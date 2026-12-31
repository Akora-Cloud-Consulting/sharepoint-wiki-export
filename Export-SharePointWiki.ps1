#Requires -Version 7.5
<#
.SYNOPSIS
    Exports a whole "Wiki for SharePoint" wiki to a folder of markdown files.

.DESCRIPTION
    Reads one site's wiki straight from SharePoint, as the person who signs in, and writes it to a folder: the page tree as
    folders, one .md file per page, the images and files the pages use, the comments, and _export.json, which lists it all.

    The script only reads. Every request it makes is an HTTPS GET to the site you name, sent from one function
    (Start-SharePointGet). It needs no licence and no app: the wiki is ordinary SharePoint data (see FORMAT.md).

    You get what the person who signs in can read. Pages they cannot open are not in the export, and SharePoint does not
    say that they exist.

.PARAMETER SiteUrl
    The address of the site that holds the wiki, for example https://contoso.sharepoint.com/sites/Handbook.

.PARAMETER OutputFolder
    The folder to write to. It must be new, empty, or an earlier export of the same wiki.

.PARAMETER ClientId
    The client ID of your own Entra app registration (see README.md). PnP.PowerShell opens a browser to sign you in.

.PARAMETER Tenant
    Your tenant, for example contoso.onmicrosoft.com. Only needed when PnP.PowerShell cannot work it out from the address.

.PARAMETER AccessToken
    A SharePoint access token you already have, instead of signing in. PnP.PowerShell is then not used at all.

.PARAMETER Zip
    Also writes the export to <OutputFolder>.zip.

.EXAMPLE
    ./Export-SharePointWiki.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Handbook -OutputFolder ./handbook -ClientId 00000000-0000-0000-0000-000000000000
#>
[CmdletBinding(DefaultParameterSetName = 'SignIn')]
param(
    [Parameter(Mandatory)] [string] $SiteUrl,
    [Parameter(Mandatory)] [string] $OutputFolder,
    [Parameter(Mandatory, ParameterSetName = 'SignIn')] [string] $ClientId,
    [Parameter(ParameterSetName = 'SignIn')] [string] $Tenant,
    [Parameter(Mandatory, ParameterSetName = 'Token')] [string] $AccessToken,
    [switch] $Zip
)

Set-StrictMode -Version 3
$ErrorActionPreference = 'Stop'

$ToolVersion = '1.0.1'
$FormatName = 'sharepoint-wiki-export'
$FormatVersion = 1

$MaxInFlight = 4            # requests to SharePoint at the same time
$PagesPerRequest = 50       # page bodies read with one request
$MaxPersonOrLookup = 8      # SharePoint refuses a query over 12 person and lookup columns; larger sets are split
$MaxNameUnits = 80          # longest file or folder name, in UTF-16 units ...
$MaxNameBytes = 200         # ... and in UTF-8 bytes, before a clash suffix and the extension
$MaxPagePath = 180          # longest path of a page inside the export

$ManifestName = '_export.json'
$PartialName = '_export.partial'
$RootNames = '_files', '_comments', '_long', $ManifestName, $PartialName

# ---------------------------------------------------------------------------------------------------------------------
# 1. Requests to SharePoint
#
# Start-SharePointGet is the only place in this script that sends anything. It sends GET, to the site's own REST API, and
# nowhere else. Redirects are not followed, so the token cannot be carried to another address.
# ---------------------------------------------------------------------------------------------------------------------

function Resolve-Site([string] $Url) {
    # The site as { Host, Path, Url }. Path is server-relative and decoded; '' for the root site.
    $uri = $null
    if (-not [Uri]::TryCreate($Url.Trim(), [UriKind]::Absolute, [ref] $uri) -or $uri.Scheme -ne 'https' -or -not $uri.IsDefaultPort -or $uri.UserInfo) {
        throw "SiteUrl must be a site address such as https://contoso.sharepoint.com/sites/Handbook. Got: $Url"
    }
    if ($uri.Host -notmatch '^[a-z0-9-]+\.(sharepoint\.(com|us|cn)|sharepoint-mil\.us|dps\.mil)$') {
        throw "$($uri.Host) is not a SharePoint Online address, so nothing was sent to it."
    }
    # The address of a page of the site works too.
    $path = [Uri]::UnescapeDataString($uri.AbsolutePath) -replace '/(SitePages|_layouts)(/.*)?$', ''
    $path = $path.TrimEnd('/')
    @{ Host = $uri.Host; Path = $path; Url = "https://$($uri.Host)$(ConvertTo-UrlPath $path)" }
}

function Assert-AllowedUrl([Uri] $Uri) {
    $api = ([Uri] "$($script:Site.Url)/_api/").AbsolutePath
    $allowed = $Uri.IsAbsoluteUri -and $Uri.Scheme -eq 'https' -and $Uri.IsDefaultPort -and -not $Uri.UserInfo -and
        $Uri.Host -eq $script:Site.Host -and $Uri.AbsolutePath.StartsWith($api, [StringComparison]::OrdinalIgnoreCase)
    if (-not $allowed) { throw "Refused a request to $Uri. This script only reads $($script:Site.Url)." }
}

function New-HttpClient {
    $handler = [System.Net.Http.HttpClientHandler]::new()
    $handler.AllowAutoRedirect = $false
    $handler.UseCookies = $false
    [System.Net.Http.HttpClient]::new($handler)
}

function Connect-Site([hashtable] $SignIn) {
    # Either the caller's token, or a PnP.PowerShell sign-in that hands out tokens for this site.
    $script:PnP = $null
    $script:Token = $SignIn.AccessToken
    $script:Http = New-HttpClient
    if ($SignIn.AccessToken) { return }

    if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
        throw 'PnP.PowerShell is not installed. Run: Install-Module PnP.PowerShell -Scope CurrentUser'
    }
    # PnP.PowerShell reports usage and looks for updates on other hosts unless it is told not to.
    $env:PNP_DISABLETELEMETRY = 'true'
    $env:PNPPOWERSHELL_DISABLETELEMETRY = 'true'
    $env:PNPPOWERSHELL_UPDATECHECK = 'Off'
    $arguments = @{ Url = $script:Site.Url; ClientId = $SignIn.ClientId; Interactive = $true; ReturnConnection = $true }
    if ($SignIn.Tenant) { $arguments.Tenant = $SignIn.Tenant }
    $script:PnP = Connect-PnPOnline @arguments
    $script:TokenRenewAt = [DateTime]::MinValue
}

function Get-BearerToken {
    # PnP.PowerShell keeps the sign-in and renews the token shortly before it ends, so asking every few minutes is enough.
    if ($script:PnP -and [DateTime]::UtcNow -ge $script:TokenRenewAt) {
        $script:Token = Get-PnPAccessToken -ResourceTypeName SharePoint -Connection $script:PnP
        $script:TokenRenewAt = [DateTime]::UtcNow.AddMinutes(4)
    }
    $script:Token
}

function Start-SharePointGet([string] $Url, [System.Net.Http.HttpCompletionOption] $Completion = 'ResponseContentRead') {
    $uri = [Uri] $Url
    Assert-AllowedUrl $uri
    $request = [System.Net.Http.HttpRequestMessage]::new([System.Net.Http.HttpMethod]::Get, $uri)
    $request.Headers.Authorization = [System.Net.Http.Headers.AuthenticationHeaderValue]::new('Bearer', (Get-BearerToken))
    $null = $request.Headers.TryAddWithoutValidation('Accept', 'application/json;odata=nometadata')
    # The form Microsoft asks for, so an administrator can recognise the traffic.
    $null = $request.Headers.TryAddWithoutValidation('User-Agent', "NONISV|SharePointWikiExport|Export-SharePointWiki/$ToolVersion")
    $script:Http.SendAsync($request, $Completion)
}

function Get-RetryDelay([System.Threading.Tasks.Task] $Task, [int] $Attempt) {
    # Seconds to wait before asking again, or $null when asking again would not help.
    $backoff = [Math]::Min(60, [Math]::Pow(2, $Attempt))
    if (-not $Task.IsCompletedSuccessfully) {
        if ($Attempt -lt 6) { return $backoff }     # the network failed
        return $null
    }
    $response = $Task.Result
    $status = [int] $response.StatusCode
    if ($status -in 429, 503) {
        # Throttled. SharePoint says how long to wait, and asking sooner makes the wait longer.
        if ($Attempt -ge 12) { return $null }
        $after = $response.Headers.RetryAfter
        if ($after -and $null -ne $after.Delta) { return [Math]::Max(1, $after.Delta.TotalSeconds) }
        if ($after -and $null -ne $after.Date) { return [Math]::Max(1, ($after.Date - [DateTimeOffset]::UtcNow).TotalSeconds) }
        return $backoff
    }
    if ($status -in 406, 408, 500, 502, 504 -and $Attempt -lt 3) { return $backoff }
    return $null
}

function Get-FailureText([System.Threading.Tasks.Task] $Task) {
    if (-not $Task.IsCompletedSuccessfully) {
        return $Task.Exception ? $Task.Exception.GetBaseException().Message : 'The request timed out.'
    }
    $response = $Task.Result
    $status = [int] $response.StatusCode
    if ($status -eq 401) {
        throw 'SharePoint did not accept the sign-in (401). The access token has ended or is not for this site. Sign in again and run the same command. Files that were already downloaded are not fetched again.'
    }
    if ($status -ge 300 -and $status -lt 400) {
        return "SharePoint sent a redirect to $($response.Headers.Location), which was not followed. If the site was renamed, use its new address."
    }
    $text = $response.Content.ReadAsStringAsync().GetAwaiter().GetResult()
    $message = [regex]::Match($text, '"value"\s*:\s*("(?:[^"\\]|\\.)*")')
    $detail = $message.Success ? ($message.Groups[1].Value | ConvertFrom-Json -DateKind String) : $response.ReasonPhrase
    "$status $detail"
}

function Read-SharePoint([string[]] $Url, [string] $Activity) {
    # Reads JSON from many addresses, at most $MaxInFlight at a time. Returns one { Ok, Data, Error } per address, in order.
    # $Activity shows progress under that name.
    $finishedCount = 0
    $results = [object[]]::new($Url.Count)
    $attempts = [int[]]::new($Url.Count)
    $waiting = [System.Collections.Generic.Queue[int]]::new()
    for ($i = 0; $i -lt $Url.Count; $i++) { $waiting.Enqueue($i) }
    $running = [System.Collections.Generic.Dictionary[System.Threading.Tasks.Task, int]]::new()
    $notBefore = [DateTime]::MinValue

    while ($waiting.Count -or $running.Count) {
        while ($waiting.Count -and $running.Count -lt $MaxInFlight -and [DateTime]::UtcNow -ge $notBefore) {
            $i = $waiting.Dequeue()
            $attempts[$i]++
            $running[(Start-SharePointGet $Url[$i])] = $i
        }
        if (-not $running.Count) { Start-Sleep -Milliseconds 100; continue }

        $tasks = [System.Threading.Tasks.Task[]] @($running.Keys)
        $finished = [System.Threading.Tasks.Task]::WaitAny($tasks, 500)
        if ($finished -lt 0) { continue }
        $task = $tasks[$finished]
        $i = $running[$task]
        $null = $running.Remove($task)

        $delay = Get-RetryDelay $task $attempts[$i]
        if ($null -ne $delay) {
            # The wait holds back every request, not only this one.
            Write-Verbose "Waiting $delay s, then asking again: $($Url[$i])"
            $until = [DateTime]::UtcNow.AddSeconds($delay)
            if ($until -gt $notBefore) { $notBefore = $until }
            $waiting.Enqueue($i)
        }
        elseif ($task.IsCompletedSuccessfully -and [int] $task.Result.StatusCode -eq 200) {
            $json = $task.Result.Content.ReadAsStringAsync().GetAwaiter().GetResult()
            # Dates stay text: a page titled "2026-01-31T00:00:00Z" must not turn into a date.
            $results[$i] = @{ Ok = $true; Data = ($json | ConvertFrom-Json -AsHashtable -DateKind String); Error = $null }
        }
        else {
            $results[$i] = @{ Ok = $false; Data = $null; Error = (Get-FailureText $task) }
        }
        if ($task.IsCompletedSuccessfully) { $task.Result.Dispose() }
        if ($null -ne $results[$i]) { $finishedCount++ }
        if ($Activity -and $finishedCount % 20 -eq 0) { Write-Progress -Activity $Activity -Status "$finishedCount of $($Url.Count)" -PercentComplete (100 * $finishedCount / $Url.Count) }
    }
    if ($Activity) { Write-Progress -Activity $Activity -Completed }
    , $results
}

function Get-SharePoint([string] $Url) {
    # One address that must answer.
    $result = (Read-SharePoint $Url)[0]
    if (-not $result.Ok) { throw "SharePoint could not answer $Url : $($result.Error)" }
    $result.Data
}

function Get-RestOfPages([hashtable] $FirstPage) {
    # The rows of a first answer and of every page after it, following SharePoint's own next links.
    $page = $FirstPage
    while ($true) {
        $page['value']
        if (-not $page['odata.nextLink']) { break }
        $page = Get-SharePoint $page['odata.nextLink']
    }
}

function Save-SharePointFile([string] $Url, [string] $Path) {
    # Streams one file to disk. Returns $null, or why it failed.
    for ($attempt = 1; ; $attempt++) {
        $task = Start-SharePointGet $Url 'ResponseHeadersRead'
        $null = ([System.IAsyncResult] $task).AsyncWaitHandle.WaitOne()
        $delay = Get-RetryDelay $task $attempt
        if ($null -eq $delay) {
            if (-not $task.IsCompletedSuccessfully -or [int] $task.Result.StatusCode -ne 200) { return Get-FailureText $task }
            $target = [System.IO.File]::Create($Path)
            try {
                $null = $task.Result.Content.CopyToAsync($target).GetAwaiter().GetResult()
                return $null
            }
            catch [System.IO.IOException], [System.Net.Http.HttpRequestException] {
                # The connection dropped half way.
                if ($attempt -ge 4) { return $_.Exception.GetBaseException().Message }
                $delay = [Math]::Pow(2, $attempt)
            }
            finally {
                $target.Dispose()
                $task.Result.Dispose()
            }
        }
        Write-Verbose "Waiting $delay s, then asking again: $Url"
        Start-Sleep -Seconds $delay
    }
}

# ---------------------------------------------------------------------------------------------------------------------
# 2. Reading the wiki
# ---------------------------------------------------------------------------------------------------------------------

function Get-ListUrl([string] $ServerRelativePath) {
    "$($script:Site.Url)/_api/web/GetList('$(ConvertTo-UrlPath $ServerRelativePath.Replace("'", "''"))')"
}

function Get-PropertyColumn([object[]] $Fields) {
    # The columns a wiki page shows as its properties: the wiki's own, and those an administrator added to Site Pages.
    $wikiColumns = 'Parent', 'Status', 'Owner', 'Tags', 'ReviewDate', 'LastReviewed', 'ExpiresOn'
    # Written under fixed names, or the body.
    $notProperties = 'Title', 'Markdown', 'WikiPageId', 'WikiOrder', 'WikiIsTemplate'
    foreach ($field in $Fields) {
        $name = $field['InternalName']
        if ($field['Hidden'] -or $field['FromBaseType'] -or $name -in $notProperties) { continue }
        if ($name -notin $wikiColumns -and ($field['ReadOnlyField'] -or -not $field['CanBeDeleted'])) { continue }
        $type = $field['TypeAsString']
        $column = @{
            Name = $name; Title = $field['Title']; Type = $type; Select = @($name); Expand = $null
            DateOnly = $type -eq 'DateTime' -and $field['DisplayFormat'] -eq 0
            RichText = [bool] $field['RichText']
            LookupField = $field['LookupField'] ? $field['LookupField'] : 'Title'
        }
        if ($type -in 'User', 'UserMulti') { $column.Select = "$name/Title", "$name/Name", "$name/EMail"; $column.Expand = $name }
        if ($type -in 'Lookup', 'LookupMulti') { $column.Select = "$name/Id", "$name/$($column.LookupField)"; $column.Expand = $name }
        $column
    }
}

function Get-ColumnQuery([object[]] $Columns) {
    # $select and $expand for these columns, as one or more queries of at most $MaxPersonOrLookup person and lookup columns.
    $plain = @($Columns | Where-Object { -not $_.Expand })
    $people = @($Columns | Where-Object { $_.Expand })
    $start = 0
    do {
        $part = @($people | Select-Object -Skip $start -First $MaxPersonOrLookup)
        $select = @('Id') + @($plain + $part | ForEach-Object { $_.Select })
        $query = '$select=' + ($select -join ',')
        if ($part) { $query += '&$expand=' + (@($part | ForEach-Object { $_.Expand }) -join ',') }
        $query
        $plain = @()
        $start += $MaxPersonOrLookup
    } while ($start -lt $people.Count)
}

function Get-ReadableColumn([string] $ListUrl, [object[]] $Columns, [System.Collections.Generic.List[object]] $NotExported) {
    # One column SharePoint cannot return would fail every request, so a query that fails is taken apart once, here.
    $answers = Read-SharePoint @(Get-ColumnQuery $Columns | ForEach-Object { "$ListUrl/items?$_&`$top=1" })
    if (@($answers | Where-Object { -not $_.Ok }).Count -eq 0) { return $Columns }
    $answers = Read-SharePoint @($Columns | ForEach-Object { "$ListUrl/items?$(Get-ColumnQuery @($_))&`$top=1" })
    for ($i = 0; $i -lt $Columns.Count; $i++) {
        if ($answers[$i].Ok) { $Columns[$i] }
        elseif ($Columns[$i].Fixed) { throw "SharePoint could not read the column $($Columns[$i].Name): $($answers[$i].Error)" }
        else { $NotExported.Add([ordered] @{ kind = 'column'; id = $Columns[$i].Name; name = $Columns[$i].Title; reason = $answers[$i].Error }) }
    }
}

function Read-Wiki {
    # Everything about the wiki except the content of its files.
    $api = "$($script:Site.Url)/_api"
    $notExported = [System.Collections.Generic.List[object]]::new()
    $pagesUrl = Get-ListUrl "$($script:Site.Path)/SitePages"

    $web = Get-SharePoint "$api/web?`$select=Title"
    $siteId = (Get-SharePoint "$api/site?`$select=Id")['Id']
    $person = Get-SharePoint "$api/web/currentuser?`$select=Title"
    $list = Get-SharePoint "$pagesUrl`?`$select=Id"
    $listId = $list['Id'].ToLowerInvariant()
    $fields = (Get-SharePoint "$pagesUrl/fields?`$select=InternalName,Title,TypeAsString,Hidden,ReadOnlyField,FromBaseType,CanBeDeleted,DisplayFormat,RichText,LookupField")['value']
    $names = @($fields | ForEach-Object { $_['InternalName'] })
    if ('WikiPageId' -notin $names -or 'Markdown' -notin $names) { throw "The site $($script:Site.Url) has no wiki: its Site Pages library has no wiki columns." }

    # The wiki's name is kept in a hidden list. Without it, the site's title is used.
    $settings = (Read-SharePoint "$(Get-ListUrl "$($script:Site.Path)/Lists/WikiSettings")/items?`$select=Title&`$filter=WikiListId eq '$listId'")[0]
    $wikiTitle = $settings.Ok -and $settings.Data['value'] ? $settings.Data['value'][0]['Title'] : $web['Title']

    # Step 1: every item of Site Pages, 5,000 at a time. No filter, because SharePoint refuses filters on large lists.
    $select = @('Id', 'Title', 'WikiPageId', 'FileRef', 'Modified')
    if ('Parent' -in $names) { $select += 'ParentId' }
    foreach ($name in 'WikiOrder', 'WikiIsTemplate') { if ($name -in $names) { $select += $name } }
    $items = @(Get-RestOfPages (Get-SharePoint "$pagesUrl/items?`$select=$($select -join ',')&`$top=5000"))
    $pages = @($items | Where-Object { $_['WikiPageId'] } | Sort-Object { $_['Id'] } | ForEach-Object { New-Page $_ })
    Write-Host "  $($pages.Count) wiki pages ($($items.Count - $pages.Count) other items in Site Pages are not wiki pages)"

    # Step 2: the bodies and the properties.
    $columns = @(
        @{ Name = 'Markdown'; Type = 'Note'; Select = 'Markdown'; Expand = $null; Fixed = $true }
        @{ Name = 'Version'; Type = 'Text'; Select = 'OData__UIVersionString'; Expand = $null; Fixed = $true }
        @{ Name = 'Dates'; Type = 'DateTime'; Select = 'Created', 'Modified'; Expand = $null; Fixed = $true }
        @{ Name = 'Author'; Type = 'User'; Select = 'Author/Title'; Expand = 'Author'; Fixed = $true }
        @{ Name = 'Editor'; Type = 'User'; Select = 'Editor/Title'; Expand = 'Editor'; Fixed = $true }
    )
    $properties = @(Get-PropertyColumn $fields)
    foreach ($column in $properties) { $column.Fixed = $false }
    if ($properties | Where-Object { $_.Type -like 'TaxonomyFieldType*' }) {
        # The names of the terms of managed metadata columns.
        $columns += @{ Name = 'TaxCatchAll'; Title = 'TaxCatchAll'; Type = 'Terms'; Select = 'TaxCatchAll/ID', 'TaxCatchAll/Term'; Expand = 'TaxCatchAll'; Fixed = $false }
    }
    $columns = @(Get-ReadableColumn $pagesUrl ($columns + $properties) $notExported)
    Read-PageContent $pagesUrl $pages $columns $notExported
    $properties = @($properties | Where-Object { $_.Name -in $columns.Name })
    Read-LocalDate $pages $properties

    # Step 3: the comments. This takes the longest. One request per page: SharePoint keeps a count on the item, but it can say 0 when there are some.
    Read-PageComment $pagesUrl $pages $notExported

    # Step 4: the names of the files.
    $files = @(Read-FileList $listId)

    @{
        SiteId = $siteId.ToLowerInvariant(); SiteTitle = $web['Title']; ListId = $listId; Title = $wikiTitle; Person = $person['Title']
        Pages = $pages; OtherItems = $items.Count - $pages.Count; Columns = $properties; Files = $files; NotExported = $notExported
    }
}

function New-Page([hashtable] $Item) {
    # The wiki's page IDs have 12 characters. Anything else in that column is not safe as a folder name.
    $order = [double] ($Item['WikiOrder'] ?? 0)
    if ($order -eq [Math]::Truncate($order) -and [Math]::Abs($order) -lt 1e15) { $order = [long] $order }        # 10, not 10.0
    $key = $Item['WikiPageId'] -cmatch '^[0-9a-hjkmnp-tv-z]{12}$' ? $Item['WikiPageId'] : "item-$($Item['Id'])"
    @{
        ItemId = [int] $Item['Id']; Key = $key; Title = [string] $Item['Title']; ParentItemId = $Item['ParentId']
        Order = $order; Template = [bool] $Item['WikiIsTemplate']; FileRef = [string] $Item['FileRef']; Modified = $Item['Modified']
        Raw = $null; Comments = @(); Path = $null; Failed = $false
    }
}

function Read-PageContent([string] $ListUrl, [object[]] $Pages, [object[]] $Columns, [System.Collections.Generic.List[object]] $NotExported) {
    # Fills Raw on every page. A group that fails is read again page by page, so one bad page costs only itself.
    $queries = @(Get-ColumnQuery $Columns)
    $byId = @{}
    foreach ($page in $Pages) { $byId[$page.ItemId] = $page }
    $urls = for ($i = 0; $i -lt $Pages.Count; $i += $PagesPerRequest) {
        $last = [Math]::Min($i + $PagesPerRequest, $Pages.Count) - 1
        $filter = "Id ge $($Pages[$i].ItemId) and Id le $($Pages[$last].ItemId) and WikiPageId ne null"
        foreach ($query in $queries) { "$ListUrl/items?$query&`$filter=$filter&`$top=5000" }
    }
    $answered = @{}
    foreach ($answer in (Read-SharePoint @($urls) 'Reading the pages')) {
        if (-not $answer.Ok) { continue }
        foreach ($row in (Get-RestOfPages $answer.Data)) {
            $page = $byId[[int] $row['Id']]
            if (-not $page) { continue }
            if (-not $page.Raw) { $page.Raw = @{} }
            foreach ($name in $row.Keys) { $page.Raw[$name] = $row[$name] }
            $answered[$page.ItemId] = 1 + $answered[$page.ItemId]
        }
    }
    foreach ($page in $Pages) {
        if ($answered[$page.ItemId] -eq $queries.Count) { continue }
        $page.Raw = @{}
        foreach ($answer in (Read-SharePoint @($queries | ForEach-Object { "$ListUrl/items($($page.ItemId))?$_" }))) {
            if ($answer.Ok) { foreach ($name in $answer.Data.Keys) { $page.Raw[$name] = $answer.Data[$name] } }
            elseif (-not $page.Failed) {
                $page.Failed = $true
                $NotExported.Add([ordered] @{ kind = 'page'; id = $page.Key; name = $page.Title; reason = $answer.Error })
            }
        }
    }
}

function Read-LocalDate([object[]] $Pages, [object[]] $Columns) {
    # SharePoint keeps a date without a time as a moment in UTC. The day it means is the day in the site's time zone, which
    # SharePoint works out itself. Each different value is asked for once.
    $script:LocalDates = @{}
    $dateColumns = @($Columns | Where-Object { $_.DateOnly })
    $values = @(foreach ($page in $Pages) { foreach ($column in $dateColumns) { if ($page.Raw[$column.Name]) { $page.Raw[$column.Name] } } }) | Sort-Object -Unique
    if (-not $values) { return }
    $answers = Read-SharePoint @($values | ForEach-Object { "$($script:Site.Url)/_api/web/regionalsettings/timezone/utctolocaltime('$_')" })
    for ($i = 0; $i -lt @($values).Count; $i++) {
        if (-not $answers[$i].Ok) { throw "SharePoint could not convert the date $(@($values)[$i]): $($answers[$i].Error)" }
        $script:LocalDates[@($values)[$i]] = $answers[$i].Data['value'].Substring(0, 10)
    }
}

function Read-PageComment([string] $ListUrl, [object[]] $Pages, [System.Collections.Generic.List[object]] $NotExported) {
    # Fills Comments on every page: the threads, oldest first, each with all its replies.
    $names = 'id', 'text', 'author', 'createdDate', 'mentions', 'contentAnchor', 'replyCount'
    $select = $names -join ','
    $withReplies = @($names) + @($names | ForEach-Object { "replies/$_" }) -join ','
    $readable = @($Pages | Where-Object { -not $_.Failed })
    $answers = Read-SharePoint @($readable | ForEach-Object { "$ListUrl/items($($_.ItemId))/Comments?`$select=$withReplies&`$expand=replies&`$top=200" }) 'Reading the comments'
    for ($i = 0; $i -lt $readable.Count; $i++) {
        $page = $readable[$i]
        try {
            if (-not $answers[$i].Ok) { throw $answers[$i].Error }
            $threads = @(Get-RestOfPages $answers[$i].Data)
            foreach ($thread in $threads) {
                # SharePoint sends at most two replies with a thread. The rest are asked for.
                if ($thread['replyCount'] -gt @($thread['replies']).Count) {
                    $thread['replies'] = @(Get-RestOfPages (Get-SharePoint "$ListUrl/items($($page.ItemId))/Comments('$($thread['id'])')/replies?`$select=$select&`$top=200"))
                }
                $thread['replies'] = @($thread['replies'] | Sort-Object { [long] $_['id'] })
            }
            $page.Comments = @($threads | Sort-Object { [long] $_['id'] })
        }
        catch {
            $NotExported.Add([ordered] @{ kind = 'comments'; id = $page.Key; name = $page.Title; reason = "$($_.Exception.Message)" })
        }
    }
}

function Read-FileList([string] $ListId) {
    # Every file in the WikiAssets library. A page's files are in WikiAssets/{list ID}/{page ID}/.
    $root = "$($script:Site.Path)/WikiAssets"
    $url = Get-ListUrl $root
    $first = (Read-SharePoint "$url/items?`$select=Id,FileRef,FSObjType,Modified,File/UniqueId,File/Length&`$expand=File&`$top=5000")[0]
    if (-not $first.Ok) {
        if ($first.Error -like '404 *') { return }      # a wiki without files
        throw "SharePoint could not list the wiki's files: $($first.Error)"
    }
    foreach ($row in (Get-RestOfPages $first.Data | Sort-Object { $_['Id'] })) {
        if ([int] $row['FSObjType'] -ne 0) { continue }
        $below = $row['FileRef'].Substring($root.Length + 1)
        $parts = $below.Split('/', 3)
        $isPageFile = $parts.Count -eq 3 -and $parts[0] -eq $ListId
        @{
            ItemId = [int] $row['Id']; FileRef = $row['FileRef']; Modified = $row['Modified']
            UniqueId = $row['File']['UniqueId'].ToLowerInvariant(); Size = [long] $row['File']['Length']
            Folder = $isPageFile ? $parts[1] : $null; Name = $isPageFile ? $parts[2] : $below
            Page = $null; Path = $null; Needed = $false; Failed = $false
        }
    }
}

# ---------------------------------------------------------------------------------------------------------------------
# 3. Names and places (no requests from here on, except the file downloads in section 6)
# ---------------------------------------------------------------------------------------------------------------------

function ConvertTo-UrlPath([string] $Path) {
    # Percent-encodes everything but letters, digits, - . _ ~ and the slashes between the parts.
    @($Path.Split('/') | ForEach-Object { [Uri]::EscapeDataString($_) }) -join '/'
}

function Get-NameKey([string] $Name) {
    # Two names with the same key are the same file on Windows or macOS.
    $Name.Normalize([System.Text.NormalizationForm]::FormC).ToLowerInvariant()
}

function ConvertTo-SafeName([string] $Text, [string] $WhenEmpty) {
    # A name that Windows, macOS and Linux all accept, and that cannot leave its folder.
    $name = $Text -replace '[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]', '-'      # half a character
    $name = $name.Normalize([System.Text.NormalizationForm]::FormC)
    $name = $name -replace '[\\/:*?"<>|\p{Cc}\u2028\u2029\u202A-\u202E\u2066-\u2069]+', '-'
    $name = $name -replace '^[\s.]+', ''
    while ($name.Length -gt $MaxNameUnits -or [System.Text.Encoding]::UTF8.GetByteCount($name) -gt $MaxNameBytes) {
        $name = $name.Substring(0, $name.Length - ([char]::IsLowSurrogate($name[-1]) ? 2 : 1))
    }
    $name = $name -replace '[\s.]+$', ''
    if (-not $name) { $name = $WhenEmpty }
    # Windows keeps these names for devices, whatever follows the first dot.
    if ($name -match '^(CON|PRN|AUX|NUL|CONIN\$|CONOUT\$|(COM|LPT)[0-9\u00B9\u00B2\u00B3])\s*(\.|$)') { $name = "_$name" }
    $name
}

function Set-PagePath([object[]] $Pages, [System.Collections.Generic.List[object]] $Notes) {
    # Gives every page its Path: Parent/Child.md. $Pages is in item ID order.
    $byId = @{}
    foreach ($page in $Pages) { $byId[$page.ItemId] = $page }
    $top = [System.Collections.Generic.List[object]]::new()
    $children = @{}
    foreach ($page in $Pages) {
        $page.Parent = $page.ParentItemId ? $byId[[int] $page.ParentItemId] : $null
        if ($page.Parent) {
            if (-not $children[$page.Parent.ItemId]) { $children[$page.Parent.ItemId] = [System.Collections.Generic.List[object]]::new() }
            $children[$page.Parent.ItemId].Add($page)
        }
        else {
            $top.Add($page)
            if ($page.ParentItemId) { $Notes.Add([ordered] @{ kind = 'parent-missing'; page = $page.Key; detail = "Its parent (item $($page.ParentItemId)) is not a wiki page you can read. The page is at the top level." }) }
        }
    }

    # Pages that no top-level page leads to are in, or below, a loop of parents. Each loop is cut at its lowest item ID.
    $reached = [System.Collections.Generic.HashSet[int]]::new()
    $walk = {
        param($from)
        $queue = [System.Collections.Generic.Queue[object]]::new()
        $queue.Enqueue($from)
        while ($queue.Count) {
            $page = $queue.Dequeue()
            if ($reached.Add($page.ItemId) -and $children[$page.ItemId]) { foreach ($child in $children[$page.ItemId]) { $queue.Enqueue($child) } }
        }
    }
    foreach ($page in $top) { & $walk $page }
    foreach ($page in $Pages) {
        if ($reached.Contains($page.ItemId)) { continue }
        $seen = [System.Collections.Generic.HashSet[int]]::new()
        $at = $page
        while ($seen.Add($at.ItemId)) { $at = $at.Parent }
        $lowest = $at
        for ($next = $at.Parent; $next.ItemId -ne $at.ItemId; $next = $next.Parent) { if ($next.ItemId -lt $lowest.ItemId) { $lowest = $next } }
        $null = $children[$lowest.Parent.ItemId].Remove($lowest)
        $top.Add($lowest)
        $Notes.Add([ordered] @{ kind = 'parent-loop'; page = $lowest.Key; detail = 'Its parents lead back to itself. The page is at the top level.' })
        & $walk $lowest
    }

    # Folder by folder. In one folder the page with the lowest item ID gets the plain name.
    $folders = [System.Collections.Generic.Queue[object]]::new()
    $folders.Enqueue(@{ Path = ''; Pages = $top; Taken = $RootNames })
    while ($folders.Count) {
        $folder = $folders.Dequeue()
        $taken = [System.Collections.Generic.HashSet[string]]::new([string[]] $folder.Taken)
        foreach ($page in @($folder.Pages | Sort-Object { $_.ItemId })) {
            # A page takes two names: its file (Name.md) and the folder of its children (Name).
            $name = ConvertTo-SafeName $page.Title 'page'
            while ($taken.Contains((Get-NameKey $name)) -or $taken.Contains((Get-NameKey "$name.md"))) { $name = "$name ($($page.Key))" }
            $null = $taken.Add((Get-NameKey $name))
            $null = $taken.Add((Get-NameKey "$name.md"))
            $path = "$($folder.Path)$name"
            if ("$path.md".Length -gt $MaxPagePath) {
                $path = "_long/$($page.Key)"
                $Notes.Add([ordered] @{ kind = 'long-path'; page = $page.Key; detail = "Its path would be over $MaxPagePath characters. The page and the pages below it are in _long." })
            }
            $page.Path = "$path.md"
            if ($children[$page.ItemId]) { $folders.Enqueue(@{ Path = "$path/"; Pages = $children[$page.ItemId]; Taken = @() }) }
        }
    }
}

function Set-FilePath([object[]] $Files, [object[]] $Pages) {
    # Gives every file its Path: _files/{page ID}/{name}. A page's files are needed; others only when a page links to them.
    $owners = @{}
    foreach ($page in $Pages) { $owners[$page.Key] = $page; $owners["$($page.ItemId)"] = $page }
    $taken = [System.Collections.Generic.HashSet[string]]::new()
    foreach ($file in $Files) {
        $owner = $file.Folder ? $owners[$file.Folder] : $null
        $file.Page = $owner ? $owner.Key : $null
        $file.Needed = $null -ne $owner
        $folder = $owner ? "_files/$($owner.Key)" : '_files/_other'
        $extension = [regex]::Match($file.Name, '(?<=[^/])\.[A-Za-z0-9]{1,10}$').Value
        $stem = ConvertTo-SafeName $file.Name.Substring(0, $file.Name.Length - $extension.Length) 'file'
        $path = "$folder/$stem$extension"
        if (-not $taken.Add((Get-NameKey $path))) {
            $path = "$folder/$stem ($($file.ItemId))$extension"
            $null = $taken.Add((Get-NameKey $path))
        }
        $file.Path = $path
    }
}

function Get-RelativeLink([string] $FromPath, [string] $ToPath) {
    # The link from one file of the export to another, percent-encoded.
    $from = @($FromPath.Split('/') | Select-Object -SkipLast 1)
    $to = $ToPath.Split('/')
    $same = 0
    while ($same -lt $from.Count -and $same -lt $to.Count - 1 -and $from[$same] -ceq $to[$same]) { $same++ }
    $parts = @('..') * ($from.Count - $same) + @($to | Select-Object -Skip $same)
    ConvertTo-UrlPath ($parts -join '/')
}

# ---------------------------------------------------------------------------------------------------------------------
# 4. Links in a page's body
# ---------------------------------------------------------------------------------------------------------------------

function New-LinkIndex([hashtable] $Wiki) {
    # What a link can point to. Pages and files that could not be read are left out, so no link leads to a missing file.
    $index = @{ PageById = @{}; PageByTitle = @{}; PageByAddress = @{}; FileByAddress = @{}; FileById = @{} }
    foreach ($page in $Wiki.Pages) {
        if ($page.Failed) { continue }
        $index.PageById[$page.Key] = $page
        $index.PageByAddress[$page.FileRef.ToLowerInvariant()] = $page
        $title = Get-TitleKey $page.Title
        if (-not $index.PageByTitle.ContainsKey($title)) { $index.PageByTitle[$title] = $page }     # the lowest item ID
    }
    foreach ($file in $Wiki.Files) {
        if ($file.Failed) { continue }
        $index.FileByAddress[$file.FileRef.ToLowerInvariant()] = $file
        $index.FileById[$file.UniqueId] = $file
    }
    $index
}

function Get-TitleKey([string] $Title) { ($Title.Trim() -replace '\s+', ' ').ToLowerInvariant() }

function Get-HeadingAnchor([string] $Heading) {
    # The anchor that GitHub, VS Code and most markdown tools give a heading.
    [Uri]::EscapeDataString(($Heading.Trim().ToLowerInvariant() -replace '[^\p{L}\p{M}\p{N}_\- ]', '' -replace ' ', '-'))
}

function ConvertTo-MarkdownText([string] $Text) {
    # Plain text as markdown that shows exactly that text.
    $escaped = $Text -replace '([\\`*\[\]<>|~$])', '\$1'
    $escaped = $escaped -replace '(?<![\p{L}\p{N}])_|_(?![\p{L}\p{N}])', '\_'
    $escaped -replace '&(?=#?[A-Za-z0-9]+;)', '\&'
}

function Find-WikiLink([string] $Text, [int] $Start, [int] $End) {
    # The wikilinks in a piece of the body: [[Title]], [[Title#Heading]], [[Title|label]], each with or without {#page id}.
    # In a table the | is written \|.
    $pattern = [regex] '\[\[(?<inner>[^\[\]\n]+)\]\](\{#(?<id>[0-9a-hjkmnp-tv-z]{12})\})?'
    for ($match = $pattern.Match($Text, $Start); $match.Success -and $match.Index + $match.Length -le $End; $match = $match.NextMatch()) {
        $slashes = 0
        while ($match.Index - $slashes -gt $Start -and $Text[$match.Index - $slashes - 1] -eq '\') { $slashes++ }
        if ($slashes % 2) { continue }
        $target, $label = $match.Groups['inner'].Value.Replace('\|', '|').Split('|', 2)
        $title, $heading = $target.Split('#', 2)
        if (-not $title.Trim()) { continue }
        @{
            Start = $match.Index; End = $match.Index + $match.Length; Title = $title.Trim(); Heading = "$heading".Trim(); Label = "$label".Trim()
            Id = $match.Groups['id'].Value; WithoutId = "[[$($match.Groups['inner'].Value)]]"
        }
    }
}

function Convert-LinkTarget([string] $Url, [string] $Raw, [hashtable] $Page, [hashtable] $Index) {
    # Where an ordinary link or image goes. $Url is the address, $Raw the address as it is written in the body.
    # Returns { Text } with the new address, plus Page or File when it is in the export, or $null to leave the link alone.
    if (-not $Url) { return $null }
    if ($Url.StartsWith('#')) { return $Url.StartsWith('#h-') ? @{ Text = $Url.Substring(0, 1) + $Url.Substring(3) } : $null }

    $address = $null
    $base = [Uri] "https://$($script:Site.Host)$(ConvertTo-UrlPath $Page.FileRef)"
    if (-not [Uri]::TryCreate($base, $Url, [ref] $address) -or $address.Scheme -notin 'https', 'http') { return $null }
    $isRelative = $Url -notmatch '^[A-Za-z][A-Za-z0-9+.-]*:'
    if ($address.Host -ne $script:Site.Host) { return $isRelative ? @{ Text = $address.AbsoluteUri } : $null }

    $path = [Uri]::UnescapeDataString($address.AbsolutePath)
    $file = $Index.FileByAddress[$path.ToLowerInvariant()]
    if (-not $file -and $path -match '/_layouts/15/(viewer|Doc)\.aspx$') {
        # A link by the file's ID, which SharePoint makes so that the file can be renamed.
        $id = [regex]::Match([Uri]::UnescapeDataString($address.Query), '[?&]sourcedoc=\{?([0-9a-fA-F-]{36})').Groups[1].Value.ToLowerInvariant()
        if ($id) { $file = $Index.FileById[$id] }
    }
    if ($file) { return @{ Text = (Get-RelativeLink $Page.Path $file.Path) + $address.Fragment; File = $file } }

    $target = $Index.PageByAddress[$path.ToLowerInvariant()]
    if ($target) { return @{ Text = (Get-RelativeLink $Page.Path $target.Path) + ($address.Fragment -replace '^#h-', '#'); Page = $target } }

    # Something else on SharePoint: the full address, so that the link works from a file on disk. A file of the wiki's
    # library that is not in the export is unresolved. Any other place on SharePoint is Outside: it is listed, not copied.
    $missing = $path.StartsWith("$($script:Site.Path)/WikiAssets/", [StringComparison]::OrdinalIgnoreCase)
    if (-not $isRelative) { return @{ Text = $Raw; Missing = $missing; Outside = -not $missing } }
    if ($Raw -match '^<?/(?!/)') { return @{ Text = $Raw -replace '^(<?)/', "`$1https://$($script:Site.Host)/"; Missing = $missing; Outside = -not $missing } }
    @{ Text = $address.AbsoluteUri.Replace('(', '%28').Replace(')', '%29'); Missing = $missing; Outside = -not $missing }
}

function Get-MarkdownParser {
    # Markdig, the markdown parser that ships with PowerShell. The wiki shows HTML in a body as text, so HTML is off.
    if (-not ('Markdig.Markdown' -as [type])) { throw 'This PowerShell has no Markdig, which this script needs. Use PowerShell 7.5, 7.6 or 7.7.' }
    $builder = [Markdig.MarkdownPipelineBuilder]::new()
    $null = [Markdig.MarkdownExtensions]::UsePreciseSourceLocation($builder)
    $null = [Markdig.MarkdownExtensions]::DisableHtml($builder)
    $null = [Markdig.MarkdownExtensions]::UsePipeTables($builder)
    $builder.Build()
}

function Get-TextRegion([object[]] $Nodes, [string] $Text) {
    # The pieces of a body that hold running text, as { Start, End }.
    foreach ($node in $Nodes) {
        if ($node -is [Markdig.Extensions.Tables.TableRow]) {
            # A cell runs to the start of the next one. Markdig's own end is too early when a cell holds a single "[".
            $cells = @($node | Where-Object { $_.Span.Length -gt 0 })
            for ($i = 0; $i -lt $cells.Count; $i++) {
                $end = $i + 1 -lt $cells.Count ? $cells[$i + 1].Span.Start : $Text.IndexOf("`n", $cells[$i].Span.Start)
                @{ Start = $cells[$i].Span.Start; End = $end -lt 0 ? $Text.Length : $end }
            }
        }
        elseif ($node -is [Markdig.Syntax.LeafBlock] -and $null -ne $node.Inline -and $node.Parent -isnot [Markdig.Extensions.Tables.TableCell]) {
            @{ Start = $node.Span.Start; End = $node.Span.End + 1 }
        }
    }
}

function Convert-Body([hashtable] $Page, [hashtable] $Index, [System.Collections.Generic.List[object]] $Unresolved, [System.Collections.Generic.List[object]] $OnSharePoint) {
    # The body with its links made relative. Nothing but links changes, and links in code and formulas stay as they are.
    $text = ([string] $Page.Raw['Markdown']) -replace "`r`n?", "`n"
    $document = [Markdig.Markdown]::Parse($text, $script:MarkdownParser)
    $nodes = @([Markdig.Syntax.MarkdownObjectExtensions]::Descendants($document))
    $edits = [System.Collections.Generic.List[object]]::new()
    $inside = { param($position, $spans) foreach ($span in $spans) { if ($position -ge $span.Start -and $position -le $span.End) { return $span } } }

    # Display formulas ($$ on its own lines, or $$x$$ on one) and, for addresses relative to the page, formulas in a line.
    $formulas = @([regex]::Matches($text, '(?m)^[ \t>]*\$\$[ \t]*\n(?:(?![ \t>]*(?:\$\$)?[ \t]*$).*\n)+[ \t>]*\$\$[ \t]*$|^[ \t>]*\$\$[^$\n]+\$\$[ \t]*$') |
            ForEach-Object { @{ Start = $_.Index; End = $_.Index + $_.Length - 1 } })
    $inlineFormulas = @([regex]::Matches($text, '(?<![\\$\w])\$(?=[^\s$])[^$\n`]*(?<=\S)\$(?!\d)') |
            ForEach-Object { @{ Start = $_.Index; End = $_.Index + $_.Length - 1 } })
    $code = @($nodes | Where-Object { $_ -is [Markdig.Syntax.Inlines.CodeInline] -or $_ -is [Markdig.Syntax.Inlines.AutolinkInline] } |
            ForEach-Object { @{ Start = $_.Span.Start; End = $_.Span.End } })
    $links = @($nodes | Where-Object { $_ -is [Markdig.Syntax.Inlines.LinkInline] })

    # Wikilinks. They live in paragraphs, headings and table cells, never in code blocks.
    foreach ($region in @(Get-TextRegion $nodes $text)) {
        foreach ($wikiLink in @(Find-WikiLink $text $region.Start $region.End)) {
            if ((& $inside $wikiLink.Start $code) -or (& $inside $wikiLink.Start $formulas)) { continue }
            # [text [[Title]]](address): a link cannot hold a link, so the wikilink becomes its text.
            $outer = $links | Where-Object { $_.Span.Start -lt $wikiLink.Start -and $_.Span.End -ge $wikiLink.End } | Select-Object -First 1
            if ($outer -and $outer.UrlSpan.Length -gt 0 -and $wikiLink.Start -ge $outer.UrlSpan.Start -and $wikiLink.Start -le $outer.Span.End -and $outer.UrlSpan.Start -gt $outer.Span.Start) { continue }

            $target = $wikiLink.Id ? $Index.PageById[$wikiLink.Id] : $Index.PageByTitle[(Get-TitleKey $wikiLink.Title)]
            if (-not $target) {
                $edits.Add(@{ Start = $wikiLink.Start; End = $wikiLink.End; Text = $wikiLink.WithoutId })
                $Unresolved.Add([ordered] @{ page = $Page.Key; link = $text.Substring($wikiLink.Start, $wikiLink.End - $wikiLink.Start); reason = 'page-not-in-export' })
                continue
            }
            $shown = $wikiLink.Label
            if (-not $shown) { $shown = ($target.Title ? $target.Title : $wikiLink.Title) + ($wikiLink.Heading ? " > $($wikiLink.Heading)" : '') }
            $shown = ConvertTo-MarkdownText ($shown -replace '\s+', ' ').Trim()
            if ($outer) { $edits.Add(@{ Start = $wikiLink.Start; End = $wikiLink.End; Text = $shown }); continue }
            $address = (Get-RelativeLink $Page.Path $target.Path) + ($wikiLink.Heading ? "#$(Get-HeadingAnchor $wikiLink.Heading)" : '')
            # ![[Title]] is an exclamation mark and a link. Without the backslash it would turn into an image.
            $mark = $wikiLink.Start -gt 0 -and $text[$wikiLink.Start - 1] -eq '!' -and ($wikiLink.Start -eq 1 -or $text[$wikiLink.Start - 2] -ne '\')
            $edits.Add(@{ Start = $wikiLink.Start - [int] $mark; End = $wikiLink.End; Text = ($mark ? '\!' : '') + "[$shown]($address)" })
        }
    }
    $wikiSpans = @($edits | ForEach-Object { @{ Start = $_.Start; End = $_.End - 1 } })

    # Ordinary links, images, and the addresses at the foot of a page that [text][name] links use.
    $done = [System.Collections.Generic.HashSet[int]]::new()
    $shownLabels = @($links | Where-Object { $_.IsImage -and $_.Label } | ForEach-Object { $_.Label.ToLowerInvariant() })
    foreach ($node in $nodes) {
        $isLink = $node -is [Markdig.Syntax.Inlines.LinkInline] -and -not $node.IsAutoLink
        if (-not $isLink -and $node -isnot [Markdig.Syntax.LinkReferenceDefinition]) { continue }
        $span = $node.UrlSpan
        if ($span.Length -le 0 -or -not $done.Add($span.Start)) { continue }
        if ((& $inside $node.Span.Start $formulas) -or (& $inside $node.Span.Start $wikiSpans) -or (& $inside $span.Start $wikiSpans)) { continue }
        # $f[x](y)$ is a formula, not a link to a page called y.
        if ($node.Url -notmatch '^([/#]|[A-Za-z][A-Za-z0-9+.-]*:)' -and (& $inside $node.Span.Start $inlineFormulas)) { continue }
        $raw = $text.Substring($span.Start, $span.Length)
        $new = Convert-LinkTarget $node.Url $raw $Page $Index
        if (-not $new) { continue }
        if ($new['File']) { $new['File'].Needed = $true }
        if ($new['Missing']) { $Unresolved.Add([ordered] @{ page = $Page.Key; link = $node.Url; reason = 'file-not-in-export' }) }
        if ($new['Outside']) {
            # A picture or video is shown by image syntax, or by a [name] definition that an image uses.
            $shown = $node -is [Markdig.Syntax.Inlines.LinkInline] ? $node.IsImage : $shownLabels -contains ("$($node.Label)").ToLowerInvariant()
            $OnSharePoint.Add([ordered] @{ page = $Page.Key; link = $new.Text.Trim('<', '>'); shown = [bool] $shown })
        }
        $edits.Add(@{ Start = $span.Start; End = $span.Start + $span.Length; Text = $new.Text })
    }

    $output = [System.Text.StringBuilder]::new()
    $at = 0
    foreach ($edit in @($edits | Sort-Object { $_.Start })) {
        $null = $output.Append($text, $at, $edit.Start - $at).Append($edit.Text)
        $at = $edit.End
    }
    $output.Append($text, $at, $text.Length - $at).ToString().TrimEnd("`n") + "`n"
}

# ---------------------------------------------------------------------------------------------------------------------
# 5. The text of the files
# ---------------------------------------------------------------------------------------------------------------------

function Format-Utc([string] $Value) {
    # 2026-01-31T09:30:00Z, with milliseconds only when there are any.
    if (-not $Value) { return $null }
    $moment = [DateTimeOffset]::Parse($Value, [cultureinfo]::InvariantCulture, [System.Globalization.DateTimeStyles]::AssumeUniversal).UtcDateTime
    $moment.ToString($moment.Millisecond ? "yyyy-MM-dd'T'HH:mm:ss.fff'Z'" : "yyyy-MM-dd'T'HH:mm:ss'Z'", [cultureinfo]::InvariantCulture)
}

function ConvertTo-YamlText([string] $Text) {
    # Plain when YAML reads it back as the same text, otherwise in double quotes with JSON's escapes.
    $isPlain = $Text -match '^\p{L}[\p{L}\p{N}_ .,()/+''-]*\z' -and $Text -notmatch '\s\z' -and $Text -notmatch '^(true|false|yes|no|on|off|y|n|null)\z'
    if ($isPlain) { return $Text }
    $escaped = $Text.Replace('\', '\\').Replace('"', '\"').Replace("`n", '\n').Replace("`r", '\r').Replace("`t", '\t').Replace("`b", '\b').Replace("`f", '\f')
    $escaped = [regex]::Replace($escaped, '[\x00-\x1F]', { param($m) '\u{0:x4}' -f [int] $m.Value[0] })
    "`"$escaped`""
}

function Format-YamlEntry([string] $Key, $Value) {
    # $Value: $null, text, a number, a boolean, a list of text, or @{ Plain = text } for dates.
    $name = ConvertTo-YamlText $Key
    if ($null -eq $Value) { return "${name}:" }
    if ($Value -is [hashtable]) { return "${name}: $($Value.Plain)" }
    if ($Value -is [bool]) { return "${name}: $($Value ? 'true' : 'false')" }
    if ($Value -is [array]) {
        if ($Value.Count -eq 0) { return "${name}: []" }
        return @("${name}:") + @($Value | ForEach-Object { "  - $(ConvertTo-YamlText $_)" })
    }
    if ($Value -is [string]) { return "${name}: $(ConvertTo-YamlText $Value)" }
    "${name}: $(([double] $Value).ToString('R', [cultureinfo]::InvariantCulture))"
}

function ConvertFrom-RichText([string] $Html) {
    $text = $Html -replace '<(?:br|/p|/div|/li)\b[^>]*>', "`n" -replace '<[^>]*>', ''
    $entities = @{ 'amp' = '&'; 'lt' = '<'; 'gt' = '>'; 'quot' = '"'; '#39' = "'"; 'nbsp' = ' ' }
    [regex]::Replace($text, '&(amp|lt|gt|quot|#39|nbsp);', { param($m) $entities[$m.Groups[1].Value] }).Trim()
}

function Get-PropertyValue([hashtable] $Column, [hashtable] $Raw) {
    # One property as people read it: names for people and lookups, text for choices, ISO 8601 for dates.
    $value = $Raw[$Column.Name]
    $isList = $Column.Type.EndsWith('Multi') -or $Column.Type -eq 'MultiChoice'
    switch -Wildcard ($Column.Type) {
        'User*' { $value = @($value | Where-Object { $_ } | ForEach-Object { $_['Title'], $_['Name'], $_['EMail'] | Where-Object { $_ } | Select-Object -First 1 }) }
        'Lookup*' { $value = @($value | Where-Object { $_ -and $_['Id'] } | ForEach-Object { [string] $_[$Column.LookupField] }) }
        'TaxonomyFieldType*' {
            # For a single term SharePoint sends a number instead of the name. The names are in TaxCatchAll.
            $value = @($value | Where-Object { $_ } | ForEach-Object {
                    $term = $_
                    $named = @($Raw['TaxCatchAll'] | Where-Object { $_ -and $_['ID'] -eq $term['WssId'] })
                    $named ? $named[0]['Term'] : [string] $term['Label']
                })
        }
        'MultiChoice' { $value = @($value | Where-Object { $_ } | ForEach-Object { [string] $_ }) }
        'Boolean' { return $null -eq $value ? $null : [bool] $value }
        'DateTime' {
            if (-not $value) { return $null }
            return @{ Plain = $Column.DateOnly ? $script:LocalDates[$value] : (Format-Utc $value) }
        }
        'URL' { return $value -and $value['Url'] ? $value['Url'] : $null }
        'Note' { if ($value -and $Column.RichText) { $value = ConvertFrom-RichText $value } }
        'Text' {
            if ($Column.Name -eq 'Tags') { return , @("$value".Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }
        }
    }
    if ($isList) { return , @($value) }
    if ($value -is [array]) { $value = $value.Count ? $value[0] : $null }
    if ($value -is [System.Collections.IDictionary]) { $value = $value['Label'] ?? $value['Title'] ?? $value['Description'] }
    if ($null -eq $value -or ($value -is [string] -and $value -eq '')) { return $null }
    if ($Column.Type -in 'Number', 'Currency') { return [double] $value }
    [string] $value
}

function Format-Page([hashtable] $Page, [object[]] $Columns, [string] $Body) {
    # The .md file of a page: its properties as YAML front matter, a blank line, and the body.
    $raw = $Page.Raw
    $entries = [System.Collections.Generic.List[string]]::new()
    $add = { param($key, $value) foreach ($line in @(Format-YamlEntry $key $value)) { $entries.Add($line) } }
    & $add 'Title' $Page.Title
    & $add 'WikiPageId' $Page.Key
    & $add 'ParentId' ($Page.Parent ? $Page.Parent.Key : $null)
    & $add 'Order' $Page.Order
    & $add 'Template' $Page.Template
    & $add 'Version' $raw['OData__UIVersionString']
    # YAML keys must differ: a column whose name is taken gets its internal name after it.
    $taken = [System.Collections.Generic.HashSet[string]]::new([string[]] ('title', 'wikipageid', 'parentid', 'order', 'template', 'version', 'created', 'author', 'modified', 'editor'))
    foreach ($column in $Columns) {
        $key = $taken.Contains($column.Title.ToLowerInvariant()) ? "$($column.Title) ($($column.Name))" : $column.Title
        $null = $taken.Add($key.ToLowerInvariant())
        & $add $key (Get-PropertyValue $column $raw)
    }
    & $add 'Created' @{ Plain = (Format-Utc $raw['Created']) }
    & $add 'Author' ($raw['Author'] ? $raw['Author']['Title'] : $null)
    & $add 'Modified' @{ Plain = (Format-Utc $raw['Modified']) }
    & $add 'Editor' ($raw['Editor'] ? $raw['Editor']['Title'] : $null)
    "---`n$($entries -join "`n")`n---`n`n$Body"
}

function Get-CommentAnchor([hashtable] $Comment) {
    # The wiki keeps what a comment is about, and whether it is resolved, as JSON beside the comment.
    $anchor = $Comment['contentAnchor']
    if (-not $anchor -or -not $anchor['position']) { return @{} }
    try { $value = $anchor['position'] | ConvertFrom-Json -AsHashtable -DateKind String } catch { return @{} }
    $value -is [hashtable] -and $value['v'] -eq 1 ? $value : @{}
}

function Format-CommentText([hashtable] $Comment, [hashtable] $Anchor) {
    # A comment is plain text with HTML entities and @mention{0} for people. Written so that markdown shows the same text.
    $people = @($Comment['mentions'] | Where-Object { $_ })
    if (-not $people) { $people = @($Anchor['people'] | Where-Object { $_ }) }
    $text = [System.Net.WebUtility]::HtmlDecode([string] $Comment['text']) -replace "`r`n?", "`n"
    $text = [regex]::Replace($text, '@mention\{(\d{1,4})\}', { param($m) $n = [int] $m.Groups[1].Value; $n -lt $people.Count ? "@$($people[$n]['name'])" : $m.Value })
    $lines = foreach ($line in $text.Trim("`n").Split("`n")) {
        $indent = $line.Length - $line.TrimStart().Length
        $rest = ConvertTo-MarkdownText $line.Trim()
        $rest = $rest -replace '^([#+=-])', '\$1' -replace '^(\d+)([.)])', '$1\$2'      # not a heading, a list or a rule
        '&nbsp;' * $indent + $rest
    }
    # A backslash at the end of a line keeps the line break; an empty line starts a paragraph.
    (@($lines) -join "\`n") -replace '(?m)^\\$', '' -replace '\\\n\n', "`n`n"
}

function Format-Comments([hashtable] $Page) {
    # The comments of a page as one .md file. Its place under _comments is the page's place in the export.
    $path = "_comments/$($Page.Path)"
    $count = 0
    $parts = [System.Collections.Generic.List[string]]::new()
    $number = 0
    foreach ($thread in $Page.Comments) {
        $number++; $count++
        $anchor = Get-CommentAnchor $thread
        $events = [System.Collections.Generic.List[object]]::new()
        # Only its author can mark a comment itself as resolved, so the name stored in the mark is not used.
        if ($anchor['resolved']) { $events.Add(@{ Kind = 'resolve'; Name = $thread['author']['name']; At = Format-Utc $anchor['resolved']['at'] }) }
        $replies = foreach ($reply in $thread['replies']) {
            $marker = Get-CommentAnchor $reply
            if ($marker['kind'] -in 'resolve', 'reopen') { $events.Add(@{ Kind = $marker['kind']; Name = $reply['author']['name']; At = Format-Utc $reply['createdDate'] }) }
            else { @{ Reply = $reply; Anchor = $marker } }
        }
        $state = @($events | Sort-Object { [DateTimeOffset] $_.At } -Stable)
        $parts.Add("## $number. $(ConvertTo-MarkdownText $thread['author']['name']), $(Format-Utc $thread['createdDate'])")
        if ($state -and $state[-1].Kind -eq 'resolve') { $parts.Add("Resolved by $(ConvertTo-MarkdownText $state[-1].Name), $($state[-1].At)") }
        if ($anchor['kind'] -eq 'text_quote') { $parts.Add("> $(ConvertTo-MarkdownText ($anchor['quote'] -replace '\s+', ' ').Trim())") }
        $parts.Add((Format-CommentText $thread $anchor))
        $replyNumber = 0
        foreach ($item in $replies) {
            $replyNumber++; $count++
            $parts.Add("### $number.$replyNumber. $(ConvertTo-MarkdownText $item.Reply['author']['name']), $(Format-Utc $item.Reply['createdDate'])")
            $parts.Add((Format-CommentText $item.Reply $item.Anchor))
        }
    }
    $front = @(Format-YamlEntry 'Title' $Page.Title) + @(Format-YamlEntry 'WikiPageId' $Page.Key) + @(Format-YamlEntry 'Comments' $count)
    $head = "# Comments on [$(ConvertTo-MarkdownText ($Page.Title ? $Page.Title : 'page'))]($(Get-RelativeLink $path $Page.Path))"
    @{ Path = $path; Count = $count; Text = "---`n$($front -join "`n")`n---`n`n$head`n`n$($parts -join "`n`n")`n" }
}

# ---------------------------------------------------------------------------------------------------------------------
# 6. Writing the folder
#
# The script never deletes a file. It replaces a file only when the last run wrote it and nobody changed it since, which it
# knows from _export.json (the paths) and from the file's date (set to the date the page or file was changed in SharePoint).
# ---------------------------------------------------------------------------------------------------------------------

function Resolve-OutputPath([string] $Root, [string] $Path) {
    $full = [System.IO.Path]::GetFullPath([System.IO.Path]::Combine($Root, $Path))
    if (-not $full.StartsWith($Root + [System.IO.Path]::DirectorySeparatorChar, [StringComparison]::Ordinal)) { throw "Refused to write outside the output folder: $Path" }
    $full
}

function Get-EarlierExport([string] $Root, [string] $SiteId, [string] $ListId) {
    # The files an earlier run wrote, or may have written before it stopped: @{ path; modified }. Throws when the folder holds anything else.
    if (-not [System.IO.Directory]::Exists($Root) -or -not @([System.IO.Directory]::EnumerateFileSystemEntries($Root) | Select-Object -First 1)) { return }
    $manifest = $null
    $path = Join-Path $Root $ManifestName
    if ([System.IO.File]::Exists($path)) {
        try { $manifest = [System.IO.File]::ReadAllText($path) | ConvertFrom-Json -AsHashtable -DateKind String } catch { $manifest = $null }
    }
    if ($manifest -isnot [hashtable] -or $manifest['format'] -ne $FormatName) { throw "The folder $Root is not empty and is not an export made by this script. Choose a new folder." }
    if ($manifest['formatVersion'] -ne $FormatVersion) { throw "The folder $Root holds an export of another format version. Choose a new folder." }
    if (-not $SiteId) { return }
    if ($manifest['site']['id'] -ne $SiteId -or $manifest['wiki']['listId'] -ne $ListId) { throw "The folder $Root holds an export of another wiki ($($manifest['site']['url'])). Choose a new folder." }
    foreach ($entry in @($manifest['written']) + @($manifest['leftover'])) { if ($entry) { $entry } }
    foreach ($page in @($manifest['pages'])) {
        if (-not $page) { continue }
        @{ path = $page['path']; modified = $page['modified'] }
        if ($page['commentsPath']) { @{ path = $page['commentsPath']; modified = $page['modified'] } }
    }
    foreach ($file in @($manifest['files'])) { if ($file) { @{ path = $file['path']; modified = $file['modified'] } } }
}

function Test-SameMoment([string] $Path, [string] $Modified) {
    # Some disks and archives keep dates to two seconds.
    [Math]::Abs(([System.IO.File]::GetLastWriteTimeUtc($Path) - [DateTimeOffset]::Parse($Modified, [cultureinfo]::InvariantCulture).UtcDateTime).TotalSeconds) -le 2
}

function Assert-NothingInTheWay([string] $Root, [object[]] $Planned, [object[]] $Earlier) {
    $known = @{}
    foreach ($entry in $Earlier) { $key = Get-NameKey $entry['path']; $known[$key] = @($known[$key] | Where-Object { $_ }) + $entry['modified'] }
    $blocked = [System.Collections.Generic.List[string]]::new()
    foreach ($entry in $Planned) {
        $full = Resolve-OutputPath $Root $entry.path
        if ([System.IO.Directory]::Exists($full)) { $blocked.Add($entry.path); continue }
        for ($slash = $entry.path.LastIndexOf('/'); $slash -gt 0; $slash = $entry.path.LastIndexOf('/', $slash - 1)) {
            $folder = $entry.path.Substring(0, $slash)
            if ([System.IO.File]::Exists((Resolve-OutputPath $Root $folder))) { $blocked.Add($folder) }
        }
        if (-not [System.IO.File]::Exists($full)) { continue }
        $dates = @($known[(Get-NameKey $entry.path)] | Where-Object { $_ })
        if (-not @($dates | Where-Object { Test-SameMoment $full $_ })) { $blocked.Add($entry.path) }
    }
    if ($blocked.Count) {
        throw "Nothing was written. These files in $Root were not made by this script, or were changed since: $(($blocked | Select-Object -Unique -First 10) -join ', '). Choose a new folder."
    }
}

function Complete-File([string] $Root, [string] $Path, [string] $Modified) {
    # Moves the finished partial file to its place, so a file is either whole or not there.
    $full = Resolve-OutputPath $Root $Path
    $null = [System.IO.Directory]::CreateDirectory([System.IO.Path]::GetDirectoryName($full))
    $partial = Join-Path $Root $PartialName
    if ($Modified) { [System.IO.File]::SetLastWriteTimeUtc($partial, [DateTimeOffset]::Parse($Modified, [cultureinfo]::InvariantCulture).UtcDateTime) }
    [System.IO.File]::Move($partial, $full, $true)
}

function Write-TextFile([string] $Root, [string] $Path, [string] $Text, [string] $Modified) {
    [System.IO.File]::WriteAllText((Join-Path $Root $PartialName), $Text, [System.Text.UTF8Encoding]::new($false))
    Complete-File $Root $Path $Modified
}

function Write-Manifest([string] $Root, [System.Collections.IDictionary] $Manifest) {
    Write-TextFile $Root $ManifestName (($Manifest | ConvertTo-Json -Depth 10) -replace "`r`n", "`n") ''
}

function Save-WikiFile([string] $Root, [hashtable] $File) {
    # Downloads one file, unless the last run already did. Returns $null, or why it failed.
    $full = Resolve-OutputPath $Root $File.Path
    if ([System.IO.File]::Exists($full) -and [System.IO.FileInfo]::new($full).Length -eq $File.Size -and (Test-SameMoment $full $File.Modified)) { return $null }
    $failure = Save-SharePointFile "$($script:Site.Url)/_api/web/GetFileById('$($File.UniqueId)')/`$value" (Join-Path $Root $PartialName)
    if ($failure) { return $failure }
    $File.Size = [System.IO.FileInfo]::new((Join-Path $Root $PartialName)).Length
    Complete-File $Root $File.Path $File.Modified
}

function Write-ZipFile([string] $Root, [string[]] $Paths, [string] $ZipPath) {
    # The files of this export only, whatever else is in the folder.
    $partial = Join-Path $Root $PartialName
    $archive = [System.IO.Compression.ZipFile]::Open($partial, [System.IO.Compression.ZipArchiveMode]::Create)
    try {
        foreach ($path in $Paths) { $null = [System.IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive, (Resolve-OutputPath $Root $path), $path) }
    }
    finally { $archive.Dispose() }
    [System.IO.File]::Move($partial, $ZipPath, $false)
}

# ---------------------------------------------------------------------------------------------------------------------
# 7. The export, step by step
# ---------------------------------------------------------------------------------------------------------------------

function Export-Wiki([string] $SiteUrl, [string] $OutputFolder, [hashtable] $SignIn, [bool] $Zip) {
    $started = [DateTime]::UtcNow
    $script:Site = Resolve-Site $SiteUrl
    $script:MarkdownParser = Get-MarkdownParser
    $root = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputFolder).TrimEnd('/', '\')
    $zipPath = "$root.zip"
    if ($Zip -and (Test-Path -LiteralPath $zipPath)) { throw "$zipPath exists already. Move it away first." }
    $null = Get-EarlierExport $root '' ''       # refuse a folder that is not ours before signing in

    Connect-Site $SignIn
    Write-Host "Reading the wiki at $($script:Site.Url)"
    $wiki = Read-Wiki
    $notExported = $wiki.NotExported

    # Where everything goes.
    $notes = [System.Collections.Generic.List[object]]::new()
    Set-PagePath $wiki.Pages $notes
    Set-FilePath $wiki.Files $wiki.Pages
    $pages = @($wiki.Pages | Where-Object { -not $_.Failed })
    foreach ($group in @($pages | Group-Object { Get-TitleKey $_.Title } | Where-Object Count -gt 1)) {
        $notes.Add([ordered] @{ kind = 'same-title'; page = $group.Group[0].Key; detail = "$($group.Count) pages have this title. Links by title alone go to this one, as in the wiki." })
    }

    # The links in the bodies say which other files are needed.
    Write-Host 'Converting links'
    $convert = {
        $script:Unresolved = [System.Collections.Generic.List[object]]::new()
        $script:LinksToSharePoint = [System.Collections.Generic.List[object]]::new()
        $index = New-LinkIndex $wiki
        foreach ($page in $pages) { $page.Text = Format-Page $page $wiki.Columns (Convert-Body $page $index $script:Unresolved $script:LinksToSharePoint) }
    }
    & $convert
    $files = @($wiki.Files | Where-Object { $_.Needed })
    $comments = @{}
    foreach ($page in $pages) { if ($page.Comments) { $comments[$page.Key] = Format-Comments $page } }

    # Check the folder, then note what is about to be written, so that a run that stops can be repeated.
    $planned = @(
        foreach ($page in $pages) {
            [ordered] @{ path = $page.Path; modified = $page.Modified }
            if ($comments[$page.Key]) { [ordered] @{ path = $comments[$page.Key].Path; modified = $page.Modified } }
        }
        foreach ($file in $files) { [ordered] @{ path = $file.Path; modified = $file.Modified } }
    )
    $earlier = @(Get-EarlierExport $root $wiki.SiteId $wiki.ListId)
    Assert-NothingInTheWay $root $planned $earlier
    $null = [System.IO.Directory]::CreateDirectory($root)
    $manifest = [ordered] @{
        format = $FormatName; formatVersion = $FormatVersion; status = 'incomplete'; tool = "Export-SharePointWiki.ps1 $ToolVersion"
        startedAt = Format-Utc $started.ToString('o'); finishedAt = $null
        site = [ordered] @{ id = $wiki.SiteId; url = $script:Site.Url; title = $wiki.SiteTitle }
        wiki = [ordered] @{ listId = $wiki.ListId; title = $wiki.Title }
        exportedBy = $wiki.Person
        written = @($planned) + @($earlier)
    }
    Write-Manifest $root $manifest

    Write-Host "Writing $($pages.Count) pages and $($files.Count) files to $root"
    $failedFiles = 0
    for ($i = 0; $i -lt $files.Count; $i++) {
        $file = $files[$i]
        Write-Progress -Activity 'Copying the files' -Status "$($i + 1) of $($files.Count)" -PercentComplete (100 * $i / $files.Count)
        $failure = Save-WikiFile $root $file
        if (-not $failure) { continue }
        $file.Failed = $true; $failedFiles++
        $notExported.Add([ordered] @{ kind = 'file'; id = $file.UniqueId; name = $file.FileRef; reason = $failure })
    }
    if ($files) { Write-Progress -Activity 'Copying the files' -Completed }
    if ($failedFiles) { & $convert }        # links to a file that could not be read keep its SharePoint address
    foreach ($page in $pages) {
        Write-TextFile $root $page.Path $page.Text $page.Modified
        if ($comments[$page.Key]) { Write-TextFile $root $comments[$page.Key].Path $comments[$page.Key].Text $page.Modified }
    }

    foreach ($file in @($wiki.Files | Where-Object { -not $_.Needed })) {
        $notExported.Add([ordered] @{ kind = 'unused-file'; id = $file.UniqueId; name = $file.FileRef; reason = 'It belongs to no page of this wiki, and no page links to it.' })
    }

    # Files of an earlier run whose page is gone or has another name now. They stay, and are named here.
    $current = [System.Collections.Generic.HashSet[string]]::new([string[]] @($planned | ForEach-Object { Get-NameKey $_.path }))
    $leftover = @($earlier | Where-Object { $current.Add((Get-NameKey $_['path'])) -and [System.IO.File]::Exists((Resolve-OutputPath $root $_['path'])) } |
            ForEach-Object { [ordered] @{ path = $_['path']; modified = $_['modified'] } })

    $exportedFiles = @($files | Where-Object { -not $_.Failed })
    $manifest.Remove('written')
    $manifest.status = 'complete'
    $manifest.finishedAt = Format-Utc ([DateTime]::UtcNow.ToString('o'))
    $commentCount = 0
    foreach ($entry in $comments.Values) { $commentCount += $entry.Count }
    $manifest.counts = [ordered] @{
        pages = $pages.Count; comments = $commentCount; files = $exportedFiles.Count; notExported = $notExported.Count
        unresolvedLinks = $script:Unresolved.Count; linksToSharePoint = $script:LinksToSharePoint.Count; otherSitePages = $wiki.OtherItems
    }
    $manifest.pages = @(foreach ($page in $pages) {
            [ordered] @{
                id = $page.Key; itemId = $page.ItemId; title = $page.Title; path = $page.Path
                parentId = $page.Parent ? $page.Parent.Key : $null; order = $page.Order; template = $page.Template
                version = $page.Raw['OData__UIVersionString']; modified = $page.Modified; address = $page.FileRef
                comments = $comments[$page.Key] ? $comments[$page.Key].Count : 0
                commentsPath = $comments[$page.Key] ? $comments[$page.Key].Path : $null
            }
        })
    $manifest.files = @(foreach ($file in $exportedFiles) {
            [ordered] @{ id = $file.UniqueId; path = $file.Path; pageId = $file.Page; size = $file.Size; modified = $file.Modified; address = $file.FileRef }
        })
    $manifest.notExported = @($notExported)
    $manifest.unresolvedLinks = @($script:Unresolved)
    $manifest.linksToSharePoint = @($script:LinksToSharePoint)
    $manifest.notes = @($notes)
    $manifest.leftover = $leftover
    Write-Manifest $root $manifest

    if ($Zip) {
        $paths = @($ManifestName) + @($manifest.pages | ForEach-Object { $_.path; if ($_.commentsPath) { $_.commentsPath } }) + @($manifest.files | ForEach-Object { $_.path })
        Write-ZipFile $root $paths $zipPath
        Write-Host "Zip file: $zipPath"
    }
    Write-Summary $manifest $root ([DateTime]::UtcNow - $started)
}

function Write-Summary([System.Collections.IDictionary] $Manifest, [string] $Root, [TimeSpan] $Took) {
    $counts = $Manifest.counts
    Write-Host ''
    Write-Host "Done in $([Math]::Round($Took.TotalSeconds)) s: $($counts.pages) pages, $($counts.comments) comments, $($counts.files) files in $Root"
    Write-Host "This is what $($Manifest.exportedBy) can read. Pages they cannot open are not in it, and SharePoint does not name them."
    foreach ($group in @($Manifest.notExported | Group-Object { $_.kind })) {
        if ($group.Name -eq 'unused-file') { Write-Host "$($group.Count) files belong to no page and no page links to them, so they were not copied. See notExported in $ManifestName." }
        else { Write-Warning "Not exported: $($group.Count) ($($group.Name)). See notExported in $ManifestName." }
    }
    if ($counts.unresolvedLinks) { Write-Warning "$($counts.unresolvedLinks) links lead to a page or file that is not in the export. See unresolvedLinks in $ManifestName." }
    $shownOutside = @($Manifest.linksToSharePoint | Where-Object { $_['shown'] }).Count
    if ($shownOutside) { Write-Warning "$shownOutside pictures or videos are in other SharePoint libraries and were not copied. See linksToSharePoint in $ManifestName." }
    if ($counts.linksToSharePoint -gt $shownOutside) { Write-Host "Links to files in other SharePoint libraries that are not pictures or videos: $($counts.linksToSharePoint - $shownOutside). They were not copied. See linksToSharePoint in $ManifestName." }
    if ($Manifest.leftover) { Write-Warning "$($Manifest.leftover.Count) files from an earlier export are no longer in the wiki and were left in the folder. See leftover in $ManifestName." }
}

# Dot-source this file to use its functions without running it (the tests do).
if ($MyInvocation.InvocationName -ne '.') {
    Export-Wiki $SiteUrl $OutputFolder @{ ClientId = $ClientId; Tenant = $Tenant; AccessToken = $AccessToken } $Zip
}
