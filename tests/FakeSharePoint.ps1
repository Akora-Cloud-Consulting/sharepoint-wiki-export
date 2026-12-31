# A made-up SharePoint for the tests. It stands in for the network: the script's HttpClient sends to it, so it sees every
# request the script would have sent. It answers the few REST addresses the script reads, and fails on any other.

if (-not ('FakeHandler' -as [type])) {
    Add-Type -ReferencedAssemblies System.Net.Http, System.Net.Primitives, System.Collections, System.Threading -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Net.Http;
using System.Threading;
using System.Threading.Tasks;
public class FakeHandler : HttpMessageHandler {
    public Func<HttpRequestMessage, HttpResponseMessage> Responder;
    public int DelayMs;
    public int MaxInFlight;
    public List<string> Methods = new List<string>();
    public List<Uri> Uris = new List<Uri>();
    public List<string> Tokens = new List<string>();
    public List<DateTime> Times = new List<DateTime>();
    private int inFlight;
    protected override async Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken token) {
        Methods.Add(request.Method.Method); Uris.Add(request.RequestUri); Times.Add(DateTime.UtcNow);
        Tokens.Add(request.Headers.Authorization == null ? "" : request.Headers.Authorization.ToString());
        int now = Interlocked.Increment(ref inFlight);
        if (now > MaxInFlight) MaxInFlight = now;
        try {
            HttpResponseMessage response = Responder(request);
            if (DelayMs > 0) await Task.Delay(DelayMs).ConfigureAwait(false);
            return response;
        } finally { Interlocked.Decrement(ref inFlight); }
    }
}
'@
}

$FakeListId = '11111111-2222-3333-4444-555555555555'
$FakeSite = 'https://contoso.sharepoint.com/sites/Handbook'

function New-FakeAnswer([int] $Status, $Body, [hashtable] $Headers = @{}) {
    $response = [System.Net.Http.HttpResponseMessage]::new([System.Net.HttpStatusCode] $Status)
    if ($Body -is [byte[]]) { $response.Content = [System.Net.Http.ByteArrayContent]::new($Body) }
    else { $response.Content = [System.Net.Http.StringContent]::new(($Body -is [string] ? $Body : ($Body | ConvertTo-Json -Depth 20 -Compress))) }
    foreach ($name in $Headers.Keys) { $null = $response.Headers.TryAddWithoutValidation($name, [string] $Headers[$name]) }
    $response
}

function New-FakeError([int] $Status, [string] $Message) {
    New-FakeAnswer $Status @{ 'odata.error' = @{ code = '-1'; message = @{ lang = 'en-US'; value = $Message } } }
}

function New-FakePage([int] $Id, [string] $PageId, [string] $Title, [string] $Body = '', [hashtable] $More = @{}) {
    $page = @{
        Id = $Id; WikiPageId = $PageId; Title = $Title; Markdown = $Body; ParentId = $null; Parent = $null; WikiOrder = 0.0; WikiIsTemplate = $false
        FileRef = "/sites/Handbook/SitePages/Page-$Id.aspx"; Created = '2026-01-02T03:04:05Z'; Modified = '2026-02-03T04:05:06Z'; OData__UIVersionString = '1.0'
        Author = @{ Title = 'Ada Author' }; Editor = @{ Title = 'Eve Editor' }; Status = 'Draft'; Owner = $null; Tags = @(); ReviewDate = $null; LastReviewed = $null; ExpiresOn = $null
    }
    foreach ($key in $More.Keys) { $page[$key] = $More[$key] }
    $page
}

function New-FakeFile([int] $Id, [string] $Path, [string] $Content = 'data') {
    @{ Id = $Id; FSObjType = 0; Modified = '2026-02-01T00:00:00Z'; FileRef = "/sites/Handbook/WikiAssets/$Path"; Content = $Content
        File = @{ UniqueId = '00000000-0000-0000-0000-{0:d12}' -f $Id; Length = [string] [System.Text.Encoding]::UTF8.GetByteCount($Content) }
    }
}

function New-FakeField([string] $Name, [string] $Title, [string] $Type, [hashtable] $More = @{}) {
    $field = @{ InternalName = $Name; Title = $Title; TypeAsString = $Type; Hidden = $false; ReadOnlyField = $false; FromBaseType = $false; CanBeDeleted = $true }
    foreach ($key in $More.Keys) { $field[$key] = $More[$key] }
    $field
}

function New-FakeWiki([object[]] $Pages = @(), [object[]] $Files = @(), [hashtable] $Comments = @{}, [object[]] $MoreFields = @()) {
    @{
        Pages = $Pages; Files = $Files; Comments = $Comments; PageSize = 5000; SiteId = 'aaaaaaaa-0000-0000-0000-000000000001'
        # Overrides: { param($uri, $count) } returns an answer, or nothing to answer as usual.
        Override = $null; Counts = @{}
        Fields = @(
            New-FakeField 'Title' 'Title' 'Text' @{ FromBaseType = $true }
            New-FakeField 'CanvasContent1' 'Authoring Canvas Content' 'Note' @{ CanBeDeleted = $false }
            New-FakeField 'LinkTitle' 'Title' 'Computed' @{ ReadOnlyField = $true }
            New-FakeField 'Markdown' 'Notes' 'Note'
            New-FakeField 'WikiPageId' 'Page ID' 'Text'
            New-FakeField 'WikiOrder' 'Order' 'Number'
            New-FakeField 'WikiIsTemplate' 'Template' 'Boolean'
            New-FakeField 'HiddenPerson' 'Hidden person' 'User' @{ Hidden = $true }
            New-FakeField 'Status' 'Status' 'Choice'
            New-FakeField 'Owner' 'Owner' 'User'
            New-FakeField 'Tags' 'Tags' 'MultiChoice'
            New-FakeField 'ReviewDate' 'Review by' 'DateTime' @{ DisplayFormat = 0 }
            New-FakeField 'LastReviewed' 'Last reviewed' 'DateTime' @{ DisplayFormat = 1 }
            New-FakeField 'Parent' 'Parent' 'Lookup' @{ LookupField = 'Title' }
        ) + $MoreFields
    }
}

function Select-FakeColumn([hashtable] $Row, [string] $Select) {
    # Only the columns that were asked for, as SharePoint does, so a forgotten $select shows up as a missing value.
    $wanted = @($Select.Split(',') | ForEach-Object { $_.Split('/')[0] } | Select-Object -Unique)
    $out = [System.Collections.Generic.Dictionary[string, object]]::new()
    foreach ($name in $wanted) { if ($Row.ContainsKey($name)) { $out[$name] = $Row[$name] } }
    $out['ID'] = $Row['Id']        # SharePoint adds it, beside Id
    $out
}

function Get-FakeAnswer([hashtable] $Wiki, [Uri] $Uri) {
    $path = [Uri]::UnescapeDataString($Uri.AbsolutePath)
    $query = @{}
    foreach ($part in $Uri.Query.TrimStart('?').Split('&', [StringSplitOptions]::RemoveEmptyEntries)) {
        $name, $value = [Uri]::UnescapeDataString($part).Split('=', 2)
        $query[$name] = $value
    }
    $Wiki.Counts[$Uri.AbsoluteUri] = 1 + $Wiki.Counts[$Uri.AbsoluteUri]
    if ($Wiki.Override) {
        $answer = & $Wiki.Override $Uri $Wiki.Counts[$Uri.AbsoluteUri]
        if ($answer) { return $answer }
    }
    $api = '/sites/Handbook/_api'
    $list = { param($rows)
        $after = $query['$skiptoken'] -match 'p_ID=(\d+)' ? [int] $Matches[1] : 0
        if ($query['$filter'] -match 'Id ge (\d+) and Id le (\d+)') { $low, $high = [int] $Matches[1], [int] $Matches[2]; $rows = @($rows | Where-Object { $_.Id -ge $low -and $_.Id -le $high }) }
        $size = [Math]::Min($Wiki.PageSize, [int] $query['$top'])
        $rest = @($rows | Where-Object { $_.Id -gt $after } | Sort-Object { $_.Id })
        $now = @($rest | Select-Object -First $size)
        $body = [ordered] @{ value = @($now | ForEach-Object { Select-FakeColumn $_ $query['$select'] }) }
        if ($rest.Count -gt $size) {
            $body['odata.nextLink'] = "https://contoso.sharepoint.com$($Uri.AbsolutePath)?%24skiptoken=Paged%3dTRUE%26p_ID%3d$($now[-1].Id)&%24select=$([Uri]::EscapeDataString($query['$select']))&%24top=$size"
        }
        New-FakeAnswer 200 $body
    }
    switch -Regex ($path) {
        "^$api/web$" { return New-FakeAnswer 200 @{ Title = 'Handbook site' } }
        "^$api/site$" { return New-FakeAnswer 200 @{ Id = $Wiki.SiteId } }
        "^$api/web/currentuser$" { return New-FakeAnswer 200 @{ Title = 'Rita Reader' } }
        "^$api/web/regionalsettings/timezone/utctolocaltime\('(.+)'\)$" {
            return New-FakeAnswer 200 @{ value = [DateTimeOffset]::Parse($Matches[1]).ToOffset([TimeSpan]::FromHours(-8)).ToString('yyyy-MM-ddTHH:mm:ss') }
        }
        "^$api/web/GetList\('/sites/Handbook/Lists/WikiSettings'\)/items$" { return New-FakeAnswer 200 @{ value = @(@{ Title = 'The Handbook' }) } }
        "^$api/web/GetList\('/sites/Handbook/SitePages'\)$" { return New-FakeAnswer 200 @{ Id = $FakeListId.ToUpperInvariant() } }
        "^$api/web/GetList\('/sites/Handbook/SitePages'\)/fields$" { return New-FakeAnswer 200 @{ value = $Wiki.Fields } }
        "^$api/web/GetList\('/sites/Handbook/SitePages'\)/items$" { return & $list $Wiki.Pages }
        "^$api/web/GetList\('/sites/Handbook/SitePages'\)/items\((\d+)\)$" {
            $row = $Wiki.Pages | Where-Object Id -EQ ([int] $Matches[1])
            return $row ? (New-FakeAnswer 200 (Select-FakeColumn $row $query['$select'])) : (New-FakeError 404 'Item does not exist.')
        }
        "^$api/web/GetList\('/sites/Handbook/SitePages'\)/items\((\d+)\)/Comments(\('(\d+)'\)/replies)?$" {
            $threads = @($Wiki.Comments[[int] $Matches[1]] | Where-Object { $_ })
            if ($Matches[3]) { $id = $Matches[3]; return New-FakeAnswer 200 @{ value = @(($threads | Where-Object { $_.id -eq $id }).replies) } }
            # Newest first, and at most two replies with a thread, as SharePoint answers.
            $rows = foreach ($thread in $threads) {
                $copy = $thread.Clone(); $copy.replyCount = @($thread.replies).Count; $copy.replies = @($thread.replies | Select-Object -Last 2); $copy
            }
            return New-FakeAnswer 200 @{ value = @($rows | Sort-Object { [int] $_.id } -Descending) }
        }
        "^$api/web/GetList\('/sites/Handbook/WikiAssets'\)/items$" { return & $list $Wiki.Files }
        "^$api/web/GetFileById\('(.+)'\)/\`$value$" {
            $id = $Matches[1]
            $file = $Wiki.Files | Where-Object { $_.File.UniqueId -eq $id }
            return New-FakeAnswer 200 ([System.Text.Encoding]::UTF8.GetBytes($file.Content))
        }
    }
    throw "The fake SharePoint has no answer for $Uri"
}

function New-FakeComment([int] $Id, [string] $Author, [string] $Text, [object[]] $Replies = @(), $Anchor = $null) {
    @{
        id = "$Id"; text = $Text; author = @{ name = $Author }; createdDate = '2026-03-01T10:{0:d2}:00Z' -f ($Id % 60); mentions = @(); replies = $Replies; replyCount = 0
        contentAnchor = $Anchor ? @{ partitionId = 'wiki-anchor-v1'; position = ($Anchor | ConvertTo-Json -Compress -Depth 5) } : $null
    }
}
