# Run with: Invoke-Pester ./tests
# Everything here is made up. No test reaches the network, except one that talks to a listener on this computer.

BeforeAll {
    . "$PSScriptRoot/FakeSharePoint.ps1"
    . "$PSScriptRoot/../Export-SharePointWiki.ps1" -SiteUrl $FakeSite -OutputFolder 'unused' -AccessToken 'unused'
    $script:RealNewHttpClient = ${function:New-HttpClient}

    function New-HttpClient { [System.Net.Http.HttpClient]::new($script:Handler, $false) }

    function Use-FakeWiki([hashtable] $Wiki) {
        $script:FakeWiki = $Wiki
        $script:Handler = [FakeHandler]::new()
        $script:Handler.Responder = [Func[System.Net.Http.HttpRequestMessage, System.Net.Http.HttpResponseMessage]] { param($request) Get-FakeAnswer $script:FakeWiki $request.RequestUri }
    }

    function Invoke-FakeExport([hashtable] $Wiki, [string] $Folder, [switch] $Zip) {
        # Runs the whole export against the fake, and returns what it wrote.
        Use-FakeWiki $Wiki
        Export-Wiki $FakeSite $Folder @{ AccessToken = 'fake-token' } $Zip 3>$null 6>$null
        Read-Export $Folder
    }

    function Read-Export([string] $Folder) {
        $manifest = [System.IO.File]::ReadAllText("$Folder/_export.json") | ConvertFrom-Json -AsHashtable -DateKind String
        $text = @{}
        $root = [System.IO.Path]::GetFullPath($Folder)
        foreach ($file in [System.IO.Directory]::EnumerateFiles($root, '*', 'AllDirectories')) {
            $text[$file.Substring($root.Length + 1).Replace('\', '/')] = [System.IO.File]::ReadAllText($file)
        }
        @{ Manifest = $manifest; Text = $text; Folder = $root }
    }

    function Get-Each([object[]] $List, [string] $Name) { foreach ($entry in $List) { $entry[$Name] } }

    function Get-BodyOf([hashtable] $Export, [string] $Path) { ($Export.Text[$Path] -split '(?m)^---\n', 3)[2].TrimStart("`n") }

    function Get-RelativeAddress([hashtable] $Export) {
        # Every link and image in the export that is not a full address, with the file it opens.
        $parser = Get-MarkdownParser
        foreach ($path in $Export.Text.Keys | Where-Object { $_ -like '*.md' }) {
            foreach ($node in [Markdig.Syntax.MarkdownObjectExtensions]::Descendants([Markdig.Markdown]::Parse((Get-BodyOf $Export $path), $parser))) {
                if ($node -isnot [Markdig.Syntax.Inlines.LinkInline] -or -not $node.Url -or $node.Url -match '^[A-Za-z][A-Za-z0-9+.-]*:') { continue }
                $target = [Uri]::UnescapeDataString($node.Url.Split('#')[0])
                $full = $target ? [System.IO.Path]::GetFullPath([System.IO.Path]::Combine($Export.Folder, [System.IO.Path]::GetDirectoryName($path), $target)) : "$($Export.Folder)/$path"
                @{ From = $path; Url = $node.Url; Exists = [System.IO.File]::Exists($full) }
            }
        }
    }

    function Get-LayoutOf([object[]] $Items) {
        $pages = @($Items | ForEach-Object { New-Page $_ })
        $notes = [System.Collections.Generic.List[object]]::new()
        Set-PagePath $pages $notes
        @{ Paths = @($pages.Path); Notes = $notes }
    }

    $Home1, $Plan, $Deep = 'aaaaaaaaaaa1', 'bbbbbbbbbbb2', 'ccccccccccc3'
}

Describe 'Requests' {
    BeforeEach { $script:Site = Resolve-Site $FakeSite; $script:PnP = $null; $script:Token = 'fake-token' }

    It 'accepts <Url>' -ForEach @(
        @{ Url = 'https://contoso.sharepoint.com/sites/Handbook'; Want = 'https://contoso.sharepoint.com/sites/Handbook' }
        @{ Url = 'https://contoso.sharepoint.com/sites/Handbook/SitePages/Home.aspx?x=1'; Want = 'https://contoso.sharepoint.com/sites/Handbook' }
        @{ Url = 'https://contoso.sharepoint.com/'; Want = 'https://contoso.sharepoint.com' }
        @{ Url = 'https://contoso.sharepoint.com/sites/Caf%C3%A9 one'; Want = 'https://contoso.sharepoint.com/sites/Caf%C3%A9%20one' }
    ) { (Resolve-Site $Url).Url | Should -Be $Want }

    It 'refuses the site address <_>' -ForEach 'http://contoso.sharepoint.com/sites/a', 'https://example.com/sites/a', 'https://contoso.sharepoint.com.example.com/a',
    'https://contoso.sharepoint.com:8443/a', 'https://me@contoso.sharepoint.com/a', 'https://example.com/contoso.sharepoint.com', 'sites/a' { { Resolve-Site $_ } | Should -Throw }

    It 'refuses to send to <_>' -ForEach 'https://example.com/sites/Handbook/_api/web', 'http://contoso.sharepoint.com/sites/Handbook/_api/web', 'https://fabrikam.sharepoint.com/sites/Handbook/_api/web',
    'https://contoso.sharepoint.com/sites/Other/_api/web', 'https://contoso.sharepoint.com/sites/Handbook/_layouts/15/x.aspx', 'https://contoso.sharepoint.com/sites/Handbook/_api/../../Other/_api/web' {
        Use-FakeWiki (New-FakeWiki)
        $script:Http = New-HttpClient
        { Start-SharePointGet $_ } | Should -Throw 'Refused a request*'
        $script:Handler.Uris.Count | Should -Be 0
    }

    It 'does not follow a next link to another host' {
        Use-FakeWiki (New-FakeWiki)
        $script:Http = New-HttpClient
        { Get-RestOfPages @{ value = @(1); 'odata.nextLink' = 'https://example.com/sites/Handbook/_api/web/steal' } } | Should -Throw 'Refused a request*'
        $script:Handler.Uris.Count | Should -Be 0
    }

    It 'reports a redirect and does not follow it' {
        $wiki = New-FakeWiki
        $wiki.Override = { New-FakeAnswer 302 '' @{ Location = 'https://example.com/sites/Handbook/_api/web' } }
        Use-FakeWiki $wiki
        $script:Http = New-HttpClient
        { Get-SharePoint "$FakeSite/_api/web" } | Should -Throw '*redirect to https://example.com/*not followed*'
        $script:Handler.Uris.Count | Should -Be 1
    }

    It 'has a real HTTP client that does not follow redirects by itself' {
        $port = Get-Random -Minimum 20000 -Maximum 60000
        $listener = [System.Net.HttpListener]::new()
        $listener.Prefixes.Add("http://localhost:$port/")
        $listener.Start()
        try {
            $task = (& $script:RealNewHttpClient).GetAsync("http://localhost:$port/start")
            $context = $listener.GetContext()
            $context.Response.StatusCode = 302
            $context.Response.RedirectLocation = "http://localhost:$port/elsewhere"
            $context.Response.Close()
            [int] $task.GetAwaiter().GetResult().StatusCode | Should -Be 302
        }
        finally { $listener.Stop() }
    }

    It 'has one place that sends, and it can only send GET' {
        $tokens = $errors = $null
        $tree = [System.Management.Automation.Language.Parser]::ParseFile((Resolve-Path "$PSScriptRoot/../Export-SharePointWiki.ps1"), [ref] $tokens, [ref] $errors)
        $calls = $tree.FindAll({ $args[0] -is [System.Management.Automation.Language.InvokeMemberExpressionAst] }, $true)
        $sending = @($calls | Where-Object { "$($_.Member)" -match '^(Send|SendAsync|GetAsync|PostAsync|PutAsync|PatchAsync|DeleteAsync|GetStringAsync|GetStreamAsync|GetByteArrayAsync|Download\w*|Upload\w*)$' })
        $sending.Count | Should -Be 1
        $sending[0].Extent.Text | Should -Be '$script:Http.SendAsync($request, $Completion)'
        @($tree.FindAll({ $args[0] -is [System.Management.Automation.Language.MemberExpressionAst] -and "$($args[0].Expression)" -like '*HttpMethod*' }, $true) | ForEach-Object { "$($_.Member)" }) | Should -Be 'Get'
        $commands = @($tree.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } | Sort-Object -Unique)
        @($commands | Where-Object { $_ -match 'Invoke-|PnP|Start-Process|Start-Job|curl|Remove-Item' }) | Should -Be 'Connect-PnPOnline', 'Get-PnPAccessToken'
    }

    It 'waits as long as Retry-After says, for every request, and then goes on' {
        $wiki = New-FakeWiki
        $wiki.Override = { param($uri, $count) if ("$uri" -match '/_api/site\?' -and $count -eq 1) { New-FakeAnswer 429 '' @{ 'Retry-After' = 2 } } }
        Use-FakeWiki $wiki
        $script:Http = New-HttpClient
        $answers = Read-SharePoint "$FakeSite/_api/site?`$select=Id", "$FakeSite/_api/web", "$FakeSite/_api/web/currentuser", "$FakeSite/_api/web", "$FakeSite/_api/web", "$FakeSite/_api/web"
        @($answers | Where-Object { $_.Ok }).Count | Should -Be 6
        $answers[0].Data['Id'] | Should -Be $wiki.SiteId
        $times = $script:Handler.Times
        $times.Count | Should -Be 7
        # The first four went out together. Nothing followed until the two seconds were over.
        ($times[4] - $times[3]).TotalSeconds | Should -BeGreaterThan 1.9
    }

    It 'understands Retry-After as a date, and a 503 without one' {
        $dated = New-FakeAnswer 429 '' @{ 'Retry-After' = [DateTimeOffset]::UtcNow.AddSeconds(30).ToString('r') }
        Get-RetryDelay ([System.Threading.Tasks.Task]::FromResult($dated)) 1 | Should -BeGreaterThan 27
        Get-RetryDelay ([System.Threading.Tasks.Task]::FromResult((New-FakeAnswer 503 ''))) 3 | Should -Be 8
        Get-RetryDelay ([System.Threading.Tasks.Task]::FromResult((New-FakeAnswer 404 ''))) 1 | Should -BeNullOrEmpty
    }

    It 'never has more than four requests at the same time' {
        Use-FakeWiki (New-FakeWiki)
        $script:Handler.DelayMs = 20
        $script:Http = New-HttpClient
        $answers = Read-SharePoint @(1..40 | ForEach-Object { "$FakeSite/_api/web?n=$_" })
        @($answers | Where-Object { $_.Ok }).Count | Should -Be 40
        $script:Handler.MaxInFlight | Should -Be 4
    }

    It 'stops with advice when the sign-in has ended' {
        $wiki = New-FakeWiki
        $wiki.Override = { New-FakeAnswer 401 '' }
        Use-FakeWiki $wiki
        $script:Http = New-HttpClient
        { Get-SharePoint "$FakeSite/_api/web" } | Should -Throw '*Sign in again and run the same command*'
    }
}

Describe 'Names and folders' {
    It 'turns <Title> into <Want>' -ForEach @(
        @{ Title = 'Plan: Q1/Q2 <draft>?'; Want = 'Plan- Q1-Q2 -draft-' }
        @{ Title = '../../etc/passwd'; Want = '-..-etc-passwd' }
        @{ Title = '..'; Want = 'page' }
        @{ Title = ''; Want = 'page' }
        @{ Title = 'Ends with dots. . '; Want = 'Ends with dots' }
        @{ Title = '.hidden'; Want = 'hidden' }
        @{ Title = 'con'; Want = '_con' }
        @{ Title = 'NUL.txt'; Want = '_NUL.txt' }
        @{ Title = 'Console'; Want = 'Console' }
        @{ Title = "Tab`tand`nline"; Want = 'Tab-and-line' }
        @{ Title = "C:\Windows\x"; Want = 'C-Windows-x' }
        @{ Title = "Cafe$([char]0x301)"; Want = "Caf$([char]0xE9)" }
        @{ Title = "abc$([char]0x202E)dm.exe"; Want = 'abc-dm.exe' }
        @{ Title = 'x' * 100; Want = 'x' * 80 }
        @{ Title = "$([char]0x4E2D)" * 100; Want = "$([char]0x4E2D)" * 66 }
        @{ Title = 'x' * 79 + [char]::ConvertFromUtf32(0x1F600); Want = 'x' * 79 }
    ) { ConvertTo-SafeName $Title 'page' | Should -BeExactly $Want }

    It 'puts children in a folder named after their parent' {
        (Get-LayoutOf (New-FakePage 1 $Home1 'Company'), (New-FakePage 2 $Plan 'Org chart' '' @{ ParentId = 1 }), (New-FakePage 3 $Deep 'Team' '' @{ ParentId = 2 })).Paths |
            Should -Be 'Company.md', 'Company/Org chart.md', 'Company/Org chart/Team.md'
    }

    It 'gives the plain name to the lowest item ID, and the page ID to the others, also when only the case differs' {
        (Get-LayoutOf (New-FakePage 1 $Home1 'Plan'), (New-FakePage 2 $Plan 'PLAN'), (New-FakePage 3 $Deep 'Plan?')).Paths | Should -Be 'Plan.md', "PLAN ($Plan).md", 'Plan-.md'
    }

    It 'keeps the folder of one page apart from the file of another' {
        # The children of "A.md" would go in a folder called A.md, which is the file of the page "A".
        (Get-LayoutOf (New-FakePage 1 $Home1 'A'), (New-FakePage 2 $Plan 'A.md'), (New-FakePage 3 $Deep 'Child' '' @{ ParentId = 2 })).Paths |
            Should -Be 'A.md', "A.md ($Plan).md", "A.md ($Plan)/Child.md"
    }

    It 'keeps the names it needs itself' {
        (Get-LayoutOf (New-FakePage 1 $Home1 '_files'), (New-FakePage 2 $Plan '_Comments'), (New-FakePage 3 $Deep '_export.json')).Paths |
            Should -Be "_files ($Home1).md", "_Comments ($Plan).md", "_export.json ($Deep).md"
    }

    It 'puts a page whose parent is missing at the top level, and says so' {
        $layout = Get-LayoutOf @(New-FakePage 5 $Home1 'Orphan' '' @{ ParentId = 99 })
        $layout.Paths | Should -Be 'Orphan.md'
        $layout.Notes[0].kind | Should -Be 'parent-missing'
    }

    It 'cuts a loop of parents at its lowest item ID' {
        # 3 is below the loop 5 > 7 > 6 > 5; 9 is its own parent.
        $layout = Get-LayoutOf (New-FakePage 3 'aaaaaaaaaaa3' 'Below' '' @{ ParentId = 6 }), (New-FakePage 5 'aaaaaaaaaaa5' 'Five' '' @{ ParentId = 7 }),
        (New-FakePage 6 'aaaaaaaaaaa6' 'Six' '' @{ ParentId = 5 }), (New-FakePage 7 'aaaaaaaaaaa7' 'Seven' '' @{ ParentId = 6 }), (New-FakePage 9 'aaaaaaaaaaa9' 'Nine' '' @{ ParentId = 9 })
        $layout.Paths | Should -Be 'Five/Six/Below.md', 'Five.md', 'Five/Six.md', 'Five/Six/Seven.md', 'Nine.md'
        @($layout.Notes.page) | Should -Be 'aaaaaaaaaaa5', 'aaaaaaaaaaa9'
    }

    It 'moves a page whose path would be too long, with the pages below it' {
        $items = @(1..5 | ForEach-Object { New-FakePage $_ "aaaaaaaaaaa$_" ("$_" * 60) '' @{ ParentId = $_ -gt 1 ? $_ - 1 : $null } })
        $layout = Get-LayoutOf $items
        $layout.Paths[1].Length | Should -BeLessOrEqual 180
        $layout.Paths[2] | Should -Be '_long/aaaaaaaaaaa3.md'
        $layout.Paths[3] | Should -Be "_long/aaaaaaaaaaa3/$('4' * 60).md"
        $layout.Notes[0].kind | Should -Be 'long-path'
    }

    It 'does not use a page ID that is not one' { (New-Page (New-FakePage 7 '../../x' 'T')).Key | Should -Be 'item-7' }

    It 'names files safely, keeps their extension, and keeps two with one name apart' {
        $page = New-Page (New-FakePage 1 $Home1 'Home')
        $files = @(
            @{ ItemId = 1; Folder = $Home1; Name = 'a#b 1.PNG' }, @{ ItemId = 2; Folder = $Home1; Name = 'A#B 1.png' }, @{ ItemId = 3; Folder = $Home1; Name = 'sub/deep/con.txt' }
            @{ ItemId = 4; Folder = 'gone00000000'; Name = 'x.png' }, @{ ItemId = 5; Folder = $null; Name = 'root.png' }, @{ ItemId = 6; Folder = $Home1; Name = 'con.txt' }
        )
        Set-FilePath $files @($page)
        $files.Path | Should -Be "_files/$Home1/a#b 1.PNG", "_files/$Home1/A#B 1 (2).png", "_files/$Home1/sub-deep-con.txt", '_files/_other/x.png', '_files/_other/root.png', "_files/$Home1/_con.txt"
        $files.Needed | Should -Be $true, $true, $true, $false, $false, $true
    }

    It 'refuses to write outside the output folder' {
        $root = [System.IO.Path]::GetFullPath("$TestDrive/out")
        { Resolve-OutputPath $root '../out2/x.md' } | Should -Throw 'Refused to write outside*'
        { Resolve-OutputPath $root ([System.IO.Path]::GetFullPath("$TestDrive/x.md")) } | Should -Throw 'Refused to write outside*'
    }
}

Describe 'Links in a body' {
    BeforeAll {
        $script:Site = Resolve-Site $FakeSite
        $script:MarkdownParser = Get-MarkdownParser
        $items = @(
            New-FakePage 1 $Home1 'Home'
            New-FakePage 2 $Plan 'Plan [2026] *new*' '' @{ ParentId = 1 }
            New-FakePage 3 $Deep 'Fees & (charges)' '' @{ ParentId = 2 }
            New-FakePage 4 'ddddddddddd4' 'home'
        )
        $pages = @($items | ForEach-Object { New-Page $_ })
        Set-PagePath $pages ([System.Collections.Generic.List[object]]::new())
        $files = @(
            @{ ItemId = 9; Folder = $Plan; Name = 'chart.png'; FileRef = "/sites/Handbook/WikiAssets/$FakeListId/$Plan/chart.png"; UniqueId = '0f0f0f0f-0000-0000-0000-000000000009'; Failed = $false }
        )
        Set-FilePath $files $pages
        $script:Fixture = @{ Page = $pages[1]; Index = New-LinkIndex @{ Pages = $pages; Files = $files } }
        $script:Assets = "/sites/Handbook/WikiAssets/$FakeListId/$Plan"

        function Convert-Fixture([string] $Markdown) {
            $script:Fixture.Page.Raw = @{ Markdown = $Markdown }
            $script:Problems = [System.Collections.Generic.List[object]]::new()
            $script:Outside = [System.Collections.Generic.List[object]]::new()
            (Convert-Body $script:Fixture.Page $script:Fixture.Index $script:Problems $script:Outside).TrimEnd("`n")
        }
    }

    It '<Name>' -ForEach @(
        @{ Name = 'a wikilink by ID shows the live title'; In = 'See [[Old name]]{#ccccccccccc3}.'; Out = 'See [Fees & (charges)](Plan%20%5B2026%5D%20-new-/Fees%20%26%20%28charges%29.md).' }
        @{ Name = 'a wikilink keeps its label'; In = '[[Old|the fees]]{#ccccccccccc3}'; Out = '[the fees](Plan%20%5B2026%5D%20-new-/Fees%20%26%20%28charges%29.md)' }
        @{ Name = 'a wikilink to a heading'; In = '[[Home#Who we are?]]'; Out = '[Home > Who we are?](../Home.md#who-we-are)' -replace '>', '\>' }
        @{ Name = 'a title alone finds the page with the lowest ID, whatever its case and spaces'; In = '[[ HOME ]]'; Out = '[Home](../Home.md)' }
        @{ Name = 'markdown characters in a title show as text'; In = '[[x]]{#bbbbbbbbbbb2}'; Out = '[Plan \[2026\] \*new\*](Plan%20%5B2026%5D%20-new-.md)' }
        @{ Name = 'code spans are left alone'; In = '`[[Home]]` and ``a ` [[Home]]`` [[Home]]'; Out = '`[[Home]]` and ``a ` [[Home]]`` [Home](../Home.md)' }
        @{ Name = 'fenced and indented code is left alone'; In = "``````md`n[[Home]] [a](/sites/x)`n```````n`n    [[Home]]`n`n- item`n`n  [[Home]]"; Out = "``````md`n[[Home]] [a](/sites/x)`n```````n`n    [[Home]]`n`n- item`n`n  [Home](../Home.md)" }
        @{ Name = 'an escaped wikilink is text'; In = '\[[Home]] \\[[Home]]'; Out = '\[[Home]] \\[Home](../Home.md)' }
        @{ Name = 'a table cell with an escaped bar'; In = "| a |`n|---|`n| [[Home\|start]] |"; Out = "| a |`n|---|`n| [start](../Home.md) |" }
        @{ Name = 'a table cell with a single bracket before the wikilink'; In = "| a | b |`n|---|---|`n| [0, 1) [[Home]] | [[Home]] |"; Out = "| a | b |`n|---|---|`n| [0, 1) [Home](../Home.md) | [Home](../Home.md) |" }
        @{ Name = 'an exclamation mark before a wikilink does not make an image'; In = 'Look![[Home]]'; Out = 'Look\![Home](../Home.md)' }
        @{ Name = 'a wikilink inside a link becomes text'; In = '[see [[Home]]](https://example.com/)'; Out = '[see Home](https://example.com/)' }
        @{ Name = 'a wikilink in a quote and a heading'; In = "# About [[Home]]`n> > [[Home]]"; Out = "# About [Home](../Home.md)`n> > [Home](../Home.md)" }
        @{ Name = 'display formulas are left alone'; In = "`$`$`n[[a, b], [c](/d)]`n`$`$`n[[Home]]"; Out = "`$`$`n[[a, b], [c](/d)]`n`$`$`n[Home](../Home.md)" }
        @{ Name = 'a formula in a line is left alone'; In = 'So $f[x](y)$ holds'; Out = 'So $f[x](y)$ holds' }
        @{ Name = 'money is not a formula'; In = 'From $5 [a](/sites/Handbook/x) to $10'; Out = 'From $5 [a](https://contoso.sharepoint.com/sites/Handbook/x) to $10' }
        @{ Name = 'a wiki image'; In = '![Chart](/sites/Handbook/WikiAssets/LIST/bbbbbbbbbbb2/chart.png "t")'; Out = '![Chart](../_files/bbbbbbbbbbb2/chart.png "t")' }
        @{ Name = 'a wiki file by its full address, with a query and a fragment'; In = '[c](https://contoso.sharepoint.com/sites/handbook/wikiassets/LIST/bbbbbbbbbbb2/chart.png?web=1#page=2)'; Out = '[c](../_files/bbbbbbbbbbb2/chart.png#page=2)' }
        @{ Name = 'a wiki file by its ID'; In = '[c](/sites/Handbook/_layouts/15/viewer.aspx?sourcedoc=%7B0F0F0F0F-0000-0000-0000-000000000009%7D&file=chart.png)'; Out = '[c](../_files/bbbbbbbbbbb2/chart.png)' }
        @{ Name = 'a page by its address'; In = '[h](/sites/Handbook/SitePages/Page-1.aspx#h-who-we-are)'; Out = '[h](../Home.md#who-we-are)' }
        @{ Name = 'a reference at the foot of the page'; In = "[a][r] and [r]`n`n[r]: </sites/Handbook/SitePages/Page-1.aspx> `"t`""; Out = "[a][r] and [r]`n`n[r]: ../Home.md `"t`"" }
        @{ Name = 'another SharePoint document keeps its address'; In = '![v](/sites/Handbook/Docs/a%20(1).mp4) [w](</sites/x/a b.docx>)'; Out = '![v](https://contoso.sharepoint.com/sites/Handbook/Docs/a%20(1).mp4) [w](<https://contoso.sharepoint.com/sites/x/a b.docx>)' }
        @{ Name = 'an address relative to the page'; In = '[o](Other.aspx?a=1)'; Out = '[o](https://contoso.sharepoint.com/sites/Handbook/SitePages/Other.aspx?a=1)' }
        @{ Name = 'other links stay as they are'; In = '[a](https://example.com/x) [m](mailto:a@example.com) <https://contoso.sharepoint.com/sites/x> [s](#h-top) [e]()'; Out = '[a](https://example.com/x) [m](mailto:a@example.com) <https://contoso.sharepoint.com/sites/x> [s](#top) [e]()' }
        @{ Name = 'HTML is text in the wiki, so links beside it work'; In = '<div>[[Home]]</div>'; Out = '<div>[Home](../Home.md)</div>' }
        @{ Name = 'a wikilink followed by brackets'; In = '[[Home]](x)'; Out = '[Home](../Home.md)(x)' }
        @{ Name = 'text that is not a wikilink'; In = '[[]] [[ | x]] [[#h]] [[a [b] c]]'; Out = '[[]] [[ | x]] [[#h]] [[a [b] c]]' }
        @{ Name = 'Windows line ends become line feeds'; In = "a`r`n[[Home]]`r`n"; Out = "a`n[Home](../Home.md)" }
    ) { Convert-Fixture ($In.Replace('LIST', $FakeListId)) | Should -BeExactly $Out }

    It 'keeps a link to an unknown page as the wiki writes it, without the ID, and reports it' {
        Convert-Fixture '[[Gone#Part|there]]{#eeeeeeeeeee5} [[Never written]]' | Should -BeExactly '[[Gone#Part|there]] [[Never written]]'
        $script:Problems.link | Should -Be '[[Gone#Part|there]]{#eeeeeeeeeee5}', '[[Never written]]'
        $script:Problems[0].reason | Should -Be 'page-not-in-export'
    }

    It 'gives a wiki file that is gone its SharePoint address, and reports it' {
        Convert-Fixture "![x]($($script:Assets)/gone.png)" | Should -BeExactly "![x](https://contoso.sharepoint.com$($script:Assets)/gone.png)"
        $script:Problems[0].reason | Should -Be 'file-not-in-export'
    }

    It 'lists a file of another SharePoint library, and says whether the page shows it' {
        Convert-Fixture '![v](/sites/Handbook/Docs/a%20(1).mp4) [w](</sites/x/a b.docx>) [d](../SiteAssets/plan.pdf)' | Should -BeExactly '![v](https://contoso.sharepoint.com/sites/Handbook/Docs/a%20(1).mp4) [w](<https://contoso.sharepoint.com/sites/x/a b.docx>) [d](https://contoso.sharepoint.com/sites/Handbook/SiteAssets/plan.pdf)'
        $listed = @($script:Outside | ForEach-Object { "$($_.shown) $($_.page) $($_.link)" })
        $listed | Should -BeExactly @(
            "True $Plan https://contoso.sharepoint.com/sites/Handbook/Docs/a%20(1).mp4"
            "False $Plan https://contoso.sharepoint.com/sites/x/a b.docx"
            "False $Plan https://contoso.sharepoint.com/sites/Handbook/SiteAssets/plan.pdf"
        )
        $script:Problems.Count | Should -Be 0
    }

    It 'lists a picture that a [name] reference shows, and not one that only links to it' {
        Convert-Fixture "![p][pic] and [d][doc]`n`n[pic]: /sites/Handbook/SiteAssets/p.png`n[doc]: /sites/Handbook/SiteAssets/d.pdf" | Out-Null
        $listed = @($script:Outside | ForEach-Object { "$($_.shown) $($_.link)" })
        $listed | Should -Contain 'True https://contoso.sharepoint.com/sites/Handbook/SiteAssets/p.png'
        $listed | Should -Contain 'False https://contoso.sharepoint.com/sites/Handbook/SiteAssets/d.pdf'
    }

    It 'does not list another website, a wiki file that is not in the export, or a page of the wiki' {
        Convert-Fixture "[a](https://example.com/x.pdf) ![g]($($script:Assets)/gone.png) [h](/sites/Handbook/SitePages/Page-1.aspx)" | Out-Null
        $script:Outside.Count | Should -Be 0
        $script:Problems.reason | Should -Be 'file-not-in-export'
    }
}

Describe 'Links to other SharePoint libraries' {
    It 'lists them in _export.json and in the summary, and leaves the other links as they were' {
        $body = @'
See [the plan](../SiteAssets/plan.pdf) and [the budget](https://contoso.sharepoint.com/sites/Handbook/Shared%20Documents/budget.xlsx).
![Logo](/sites/Handbook/SiteAssets/logo.png)
[a site](https://example.com/a.pdf) [gone](/sites/Handbook/WikiAssets/aaaaaaaaaaaa/Gone.pdf)
'@
        $export = Invoke-FakeExport (New-FakeWiki @(New-FakePage 1 $Home1 'Home' $body)) "$TestDrive/outside"
        $export.Manifest['counts']['linksToSharePoint'] | Should -Be 3
        $listed = @($export.Manifest['linksToSharePoint'] | ForEach-Object { "$($_['shown']) $($_['page']) $($_['link'])" })
        $listed | Should -Contain "False $Home1 https://contoso.sharepoint.com/sites/Handbook/SiteAssets/plan.pdf"
        $listed | Should -Contain "False $Home1 https://contoso.sharepoint.com/sites/Handbook/Shared%20Documents/budget.xlsx"
        $listed | Should -Contain "True $Home1 https://contoso.sharepoint.com/sites/Handbook/SiteAssets/logo.png"
        $export.Manifest['unresolvedLinks'].reason | Should -Be 'file-not-in-export'
        $export.Text['Home.md'] | Should -Match '\[a site\]\(https://example\.com/a\.pdf\)'
        $export.Text['Home.md'] | Should -Match '!\[Logo\]\(https://contoso\.sharepoint\.com/sites/Handbook/SiteAssets/logo\.png\)'
    }

    It 'says in the summary how many pictures and how many other links were left in SharePoint' {
        $manifest = @{ exportedBy = 'Rita Reader'; counts = @{ pages = 1; comments = 0; files = 0; unresolvedLinks = 0; linksToSharePoint = 3 }; notExported = @(); leftover = $null
            linksToSharePoint = @(@{ shown = $true }, @{ shown = $false }, @{ shown = $false }) }
        $out = (Write-Summary $manifest "$TestDrive/summary" ([TimeSpan]::Zero) 3>&1 6>&1 | ForEach-Object { "$_" }) -join "`n"
        $out | Should -Match '1 pictures or videos are in other SharePoint libraries and were not copied'
        $out | Should -Match 'not pictures or videos: 2\.'
    }
}

Describe 'Front matter' {
    It 'writes <Value> as <Want>' -ForEach @(
        @{ Value = 'Plain text (a), b'; Want = 'K: Plain text (a), b' }, @{ Value = 'a: b'; Want = 'K: "a: b"' }, @{ Value = 'yes'; Want = 'K: "yes"' }, @{ Value = '2026'; Want = 'K: "2026"' }
        @{ Value = "say `"hi`"`n\"; Want = 'K: "say \"hi\"\n\\"' }, @{ Value = $null; Want = 'K:' }, @{ Value = $true; Want = 'K: true' }, @{ Value = 1.5; Want = 'K: 1.5' }, @{ Value = [long] 10; Want = 'K: 10' }
    ) { Format-YamlEntry 'K' $Value | Should -BeExactly $Want }

    It 'writes every property of a page, in order' {
        $more = @(
            New-FakeField 'Area' 'Author' 'Text'            # its title is taken by a fixed key
            New-FakeField 'People' 'Reviewers' 'UserMulti'
            New-FakeField 'Topic' 'Topic' 'TaxonomyFieldType'
            New-FakeField 'Topics' 'Topics' 'TaxonomyFieldTypeMulti'
            New-FakeField 'Cost' 'Cost' 'Currency'
            New-FakeField 'Active' 'Active' 'Boolean'
            New-FakeField 'Link' 'Link' 'URL'
            New-FakeField 'Rich' 'Rich' 'Note' @{ RichText = $true }
            New-FakeField 'Secret' 'Secret' 'Text' @{ Hidden = $true }
        )
        $page = New-FakePage 2 $Plan 'Plan: one' 'Body' @{
            ParentId = 1; Parent = @{ Id = 1; Title = 'Home' }; WikiOrder = 20.0; WikiIsTemplate = $true; Status = 'In review'; Owner = @{ Title = 'Olga Owner'; Name = 'i:0#.f|x'; EMail = 'o@example.com' }
            Tags = @('one', 'two: 2'); ReviewDate = '2026-05-01T05:00:00Z'; LastReviewed = '2026-04-01T09:30:00Z'; Area = 'North'; People = @(@{ Title = 'A' }, @{ Title = $null; Name = 'login' })
            Topic = @{ Label = '7'; WssId = 7; TermGuid = 'g' }; Topics = @(@{ Label = 'Tax'; WssId = 8; TermGuid = 'h' }); TaxCatchAll = @(@{ ID = 7; Term = 'Finance' }, @{ ID = 8; Term = 'Tax' })
            Cost = 12.5; Active = $false; Link = @{ Url = 'https://example.com'; Description = 'd' }; Rich = '<p>One &amp; two</p>'
        }
        $export = Invoke-FakeExport (New-FakeWiki @((New-FakePage 1 $Home1 'Home'), $page) -MoreFields $more) "$TestDrive/front"
        # The day of a date is the day at the site: 05:00 UTC on 1 May is still 30 April there.
        $expected = (@'
---
Title: "Plan: one"
WikiPageId: bbbbbbbbbbb2
ParentId: aaaaaaaaaaa1
Order: 20
Template: true
Version: "1.0"
Status: In review
Owner: Olga Owner
Tags:
  - one
  - "two: 2"
Review by: 2026-04-30
Last reviewed: 2026-04-01T09:30:00Z
Parent: Home
Author (Area): North
Reviewers:
  - A
  - login
Topic: Finance
Topics:
  - Tax
Cost: 12.5
Active: false
Link: "https://example.com"
Rich: "One & two"
Created: 2026-01-02T03:04:05Z
Author: Ada Author
Modified: 2026-02-03T04:05:06Z
Editor: Eve Editor
---

Body
'@ -replace "`r") + "`n"
        $export.Text['Home/Plan- one.md'] | Should -BeExactly $expected
    }

    It 'splits a wiki with many person and lookup columns over several requests' {
        $fields = 1..14 | ForEach-Object { New-FakeField "P$_" "Person $_" 'User' }
        $values = @{}
        1..14 | ForEach-Object { $values["P$_"] = @{ Title = "Name $_" } }
        $export = Invoke-FakeExport (New-FakeWiki @(New-FakePage 1 $Home1 'Home' '' $values) -MoreFields $fields) "$TestDrive/many"
        foreach ($n in 1..14) { $export.Text['Home.md'] | Should -Match "(?m)^Person ${n}: Name $n$" }
        foreach ($uri in $script:Handler.Uris) { if ("$uri" -match 'expand=([^&]+)') { $Matches[1].Split(',').Count | Should -BeLessOrEqual 8 } }
    }

    It 'leaves out a column that SharePoint cannot return, and names it' {
        $wiki = New-FakeWiki @(New-FakePage 1 $Home1 'Home') -MoreFields @(New-FakeField 'Broken' 'Broken one' 'Text')
        $wiki.Override = { param($uri) if ("$uri" -match 'select=[^&]*Broken') { New-FakeError 400 "The field or property 'Broken' does not exist." } }
        $export = Invoke-FakeExport $wiki "$TestDrive/broken"
        $export.Manifest['pages'].Count | Should -Be 1
        $export.Manifest['notExported'][0]['kind'] | Should -Be 'column'
        $export.Text['Home.md'] | Should -Not -Match 'Broken'
    }
}

Describe 'Properties with no value' {
    BeforeAll {
        function New-PropertyColumn([string] $Type) { @{ Name = 'Col'; Title = 'Col'; Type = $Type; DateOnly = $false; RichText = $false; LookupField = 'Title' } }
    }

    It 'exports an empty <Type> as nothing, not as an empty text or a zero' -ForEach @(
        @{ Type = 'User' }, @{ Type = 'Lookup' }, @{ Type = 'TaxonomyFieldType' }, @{ Type = 'Choice' }, @{ Type = 'Text' }, @{ Type = 'Note' }
        @{ Type = 'Number' }, @{ Type = 'Currency' }, @{ Type = 'DateTime' }, @{ Type = 'URL' }, @{ Type = 'Boolean' }
    ) {
        # Should -BeNull also passes an empty text, so compare with $null itself.
        $value = Get-PropertyValue (New-PropertyColumn $Type) @{ Col = $null }
        ($null -eq $value) | Should -BeTrue
    }

    It 'exports an empty <Type> as an empty list' -ForEach @(
        @{ Type = 'UserMulti' }, @{ Type = 'LookupMulti' }, @{ Type = 'TaxonomyFieldTypeMulti' }, @{ Type = 'MultiChoice' }
    ) {
        $value = Get-PropertyValue (New-PropertyColumn $Type) @{ Col = $null }
        $value -is [array] | Should -BeTrue
        $value.Count | Should -Be 0
    }

    It 'exports an empty text as nothing' {
        ($null -eq (Get-PropertyValue (New-PropertyColumn 'Choice') @{ Col = '' })) | Should -BeTrue
    }

    It 'keeps a real zero and a real false as values' {
        $zero = Get-PropertyValue (New-PropertyColumn 'Number') @{ Col = 0 }
        $zero | Should -Be 0
        $zero -is [double] | Should -BeTrue
        Format-YamlEntry 'Cost' $zero | Should -BeExactly 'Cost: 0'
        Get-PropertyValue (New-PropertyColumn 'Currency') @{ Col = 0.0 } | Should -Be 0
        $no = Get-PropertyValue (New-PropertyColumn 'Boolean') @{ Col = $false }
        $no -is [bool] | Should -BeTrue
        Format-YamlEntry 'Active' $no | Should -BeExactly 'Active: false'
    }

    It 'writes an empty person, lookup, choice and date as a key with nothing after the colon, and a real zero as 0' {
        $export = Invoke-FakeExport (New-FakeWiki @(New-FakePage 1 $Home1 'Home' '' @{ Status = $null })) "$TestDrive/no-value"
        $lines = $export.Text['Home.md'] -split "`n"
        foreach ($key in 'Parent', 'Owner', 'Status', 'Review by', 'Last reviewed') { $lines | Should -Contain "${key}:" }
        $lines | Should -Contain 'Tags: []'
        $lines | Should -Contain 'Order: 0'
    }
}

Describe 'Comments' {
    It 'writes threads oldest first, with every reply, the passage, the mentions and who resolved them' {
        $replies = @(1..4 | ForEach-Object { New-FakeComment (10 + $_) "Replier $_" "Reply $_" })
        $marker = New-FakeComment 20 'Rosa' 'Resolved.' @() @{ v = 1; kind = 'resolve' }
        $first = New-FakeComment 1 'Ann' 'Is a &lt;b&gt; *really* #1?&#10;# not a heading&#10;&#10;Ask @mention{0}' $replies @{ v = 1; kind = 'text_quote'; quote = 'the [first] claim'; prefix = ''; suffix = '' }
        $first.mentions = @(@{ name = 'Max Mention' })
        $second = New-FakeComment 2 'Bob' 'All good' @($marker) @{ v = 1; kind = 'page' }
        $export = Invoke-FakeExport (New-FakeWiki @(New-FakePage 1 $Home1 'Home') -Comments @{ 1 = @($first, $second) }) "$TestDrive/comments"
        $export.Text['_comments/Home.md'] | Should -BeExactly ((@'
---
Title: Home
WikiPageId: aaaaaaaaaaa1
Comments: 6
---

# Comments on [Home](../Home.md)

## 1. Ann, 2026-03-01T10:01:00Z

> the \[first\] claim

Is a \<b\> \*really\* #1?\
\# not a heading

Ask @Max Mention

### 1.1. Replier 1, 2026-03-01T10:11:00Z

Reply 1

### 1.2. Replier 2, 2026-03-01T10:12:00Z

Reply 2

### 1.3. Replier 3, 2026-03-01T10:13:00Z

Reply 3

### 1.4. Replier 4, 2026-03-01T10:14:00Z

Reply 4

## 2. Bob, 2026-03-01T10:02:00Z

Resolved by Rosa, 2026-03-01T10:20:00Z

All good
'@ -replace "`r").TrimEnd("`n") + "`n")
        $export.Manifest['pages'][0]['comments'] | Should -Be 6
        $export.Manifest['pages'][0]['commentsPath'] | Should -Be '_comments/Home.md'
    }

    It 'names the author when a comment is marked resolved on itself, whatever name is stored with it' {
        $comment = New-FakeComment 1 'Ann' 'Done' @() @{ v = 1; kind = 'page'; resolved = @{ name = 'Someone Else'; at = '2026-03-02T09:00:00Z' } }
        $export = Invoke-FakeExport (New-FakeWiki @(New-FakePage 1 $Home1 'Home') -Comments @{ 1 = @($comment) }) "$TestDrive/resolved-by"
        $export.Text['_comments/Home.md'] | Should -BeLike '*Resolved by Ann, 2026-03-02T09:00:00Z*'
        $export.Text['_comments/Home.md'] | Should -Not -BeLike '*Someone Else*'
    }
}

Describe 'A whole export' {
    BeforeAll {
        function New-SampleWiki {
            $pages = @(
                New-FakePage 1 $Home1 'Home' "Start: [[Plan]]{#$Plan}, [[Deep page]], [[Nowhere]].`n`n![p](/sites/Handbook/WikiAssets/$FakeListId/$Home1/pic.png)"
                New-FakePage 2 $Plan 'Plan' "Back [[Home]]. Shared: [f](/sites/Handbook/WikiAssets/old/shared.pdf)" @{ ParentId = 1 }
                New-FakePage 3 $Deep 'Deep page' 'Up [[Plan]]' @{ ParentId = 2 }
                New-FakePage 4 '' 'An ordinary site page'
                New-FakePage 5 'eeeeeeeeeee5' "$([char]0x65E5)$([char]0x672C)" 'Text'
            )
            $files = @((New-FakeFile 1 "$FakeListId/$Home1/pic.png"), (New-FakeFile 2 'old/shared.pdf' 'shared'), (New-FakeFile 3 "$FakeListId/goneggggggg/x.png"), (New-FakeFile 4 "$FakeListId/$Home1/unlinked.docx" 'doc'))
            New-FakeWiki $pages $files @{ 3 = @(New-FakeComment 1 'Ann' 'Hello') }
        }
    }

    It 'accounts for every wiki page, and every relative link opens a file' {
        $export = Invoke-FakeExport (New-SampleWiki) "$TestDrive/whole"
        @($export.Text.Keys | Sort-Object) | Should -Be @('_comments/Home/Plan/Deep page.md', '_export.json', '_files/_other/old-shared.pdf', "_files/$Home1/pic.png", "_files/$Home1/unlinked.docx",
            'Home.md', 'Home/Plan.md', 'Home/Plan/Deep page.md', "$([char]0x65E5)$([char]0x672C).md" | Sort-Object)
        $export.Manifest['status'] | Should -Be 'complete'
        @(Get-Each $export.Manifest['pages'] 'id') | Should -Be $Home1, $Plan, $Deep, 'eeeeeeeeeee5'
        $export.Manifest['counts']['otherSitePages'] | Should -Be 1
        $export.Manifest['wiki']['title'] | Should -Be 'The Handbook'
        @(Get-Each $export.Manifest['unresolvedLinks'] 'link') | Should -Be '[[Nowhere]]'
        @(Get-Each $export.Manifest['notExported'] 'kind') | Should -Be 'unused-file'
        $addresses = @(Get-RelativeAddress $export)
        $addresses.Count | Should -Be 7
        @($addresses | Where-Object { -not $_.Exists }).Count | Should -Be 0
    }

    It 'only sends GET, with the token, to the site''s own REST API' {
        $null = Invoke-FakeExport (New-SampleWiki) "$TestDrive/gets"
        $script:Handler.Uris.Count | Should -BeGreaterThan 15
        @($script:Handler.Methods | Sort-Object -Unique) | Should -Be 'GET'
        @($script:Handler.Uris | ForEach-Object { "$($_.Scheme)://$($_.Host)" } | Sort-Object -Unique) | Should -Be 'https://contoso.sharepoint.com'
        @($script:Handler.Uris | Where-Object { $_.AbsolutePath -notlike '/sites/Handbook/_api/*' }).Count | Should -Be 0
        @($script:Handler.Tokens | Sort-Object -Unique) | Should -Be 'Bearer fake-token'
    }

    It 'writes UTF-8 without a byte order mark, and line feeds only' {
        $export = Invoke-FakeExport (New-SampleWiki) "$TestDrive/bytes"
        foreach ($path in $export.Text.Keys | Where-Object { $_ -match '\.(md|json)$' }) {
            $bytes = [System.IO.File]::ReadAllBytes("$($export.Folder)/$path")
            $bytes[0] | Should -Not -Be 0xEF
            $bytes | Should -Not -Contain 13
        }
    }

    It 'reads a library over 5,000 items page by page' {
        $wiki = New-FakeWiki @(1..12003 | ForEach-Object { @{ Id = $_; WikiPageId = $_ % 3 ? $null : 'a{0:d11}' -f $_; Title = "Page $_"; FileRef = "/x/$_.aspx"; Modified = '2026-01-01T00:00:00Z'; ParentId = $null; WikiOrder = 0; WikiIsTemplate = $false } })
        Use-FakeWiki $wiki
        $script:Site = Resolve-Site $FakeSite; $script:Token = 'fake-token'; $script:PnP = $null; $script:Http = New-HttpClient
        $rows = @(Get-RestOfPages (Get-SharePoint "$(Get-ListUrl '/sites/Handbook/SitePages')/items?`$select=Id,WikiPageId&`$top=5000"))
        $rows.Count | Should -Be 12003
        @($rows | ForEach-Object { $_['Id'] } | Sort-Object -Unique).Count | Should -Be 12003
        $script:Handler.Uris.Count | Should -Be 3
    }

    It 'names a page that cannot be read, exports the rest, and leaves no link to it' {
        $wiki = New-SampleWiki
        $wiki.Override = { param($uri) if ("$uri" -match 'Markdown' -and "$uri" -match 'filter=|items\(2\)') { New-FakeError 403 'Access denied.' } }
        $export = Invoke-FakeExport $wiki "$TestDrive/unreadable"
        @(Get-Each $export.Manifest['pages'] 'id') | Should -Be $Home1, $Deep, 'eeeeeeeeeee5'
        $missing = @($export.Manifest['notExported'] | Where-Object { $_['kind'] -eq 'page' })
        $missing[0]['id'] | Should -Be $Plan
        $missing[0]['reason'] | Should -Be '403 Access denied.'
        $export.Text.ContainsKey('Home/Plan/Deep page.md') | Should -BeTrue
        Get-BodyOf $export 'Home.md' | Should -Match 'Start: \[\[Plan\]\], \[Deep page\]\(Home/Plan/Deep%20page\.md\)'
        @(Get-RelativeAddress $export | Where-Object { -not $_.Exists }).Count | Should -Be 0
    }

    It 'names a file and comments that cannot be read' {
        $wiki = New-SampleWiki
        $wiki.Override = { param($uri) if ("$uri" -match "GetFileById\('00000000-0000-0000-0000-000000000001'\)|items\(3\)/Comments") { New-FakeError 404 'Gone.' } }
        $export = Invoke-FakeExport $wiki "$TestDrive/nofile"
        @(Get-Each $export.Manifest['notExported'] 'kind' | Sort-Object) | Should -Be 'comments', 'file', 'unused-file'
        Get-BodyOf $export 'Home.md' | Should -Match '!\[p\]\(https://contoso\.sharepoint\.com/sites/Handbook/WikiAssets/'
        @(Get-RelativeAddress $export | Where-Object { -not $_.Exists }).Count | Should -Be 0
    }

    It 'says so when the site has no wiki' {
        $wiki = New-FakeWiki
        $wiki.Fields = @(New-FakeField 'Title' 'Title' 'Text')
        { Invoke-FakeExport $wiki "$TestDrive/nowiki" } | Should -Throw '*has no wiki*'
        "$TestDrive/nowiki" | Should -Not -Exist
    }

    It 'writes a zip with the same files' {
        $export = Invoke-FakeExport (New-SampleWiki) "$TestDrive/zipped" -Zip
        $archive = [System.IO.Compression.ZipFile]::OpenRead("$TestDrive/zipped.zip")
        try { @($archive.Entries.FullName | Sort-Object) | Should -Be @($export.Text.Keys | Sort-Object) } finally { $archive.Dispose() }
        { Invoke-FakeExport (New-SampleWiki) "$TestDrive/zipped" -Zip } | Should -Throw '*exists already*'
    }
}

Describe 'Running again in the same folder' {
    BeforeEach {
        $script:Folder = "$TestDrive/again-$(Get-Random)"
        function New-TwoPages { New-FakeWiki @((New-FakePage 1 $Home1 'Home' 'one'), (New-FakePage 2 $Plan 'Plan' 'two')) @(New-FakeFile 1 "$FakeListId/$Home1/pic.png") }
    }

    It 'updates an earlier export, does not fetch an unchanged file again, and leaves your own files alone' {
        $null = Invoke-FakeExport (New-TwoPages) $script:Folder
        [System.IO.File]::WriteAllText("$($script:Folder)/my notes.txt", 'mine')
        $wiki = New-TwoPages
        $wiki.Pages[0].Markdown = 'changed'; $wiki.Pages[0].Modified = '2026-06-01T00:00:00Z'
        $export = Invoke-FakeExport $wiki $script:Folder
        Get-BodyOf $export 'Home.md' | Should -Be "changed`n"
        $export.Text['my notes.txt'] | Should -Be 'mine'
        @($script:Handler.Uris | Where-Object { "$_" -like '*GetFileById*' }).Count | Should -Be 0
    }

    It 'leaves the file of a page that was renamed, and names it' {
        $null = Invoke-FakeExport (New-TwoPages) $script:Folder
        $wiki = New-TwoPages
        $wiki.Pages[1].Title = 'New plan'
        $export = Invoke-FakeExport $wiki $script:Folder
        @(Get-Each $export.Manifest['leftover'] 'path') | Should -Be 'Plan.md'
        $export.Text.ContainsKey('Plan.md') | Should -BeTrue
        # A third run still knows the file as its own.
        @(Get-Each (Invoke-FakeExport (New-TwoPages) $script:Folder).Manifest['leftover'] 'path') | Should -Be 'New plan.md'
    }

    It 'refuses a folder with other files, and leaves it as it was' {
        $null = New-Item -ItemType Directory $script:Folder
        [System.IO.File]::WriteAllText("$($script:Folder)/Home.md", 'mine')
        { Invoke-FakeExport (New-TwoPages) $script:Folder } | Should -Throw '*not empty and is not an export*'
        $script:Handler.Uris.Count | Should -Be 0
        @(Get-ChildItem $script:Folder).Count | Should -Be 1
        [System.IO.File]::ReadAllText("$($script:Folder)/Home.md") | Should -Be 'mine'
    }

    It 'refuses the export of another wiki' {
        $null = Invoke-FakeExport (New-TwoPages) $script:Folder
        $wiki = New-TwoPages
        $wiki.SiteId = 'bbbbbbbb-0000-0000-0000-000000000002'
        { Invoke-FakeExport $wiki $script:Folder } | Should -Throw '*an export of another wiki*'
    }

    It 'writes nothing when a page was edited in the folder' {
        $null = Invoke-FakeExport (New-TwoPages) $script:Folder
        [System.IO.File]::WriteAllText("$($script:Folder)/Plan.md", 'my edit')
        $wiki = New-TwoPages
        $wiki.Pages[0].Markdown = 'changed'
        { Invoke-FakeExport $wiki $script:Folder } | Should -Throw '*Nothing was written*Plan.md*'
        $now = Read-Export $script:Folder
        $now.Text['Plan.md'] | Should -Be 'my edit'
        Get-BodyOf $now 'Home.md' | Should -Be "one`n"
    }

    It 'writes nothing over a file of yours that a new page would replace' {
        $null = Invoke-FakeExport (New-TwoPages) $script:Folder
        [System.IO.File]::WriteAllText("$($script:Folder)/Third.md", 'mine')
        $wiki = New-TwoPages
        $wiki.Pages += New-FakePage 3 $Deep 'Third'
        { Invoke-FakeExport $wiki $script:Folder } | Should -Throw '*Third.md*'
        [System.IO.File]::ReadAllText("$($script:Folder)/Third.md") | Should -Be 'mine'
    }

    It 'finishes after a run that stopped half way, also when the wiki changed in between' {
        # The first run writes a whole export. The second stops at its first page. The third must still know both.
        $null = Invoke-FakeExport (New-TwoPages) $script:Folder
        $changed = New-TwoPages
        $changed.Pages[0].Modified = $changed.Pages[1].Modified = '2026-07-01T00:00:00Z'
        $changed.Pages[1].Markdown = 'two changed'
        $script:Writes = 0
        $real = ${function:Write-TextFile}
        function Write-TextFile([string] $Root, [string] $Path, [string] $Text, [string] $Modified) {
            if ($Path -eq 'Plan.md') { throw 'The power went out.' }
            & $real $Root $Path $Text $Modified
        }
        { Invoke-FakeExport $changed $script:Folder } | Should -Throw 'The power went out.'
        (Read-Export $script:Folder).Manifest['status'] | Should -Be 'incomplete'
        ${function:Write-TextFile} = $real
        $export = Invoke-FakeExport $changed $script:Folder
        $export.Manifest['status'] | Should -Be 'complete'
        Get-BodyOf $export 'Plan.md' | Should -Be "two changed`n"
        $export.Manifest['leftover'].Count | Should -Be 0
    }
}
