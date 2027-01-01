# Used by all test files: the replaced Microsoft modules, new folders, and a browser to look at a report
$root = Split-Path $PSScriptRoot
function Use-FakeModules {
    $stubs = Join-Path $PSScriptRoot 'stubs'
    if ($env:PSModulePath -notlike "$stubs*") { $env:PSModulePath = $stubs + [IO.Path]::PathSeparator + $env:PSModulePath }
    # Loaded again for every test, because the commands depend on $global:FakeMissing
    Remove-Module ExchangeOnlineManagement, Microsoft.Graph.Authentication -ErrorAction SilentlyContinue
    $global:FakeMissing = @()
    $global:GraphCalls = [System.Collections.Generic.List[string]]::new()
}
function New-TestFolder { (New-Item -ItemType Directory -Path (Join-Path $TestDrive ([guid]::NewGuid()))).FullName }

# Opens a report in a real browser and returns the page as it is after its program has run
function Get-RenderedPage([string]$Path) {
    $browser = @($env:BROWSER_PATH, "$env:ProgramFiles\Google\Chrome\Application\chrome.exe", "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe", '/opt/pw-browsers/chromium') |
        Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1
    if (-not $browser) { throw 'No browser found. Set BROWSER_PATH to Chrome or Edge.' }
    $folder = New-TestFolder
    $out = Join-Path $folder 'page.txt'
    $options = '--headless=new', '--no-sandbox', '--disable-gpu', '--no-first-run', "--user-data-dir=`"$folder`"", '--dump-dom', "`"file:///$($Path.TrimStart('/').Replace('\', '/').Replace(' ', '%20'))`""
    $process = Start-Process $browser $options -RedirectStandardOutput $out -RedirectStandardError (Join-Path $folder 'browser.txt') -PassThru
    if (-not $process.WaitForExit(60000)) { $process.Kill(); throw 'The browser did not answer within a minute.' }
    # On Windows, other processes of the browser can keep the file open for a moment, so it is opened for shared reading
    $reader = [System.IO.StreamReader]::new([System.IO.FileStream]::new($out, 'Open', 'Read', 'ReadWrite, Delete'))
    try { $page = $reader.ReadToEnd() } finally { $reader.Dispose() }
    if (-not $page.Contains('<title>Sensitivity label usage</title>')) { throw 'The browser did not open the report.' }
    $page
}
# The rows of a table of the page, the cells separated by |
function Get-TableRow([string]$Page, [string]$Id) {
    $body = [regex]::Match($Page, "(?s)<tbody id=`"$Id`">(.*?)</tbody>").Groups[1].Value
    foreach ($row in [regex]::Matches($body, '(?s)<tr.*?</tr>')) {
        (([regex]::Matches($row.Value, '(?s)<t[dh].*?</t[dh]>') | ForEach-Object { $_.Value -replace '<span class="(diff|tag)">', ' ' -replace '<[^>]+>' }) -join '|')
    }
}
