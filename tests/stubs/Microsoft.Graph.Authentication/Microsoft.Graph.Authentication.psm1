# Replaces the real module in the tests. $global:FakeGraph answers the requests, without a tenant
function Connect-MgGraph { param($Scopes, [switch]$NoWelcome, $ContextScope, $TenantId) $global:GraphCalls.Add('Connect') }
function Disconnect-MgGraph { }
function Get-MgContext { @{ Account = 'test@contoso.com'; TenantId = 'test' } }
function Invoke-MgGraphRequest {
    param($Method, $Uri, $Headers, $Body, $ContentType, $OutputType)
    $path = $Uri -replace '^https://graph\.microsoft\.com/v1\.0/'
    $global:GraphCalls.Add("$Method $path")
    $answer = & $global:FakeGraph $Method $path $Body
    if ($OutputType -eq 'Json') { ConvertTo-Json $answer -Depth 10 } else { $answer }
}
