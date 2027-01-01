# Replaces the real module in the tests, without a tenant. The tests fill these variables:
#   $global:FakeAuditLog   records of the audit log
#   $global:FakePurview    labels (Labels), number of items per name and workload (Items), label events (Events)
#   $global:FakeMissing    commands the account may not use. Like the real module, this one does not offer them then
$script:connections = @()
function Get-ConnectionInformation { $script:connections }
function Connect-Fake { $script:connections += [pscustomobject]@{ ConnectionId = [guid]::NewGuid(); UserPrincipalName = 'admin@contoso.com'; TenantID = 'tenant-1' } }
function Connect-ExchangeOnline { param([switch]$ShowBanner, $CommandName) Connect-Fake }
function Connect-IPPSSession { [CmdletBinding()] param($UserPrincipalName) Connect-Fake }
function Disconnect-ExchangeOnline { param($ConnectionId, [switch]$Confirm) $script:connections = @($script:connections | Where-Object { $_.ConnectionId -ne $ConnectionId }) }
function Search-UnifiedAuditLog {
    [CmdletBinding()]
    param($StartDate, $EndDate, $UserIds, $SessionId, $SessionCommand, $ResultSize)
    $global:FakeAuditLog
}
function Get-Label { [CmdletBinding()] param() $global:FakePurview.Labels }
function Export-ContentExplorerData {
    [CmdletBinding()]
    param($TagType, $TagName, $Workload, $PageSize)
    if ($global:FakePurview.Error) { throw $global:FakePurview.Error }
    $items = $global:FakePurview.Items[$TagName]
    $count = if (-not $items) { 0 } elseif ($Workload) { [int]$items[$Workload] } else { ($items.Values | Measure-Object -Sum).Sum }
    [pscustomobject]@{ TotalCount = $count }
    if ($count) { [pscustomobject]@{ FileName = 'document.docx' } }
}
function Export-ActivityExplorerData {
    [CmdletBinding()]
    param($StartTime, $EndTime, $OutputFormat, $PageSize, $Filter1, $PageCookie)
    $json = if ($global:FakePurview.Events) { ConvertTo-Json @($global:FakePurview.Events) } else { '' }
    [pscustomobject]@{ ResultData = $json; LastPage = $true; WaterMark = '' }
}
Export-ModuleMember -Function (Get-Command -Module $ExecutionContext.SessionState.Module).Name.Where({ $_ -notin @($global:FakeMissing) + 'Connect-Fake' })
