# Replaces the real module in the tests. Returns the records in $global:FakeAuditLog, without a tenant
function Get-ConnectionInformation { }
function Connect-ExchangeOnline { param([switch]$ShowBanner, $CommandName) }
function Disconnect-ExchangeOnline { param($ConnectionId, [switch]$Confirm) }
function Search-UnifiedAuditLog {
    [CmdletBinding()]
    param($StartDate, $EndDate, $UserIds, $SessionId, $SessionCommand, $ResultSize)
    $global:FakeAuditLog
}
