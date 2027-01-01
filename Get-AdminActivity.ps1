#Requires -Version 5.1

<#
.SYNOPSIS
    Counts per month what an admin has done, based on the Microsoft Purview audit log.
.DESCRIPTION
    Runs on your computer, only reads and changes nothing in the tenant. The CSV contains month, workload,
    record type, operation, policy type and the number of times. It does not contain names, IP addresses, changed objects,
    or exact times. The user is not in the file or its name either, so write down whose file it is if you need to.

    Left out are sign-ins, failed actions, the normal use of files, sites and the own mailbox, and the few read
    operations that Global Reader or Security Reader are documented to cover. All other read access stays in the
    file, for example Content explorer and eDiscovery, because it needs other roles. Operations the script does not
    know stay in the file too. The script lists on the screen what it left out.

    PolicyType is only used for "Add policy.", "Update policy." and "Delete policy.", with the value from the log,
    for example ConditionalAccessPolicy. The log does not always contain it, mostly not for updates. For two
    default policies of Microsoft it is derived from the name. All other policies without a type are only numbered
    in the file ("Unknown policy 1"). Their names are shown on the screen, but not written to the file.

    Months are UTC. The first and the last month are usually incomplete, the file name shows the period.

    The account that runs the script needs the Exchange Online role "View-Only Audit Logs". Global Administrator
    is not necessary: Exchange Administrator has it, or a role group of your own with only this role.

    If the module ExchangeOnlineManagement is missing or too old, the script offers to install it for your user.

    If the sign-in fails, open a new PowerShell window and run only this script. Other modules in the same window,
    for example Microsoft.Graph, can get in the way.
.PARAMETER UserPrincipalName
    The admin whose activity is counted. If the UPN was changed in the period, enter the old and the new one.
.PARAMETER Days
    How many days to go back, 1 to 365. Default is 180, the retention of Audit (Standard).
    With Audit (Premium), Entra ID, Exchange, SharePoint and OneDrive are kept for one year by default,
    all other workloads for 180 days unless a retention policy says otherwise.
.PARAMETER OutputFolder
    Folder for the CSV file. Default is the current folder.
.EXAMPLE
    .\Get-AdminActivity.ps1 -UserPrincipalName admin@contoso.com
.EXAMPLE
    .\Get-AdminActivity.ps1 -UserPrincipalName admin@contoso.com -Days 365
.NOTES
    What the script does, in this order. The same steps are marked in the code:
      1. Load the module ExchangeOnlineManagement, after a question install it.
      2. Sign in to Exchange Online, only with the command Search-UnifiedAuditLog.
      3. Read the audit log of the admin month by month. If a month has too many records, read it in smaller parts.
         Each record is checked and counted in memory (functions Test-NotNeeded and Add-Record).
      4. Sign out and list on the screen what was left out.
      5. Give policies their type, or a number if the type is unknown.
      6. Write the CSV file.
.LINK
    https://tools.derdecker.at/roles/my-admin
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string[]]$UserPrincipalName,
    [ValidateRange(1, 365)][int]$Days = 180,
    [string]$OutputFolder = '.'
)
# Stop at the first error instead of going on with incomplete data
$ErrorActionPreference = 'Stop'
# Check the output folder now, not after a long search
$folder = (Get-Item -LiteralPath $OutputFolder).FullName

# ---------- Helper: PowerShell module ----------
# Imports the module. If it is missing or too old, the script asks and installs it, only for the current user.
# An old version stays installed, the script then uses the new one
function Import-NeededModule([string]$Name, [version]$MinimumVersion) {
    # A module that is already loaded cannot be replaced in the same window
    if (Get-Module -Name $Name | Where-Object { $_.Version -lt $MinimumVersion }) {
        throw "An old version of $Name is loaded in this window. Open a new PowerShell window and run the script again."
    }
    # -WhatIf and -Confirm of a script are not meant for this. Install-Module only looks at the global values
    $before = $global:WhatIfPreference, $global:ConfirmPreference
    $WhatIfPreference = $global:WhatIfPreference = $false
    $ConfirmPreference = $global:ConfirmPreference = 'None'
    try {
        # Find the newest installed version. Without one, or if it is too old, ask first and then install
        $newest = (Get-Module -ListAvailable -Name $Name | Sort-Object Version -Descending | Select-Object -First 1).Version
        if (-not $newest -or $newest -lt $MinimumVersion) {
            $title = "The PowerShell module $Name is not installed"
            $question = 'Install it from the PowerShell Gallery now?'
            if ($newest) {
                $title = "The PowerShell module $Name is too old: version $newest, needed is $MinimumVersion or newer"
                $question = 'Install the current version from the PowerShell Gallery now?'
            }
            $manual = "Install-Module $Name -MinimumVersion $MinimumVersion -Scope CurrentUser"
            try {
                $answer = $Host.UI.PromptForChoice($title, "$question Only for your user, without admin rights.", @('&Yes', '&No'), 0)
            } catch { $answer = 1 } # no questions possible, for example in a scheduled task
            if ($answer -ne 0) { throw "$title. To install it yourself, run: $manual" }
            Write-Host "Installing $Name, this can take a minute ..."
            try {
                # Windows PowerShell 5.1 may not use TLS 1.2 on its own, and needs the NuGet provider first
                if ($PSVersionTable.PSVersion.Major -lt 6) {
                    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
                    $null = Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force
                }
                Install-Module -Name $Name -MinimumVersion $MinimumVersion -Repository PSGallery -Scope CurrentUser -Force -AllowClobber
            } catch { throw "$Name could not be installed: $($_.Exception.Message) To try it yourself, run: $manual" }
        }
        Import-Module -Name $Name -MinimumVersion $MinimumVersion
    } finally { $global:WhatIfPreference, $global:ConfirmPreference = $before }
}

# ---------- Step 1: Load the module ----------
Import-NeededModule ExchangeOnlineManagement 3.2.0

# ---------- Settings and counters ----------
# One search returns at most 50,000 records. From this number on, the period is split.
$splitAt = 49500
# IDs of the records already read, so none is counted twice
$seen = [System.Collections.Generic.HashSet[string]]::new()
# The result: one entry per month, workload, record type, operation and policy
$counts = @{}
# Periods that could not be read completely
$missing = [System.Collections.Generic.List[string]]::new()

# What was left out and why, and the policies found with type, name and number of changes
$leftOut = @{}
$failed = 0
$policies = @{}

# ---------- Helpers: check and count one record ----------
# Decides whether a record is left out ($true) or counted ($false).
# Only what needs no admin role, or what Global Reader or Security Reader are documented to cover.
# Everything else stays in the file, also read access: it can need a role that the reader roles do not include.
function Test-NotNeeded([string]$RecordType, [string]$Operation, [string]$AuditData) {
    # Sign-ins
    if ($RecordType -eq 'AzureActiveDirectoryStsLogon' -or $Operation -match '^UserLog(ged|in)') { return $true }
    if ($Operation -in 'SignInEvent', 'TeamsSessionStarted', 'Validate Password.') { return $true }
    # Reading files, sites, plans and reports needs permissions on the content, not an admin role
    if ($RecordType -like 'SharePoint*' -and $Operation -match '^((File|Page|List)(Accessed|Viewed|Previewed|Prefetched|Downloaded)(Extended)?|SearchQueryPerformed)$') { return $true }
    if ($Operation -in 'PlanRead', 'PlanListRead', 'ViewReport') { return $true }
    # Reading the own mailbox (LogonType 0 = owner). Access to other mailboxes stays in the file.
    if ($Operation -in 'MailItemsAccessed', 'AttachmentAccess', 'MailboxLogin', 'FolderBind', 'MessageBind') { return $AuditData -match '"LogonType"\s*:\s*"?(0|Owner)\b' }
    # Global Reader and Security Reader: https://learn.microsoft.com/defender-office-365/scc-permissions
    if ($Operation -match '^Get-Dlp') { return $true }                             # View-Only DLP Compliance Management
    if ($Operation -match '^Get-(Label|AutoSensitivityLabel)') { return $true }    # Sensitivity Label Reader
    if ($Operation -match '^Get-(Retention|ComplianceTag)') { return $true }       # View-Only Retention Management, only Global Reader
    if ($RecordType -eq 'AuditSearch') { return $true }                            # View-Only Audit Logs, only Global Reader
    # Security Reader: https://learn.microsoft.com/purview/data-classification-activity-explorer
    $Operation -eq 'Export-ActivityExplorerData'
}

# Returns the policy type of a record, for example ConditionalAccessPolicy.
# The type is in the record only if it was set. The value is taken as it is, without the brackets and quotes around it.
function Get-PolicyType($Data) {
    $property = @($Data.ModifiedProperties | Where-Object { $_.Name -eq 'PolicyType' })[0]
    if (-not $property) { return }
    [regex]::Match("$($property.NewValue) $($property.OldValue)", '\w+').Value
}

# Checks one record and adds it to the counters. Nothing else of the record is kept, except the names of policies.
function Add-Record($Record, [string]$Month) {
    # The log returns some records more than once, also when a period is searched again in smaller parts
    if (-not $seen.Add([string]$Record.Identity)) { return }
    $recordType = [string]$Record.RecordType
    $operation = [string]$Record.Operations
    if (Test-NotNeeded $recordType $operation.Trim() $Record.AuditData) { $leftOut[$operation]++; return }
    # The details are JSON text. Only the workload, the result and the policy are needed from it
    $data = $null
    try {
        $data = $Record.AuditData | ConvertFrom-Json
        $workload = [string]$data.Workload
        $status = [string]$data.ResultStatus
    } catch {
        # Some records have keys that differ only in case, ConvertFrom-Json refuses them
        $workload = [regex]::Match($Record.AuditData, '"Workload"\s*:\s*"([^"]*)"').Groups[1].Value
        $status = [regex]::Match($Record.AuditData, '"ResultStatus"\s*:\s*"([^"]*)"').Groups[1].Value
    }
    # What failed was not done, so it does not count
    if ($status -in 'Failed', 'Failure', 'False') { $script:failed++; return }
    $policy = ''
    # These three operations exist for many kinds of policies, only the type tells which role is needed
    if ($operation.Trim() -in 'Add policy.', 'Update policy.', 'Delete policy.') {
        # A large change is split into several records with a running number, only the first one counts
        $part = [regex]::Match([string]@($data.ExtendedProperties | Where-Object { $_.Name -eq 'additionalDetails' })[0].Value, '"seq"\s*:\s*"?(\d+)')
        if ($part.Success -and [int]$part.Groups[1].Value -gt 1) { return }
        $policy = if ($data.ObjectId) { [string]$data.ObjectId } else { 'no ID' }
        if (-not $policies.ContainsKey($policy)) { $policies[$policy] = @{ Type = ''; Name = ''; Count = 0 } }
        $policies[$policy].Count++
        $type = Get-PolicyType $data
        if ($type) { $policies[$policy].Type = $type }
        $name = @($data.Target | Where-Object { $_.Type -eq 1 })[0].ID
        if ($name) { $policies[$policy].Name = $name }
    }
    # Count: create the line when the action is seen for the first time, then add one
    $key = $Month, $workload, $recordType, $operation, $policy -join '|'
    if (-not $counts.ContainsKey($key)) {
        $counts[$key] = [pscustomobject][ordered]@{
            Month = $Month; Workload = $workload; RecordType = $recordType; Operation = $operation; PolicyType = $policy; Count = 0
        }
    }
    $counts[$key].Count++
}

# ---------- Helpers: read the audit log ----------
# Reads one period. Returns $true if it is complete and $false if it has to be split.
function Read-Period([datetime]$Start, [datetime]$End, [string]$Month) {
    # The session ID connects the pages of one search, each call returns the next up to 5,000 records
    $search = @{
        StartDate = $Start; EndDate = $End; UserIds = $UserPrincipalName
        SessionId = [guid]::NewGuid().ToString(); SessionCommand = 'ReturnLargeSet'; ResultSize = 5000
        ErrorAction = 'Stop'
    }
    $read = 0
    $more = $false
    while ($true) {
        $page = @(Search-UnifiedAuditLog @search | Where-Object { $_ })
        if (-not $page) { return -not $more }          # empty although more was announced: not complete
        if ($page[0].ResultIndex -eq -1) { return $false } # timeout in the service
        foreach ($record in $page) { Add-Record $record $Month }
        $read += $page.Count
        # ResultCount is only a running number since May 2026, the metadata says whether there is more
        $more = $null
        if ($page[-1].AuditSearchRequestMetadata) { $more = ($page[-1].AuditSearchRequestMetadata | ConvertFrom-Json).moreRecordsAvailable }
        if ($more -eq $false) { return $true }
        if ($read -ge $splitAt) { return $false }
    }
}

# Reads one period and splits it if necessary. A failed search is repeated twice, then the period counts as missing.
# Month, then weeks, then days, then hours
function Search-Period([datetime]$Start, [datetime]$End, [string]$Month) {
    $label = '{0:yyyy-MM-dd HH:mm} to {1:yyyy-MM-dd HH:mm} UTC' -f $Start, $End
    Write-Progress -Activity 'Reading the audit log' -Status $label
    for ($try = 1; ; $try++) {
        try { $complete = Read-Period $Start $End $Month; break }
        catch {
            if ($try -ge 3) {
                Write-Warning "$label could not be read: $($_.Exception.Message)"
                $missing.Add($label)
                return
            }
            Start-Sleep -Seconds (10 * $try)
        }
    }
    # Too many records or a timeout: choose the next smaller step and read the period again in parts
    if ($complete) { return }
    $length = $End - $Start
    $step = if ($length.TotalDays -gt 7) { [timespan]::FromDays(7) } elseif ($length.TotalDays -gt 1) { [timespan]::FromDays(1) } elseif ($length.TotalHours -gt 1) { [timespan]::FromHours(1) }
    if (-not $step) {
        Write-Warning "$label has too many records or timed out."
        $missing.Add($label)
        return
    }
    Write-Host "  Splitting $label"
    for ($from = $Start; $from -lt $End; $from = $to) {
        $to = $from + $step
        if ($to -gt $End) { $to = $End }
        Search-Period $from $to $Month
    }
}

# ---------- Step 2: Sign in to Exchange Online ----------
# Sign in. Only the connection of this script is closed at the end, not others in the same window.
$before = @(Get-ConnectionInformation | ForEach-Object { $_.ConnectionId })
try { Connect-ExchangeOnline -ShowBanner:$false -CommandName Search-UnifiedAuditLog }
catch { throw "The sign-in failed: $($_.Exception.Message) Open a new PowerShell window and run only this script. Other modules in the same window, for example Microsoft.Graph, can get in the way." }
$connection = @(Get-ConnectionInformation | Where-Object { $_.ConnectionId -notin $before })
try {
    # Without the role, Exchange Online does not offer the command at all
    if (-not (Get-Command Search-UnifiedAuditLog -ErrorAction SilentlyContinue)) {
        throw 'Search-UnifiedAuditLog is not available. The account needs the Exchange Online role "View-Only Audit Logs", for example through Exchange Administrator.'
    }

    # ---------- Step 3: Read the audit log, month by month ----------
    $end = [datetime]::UtcNow
    $start = $end.Date.AddDays(-$Days)
    for ($from = $start; $from -lt $end; $from = $to) {
        $to = [datetime]::new($from.Year, $from.Month, 1, 0, 0, 0, [DateTimeKind]::Utc).AddMonths(1)
        if ($to -gt $end) { $to = $end }
        $month = $from.ToString('yyyy-MM', [cultureinfo]::InvariantCulture)
        $known = $seen.Count
        Search-Period $from $to $month
        Write-Host "$month`: $($seen.Count - $known) records"
    }
} finally {
    # Runs also after an error or Ctrl+C, so no connection stays open
    Write-Progress -Activity 'Reading the audit log' -Completed
    foreach ($item in $connection) { Disconnect-ExchangeOnline -ConnectionId $item.ConnectionId -Confirm:$false }
}

# ---------- Step 4: Show what was left out ----------
if ($leftOut.Count) {
    Write-Host "`nLeft out, no role needed besides Global Reader and Security Reader:"
    $leftOut.GetEnumerator() | Sort-Object Value -Descending | ForEach-Object { Write-Host "  $($_.Value) x $($_.Key)" }
}
if ($failed) { Write-Host "Left out because the action failed: $failed" }

# Without a result there is no file. The message says whether nothing was found or something went wrong
if (-not $counts.Count) {
    if ($missing) { throw 'The audit log could not be read completely and nothing countable was found, no file was written. See the warnings above.' }
    if ($seen.Count) { Write-Warning 'Nothing is left after leaving out sign-ins, covered read access and failed actions, no file was written.'; return }
    Write-Warning 'No records found, no file was written. Check the UPN and whether auditing is on: Get-AdminAuditLogConfig | Format-List UnifiedAuditLogIngestionEnabled'
    return
}

# ---------- Step 5: Give policies their type ----------
# Policies: the type if any record of the same policy had it, otherwise a number without a name.
# These two names come from Microsoft, not from the tenant, so the type can be derived from them.
$knownNames = @{ 'Default Policy' = 'ConditionalAccessPolicy'; 'Known Networks List' = 'NamedNetworkPolicy' }
$number = 0
foreach ($policy in $policies.Values | Sort-Object { $_.Count } -Descending) {
    if (-not $policy.Type -and $knownNames.ContainsKey($policy.Name)) { $policy.Type = $knownNames[$policy.Name] }
    if ($policy.Type) { continue }
    if (-not $number) { Write-Host "`nPolicies without a type in the log (the names are only shown here, not written to the file):" }
    $number++
    $policy.Type = "Unknown policy $number"
    Write-Host "  $($policy.Type): $($policy.Name), $($policy.Count) x"
}
# Policies of the same type end up in one line. Not with Group-Object: Windows PowerShell 5.1 fails as soon as one line has no policy
$lines = @{}
foreach ($row in $counts.Values) {
    if ($row.PolicyType) { $row.PolicyType = $policies[$row.PolicyType].Type }
    $key = $row.Month, $row.Workload, $row.RecordType, $row.Operation, $row.PolicyType -join '|'
    if ($lines.ContainsKey($key)) { $lines[$key].Count += $row.Count } else { $lines[$key] = $row }
}
$rows = @($lines.Values)

# ---------- Step 6: Write the CSV file ----------
# The name shows the period, and whether something is missing
$name = 'admin-activity_{0:yyyy-MM-dd}_{1:yyyy-MM-dd}_{2:HHmmss}' -f $start, $end, (Get-Date)
if ($missing) {
    $name += '_INCOMPLETE'
    Write-Warning "The counts are too low, these periods are missing or incomplete: $($missing -join '; ')"
}
$path = Join-Path $folder "$name.csv"
# Excel would run text that starts with = + - or @ as a formula, also after spaces, tabs or line breaks.
# A ' in front makes it plain text. The page removes it again. The function is the same in every script that writes a CSV file
function Protect-FormulaCell($Value) { if ("$Value" -match '^\s*[=+\-@]') { "'$Value" } else { $Value } }
foreach ($row in $rows) { foreach ($column in 'Workload', 'RecordType', 'Operation', 'PolicyType') { $row.$column = Protect-FormulaCell $row.$column } }
# The separator follows the regional settings, so that Excel opens the file in columns
$rows | Sort-Object Month, Workload, @{ Expression = 'Count'; Descending = $true }, Operation, PolicyType |
    Export-Csv -LiteralPath $path -NoTypeInformation -UseCulture -Encoding UTF8
if ($Days -gt 180) { Write-Host 'Records older than 180 days only exist with Audit (Premium) or a retention policy. An empty month does not prove that nothing was done.' }
Write-Host "`n$($seen.Count) records read, $(($rows | Measure-Object Count -Sum).Sum) actions in $(@($rows).Count) lines: $path"
