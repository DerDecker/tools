#Requires -Version 5.1

<#
.SYNOPSIS
    Reports how sensitivity labels are used, from Data explorer and Activity explorer in Microsoft Purview, as an HTML file.
.DESCRIPTION
    Runs on your computer, only reads and changes nothing in the tenant. The report has three parts:
    - How many items carry each label today, in Exchange, SharePoint, OneDrive and Teams (Data explorer).
    - What changed since the last report of an earlier month. For this the script writes a small JSON file with the
      numbers next to the report. Use the same folder every month.
    - Label activity of the last 29 days: what happened, how the labels were applied, and which labels were
      downgraded (Activity explorer, which keeps 30 days).

    The report works without the internet. The list of downgrades contains users and file paths. Use -SkipActivity
    for a report without them.

    Permissions:
    - For the numbers: Data Explorer List Viewer (older name: Content Explorer List Viewer), a role group in the
      Purview portal under Settings > Roles and scopes > Role groups. No admin role includes it.
    - For the list of labels and the activity: Security Reader in Microsoft Entra. Without the permission for the
      activity, the report is written without that part.
    The script checks this right after the sign-in and shows what is missing. -CheckPermissions does only that.

    If the module ExchangeOnlineManagement is missing or too old, the script offers to install it for your user.
    Do not use PowerShell ISE, the sign-in fails there.

    Data explorer does not check label names: a name it does not know has 0 items, without an error. If the name of
    a label has no items, the script therefore also tries its GUID, parent/sublabel and display name.
.PARAMETER UserPrincipalName
    The account to sign in with. Without it, the sign-in window asks.
.PARAMETER LabelName
    Only these labels, written as Data explorer knows them. The list of labels is then not read from the tenant.
.PARAMETER SkipActivity
    Leaves out the activity, and with it all users and file paths.
.PARAMETER CheckPermissions
    Only checks whether the account has the permissions and writes no report.
.PARAMETER OutputFolder
    Folder for the report and the numbers for the next comparison. Default is the current folder.
.EXAMPLE
    .\Get-LabelUsageReport.ps1 -OutputFolder C:\LabelReport
.EXAMPLE
    .\Get-LabelUsageReport.ps1 -SkipActivity
.EXAMPLE
    .\Get-LabelUsageReport.ps1 -CheckPermissions
.NOTES
    What the script does, in this order. The same steps are marked in the code:
      1. Load the module ExchangeOnlineManagement, after a question install it.
      2. Sign in to Security & Compliance PowerShell and check the permissions. With -CheckPermissions, the script ends here.
      3. Read the labels and count the items for each label and location.
      4. Read the label activity of the last 29 days. With -SkipActivity, this step is left out.
      5. Sign out, also after an error.
      6. Check the numbers and get the ones of an earlier month.
      7. Write the report and the numbers for the next comparison.
.LINK
    https://tools.derdecker.at/label-usage
#>
[CmdletBinding()]
param(
    [string]$UserPrincipalName,
    [string[]]$LabelName,
    [switch]$SkipActivity,
    [switch]$CheckPermissions,
    [string]$OutputFolder = '.'
)
# Every error stops the script, unless it is handled below
$ErrorActionPreference = 'Stop'
if ($Host.Name -like '*ISE*') { throw 'The sign-in fails in PowerShell ISE. Run the script in a normal PowerShell window.' }
# Full path, because .NET does not know the current folder of PowerShell. Stops here if the folder does not exist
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
Import-NeededModule ExchangeOnlineManagement 3.10.0

# ---------- Settings ----------
# Name in the report and name for the query. The order is also the order of the columns
$workloads = [ordered]@{ Exchange = 'EXO'; SharePoint = 'SPO'; OneDrive = 'ODB'; Teams = 'Teams' }
# The connections this script opens. Only these are closed at the end, not others in the same window
$connections = [System.Collections.Generic.List[string]]::new()
$connectedAt = $null   # time of the last sign-in, to renew it in time
$failedInRow = 0       # queries that failed one after the other
$account = $UserPrincipalName
$tenantId = ''         # ID of the tenant, known after the sign-in

# ---------- Helper: sign in ----------
# Signs in and remembers the new connection, the account and the tenant
function Connect-Purview {
    $before = @(Get-ConnectionInformation | ForEach-Object { [string]$_.ConnectionId })
    $signIn = @{ WarningAction = 'SilentlyContinue' }
    if ($account) { $signIn.UserPrincipalName = $account }
    try { $null = Connect-IPPSSession @signIn }
    catch { throw "The sign-in failed: $($_.Exception.Message) Open a new PowerShell window and run only this script. Other modules in the same window, for example Microsoft.Graph, can get in the way." }
    foreach ($item in Get-ConnectionInformation) {
        if ([string]$item.ConnectionId -notin $before) {
            $connections.Add([string]$item.ConnectionId)
            if ($item.UserPrincipalName) { $script:account = [string]$item.UserPrincipalName }
            if ($item.TenantID) { $script:tenantId = [string]$item.TenantID }
        }
    }
    $script:connectedAt = Get-Date
}

# The token of the session expires after about an hour
function Update-Connection { if (((Get-Date) - $script:connectedAt).TotalMinutes -gt 45) { Connect-Purview } }

# ---------- Helpers: labels, permissions and numbers from Data explorer ----------
# Number of items for one tag name. $null means it could not be read, which is not the same as 0.
function Get-ItemCount([string]$TagName, [string]$Workload) {
    $query = @{ TagType = 'Sensitivity'; TagName = $TagName; PageSize = 1; ErrorAction = 'Stop'; WarningAction = 'SilentlyContinue' }
    if ($Workload) { $query.Workload = $Workload }
    if ($script:failedInRow -ge 3) { return $null }     # something general is wrong, more tries only cost time
    Update-Connection
    for ($try = 1; $try -le 3; $try++) {
        try {
            $answer = @(Export-ContentExplorerData @query)
            $script:failedInRow = 0
            # The first object has the statistics, the records follow after it. No object at all: no items
            if (-not $answer -or $null -eq $answer[0]) { return [long]0 }
            if ($null -eq $answer[0].TotalCount) { throw 'The answer has no TotalCount.' }
            return [long]$answer[0].TotalCount
        } catch {
            $message = $_.Exception.Message
            if ($try -lt 3) { Start-Sleep -Seconds (5 * $try) }
        }
    }
    $script:failedInRow++
    Write-Warning "$TagName $Workload could not be read: $message"
    return $null
}

# The labels of the tenant, in the order of the portal, with all names Data explorer could know them by
function Get-LabelList {
    # With -LabelName, only the names that were entered
    if ($LabelName) {
        return $LabelName | Select-Object -Unique | ForEach-Object {
            [pscustomobject]@{ Id = $_; Name = $_; Parent = ''; IsParent = $false; Disabled = $false; TagNames = @($_) }
        }
    }
    $all = @(Get-Label | Where-Object { $_ } | Sort-Object { [int]$_.Priority })
    $byId = @{}
    foreach ($label in $all) { $byId[[string]$label.Guid] = $label }
    # Parents first, each followed by its sublabels, in the order of the portal
    $top = @($all | Where-Object { -not $byId.ContainsKey("$($_.ParentId)") })
    foreach ($first in $top) {
        $children = @($all | Where-Object { "$($_.ParentId)" -eq [string]$first.Guid })
        foreach ($label in @($first) + $children) {
            $parent = if ($label -ne $first) { [string]$first.DisplayName } else { '' }
            $names = @([string]$label.Name, [string]$label.Guid)
            if ($parent) { $names += "$parent/$($label.DisplayName)" }
            $names += [string]$label.DisplayName
            # A name that also belongs to another label would return the items of that one
            $others = @($all | Where-Object { [string]$_.Guid -ne [string]$label.Guid } | ForEach-Object { [string]$_.Name; [string]$_.DisplayName })
            [pscustomobject]@{
                Id = [string]$label.Guid; Name = [string]$label.DisplayName; Parent = $parent
                IsParent = [bool]($children.Count -and -not $parent); Disabled = "$($label.Disabled)" -eq 'True'
                TagNames = @($names | Where-Object { $_ -and $_ -notin $others } | Select-Object -Unique)
            }
        }
    }
}

# Purview only offers the commands an account may use. A small query then shows whether the command really answers.
# Returns OK, Missing or Failed. An answer without items or events is OK, it says nothing about the permission.
function Test-Permission([string]$Purpose, [string]$Command, [string]$Needed, [scriptblock]$Query) {
    $state = 'OK'; $color = 'Green'; $detail = ''
    if (-not (Get-Command $Command -ErrorAction SilentlyContinue)) {
        $state = 'Missing'; $color = 'Red'; $detail = "assign $Needed"
    } else {
        try { $null = & $Query }
        catch { $state = 'Failed'; $color = 'Yellow'; $detail = "$($_.Exception.Message.TrimEnd('. ')). If this stays, check $Needed" }
    }
    Write-Host ('  {0,-8}{1}{2}' -f $state, $Purpose, $(if ($detail) { ": $detail" })) -ForegroundColor $color
    $state
}

# The four numbers of one label: Exchange, SharePoint, OneDrive, Teams
function Get-Counts($Label) {
    $counts = @(foreach ($workload in $workloads.Values) { Get-ItemCount $Label.TagNames[0] $workload })
    if (($counts | Measure-Object -Sum).Sum -or $counts -contains $null) { return $counts }
    # 0 can mean that Data explorer knows the label under another name
    foreach ($other in $Label.TagNames | Select-Object -Skip 1) {
        if (Get-ItemCount $other) {
            Write-Verbose "$($Label.Name) was found as $other"
            return @(foreach ($workload in $workloads.Values) { Get-ItemCount $other $workload })
        }
    }
    return $counts
}

# ---------- Helpers: label activity from Activity explorer ----------
# All label events of the period. Activity explorer has no more than 30 days
function Get-LabelEvents([datetime]$Start, [datetime]$End) {
    $seen = [System.Collections.Generic.HashSet[string]]::new()
    # Several short periods instead of one long one, as Microsoft recommends
    for ($from = $Start; $from -lt $End; $from = $to) {
        $to = $from.AddDays(5)
        if ($to -gt $End) { $to = $End }
        Write-Progress -Activity 'Reading Activity explorer' -Status ('{0:yyyy-MM-dd} to {1:yyyy-MM-dd}' -f $from, $to)
        for ($try = 1; ; $try++) {
            Update-Connection
            try {
                $query = @{
                    StartTime = $from; EndTime = $to; OutputFormat = 'Json'; PageSize = 5000; ErrorAction = 'Stop'
                    Filter1 = @('Activity', 'LabelApplied', 'LabelChanged', 'LabelRemoved')
                }
                $part = [System.Collections.Generic.List[object]]::new()
                while ($true) {
                    $answer = Export-ActivityExplorerData @query
                    if ($null -eq $answer) { throw 'Activity explorer returned nothing.' }
                    if ($answer.ResultData) {
                        # Windows PowerShell 5.1 returns the list as one object, foreach takes it apart
                        $list = $answer.ResultData | ConvertFrom-Json
                        foreach ($item in $list) { $part.Add($item) }
                    }
                    if ("$($answer.LastPage)" -eq 'True') { break }
                    if (-not $answer.WaterMark -or $answer.WaterMark -eq $query.PageCookie) { throw 'Activity explorer did not return the next page.' }
                    $query.PageCookie = $answer.WaterMark
                }
                break
            } catch {
                if ($try -ge 3) { throw }
                Start-Sleep -Seconds (5 * $try)
            }
        }
        # An event at the border of two periods is in both
        foreach ($item in $part) { if (-not $item.RecordIdentity -or $seen.Add([string]$item.RecordIdentity)) { $item } }
    }
}

# Turns the events into the numbers and the list of the report
function Get-ActivitySummary($Events, $Labels, [datetime]$Start, [datetime]$End) {
    $names = @{}
    foreach ($label in $Labels) { $names[$label.Id] = if ($label.Parent) { "$($label.Parent) / $($label.Name)" } else { $label.Name } }
    # Activity explorer has the GUID of a label. Deleted labels are not in the list, their GUID stays
    $nameOf = { param($id) if ($id -and $names.ContainsKey([string]$id)) { $names[[string]$id] } else { [string]$id } }
    # Three counters: what happened, how the label was applied, which label was set
    $types = @{}; $how = @{}; $byLabel = @{}
    $downgrades = [System.Collections.Generic.List[object]]::new()
    foreach ($item in $Events) {
        # Activity explorer writes None if it does not say more. In a report, that would read like "nothing happened"
        $type = if ($item.LabelEventType -eq 'None') { 'Not specified' } elseif ($item.LabelEventType) { [string]$item.LabelEventType } else { [string]$item.Activity }
        $types[$type]++
        $how[$(if ($item.HowApplied -and $item.HowApplied -ne 'None') { [string]$item.HowApplied } else { 'Not specified' })]++
        if ($item.Activity -ne 'LabelRemoved' -and $item.SensitivityLabel) { $byLabel[(& $nameOf $item.SensitivityLabel)]++ }
        if ($type -like '*Downgrade*') {
            # PowerShell 7 makes a date out of it, Windows PowerShell 5.1 leaves the text
            $time = if ($item.Happened -is [datetime]) { $item.Happened.ToString('yyyy-MM-dd HH:mm', [cultureinfo]::InvariantCulture) } else { "$($item.Happened)" -replace '^(\d{4}-\d\d-\d\d)T(\d\d:\d\d).*$', '$1 $2' }
            $downgrades.Add([pscustomobject]@{
                time = $time; user = [string]$item.User; workload = [string]$item.Workload; file = [string]$item.FilePath
                from = & $nameOf $item.OldSensitivityLabel; to = & $nameOf $item.SensitivityLabel
            })
        }
    }
    # From a counter to a sorted list, the largest number first
    $list = { param($table) , @($table.GetEnumerator() | Sort-Object @{ Expression = 'Value'; Descending = $true }, Name | ForEach-Object { [pscustomobject]@{ name = $_.Key; count = $_.Value } }) }
    [ordered]@{
        from = $Start.ToString('yyyy-MM-dd', [cultureinfo]::InvariantCulture); to = $End.ToString('yyyy-MM-dd', [cultureinfo]::InvariantCulture)
        types = & $list $types; how = & $list $how; labels = & $list $byLabel
        downgrades = @($downgrades | Sort-Object time -Descending)
    }
}

# ---------- Helper: numbers of an earlier month ----------
# Whether the numbers of an earlier run are from the same tenant. The tenant ID decides. Files of older
# versions of this script do not have it. For them, a label with the same ID must be in both runs. The default
# labels of Microsoft (defa4170-...) have the same ID in many tenants, they only count with the same domain.
function Test-SameTenant($Old, $Current) {
    if ($Old.tenantId -and $Current.tenantId) { return $Old.tenantId -eq $Current.tenantId }
    $ids = @($Current.rows | ForEach-Object { "$($_.id)" })
    $shared = @($Old.rows | ForEach-Object { "$($_.id)" } | Where-Object { $_ -and $_ -in $ids })
    if ($shared -notlike 'defa4170-*') { return $true }
    return [bool]$shared -and $Old.tenant -eq $Current.tenant
}

# The newest numbers of the same tenant from an earlier month
function Get-Previous($Current) {
    $month = (Get-Date).ToString('yyyy-MM', [cultureinfo]::InvariantCulture)
    foreach ($file in Get-ChildItem -LiteralPath $folder -Filter 'label-usage_*.json' | Sort-Object Name -Descending) {
        if ($file.Name -notmatch '^label-usage_(\d{4}-\d\d)' -or $Matches[1] -ge $month) { continue }
        try { $old = [System.IO.File]::ReadAllText($file.FullName) | ConvertFrom-Json }
        catch { Write-Warning "$($file.Name) cannot be read and is not used for the comparison."; continue }
        if (Test-SameTenant $old $Current) { return $old }
    }
}

# ---------- Step 2: Sign in and check the permissions ----------
$activity = $null      # stays empty if the activity is not read, $activityNote then has the reason
$activityNote = if ($SkipActivity) { 'Left out with -SkipActivity.' } else { '' }
try {
    Connect-Purview
    Write-Host 'Permissions:'
    $canLabels = if ($LabelName) { 'OK' } else {
        Test-Permission 'List of labels' 'Get-Label' 'Security Reader in Microsoft Entra.' { Get-Label -ErrorAction Stop }
    }
    $canCount = Test-Permission 'Items per label (Data explorer)' 'Export-ContentExplorerData' 'the Purview role group Data Explorer List Viewer (older name: Content Explorer List Viewer).' {
        # The name does not matter, an unknown label has 0 items
        $tag = if ($LabelName) { $LabelName[0] } else { 'Public' }
        Export-ContentExplorerData -TagType Sensitivity -TagName $tag -Workload EXO -PageSize 1 -ErrorAction Stop -WarningAction SilentlyContinue
    }
    $canActivity = if ($SkipActivity) { 'OK' } else {
        Test-Permission 'Label activity (Activity explorer)' 'Export-ActivityExplorerData' 'Security Reader in Microsoft Entra.' {
            $now = (Get-Date).ToUniversalTime()
            Export-ActivityExplorerData -StartTime $now.AddDays(-1) -EndTime $now.AddHours(-1) -OutputFormat Json -PageSize 1 -ErrorAction Stop
        }
    }
    if ('Missing' -in $canLabels, $canCount, $canActivity) { Write-Host 'After you assign something, it can take a while. Then run the script again, it signs in again.' }
    if ($CheckPermissions) { return }
    if ('Missing' -in $canLabels, $canCount) {
        throw "Permissions are missing, see the list above. No report was written.$(if ($canLabels -eq 'Missing') { ' Without the list of labels, you can enter them with -LabelName.' })"
    }
    # ---------- Step 3: Read the labels and count the items ----------
    # PageSize is 1, because only the total is needed and not the list of items.
    $labels = @(Get-LabelList)
    if (-not $labels) { throw 'No sensitivity labels found in this tenant.' }

    $number = 0
    $rows = @(foreach ($label in $labels) {
        $title = if ($label.Parent) { "$($label.Parent) / $($label.Name)" } else { $label.Name }
        $number++
        Write-Progress -Activity 'Reading Data explorer' -Status "$title ($number of $($labels.Count))" -PercentComplete (100 * ($number - 1) / $labels.Count)
        $counts = @(Get-Counts $label)
        # The sum of what could be read. Without any number it stays empty, so that the report does not show 0
        $total = if (@($counts | Where-Object { $null -ne $_ })) { [long]($counts | Measure-Object -Sum).Sum } else { $null }
        Write-Host ("{0}: {1}" -f $title, $(if ($null -eq $total) { 'could not be read' } else { $total }))
        [pscustomobject]@{
            id = $label.Id; name = $label.Name; parent = $label.Parent; isParent = $label.IsParent; disabled = $label.Disabled
            total = $total; counts = $counts
        }
    })
    Write-Progress -Activity 'Reading Data explorer' -Completed

    $items = ($rows | Measure-Object total -Sum).Sum
    if (-not $items) {
        if (@($rows | Where-Object { $null -eq $_.total })) { throw 'Data explorer could not be read, no report was written. See the warnings above.' }
        throw 'Data explorer returned 0 items for every label, no report was written. Compare with the portal: if it shows items there, the names of the labels do not match. Try one label with -LabelName.'
    }

    # ---------- Step 4: Read the label activity ----------
    # The numbers are the main part, so a problem with the activity does not stop the report
    if (-not $SkipActivity) {
        if ($canActivity -eq 'Missing') {
            $activityNote = 'Not available: the account has no access to Activity explorer. Security Reader is enough.'
        } else {
            try {
                # 29 days, to stay within the 30 days that Activity explorer keeps
                $end = (Get-Date).ToUniversalTime().AddHours(-1)
                $start = $end.AddDays(-29)
                $events = @(Get-LabelEvents $start $end)
                $activity = Get-ActivitySummary $events $labels $start $end
                Write-Host "$($events.Count) label events in the last 29 days, $($activity.downgrades.Count) downgrades"
            } catch { $activityNote = "Could not be read: $($_.Exception.Message)" }
        }
        if ($activityNote) { Write-Warning "Label activity: $activityNote" }
    }
} finally {
    # ---------- Step 5: Sign out ----------
    Write-Progress -Activity 'Reading Activity explorer' -Completed
    foreach ($id in $connections) { Disconnect-ExchangeOnline -ConnectionId $id -Confirm:$false }
}

# ---------- Step 6: Check the numbers and get the ones of an earlier month ----------
# It is not documented whether the number of a parent label includes its sublabels. This would be a sign of it
foreach ($parent in $rows | Where-Object { $_.isParent -and $_.total }) {
    $sum = ($rows | Where-Object { $_.parent -eq $parent.name } | Measure-Object total -Sum).Sum
    if ($sum -eq $parent.total) { Write-Warning "$($parent.name) has exactly as many items as its sublabels together. If the portal shows less for it, the items are counted twice in the total." }
}
# Gaps are empty and not 0. With a gap, the file name and the report say that it is incomplete
$incomplete = [bool]@($rows | Where-Object { $_.counts -contains $null })

# The numbers of today. They go into the report and into the JSON file for the next comparison
$snapshot = [ordered]@{
    created = (Get-Date).ToString('yyyy-MM-dd HH:mm', [cultureinfo]::InvariantCulture)
    tenant = "$account".Split('@')[-1]     # only for the title of the report, the ID identifies the tenant
    tenantId = $tenantId
    workloads = @($workloads.Keys)
    rows = $rows
}
$previous = if (-not $LabelName) { Get-Previous $snapshot }
# Windows PowerShell 5.1 would write a missing result as {} into the report, and the page could not show it
if (-not $previous) { $previous = $null }
$data = [ordered]@{ current = $snapshot; previous = $previous; activity = $activity; activityNote = $activityNote }
# "<" must not be in the data, a label name could otherwise end the script block of the page
$json = (ConvertTo-Json -InputObject $data -Depth 8 -Compress).Replace('<', '\u003c')

# ---------- Step 7: Write the report ----------
# The report is one HTML page. Its style and its small program are in the text below, the program builds the
# tables in the browser from the data that is inserted at DATA. It loads nothing from the internet.
$page = @'
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="utf-8">
<meta name="viewport" content="width=device-width, initial-scale=1">
<title>Sensitivity label usage</title>
<style>
:root { color-scheme: light dark; --bg: #f6f6f5; --card: #fff; --ink: #191919; --soft: #666; --line: #e3e3e1;
  --c0: #257de0; --c1: #f47230; --c2: #00b894; --c3: #f2a600; --bad: #b32425; }
@media (prefers-color-scheme: dark) { :root { --bg: #101010; --card: #191919; --ink: #efefef; --soft: #9c9c9c; --line: #333;
  --c0: #338ced; --c1: #e76624; --c2: #00a888; --c3: #d28e05; --bad: #eb6263; } }
* { box-sizing: border-box; }
body { margin: 0; padding: 32px 16px; background: var(--bg); color: var(--ink); font: 15px/1.5 "Segoe UI", system-ui, sans-serif; }
main { max-width: 1120px; margin: auto; }
h1 { margin: 0; font-size: 28px; line-height: 1.2; }
p { margin: 6px 0 0; color: var(--soft); }
.tiles { display: flex; flex-wrap: wrap; gap: 12px; margin: 24px 0; }
.tile { flex: 1 1 160px; padding: 14px 16px; background: var(--card); border: 1px solid var(--line); border-radius: 8px; }
.tile span { color: var(--soft); }
.tile b { display: block; font-size: 28px; font-weight: 600; line-height: 1.3; }
.tools { display: flex; flex-wrap: wrap; align-items: center; gap: 8px 20px; margin-bottom: 10px; }
button, select { padding: 5px 10px; font: inherit; color: inherit; background: var(--card); border: 1px solid var(--line); border-radius: 6px; cursor: pointer; }
.scroll { overflow-x: auto; background: var(--card); border: 1px solid var(--line); border-radius: 8px; }
table { width: 100%; min-width: 860px; border-collapse: collapse; font-variant-numeric: tabular-nums; }
th, td { padding: 8px 12px; text-align: right; border-bottom: 1px solid var(--line); white-space: nowrap; }
tbody tr:last-child > * { border-bottom: 0; }
thead th { color: var(--soft); font-weight: 600; }
th:first-child { text-align: left; font-weight: 600; white-space: normal; min-width: 200px; }
.sub th { padding-left: 32px; font-weight: 400; }
.tag { margin-left: 8px; color: var(--soft); font-size: 13px; font-weight: 400; }
.key { display: inline-block; width: 10px; height: 10px; margin-right: 6px; border-radius: 2px; }
.barcell { width: 34%; }
.bar { display: flex; gap: 2px; height: 16px; }
.bar i { min-width: 2px; }
.bar i:last-child { border-radius: 0 4px 4px 0; }
.diff { display: block; color: var(--soft); font-size: 13px; line-height: 1.2; }
h2 { margin: 36px 0 0; font-size: 20px; }
.lists { display: grid; grid-template-columns: repeat(auto-fit, minmax(min(100%, 300px), 1fr)); gap: 12px; margin-top: 12px; }
.lists table, .wide table { min-width: 0; }
.lists td, .wide td { white-space: normal; overflow-wrap: anywhere; }
.wide { margin-top: 12px; max-height: 70vh; }
.wide table { min-width: 860px; }
.wide th, .wide td { min-width: 110px; text-align: left; font-weight: 400; }
.wide thead th { position: sticky; top: 0; background: var(--card); font-weight: 600; }
.zero { color: var(--soft); }
.gap { color: var(--bad); }
.problem { margin: 16px 0; padding: 14px 16px; background: var(--card); border: 2px solid var(--bad); border-radius: 8px; }
ul { margin: 20px 0 0; padding-left: 20px; color: var(--soft); }
@media print { .wide { max-height: none; } .tools { display: none; } body { padding: 0; } * { print-color-adjust: exact; -webkit-print-color-adjust: exact; } }
</style>
</head>
<body>
<main>
<h1>Sensitivity label usage</h1>
<noscript><p class="problem">This report needs JavaScript to show its numbers.</p></noscript>
<div class="problem" id="problem" hidden><b>Something went wrong, this report is incomplete.</b>
<p>Please <a href="https://tools.derdecker.at/feedback?tool=label-usage">report it</a> and mention your PowerShell version and this message: <code id="problemtext"></code></p></div>
<p id="meta"></p>
<div class="tiles" id="tiles"></div>
<div class="tools">
  <label>Sort by <select id="sort"><option value="order">label order</option><option value="count">number of items</option></select></label>
  <label><input type="checkbox" id="hide"> Hide labels without items</label>
  <button type="button" id="csv">Download CSV</button>
</div>
<div class="scroll"><table><thead><tr id="head"></tr></thead><tbody id="body"></tbody></table></div>
<ul>
  <li>Snapshot from Data explorer in Microsoft Purview. New numbers can take up to 7 days there, for files in SharePoint up to 14 days.</li>
  <li>According to Microsoft, files in SharePoint and OneDrive with an encrypting label do not show up in Data explorer. Their real number can be higher.</li>
  <li>Files in SharePoint and OneDrive are only counted if sensitivity labels are enabled for them in the tenant.</li>
  <li>Data explorer does not list labels without items, this report shows them with 0. A 0 can also mean that Data explorer did not recognise the label.</li>
  <li>Entries that Data explorer shows with a GUID instead of a name are not in this report. They are deleted labels or, more likely, labels of other tenants, for example on files and e-mails you received.</li>
</ul>
<h2 id="acthead">Label activity</h2>
<p id="actnote"></p>
<div class="lists" id="lists"></div>
<div id="down" hidden>
<h2>Downgrades</h2>
<p>This list contains users and file paths. Think about who gets the report.</p>
<div class="scroll wide"><table><thead><tr><th>Time (UTC)</th><th>User</th><th>Location</th><th>File</th><th>From</th><th>To</th></tr></thead><tbody id="downbody"></tbody></table></div>
</div>
</main>
<script>
// Any error in the program below shows the box at the top, so the report never just stays empty
addEventListener('error', e => {
  document.getElementById('problem').hidden = false;
  document.getElementById('problemtext').textContent = e.message;
});
</script>
<script>
const all = /*DATA*/null, data = all.current, previous = all.previous;
// Small helpers: find an element, format a number, create an element. textContent keeps label names from being read as HTML
const $ = id => document.getElementById(id);
const fmt = n => n === null ? 'not read' : n.toLocaleString('en-US');
const el = (tag, text, cls) => { const e = document.createElement(tag); if (text !== undefined) e.textContent = text; if (cls) e.className = cls; return e; };
const sum = list => list.reduce((a, b) => a + (b || 0), 0);
const rows = data.rows;
// Compared by GUID, because sublabels of different parents can have the same name
const before = new Map(previous ? previous.rows.map(r => [r.id, r]) : []);
const signed = n => (n > 0 ? '+' : n < 0 ? '\u2212' : '\u00b1') + Math.abs(n).toLocaleString('en-US');
const used = rows.filter(r => r.total > 0).length, unread = rows.filter(r => r.counts.includes(null)).length;
const max = Math.max(1, ...rows.map(r => sum(r.counts)));

$('meta').textContent = (data.tenant ? data.tenant + ', ' : '') + data.created + '. ' + (previous ? 'The small numbers show the change since ' + previous.created.slice(0, 10) + '.'
  : 'No numbers from an earlier month to compare with yet.');
// The tiles at the top
const tile = (label, value) => { const t = el('div', undefined, 'tile'); t.append(el('span', label), el('b', value)); $('tiles').append(t); };
tile('Items with a label', fmt(sum(rows.map(r => r.total))));
tile('Labels in use', used + ' of ' + rows.length);
tile('Labels without items', String(rows.filter(r => r.total === 0).length));
if (unread) tile('Labels not read completely', String(unread));

// The head of the table, the colored squares are the legend of the bars
const key = i => { const k = el('span', undefined, 'key'); k.style.background = 'var(--c' + i + ')'; return k; };
$('head').append(el('th', 'Label'), el('th', '', 'barcell'), el('th', 'Total'));
data.workloads.forEach((w, i) => { const th = el('th'); th.append(key(i), w); $('head').append(th); });

// Fills the table, again after every change of the sorting or the check box
function draw() {
  let list = rows.slice();
  const byCount = $('sort').value === 'count';
  if (byCount) list.sort((a, b) => (b.total ?? -1) - (a.total ?? -1));
  if ($('hide').checked) list = list.filter(r => r.total !== 0);
  $('body').replaceChildren(...list.map(r => {
    const tr = el('tr', undefined, r.parent && !byCount ? 'sub' : '');
    // Sorted by number or with a hidden parent, a sublabel needs the name of its parent
    const full = r.parent && (byCount || !list.some(p => p.isParent && p.name === r.parent));
    const th = el('th', full ? r.parent + ' / ' + r.name : r.name);
    th.scope = 'row';
    if (r.disabled) th.append(el('span', 'disabled', 'tag'));
    const cell = el('td', undefined, 'barcell'), bar = el('div', undefined, 'bar');
    r.counts.forEach((n, i) => {
      if (!n) return;
      const part = el('i');
      part.style.cssText = 'width:' + (100 * n / max) + '%;background:var(--c' + i + ')';
      part.title = data.workloads[i] + ': ' + fmt(n);
      bar.append(part);
    });
    cell.append(bar);
    const old = before.get(r.id);
    if (previous && !old) th.append(el('span', 'new', 'tag'));
    const num = (n, o) => {
      const td = el('td', fmt(n), n === null ? 'gap' : n ? '' : 'zero');
      if (old && n !== null && n !== o) td.append(el('span', signed(n - o), 'diff'));
      return td;
    };
    // With a gap, the total is only the sum of what could be read and cannot be compared
    tr.append(th, cell, num(r.total, r.counts.includes(null) ? r.total : old?.total), ...r.counts.map((n, i) => num(n, old?.counts[i])));
    return tr;
  }));
}
$('sort').onchange = $('hide').onchange = draw;
$('csv').onclick = () => {
  // A leading =, +, - or @ would be a formula in Excel
  const quote = v => '"' + String(v ?? '').replace(/^[=+\-@]/, "'$&").replace(/"/g, '""') + '"';
  const lines = [['Parent', 'Label', 'Total', ...data.workloads, ...(previous ? ['Total ' + previous.created.slice(0, 10)] : [])],
    ...rows.map(r => [r.parent, r.name, r.total, ...r.counts, ...(previous ? [before.get(r.id)?.total] : [])])];
  const a = el('a');
  a.href = URL.createObjectURL(new Blob(['\ufeff' + lines.map(l => l.map(quote).join(';')).join('\r\n')], { type: 'text/csv' }));
  a.download = 'label-usage.csv';
  a.click();
};
draw();

// The second half of the report: label activity and downgrades
const act = all.activity;
if (act) {
  const events = sum(act.types.map(t => t.count));
  $('acthead').textContent = 'Label activity, last 29 days';
  $('actnote').textContent = act.from + ' to ' + act.to + ': ' + fmt(events) + ' events in Activity explorer where a label was applied, changed or removed.';
  if (events) for (const [title, list] of [['What happened', act.types], ['How applied', act.how], ['Label that was set', act.labels]]) {
    const box = el('div', undefined, 'scroll'), table = el('table'), head = el('tr'), body = el('tbody'), thead = el('thead');
    head.append(el('th', title), el('th', 'Events'));
    thead.append(head);
    body.append(...list.map(x => { const tr = el('tr'); tr.append(el('td', x.name), el('td', fmt(x.count))); tr.firstChild.style.textAlign = 'left'; return tr; }));
    table.append(thead, body); box.append(table); $('lists').append(box);
  }
  $('down').hidden = !act.downgrades.length;
  $('downbody').append(...act.downgrades.map(d => { const tr = el('tr'); tr.append(...[d.time, d.user, d.workload, d.file, d.from, d.to].map(v => el('td', v))); return tr; }));
} else $('actnote').textContent = all.activityNote;
</script>
</body>
</html>
'@
$name = 'label-usage_{0:yyyy-MM-dd_HHmmss}' -f (Get-Date)
$utf8 = [System.Text.UTF8Encoding]::new($false)
if ($incomplete) {
    Write-Warning 'Not everything could be read. The report marks the gaps, its totals are too low. The numbers are not kept for the next comparison.'
} elseif (-not $LabelName) {
    # Only complete numbers of all labels are useful for the next comparison
    [System.IO.File]::WriteAllText((Join-Path $folder "$name.json"), (ConvertTo-Json -InputObject $snapshot -Depth 5), $utf8)
}
$path = Join-Path $folder "$name$(if ($incomplete) { '_INCOMPLETE' }).html"
[System.IO.File]::WriteAllText($path, $page.Replace('/*DATA*/null', $json), $utf8)
Write-Host "`n$items items with a label, $($rows.Count) labels: $path"
