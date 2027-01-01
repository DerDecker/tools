#Requires -Version 5.1

<#
.SYNOPSIS
    Exports who has which Microsoft Entra roles to a CSV file, for the report on https://tools.derdecker.at/roles/assignments.
.DESCRIPTION
    Reads role assignments, the groups that have roles and their members and owners, active and eligible.
    Only reads, changes nothing in the tenant and uses Microsoft Graph v1.0 only. The files are only written
    to your computer. Without Microsoft Entra ID P2 there is no PIM, then only active assignments are exported.
    Global Reader is enough to read, but an admin may have to consent to the permissions first.
    If the module Microsoft.Graph.Authentication is missing or too old, the script offers to install it for your user.
.PARAMETER Pseudonymize
    Writes a second CSV without names and IDs: users, groups, service principals, custom roles and scopes are
    replaced, for example by "User 017". The numbers are random in every run. Look them up in the first CSV,
    which contains both and stays with you.
    Without this parameter, the script asks. Use -Pseudonymize:$false to say no without being asked.
.PARAMETER IncludeLastSignIn
    Adds the date of the last successful sign-in of users with a role, and whether their account is enabled.
    Needs two more permissions (AuditLog.Read.All, User.Read.All). The last sign-in also needs at least
    Microsoft Entra ID P1.
.PARAMETER OutputFolder
    Folder for the CSV files. Default is the current folder.
.PARAMETER TenantId
    Tenant to sign in to. Optional.
.EXAMPLE
    .\Get-EntraRoleAssignments.ps1
    Asks whether to pseudonymize the data, then signs in and writes the files.
.EXAMPLE
    .\Get-EntraRoleAssignments.ps1 -Pseudonymize -IncludeLastSignIn
.NOTES
    What the script does, in this order. The same steps are marked in the code:
      1. Load the module Microsoft.Graph.Authentication, after a question install it.
      2. Ask whether to pseudonymize the data, unless the parameter is set.
      3. Sign in to Microsoft Graph with read permissions.
      4. Read the role assignments, active and eligible.
      5. Read the members and owners of the groups that have roles, also nested groups.
      6. Only with -IncludeLastSignIn: read the last sign-in and whether the accounts are enabled.
      7. Sign out and write the CSV file with the real names.
      8. If you want pseudonymized data: write the second CSV file.
.LINK
    https://tools.derdecker.at/roles/assignments
#>
[CmdletBinding()]
param(
    [switch]$Pseudonymize,
    [switch]$IncludeLastSignIn,
    [string]$OutputFolder = '.',
    [string]$TenantId
)
# Stop at the first error, unless the script handles it itself
$ErrorActionPreference = 'Stop'
# Check the output folder now, not after reading everything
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
Import-NeededModule Microsoft.Graph.Authentication 2.4.0 # first version with -NoWelcome

# ---------- Step 2: Ask whether to pseudonymize the data ----------
if (-not $PSBoundParameters.ContainsKey('Pseudonymize')) {
    $answer = $Host.UI.PromptForChoice('Pseudonymize the data?', 'Yes writes a second file in which users and groups only have numbers. You can open that one on the page without revealing names.', @('&Yes', '&No'), 0)
    $Pseudonymize = $answer -eq 0
}

# ---------- Helpers: read from Microsoft Graph ----------
# One request. The method is always GET, so the script cannot change anything
function Invoke-Graph([string]$Uri) {
    # Without a language, Graph returns the role names in the language of the tenant or the computer
    Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/$Uri" -Headers @{ 'Accept-Language' = 'en-US' }
}
# Reads a whole list. Graph returns long lists in pages, each page has the link to the next one
function Get-GraphList([string]$Uri) {
    while ($Uri) {
        $page = Invoke-Graph $Uri
        $page.value
        $Uri = if ($page.'@odata.nextLink') { $page.'@odata.nextLink' -replace '^https://graph\.microsoft\.com/v1\.0/' }
    }
}
# The error code of Graph is sometimes in the message and sometimes in the details, so take both
function Get-ErrorText($ErrorRecord) { "$($ErrorRecord.Exception.Message) $($ErrorRecord.ErrorDetails.Message)" }

# ---------- Helpers: collect the lines of the CSV file ----------
# All lines, the type of every user, group and app found, and the names of the groups
$rows = [System.Collections.Generic.List[object]]::new()
$principals = @{}
$groupNames = @{}
# Turns the type of Graph into a short word. Deleted objects have no type anymore
function Get-PrincipalType($Principal) {
    switch ($Principal.'@odata.type') {
        '#microsoft.graph.user' { 'User' }
        '#microsoft.graph.group' { 'Group' }
        '#microsoft.graph.servicePrincipal' { 'ServicePrincipal' }
        $null { 'Unknown' }
        default { 'Other' }
    }
}
# Adds one line: a role assignment, a membership or a note about something that is missing (Info)
function Add-Row([string]$Type, [string]$State, $Principal, [string]$PrincipalId, $Values = @{}) {
    $principalType = if ($Type -ne 'Info') { Get-PrincipalType $Principal }
    if ($principalType -eq 'Other') { return } # devices and contacts can be in groups, but cannot use roles
    if ($principalType) { $principals[$PrincipalId] = $principalType }
    if ($principalType -eq 'Group' -and $Principal.displayName) { $groupNames[$PrincipalId] = $Principal.displayName }
    $rows.Add([pscustomobject][ordered]@{
        Type = $Type; State = $State
        PrincipalType = $principalType; Principal = $Principal.displayName; UserPrincipalName = $Principal.userPrincipalName; PrincipalId = $PrincipalId
        Role = $Values.Role; RoleId = $Values.RoleId; Scope = $Values.Scope
        Relation = $Values.Relation; Group = $null; GroupId = $Values.GroupId
        AccountEnabled = $null; LastSignIn = $null
    })
}

# ---------- Step 3: Sign in to Microsoft Graph ----------
# Sign in. The app is Microsoft's own "Microsoft Graph Command Line Tools", the token is only kept for this session
$scopes = @('RoleManagement.Read.Directory', 'GroupMember.Read.All', 'PrivilegedEligibilitySchedule.Read.AzureADGroup', 'User.ReadBasic.All')
if ($IncludeLastSignIn) { $scopes += 'AuditLog.Read.All', 'User.Read.All' }
$connect = @{ Scopes = $scopes; NoWelcome = $true; ContextScope = 'Process' }
if ($TenantId) { $connect.TenantId = $TenantId }
Connect-MgGraph @connect
try {
    $context = Get-MgContext
    Write-Host "Signed in as $($context.Account), tenant $($context.TenantId)"

    # ---------- Step 4: Read the role assignments ----------
    # First the names of all roles, then who has them
    $roles = @{}
    foreach ($role in Get-GraphList 'roleManagement/directory/roleDefinitions?$select=id,displayName,isBuiltIn') { $roles[$role.id] = $role }
    $active = @(Get-GraphList 'roleManagement/directory/roleAssignments?$expand=principal')
    $eligible = @(); $activated = @(); $pim = $true
    # Eligible assignments only exist with PIM. If they cannot be read, the script goes on and notes it in the file
    try { $eligible = @(Get-GraphList 'roleManagement/directory/roleEligibilityScheduleInstances?$expand=principal') }
    catch {
        if ((Get-ErrorText $_) -match 'AadPremiumLicenseRequired') {
            $pim = $false
            Add-Row 'Info' 'NoP2'
            Write-Warning 'This tenant has no Microsoft Entra ID P2 or ID Governance license, so PIM is not available. Only active assignments are exported.'
        } else {
            Add-Row 'Info' 'EligibleMissing'
            Write-Warning "Eligible role assignments could not be read and are missing in the export: $(Get-ErrorText $_)"
        }
    }
    # A role activated in PIM is an assignment too, but it stays eligible for the report
    if ($eligible) {
        try { $activated = @(Get-GraphList 'roleManagement/directory/roleAssignmentScheduleInstances' | Where-Object { $_.assignmentType -eq 'Activated' } | ForEach-Object { $_.roleAssignmentOriginId }) }
        catch {
            Add-Row 'Info' 'ActivatedMissing'
            Write-Warning "Roles that are activated right now are exported as active: $(Get-ErrorText $_)"
        }
    }
    # One line per assignment. Groups are put in a queue, their members are read in step 5
    $queue = [System.Collections.Generic.Queue[string]]::new()
    $seen = @{}
    foreach ($set in @{ State = 'Active'; Items = $active }, @{ State = 'Eligible'; Items = $eligible }) {
        foreach ($item in $set.Items) {
            $state = if ($set.State -eq 'Active' -and $item.id -in $activated) { 'Activated' } else { $set.State }
            # The scope is / for the whole tenant, otherwise for example an administrative unit
            $scope = if ($item.directoryScopeId) { $item.directoryScopeId } elseif ($item.appScopeId -eq '/') { '/' } else { "app $($item.appScopeId)" }
            $name = if ($roles[$item.roleDefinitionId]) { $roles[$item.roleDefinitionId].displayName } else { $item.roleDefinitionId }
            Add-Row 'RoleAssignment' $state $item.principal $item.principalId @{ Role = $name; RoleId = $item.roleDefinitionId; Scope = $scope }
            if ((Get-PrincipalType $item.principal) -eq 'Group' -and -not $seen[$item.principalId]) { $seen[$item.principalId] = 'role'; $queue.Enqueue($item.principalId) }
        }
    }

    # ---------- Step 5: Read the members and owners of the groups ----------
    # Members and owners. A group can be an eligible member of another group, so groups found on the way are read as well
    $select = '?$select=id,displayName,userPrincipalName&$top=999'
    $incomplete = $false
    while ($queue.Count) {
        $groupId = $queue.Dequeue()
        Write-Progress -Activity 'Reading groups' -Status "$($seen.Count - $queue.Count) of $($seen.Count)"
        # Up to three requests per group: active members, active owners, and eligible members and owners
        $found = @(
            @{ Relation = 'Member'; State = 'Active'; Uri = "groups/$groupId/transitiveMembers$select" }
            if ($seen[$groupId] -eq 'role') { @{ Relation = 'Owner'; State = 'Active'; Uri = "groups/$groupId/owners$select" } }
            if ($pim) { @{ State = 'Eligible'; Uri = "identityGovernance/privilegedAccess/group/eligibilityScheduleInstances?`$filter=groupId eq '$groupId'&`$expand=principal" } }
        )
        foreach ($query in $found) {
            try { $items = @(Get-GraphList $query.Uri) }
            catch {
                # The role assignment is there, but not the group: it is in the tenant of a partner (GDAP) or was deleted
                if ($query.Relation -eq 'Member' -and (Get-ErrorText $_) -match 'Request_ResourceNotFound') {
                    Add-Row 'Info' 'GroupNotFound' $null '' @{ GroupId = $groupId }
                    Write-Warning "Group $groupId has a role, but was not found in this tenant. It probably belongs to a partner (GDAP) or was deleted."
                    break
                }
                $incomplete = $true
                Write-Warning "$($query.State) members or owners of group $groupId could not be read: $(Get-ErrorText $_)"
                continue
            }
            foreach ($item in $items) {
                if ($query.State -eq 'Eligible') { $principal = $item.principal; $id = $item.principalId; $relation = if ($item.accessId -eq 'owner') { 'Owner' } else { 'Member' } }
                else { $principal = $item; $id = $item.id; $relation = $query.Relation }
                Add-Row 'Membership' $query.State $principal $id @{ Relation = $relation; GroupId = $groupId }
                if ($relation -eq 'Member' -and (Get-PrincipalType $principal) -eq 'Group' -and -not $seen[$id]) { $seen[$id] = 'nested'; $queue.Enqueue($id) }
            }
        }
    }
    Write-Progress -Activity 'Reading groups' -Completed
    if ($incomplete) { Add-Row 'Info' 'GroupsMissing' }

    # ---------- Step 6: Read the last sign-in and the account status (optional) ----------
    if ($IncludeLastSignIn) {
        $users = @($rows | Where-Object { $_.PrincipalType -eq 'User' -and $_.Relation -ne 'Owner' } | ForEach-Object { $_.PrincipalId } | Select-Object -Unique)
        # Without P1 only the sign-ins are missing, so the second try reads just the account status
        foreach ($withSignIn in $true, $false) {
            $enabled = @{}; $lastSignIn = @{}
            try {
                foreach ($id in $users) {
                    Write-Progress -Activity 'Reading the accounts' -Status "$($enabled.Count + 1) of $($users.Count)"
                    $user = Invoke-Graph "users/$($id)?`$select=id,accountEnabled$(if ($withSignIn) { ',signInActivity' })"
                    $enabled[$id] = $user.accountEnabled
                    if ($withSignIn) {
                        $date = $user.signInActivity.lastSuccessfulSignInDateTime
                        # Depending on the PowerShell version, this is a date or a text
                        $lastSignIn[$id] = if ($date) { ([datetimeoffset]$date).UtcDateTime.ToString('yyyy-MM-dd', [cultureinfo]::InvariantCulture) } else { 'none' }
                    }
                }
                foreach ($row in $rows) {
                    if ($row.PrincipalId -and $enabled.ContainsKey($row.PrincipalId)) { $row.AccountEnabled = $enabled[$row.PrincipalId]; $row.LastSignIn = $lastSignIn[$row.PrincipalId] }
                }
                break
            } catch {
                if ($withSignIn) {
                    Add-Row 'Info' 'SignInMissing'
                    Write-Warning "The last sign-ins could not be read and are missing in the export. They need at least Microsoft Entra ID P1. $(Get-ErrorText $_)"
                } else {
                    Add-Row 'Info' 'AccountStatusMissing'
                    Write-Warning "Disabled accounts could not be read and are not marked in the export. $(Get-ErrorText $_)"
                }
            }
        }
        Write-Progress -Activity 'Reading the accounts' -Completed
    }
} finally { $null = Disconnect-MgGraph }

# ---------- Step 7: Write the CSV file ----------
# The names of the groups are only complete now, so they are added at the end
foreach ($row in $rows) { if ($row.GroupId) { $row.Group = $groupNames[$row.GroupId] } }

# Excel would run text that starts with = + - or @ as a formula, also after spaces, tabs or line breaks.
# A ' in front makes it plain text. The page removes it again. The function is the same in every script that writes a CSV file
function Protect-FormulaCell($Value) { if ("$Value" -match '^\s*[=+\-@]') { "'$Value" } else { $Value } }
# Writes the lines to a CSV file
function Export-Report($Rows, [string]$Path) {
    $safe = foreach ($row in $Rows) {
        $copy = [ordered]@{}
        foreach ($p in $row.PSObject.Properties) { $copy[$p.Name] = Protect-FormulaCell $p.Value }
        [pscustomobject]$copy
    }
    [System.IO.File]::WriteAllLines($Path, [string[]]@($safe | ConvertTo-Csv -NoTypeInformation), [System.Text.UTF8Encoding]::new($true))
    Write-Host "Written: $Path"
}

$file = Join-Path $folder "EntraRoleAssignments-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
if (-not $Pseudonymize) { Export-Report $rows "$file.csv"; return }

# ---------- Step 8: Write the pseudonymized CSV file (optional) ----------
# Random numbers in every run, so nobody can calculate a name or an ID from them
function New-PseudonymMap([string[]]$Values, [string]$Prefix) {
    $map = @{}
    if ($Values) { $number = 0; foreach ($value in $Values | Sort-Object { [guid]::NewGuid() }) { $map[$value] = '{0} {1:D3}' -f $Prefix, ++$number } }
    $map
}
# A number for every user, group and service principal
$names = @{}
foreach ($kind in @{ Type = 'User'; Prefix = 'User' }, @{ Type = 'Group'; Prefix = 'Group' }, @{ Type = 'ServicePrincipal'; Prefix = 'Service principal' }, @{ Type = 'Unknown'; Prefix = 'Unknown' }) {
    $ids = @($principals.Keys | Where-Object { $principals[$_] -eq $kind.Type })
    $map = New-PseudonymMap $ids $kind.Prefix
    foreach ($id in $map.Keys) { $names[$id] = $map[$id] }
}
# The names of custom roles can reveal the company
$customRoles = New-PseudonymMap @($rows | Where-Object { $_.RoleId -and -not $roles[$_.RoleId].isBuiltIn } | ForEach-Object { $_.RoleId } | Select-Object -Unique) 'Custom role'
$scopeNames = New-PseudonymMap @($rows | Where-Object { $_.Scope -and $_.Scope -ne '/' } | ForEach-Object { $_.Scope } | Select-Object -Unique) 'Scope'

# Copy every line with numbers instead of names and IDs. The first file gets the numbers too, so you can look them up
$public = foreach ($row in $rows) {
    $principal = if ($row.PrincipalId) { $names[$row.PrincipalId] }
    $group = if ($row.GroupId) { $names[$row.GroupId] }
    $role = if ($row.RoleId) { $customRoles[$row.RoleId] }
    $scope = if ($row.Scope) { $scopeNames[$row.Scope] }
    $copy = $row.PSObject.Copy()
    $copy.Principal = $principal; $copy.PrincipalId = $principal; $copy.UserPrincipalName = $null
    $copy.Group = $group; $copy.GroupId = $group
    if ($role) { $copy.Role = $role; $copy.RoleId = $role }
    if ($scope) { $copy.Scope = $scope }
    $copy
    $row | Add-Member -NotePropertyMembers ([ordered]@{ PrincipalPseudonym = $principal; GroupPseudonym = $group; RolePseudonym = $role; ScopePseudonym = $scope })
}
Export-Report $rows "$file.csv"
Export-Report ($public | Sort-Object Type, Principal, Role, Group) "$file-pseudonymized.csv"
Write-Host 'Open the file that ends in "-pseudonymized.csv" on the page. The other one contains the real names, keep it to yourself.'
