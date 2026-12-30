#Requires -Version 5.1

<#
.SYNOPSIS
    Creates a role-assignable Entra group from the CSV of the Entra role tree and assigns the roles to it.
.DESCRIPTION
    The group gets the name of the CSV file without its extension. The roles are assigned as active,
    tenant-wide assignments. The group has no members. Uses Microsoft Graph v1.0 only.
    Needs Privileged Role Administrator or global admin and Microsoft Entra ID P1 (for PIM you need at least Entra ID P2).
    If the module Microsoft.Graph.Authentication is missing or too old, the script offers to install it for your user.
.PARAMETER CsvPath
    CSV from "Select roles" with the columns DisplayName and RoleDefinitionId.
.PARAMETER TenantId
    Tenant to sign in to. Optional.
.EXAMPLE
    .\New-EntraRoleGroup.ps1 -CsvPath .\PIM-Helpdesk.csv -WhatIf
    Checks everything and shows what would happen, without changing anything.
.EXAMPLE
    .\New-EntraRoleGroup.ps1 -CsvPath .\PIM-Helpdesk.csv
    Creates the group "PIM-Helpdesk" after a confirmation.
.NOTES
    What the script does, in this order. The same steps are marked in the code:
      1. Read the CSV file and check the role IDs.
      2. Load the module Microsoft.Graph.Authentication, after a question install it, and sign in.
      3. Check that all roles exist and that the group name is free. Until here, nothing is changed.
      4. Show the group and the roles and ask for confirmation. With -WhatIf, the script ends here.
      5. Create the role-assignable group.
      6. Assign the roles to the group.
    The script does not sign out. To do that, run Disconnect-MgGraph.
.LINK
    https://tools.derdecker.at/roles/pim
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory)][string]$CsvPath,
    [string]$TenantId
)
# Stop at the first error, so nothing is created after a failed check
$ErrorActionPreference = 'Stop'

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

# ---------- Settings ----------
# Microsoft does not support these roles through groups:
# https://learn.microsoft.com/en-us/power-platform/admin/use-service-admin-role-manage-tenant
$notViaGroups = @(
    '11648597-926c-4cf3-9c36-bcebb0ba8dcc' # Power Platform Administrator
    '44367163-eba1-44c3-98af-f5787879f96a' # Dynamics 365 Administrator
)

# ---------- Helper: send a request to Microsoft Graph ----------
function Invoke-Graph([string]$Method, [string]$Uri, $Body) {
    # -WhatIf and -Confirm belong to this script, not to the individual requests
    $WhatIfPreference = $false
    $ConfirmPreference = 'None'
    $request = @{ Method = $Method; Uri = "https://graph.microsoft.com/v1.0/$Uri" }
    if ($Body) {
        $request.Body = $Body | ConvertTo-Json
        $request.ContentType = 'application/json; charset=utf-8'
    }
    Invoke-MgGraphRequest @request
}

# ---------- Step 1: Read the CSV file ----------
# Read the CSV. Excel may have saved it again with semicolons.
$file = Get-Item -LiteralPath $CsvPath
# The file name without extension becomes the group name
$groupName = $file.BaseName.Trim()
if (-not $groupName -or $groupName.Length -gt 256) { throw 'The file name must have 1 to 256 characters, it becomes the group name.' }
$header = Get-Content -LiteralPath $file.FullName -TotalCount 1
$delimiter = if ($header -like '*;*') { ';' } else { ',' }
$rows = @(Import-Csv -LiteralPath $file.FullName -Delimiter $delimiter -Encoding UTF8)
if (-not $rows) { throw "No roles found in '$($file.Name)'." }
if ($rows[0].PSObject.Properties.Name -notcontains 'RoleDefinitionId') { throw "Column RoleDefinitionId is missing in '$($file.Name)'." }
# Every ID must be a valid GUID, duplicates are removed
$ids = @(foreach ($row in $rows) {
    $guid = [guid]::Empty
    if (-not [guid]::TryParse($row.RoleDefinitionId, [ref]$guid)) { throw "Invalid RoleDefinitionId '$($row.RoleDefinitionId)' for '$($row.DisplayName)'." }
    $guid.ToString()
}) | Select-Object -Unique

# ---------- Step 2: Load the module and sign in ----------
# The two permissions are needed to assign roles and to create the group
Import-NeededModule Microsoft.Graph.Authentication 2.4.0 # first version with -NoWelcome
$connect = @{ Scopes = 'RoleManagement.ReadWrite.Directory', 'Group.ReadWrite.All'; NoWelcome = $true }
if ($TenantId) { $connect.TenantId = $TenantId }
Connect-MgGraph @connect
$context = Get-MgContext
Write-Host "Signed in as $($context.Account), tenant $($context.TenantId)"

# ---------- Step 3: Check the roles and the group name ----------
# Check everything before anything is created. Names come from the tenant, because only the ID counts.
$known = @{}
$uri = 'roleManagement/directory/roleDefinitions'
while ($uri) {
    $page = Invoke-Graph GET $uri
    foreach ($role in $page.value) { $known[$role.id] = $role.displayName }
    $uri = if ($page.'@odata.nextLink') { $page.'@odata.nextLink' -replace '^https://graph\.microsoft\.com/v1\.0/' }
}
$unknown = @($ids | Where-Object { -not $known.ContainsKey($_) })
if ($unknown) { throw "These roles do not exist in this tenant: $($unknown -join ', '). Nothing was created." }

# A second group with the same name would be easy to mix up, so the script stops
$filter = [uri]::EscapeDataString("displayName eq '$($groupName.Replace("'", "''"))'")
if (@((Invoke-Graph GET "groups?`$filter=$filter&`$select=id").value).Count) {
    throw "A group named '$groupName' already exists. Rename the CSV file or delete the group. Nothing was created."
}

# Leave out the roles that do not work through groups
foreach ($id in $ids | Where-Object { $_ -in $notViaGroups }) {
    Write-Warning "$($known[$id]) is skipped: Microsoft does not support it through groups. Assign it directly to the user."
}
$ids = @($ids | Where-Object { $_ -notin $notViaGroups })
if (-not $ids) { throw 'No role left to assign. Nothing was created.' }

# ---------- Step 4: Show the result and ask for confirmation ----------
Write-Host "Group: $groupName`nRoles:"
$ids | ForEach-Object { Write-Host "  $($known[$_])" }
if (-not $PSCmdlet.ShouldProcess("tenant $($context.TenantId)", "Create role-assignable group '$groupName' with $($ids.Count) active role(s)")) { return }

# ---------- Step 5: Create the group ----------
# mailNickname is mandatory, also for groups without mail, and allows only some characters
$nickname = $groupName -replace '[^A-Za-z0-9_-]'
if (-not $nickname) { $nickname = [guid]::NewGuid().ToString('N') }
# isAssignableToRole can only be set when the group is created, not later
$group = Invoke-Graph POST 'groups' @{
    displayName        = $groupName
    description        = 'Role-assignable group, created from the Entra role tree'
    mailNickname       = $nickname.Substring(0, [Math]::Min(64, $nickname.Length))
    mailEnabled        = $false
    securityEnabled    = $true
    isAssignableToRole = $true
    visibility         = 'Private'
}
Write-Host "Group created: $($group.id)"

# ---------- Step 6: Assign the roles ----------
# The assignments are active and valid for the whole tenant (/)
# A new group can take a moment until the role assignment finds it, so failures are retried
$failed = @(foreach ($id in $ids) {
    for ($try = 1; ; $try++) {
        try {
            $null = Invoke-Graph POST 'roleManagement/directory/roleAssignments' @{
                principalId      = $group.id
                roleDefinitionId = $id
                directoryScopeId = '/'
            }
            Write-Host "  Assigned: $($known[$id])"
            break
        } catch {
            $message = "$($_.Exception.Message) $($_.ErrorDetails.Message)"
            # An earlier try got through although it reported an error
            if ($try -gt 1 -and $message -match 'conflicting object|already exists') { Write-Host "  Assigned: $($known[$id])"; break }
            if ($try -ge 6 -or $message -match 'Forbidden|Authorization_RequestDenied') {
                Write-Warning "$($known[$id]) not assigned: $message"
                $known[$id]
                break
            }
            Start-Sleep -Seconds (5 * $try)
        }
    }
})
if ($failed) { throw "Group '$groupName' ($($group.id)) exists, but these roles are missing: $($failed -join ', '). Assign them by hand, or delete the group and run the script again." }

# Return the result as an object, so other scripts can use it
[pscustomobject]@{ GroupName = $groupName; GroupId = $group.id; Roles = $ids.Count }
