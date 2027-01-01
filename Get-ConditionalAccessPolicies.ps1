#Requires -Version 5.1

<#
.SYNOPSIS
    Exports the Conditional Access policies to a JSON file, for the Excel documentation on https://tools.derdecker.at/conditional-access.
.DESCRIPTION
    Reads all Conditional Access policies and the names of the groups, users, roles, apps, named locations,
    authentication contexts and terms of use in them. Also reads the countries and IP ranges of the named locations,
    and how many members the groups have, but not who they are.
    Only reads, changes nothing in the tenant and uses Microsoft Graph v1.0 only. The file is only written
    to your computer. Open it on the page to get the Excel file, the page reads it in your browser only.
    Global Reader is enough to read, but an admin may have to consent to the permissions first.
    If the module Microsoft.Graph.Authentication is missing or too old, the script offers to install it for your user.
.PARAMETER OutputFolder
    Folder for the JSON file. Default is the current folder.
.PARAMETER TenantId
    Tenant to sign in to. Optional.
.EXAMPLE
    .\Get-ConditionalAccessPolicies.ps1
    Signs in and writes the file into the current folder.
.EXAMPLE
    .\Get-ConditionalAccessPolicies.ps1 -OutputFolder C:\Temp -TenantId contoso.com
.NOTES
    What the script does, in this order. The same steps are marked in the code:
      1. Load the module Microsoft.Graph.Authentication, after a question install it.
      2. Sign in to Microsoft Graph with read permissions.
      3. Read the Conditional Access policies.
      4. Read the names, because the policies only contain IDs, the named locations and the number of group members.
      5. Sign out and write the JSON file.
.LINK
    https://tools.derdecker.at/conditional-access
#>
[CmdletBinding()]
param(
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

# ---------- Helpers: read from Microsoft Graph ----------
# One request, the answer is the JSON text. The method is always GET, so the script cannot change anything
function Invoke-Graph([string]$Uri, [hashtable]$MoreHeaders = @{}) {
    # Without a language, Graph returns the role names in the language of the tenant or the computer.
    # Without Prefer, it hides newer grant controls such as riskRemediation
    Invoke-MgGraphRequest -Method GET -Uri "https://graph.microsoft.com/v1.0/$Uri" -OutputType Json -Headers (@{ 'Accept-Language' = 'en-US'; Prefer = 'include-unknown-enum-members' } + $MoreHeaders)
}
# Reads a whole list as JSON texts. Graph returns long lists in pages, each page has the link to the next one
function Get-GraphPage([string]$Uri) {
    while ($Uri) {
        $json = Invoke-Graph $Uri
        $json
        $next = ($json | ConvertFrom-Json).'@odata.nextLink'
        $Uri = if ($next) { $next -replace '^https://graph\.microsoft\.com/v1\.0/' }
    }
}
# Reads a whole list as objects
function Get-GraphList([string]$Uri) { foreach ($json in Get-GraphPage $Uri) { ($json | ConvertFrom-Json).value } }
# Reads the objects with these IDs. Graph allows at most 15 values in this filter
function Get-GraphObject([string]$Uri, [string]$Property, [string[]]$Values) {
    $select = if ($Property -eq 'id') { 'id,displayName' } else { "id,$Property,displayName" }
    for ($i = 0; $i -lt $Values.Count; $i += 15) {
        $list = ($Values[$i..([Math]::Min($i + 14, $Values.Count - 1))] | ForEach-Object { "'$_'" }) -join ','
        Get-GraphList "$($Uri)?`$select=$select&`$filter=$Property in ($list)"
    }
}

# ---------- Step 2: Sign in to Microsoft Graph ----------
# The app is Microsoft's own "Microsoft Graph Command Line Tools", the token is only kept for this session
$connect = @{
    Scopes = 'Policy.Read.All', 'GroupMember.Read.All', 'User.ReadBasic.All', 'RoleManagement.Read.Directory', 'Application.Read.All', 'AuthenticationContext.Read.All', 'Agreement.Read.All', 'User.Read'
    NoWelcome = $true; ContextScope = 'Process'
}
if ($TenantId) { $connect.TenantId = $TenantId }
Connect-MgGraph @connect
try {
    $context = Get-MgContext
    Write-Host "Signed in as $($context.Account), tenant $($context.TenantId)"

    # ---------- Step 3: Read the policies ----------
    # The answers go into the file unchanged. The script itself only looks for the IDs in them
    $pages = @(Get-GraphPage 'identity/conditionalAccess/policies')
    $policies = @($pages | ForEach-Object { ($_ | ConvertFrom-Json).value })
    Write-Host "Policies: $($policies.Count)"

    # ---------- Step 4: Read the names ----------
    $names = @{}
    $notes = [System.Collections.Generic.List[string]]::new()
    # Collects the values of some properties from all policies, each value once. -GuidOnly leaves out words such as All
    function Get-PolicyValue([scriptblock]$Property, [switch]$GuidOnly) {
        $policies | ForEach-Object $Property | Where-Object { $_ -and (-not $GuidOnly -or $_ -match '^[0-9a-f]{8}-[0-9a-f]{4}-') } | Select-Object -Unique
    }
    # Reads names and keeps them. An ID without a name was not found in the tenant, the Excel file marks it
    function Add-Name([string]$What, [string[]]$Ids, [scriptblock]$Read, [string]$Key = 'id') {
        if (-not $Ids) { return }
        Write-Progress -Activity 'Reading the names' -Status $What
        try { foreach ($item in & $Read) { if ($item.displayName) { $names[$item.$Key] = $item.displayName } else { $names[$item.$Key] = $item.$Key } } }
        catch {
            # Otherwise the Excel file would say "Not found" although nobody could look
            foreach ($id in $Ids) { if (-not $names.ContainsKey($id)) { $names[$id] = $id } }
            $text = "The names of the $What could not be read, so the Excel shows IDs instead. Microsoft Graph says: $($_.Exception.Message)"
            $notes.Add($text)
            Write-Warning $text
        }
    }
    $groups = @(Get-PolicyValue { $_.conditions.users.includeGroups; $_.conditions.users.excludeGroups } -GuidOnly)
    Add-Name 'groups' $groups { Get-GraphObject 'groups' 'id' $groups }
    # Only the number of members, including those in nested groups. A group without a name was deleted, one with its ID as the name could not be read
    $members = @{}
    try {
        foreach ($group in $groups | Where-Object { $names.ContainsKey($_) -and $names[$_] -ne $_ }) {
            Write-Progress -Activity 'Counting the members of the groups' -Status $names[$group]
            $answer = Invoke-Graph "groups/$group/transitiveMembers?`$select=id&`$top=1&`$count=true" @{ ConsistencyLevel = 'eventual' } | ConvertFrom-Json
            if ($null -ne $answer.'@odata.count') { $members[$group] = $answer.'@odata.count' }
        }
    } catch {
        $text = "The number of members could not be read for all groups. Microsoft Graph says: $($_.Exception.Message)"
        $notes.Add($text)
        Write-Warning $text
    }
    Write-Progress -Activity 'Counting the members of the groups' -Completed

    $users = @(Get-PolicyValue { $_.conditions.users.includeUsers; $_.conditions.users.excludeUsers } -GuidOnly)
    Add-Name 'users' $users { Get-GraphObject 'users' 'id' $users }

    $roles = @(Get-PolicyValue { $_.conditions.users.includeRoles; $_.conditions.users.excludeRoles })
    Add-Name 'roles' $roles { Get-GraphList 'roleManagement/directory/roleDefinitions?$select=id,displayName' }

    $servicePrincipals = @(Get-PolicyValue { $_.conditions.clientApplications.includeServicePrincipals; $_.conditions.clientApplications.excludeServicePrincipals } -GuidOnly)
    Add-Name 'service principals' $servicePrincipals { Get-GraphObject 'servicePrincipals' 'id' $servicePrincipals }

    # Policies name apps by their application (client) ID
    $apps = @(Get-PolicyValue { $_.conditions.applications.includeApplications; $_.conditions.applications.excludeApplications } -GuidOnly)
    Add-Name 'apps' $apps { Get-GraphObject 'servicePrincipals' 'appId' $apps } 'appId'

    $locations = @(Get-PolicyValue { $_.conditions.locations.includeLocations; $_.conditions.locations.excludeLocations } -GuidOnly)
    Add-Name 'named locations' $locations { Get-GraphList 'identity/conditionalAccess/namedLocations' }
    # All named locations with their countries and IP ranges, like the policies unchanged
    $locationPages = try { @(Get-GraphPage 'identity/conditionalAccess/namedLocations') } catch {
        $text = "The countries and IP ranges of the named locations could not be read. Microsoft Graph says: $($_.Exception.Message)"
        $notes.Add($text)
        Write-Warning $text
    }

    $contexts = @(Get-PolicyValue { $_.conditions.applications.includeAuthenticationContextClassReferences })
    Add-Name 'authentication contexts' $contexts {
        Get-GraphList 'identity/conditionalAccess/authenticationContextClassReferences' | ForEach-Object { [pscustomobject]@{ id = $_.id; displayName = "$($_.id) $($_.displayName)".Trim() } }
    }

    $terms = @(Get-PolicyValue { $_.grantControls.termsOfUse })
    Add-Name 'terms of use' $terms { Get-GraphList 'identityGovernance/termsOfUse/agreements' }

    # The name of the tenant is only for the title, the export works without it
    $tenantName = try { @(Get-GraphList 'organization?$select=id,displayName')[0].displayName } catch { $null }
    Write-Progress -Activity 'Reading the names' -Completed
} finally { $null = Disconnect-MgGraph }

# ---------- Step 5: Write the JSON file ----------
$info = [ordered]@{
    format = 'conditional-access-export'; version = 1; created = (Get-Date).ToString('yyyy-MM-dd', [cultureinfo]::InvariantCulture)
    tenant = [ordered]@{ id = $context.TenantId; name = $tenantName }
    notes = $notes.ToArray(); names = $names; members = $members
} | ConvertTo-Json -Depth 4
# Put the unchanged answers of Graph at the end of the object
$json = $info.TrimEnd().TrimEnd('}').TrimEnd()
if ($locationPages) { $json += ",`r`n  `"locationPages`": [`r`n" + ($locationPages -join ",`r`n") + "`r`n  ]" }
$json += ",`r`n  `"pages`": [`r`n" + ($pages -join ",`r`n") + "`r`n  ]`r`n}"
$file = Join-Path $folder "ConditionalAccessPolicies-$(Get-Date -Format 'yyyyMMdd-HHmmss').json"
[System.IO.File]::WriteAllText($file, $json, [System.Text.UTF8Encoding]::new($false))
Write-Host "Written: $file"
Write-Host 'Open this file on https://tools.derdecker.at/conditional-access to get the Excel file. It contains names from your tenant, keep it to yourself.'
