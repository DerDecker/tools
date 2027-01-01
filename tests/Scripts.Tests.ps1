# Runs the scripts as they are, only the two Microsoft modules are replaced (folder stubs)
BeforeAll {
    $root = Split-Path $PSScriptRoot
    $oldModulePath = $env:PSModulePath
    $env:PSModulePath = (Join-Path $PSScriptRoot 'stubs') + [IO.Path]::PathSeparator + $env:PSModulePath
    # Text that Excel would run as a formula, and how it has to be in the file
    $formulas = '=1+1', '+1', '-1', '@SUM(1)', '  =1+1', "`t=1+1", "`r`n=1+1", " `t`n@SUM(1)"
    $harmless = 'Add user.', 'a=b', "O'Neil", 'R&D - Vienna', ' leading space'
    function New-TestFolder { (New-Item -ItemType Directory -Path (Join-Path $TestDrive ([guid]::NewGuid()))).FullName }
}
AfterAll { $env:PSModulePath = $oldModulePath }

Describe 'Protection against formulas in Excel' {
    It 'is the same function in both scripts' {
        $texts = foreach ($name in 'Get-AdminActivity.ps1', 'Get-EntraRoleAssignments.ps1') {
            $ast = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $root $name), [ref]$null, [ref]$null)
            $ast.Find({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $args[0].Name -eq 'Protect-FormulaCell' }, $true).Extent.Text
        }
        $texts[0] | Should -Not -BeNullOrEmpty
        $texts[1] | Should -BeExactly $texts[0]
    }
}

Describe 'Get-AdminActivity.ps1' {
    BeforeAll {
        function New-Record([string]$Operation, [hashtable]$Data = @{}) {
            [pscustomobject]@{
                Identity = [guid]::NewGuid().ToString(); ResultIndex = 1; RecordType = 'AzureActiveDirectory'; Operations = $Operation
                AuditData = @{ Workload = 'AzureActiveDirectory'; ResultStatus = 'Success' } + $Data | ConvertTo-Json -Depth 5
                AuditSearchRequestMetadata = '{"moreRecordsAvailable":false}'
            }
        }
        function Invoke-Script {
            $folder = New-TestFolder
            & (Join-Path $root 'Get-AdminActivity.ps1') -UserPrincipalName admin@contoso.com -Days 1 -OutputFolder $folder 6>$null
            Import-Csv -LiteralPath (Get-ChildItem $folder -Filter *.csv).FullName -UseCulture -Encoding UTF8
        }
    }
    It 'puts a quote in front of formulas and leaves other text alone' {
        $global:FakeAuditLog = @($formulas + $harmless | ForEach-Object { New-Record $_ })
        $expected = @($formulas | ForEach-Object { "'$_" }) + $harmless
        (Invoke-Script).Operation | Sort-Object | Should -BeExactly ($expected | Sort-Object)
    }
    It 'counts policies with a type and lines without a policy' { # crashed in 5.1 before
        $policy = @{ ObjectId = 'p1'; ModifiedProperties = @(@{ Name = 'PolicyType'; NewValue = '["ConditionalAccessPolicy"]'; OldValue = '[]' }) }
        $global:FakeAuditLog = @((New-Record 'Add policy.' $policy), (New-Record 'Update policy.' @{ ObjectId = 'p1' }), (New-Record 'Add user.'), (New-Record 'Add user.'))
        $rows = Invoke-Script
        $rows | Sort-Object Operation | ForEach-Object { "$($_.Operation)|$($_.PolicyType)|$($_.Count)" } |
            Should -BeExactly 'Add policy.|ConditionalAccessPolicy|1', 'Add user.||2', 'Update policy.|ConditionalAccessPolicy|1'
    }
}

Describe 'Get-EntraRoleAssignments.ps1' {
    BeforeAll {
        $global:GraphCalls = [System.Collections.Generic.List[string]]::new()
        $names = $formulas + $harmless
        $global:FakeGraph = {
            param($Method, $Path)
            if ($Path -like '*/roleDefinitions*') { return @{ value = @(@{ id = 'r1'; displayName = 'Global Reader'; isBuiltIn = $true }) } }
            if ($Path -like '*/roleAssignments*') {
                $number = 0
                return @{ value = @(foreach ($name in $names) {
                    $number++
                    @{ id = "a$number"; principalId = "user$number"; roleDefinitionId = 'r1'; directoryScopeId = '/'
                        principal = @{ '@odata.type' = '#microsoft.graph.user'; displayName = $name; userPrincipalName = "user$number@contoso.com" } }
                }) }
            }
            @{ value = @() }
        }.GetNewClosure()
        $folder = New-TestFolder
        & (Join-Path $root 'Get-EntraRoleAssignments.ps1') -Pseudonymize -OutputFolder $folder 6>$null
        $files = Get-ChildItem $folder -Filter *.csv
        $public = $files | Where-Object Name -like '*-pseudonymized.csv'
        $private = $files | Where-Object Name -notlike '*-pseudonymized.csv'
    }
    It 'puts a quote in front of formulas and leaves other text alone' {
        $expected = @($formulas | ForEach-Object { "'$_" }) + $harmless
        (Import-Csv -LiteralPath $private.FullName -Encoding UTF8).Principal | Should -BeExactly $expected
    }
    It 'writes no names and IDs to the pseudonymized file' {
        $rows = @(Import-Csv -LiteralPath $public.FullName -Encoding UTF8)
        $rows.Count | Should -Be $names.Count
        foreach ($row in $rows) { $row.Principal | Should -Match '^User \d{3}$'; $row.PrincipalId | Should -BeExactly $row.Principal }
        Get-Content -LiteralPath $public.FullName -Raw | Should -Not -Match 'contoso|user\d|Neil'
    }
}

Describe 'New-EntraRoleGroup.ps1' {
    BeforeAll {
        $good = '11111111-1111-1111-1111-111111111111'
        $bad = '22222222-2222-2222-2222-222222222222'
        $global:FakeGraph = {
            param($Method, $Path, $Body)
            if ($Method -eq 'POST' -and $Path -eq 'groups') { return @{ id = 'g1' } }
            if ($Method -eq 'POST') { if ($Body -match $bad) { throw 'Forbidden' }; return @{ id = 'a1' } }
            if ($Path -like '*/roleDefinitions*') { return @{ value = @(@{ id = $good; displayName = 'Good role' }, @{ id = $bad; displayName = 'Bad role' }) } }
            @{ value = @() }
        }.GetNewClosure()
        function New-RoleFile([string[]]$Id) {
            $path = Join-Path (New-TestFolder) 'Helpdesk.csv'
            $Id | ForEach-Object { [pscustomobject]@{ DisplayName = 'Role'; RoleDefinitionId = $_ } } | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8
            $path
        }
        $script = Join-Path $root 'New-EntraRoleGroup.ps1'
    }
    BeforeEach { $global:GraphCalls = [System.Collections.Generic.List[string]]::new() }
    It 'stops at an invalid role ID before it signs in' {
        { & $script -CsvPath (New-RoleFile $good, 'not-a-guid') -Confirm:$false 6>$null } | Should -Throw "Invalid RoleDefinitionId 'not-a-guid'*"
        $global:GraphCalls.Count | Should -Be 0
    }
    It 'changes nothing with -WhatIf' {
        & $script -CsvPath (New-RoleFile $good) -WhatIf 6>$null
        $global:GraphCalls | Should -Contain 'Connect'
        $global:GraphCalls -like 'POST*' | Should -BeNullOrEmpty
    }
    It 'assigns the other roles if one fails, and names the missing one' {
        { & $script -CsvPath (New-RoleFile $bad, $good) -Confirm:$false 3>$null 6>$null } | Should -Throw '*these roles are missing: Bad role.*'
        @($global:GraphCalls -like 'POST *roleAssignments').Count | Should -Be 2
    }
}
