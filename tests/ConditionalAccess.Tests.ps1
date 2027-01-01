# Runs Get-ConditionalAccessPolicies.ps1 and reads the JSON file again, like the page does
BeforeAll {
    . (Join-Path $PSScriptRoot 'Helpers.ps1')
    function Invoke-Script {
        $folder = New-TestFolder
        & (Join-Path $root 'Get-ConditionalAccessPolicies.ps1') -OutputFolder $folder 3>$null 6>$null
        [System.IO.File]::ReadAllText((Get-ChildItem $folder -Filter *.json).FullName) | ConvertFrom-Json
    }
}
Describe 'Get-ConditionalAccessPolicies.ps1' {
    BeforeEach {
        Use-FakeModules
        $group = '11111111-1111-1111-1111-111111111111'
        $state = @{
            Denied = ''
            Policies = @(@{ id = 'p1'; displayName = 'Require MFA } "for" all'; conditions = @{ users = @{ includeUsers = @('All'); excludeGroups = @($group) } } })
        }
        $global:FakeGraph = {
            param($Method, $Path)
            if ($state.Denied -and $Path -like $state.Denied) { throw 'Forbidden' }
            if ($Path -like '*/policies') { return @{ value = @($state.Policies) } }
            if ($Path -like 'groups*') { return @{ value = @(@{ id = $group; displayName = 'Break glass' }) } }
            if ($Path -like 'organization*') { return @{ value = @(@{ id = 't'; displayName = 'Contoso' }) } }
            @{ value = @() }
        }.GetNewClosure()
    }
    It 'writes a single policy with the names' {
        $file = Invoke-Script
        $file.tenant.name | Should -Be 'Contoso'
        $file.names.$group | Should -Be 'Break glass'
        @($file.pages).Count | Should -Be 1
        @($file.pages[0].value).displayName | Should -BeExactly 'Require MFA } "for" all'
        @($file.notes).Count | Should -Be 0
    }
    It 'writes a valid file if there are no policies' {
        $state.Policies = @()
        $file = Invoke-Script
        @($file.pages).Count | Should -Be 1
        @($file.pages[0].value).Count | Should -Be 0
    }
    It 'notes names that cannot be read' {
        $state.Denied = 'groups*'
        $file = Invoke-Script
        $file.names.$group | Should -Be $group
        $file.notes | Should -BeLike 'The names of the groups could not be read*Forbidden*'
    }
    It 'writes no file without the permission for the policies' {
        $state.Denied = '*/policies'
        $folder = New-TestFolder
        { & (Join-Path $root 'Get-ConditionalAccessPolicies.ps1') -OutputFolder $folder 6>$null } | Should -Throw '*Forbidden*'
        Get-ChildItem $folder | Should -BeNullOrEmpty
    }
}
