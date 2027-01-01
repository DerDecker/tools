# Runs Get-LabelUsageReport.ps1 and looks at the report in a browser. That the script ends without an error is not
# enough: in Windows PowerShell 5.1, the first report of a tenant was once empty although the script said nothing
BeforeAll {
    . (Join-Path $PSScriptRoot 'Helpers.ps1')
    function New-Label([string]$Name, [int]$Priority = 0, [string]$ParentId = '') {
        [pscustomobject]@{ Guid = "id-$Name"; Name = $Name; DisplayName = $Name; ParentId = $ParentId; Priority = $Priority; Disabled = $false }
    }
    function New-LabelEvent([string]$Type, [string]$Label, [string]$OldLabel) {
        [pscustomobject]@{
            RecordIdentity = [guid]::NewGuid().ToString(); Activity = 'LabelChanged'; LabelEventType = $Type; HowApplied = 'Manual'; Happened = '2026-12-15T10:05:00Z'
            User = 'anna@contoso.com'; Workload = 'SharePoint'; FilePath = 'plan.docx'; SensitivityLabel = "id-$Label"; OldSensitivityLabel = "id-$OldLabel"
        }
    }
    function Invoke-Script([string]$Folder = (New-TestFolder), [hashtable]$Options = @{}) {
        & (Join-Path $root 'Get-LabelUsageReport.ps1') -OutputFolder $Folder @Options 3>$null 6>$null
        $Folder
    }
    function Get-Report([string]$Folder) { Get-RenderedPage (Get-ChildItem $Folder -Filter *.html).FullName }
}
Describe 'Get-LabelUsageReport.ps1' {
    BeforeEach {
        Use-FakeModules
        Mock Start-Sleep { }
        $global:FakePurview = @{
            Labels = @((New-Label 'Public' 0), (New-Label 'Secret' 1), (New-Label 'Board' 2 'id-Secret'), (New-Label 'Unused' 3))
            Items = @{ Public = @{ EXO = 1200; SPO = 30 }; Board = @{ ODB = 4; Teams = 1 } }
            Events = @((New-LabelEvent 'LabelDowngraded' 'Public' 'Board'), (New-LabelEvent 'LabelUpgraded' 'Board' 'Public'))
        }
    }
    It 'shows the numbers in the first report of a tenant' {
        $folder = Invoke-Script
        $page = Get-Report $folder
        $page | Should -Match 'contoso\.com, .*No numbers from an earlier month'
        Get-TableRow $page 'body' | Should -BeExactly 'Public||1,230|1,200|30|0|0', 'Secret||0|0|0|0|0', 'Board||5|0|0|4|1', 'Unused||0|0|0|0|0'
        Get-TableRow $page 'downbody' | Should -BeExactly '2026-12-15 10:05|anna@contoso.com|SharePoint|plan.docx|Secret / Board|Public'
        @(Get-ChildItem $folder -Filter *.json).Count | Should -Be 1
        $page | Should -Match '<div class="problem" id="problem" hidden'
    }
    It 'shows a single label with a single item and a single event' {
        $global:FakePurview = @{ Labels = New-Label 'Public'; Items = @{ Public = @{ EXO = 1 } }; Events = New-LabelEvent 'LabelDowngraded' 'Public' 'Gone' }
        $page = Get-Report (Invoke-Script)
        Get-TableRow $page 'body' | Should -BeExactly 'Public||1|1|0|0|0'
        Get-TableRow $page 'downbody' | Should -BeExactly '2026-12-15 10:05|anna@contoso.com|SharePoint|plan.docx|id-Gone|Public'
        $page | Should -Match '<div class="problem" id="problem" hidden'
    }
    It 'compares with an earlier month' {
        $folder = Invoke-Script
        # Turn the numbers of this run into the ones of an earlier month, then run again with more items
        Get-ChildItem $folder -Filter *.html | Remove-Item
        Get-ChildItem $folder -Filter *.json | Rename-Item -NewName 'label-usage_2020-01-31_090000.json'
        $global:FakePurview.Items.Public.EXO = 1210
        $page = Get-Report (Invoke-Script $folder)
        $page | Should -Match 'The small numbers show the change since'
        @(Get-TableRow $page 'body')[0] | Should -BeExactly 'Public||1,240 +10|1,210 +10|30|0|0'
        $page | Should -Match '<div class="problem" id="problem" hidden'
    }
    It 'shows a report without label events' {
        $global:FakePurview.Events = @()
        $page = Get-Report (Invoke-Script)
        $page | Should -Match ': 0 events in Activity explorer'
        @(Get-TableRow $page 'body').Count | Should -Be 4
        $page | Should -Match '<div class="problem" id="problem" hidden'
    }
    It 'shows the numbers and the reason if only the permission for the activity is missing' {
        $global:FakeMissing = 'Export-ActivityExplorerData'
        $page = Get-Report (Invoke-Script)
        $page | Should -Match 'Not available: the account has no access to Activity explorer'
        @(Get-TableRow $page 'body').Count | Should -Be 4
        $page | Should -Match '<div class="problem" id="problem" hidden'
    }
    It 'writes no report if <What>' -ForEach @(
        @{ What = 'no label has items'; Change = { $global:FakePurview.Items = @{} }; Message = '*0 items for every label*' }
        @{ What = 'the tenant has no labels'; Change = { $global:FakePurview.Labels = @() }; Message = 'No sensitivity labels found*' }
        @{ What = 'Data explorer does not answer'; Change = { $global:FakePurview.Error = 'Server error' }; Message = 'Data explorer could not be read*' }
        @{ What = 'the permission for the numbers is missing'; Change = { $global:FakeMissing = 'Export-ContentExplorerData' }; Message = 'Permissions are missing*' }
        @{ What = 'the permission for the labels is missing'; Change = { $global:FakeMissing = 'Get-Label' }; Message = 'Permissions are missing*' }
    ) {
        . $Change
        $folder = New-TestFolder
        { Invoke-Script $folder } | Should -Throw $Message
        Get-ChildItem $folder | Should -BeNullOrEmpty
    }
    It 'says so in the report if the page cannot show the numbers' {
        $file = Get-ChildItem (Invoke-Script) -Filter *.html
        # The mistake from above: {} instead of null
        $broken = [System.IO.File]::ReadAllText($file.FullName).Replace('"previous":null', '"previous":{}')
        [System.IO.File]::WriteAllText($file.FullName, $broken)
        $page = Get-RenderedPage $file.FullName
        $page | Should -Match '<div class="problem" id="problem">'
        $page | Should -Match '<code id="problemtext">[^<]*TypeError'
    }
}
