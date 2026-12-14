$ErrorActionPreference = 'Stop'

Describe 'M365PropTransfer Module' {
    BeforeAll {
        $psd1 = Join-Path $PSScriptRoot '..\src\Modules\M365PropTransfer.psd1'
        Import-Module $psd1 -Force
        $script:manifest = Get-Content (Join-Path $PSScriptRoot '..\examples\transfer-plan.example.json') -Raw | ConvertFrom-Json
    }

    It 'Loads module manifest and exports all Phase 1-3 functions' {
        $cmds = (Get-Module M365PropTransfer).ExportedFunctions.Keys
        $cmds | Should -Contain 'Connect-M365TransferSession'
        $cmds | Should -Contain 'Invoke-M365UserDiscovery'
        $cmds | Should -Contain 'New-M365SharedWithMeNotice'
        $cmds | Should -Contain 'Invoke-M365PreFlightCheck'
        $cmds | Should -Contain 'Send-M365SharedWithMeNotice'
        $cmds | Should -Contain 'Grant-M365OneDriveOwnership'
        $cmds | Should -Contain 'Confirm-M365OneDriveTransfer'
        $cmds | Should -Contain 'Invoke-M365PropertyTransfer'
        $cmds | Should -Contain 'Invoke-M365TransferVerification'
    }

    It 'Passes pre-flight validation on example manifest' {
        $pre = Invoke-M365PreFlightCheck -Manifest $script:manifest
        $pre.Passed | Should -BeTrue
        $pre.PlannedNotices | Should -Be 1
        $pre.IncludedGroups | Should -Be 1
    }

    It 'Groups SharedWithMe notices by owner' {
        $notices = New-M365SharedWithMeNotice -Manifest $script:manifest -Channel Email
        $notices.Count | Should -Be 1
        $notices[0].Recipient | Should -Be 'alice@example.com'
        $notices[0].ItemCount | Should -Be 1
    }

    It 'Blocks verification before actions are recorded in state.json' {
        $tmpState = Join-Path ([System.IO.Path]::GetTempPath()) "m365-test-state-$(Get-Random).json"
        $tmpReport = Join-Path ([System.IO.Path]::GetTempPath()) "m365-test-report-$(Get-Random).json"
        try {
            $report = Invoke-M365TransferVerification -Manifest $script:manifest -StatePath $tmpState -ReportPath $tmpReport
            $report.verdict | Should -Be 'BLOCKED_PENDING_ITEMS'
            $report.blockedCount | Should -BeGreaterThan 0
        }
        finally {
            Remove-Item $tmpState, $tmpReport -ErrorAction SilentlyContinue
        }
    }
}
