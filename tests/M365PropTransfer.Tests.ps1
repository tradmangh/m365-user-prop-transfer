$ErrorActionPreference = 'Stop'

Describe 'M365PropTransfer Module' {
    It 'Loads module manifest and exports expected functions' {
        $psd1 = Join-Path $PSScriptRoot '..\src\Modules\M365PropTransfer.psd1'
        Import-Module $psd1 -Force
        $cmds = (Get-Module M365PropTransfer).ExportedFunctions.Keys
        $cmds | Should -Contain 'Connect-M365TransferSession'
        $cmds | Should -Contain 'Invoke-M365UserDiscovery'
        $cmds | Should -Contain 'New-M365SharedWithMeNotice'
    }

    It 'Groups SharedWithMe notices by owner' {
        $manifest = Get-Content (Join-Path $PSScriptRoot '..\examples\transfer-plan.example.json') -Raw | ConvertFrom-Json
        $notices = New-M365SharedWithMeNotice -Manifest $manifest -Channel Email
        $notices.Count | Should -Be 1
        $notices[0].Recipient | Should -Be 'alice@example.com'
        $notices[0].ItemCount | Should -Be 1
    }
}
