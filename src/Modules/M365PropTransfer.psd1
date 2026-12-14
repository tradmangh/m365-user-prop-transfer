@{
    RootModule        = 'M365PropTransfer.psm1'
    ModuleVersion     = '0.3.0'
    GUID              = 'a3c7e912-4b8d-4f1a-9c2e-8d7f6a5b4c3d'
    Author            = 'Thomas Radman'
    Description       = 'Safe, auditable Microsoft 365 user property and ownership transfer toolkit with SoloAdmin and CorporateAdmin modes.'
    PowerShellVersion = '7.2'
    FunctionsToExport = @(
        'Connect-M365TransferSession',
        'Invoke-M365UserDiscovery',
        'New-M365SharedWithMeNotice',
        'Invoke-M365PreFlightCheck',
        'Send-M365SharedWithMeNotice',
        'Grant-M365OneDriveOwnership',
        'Confirm-M365OneDriveTransfer',
        'Invoke-M365PropertyTransfer',
        'Invoke-M365TransferVerification'
    )
}
