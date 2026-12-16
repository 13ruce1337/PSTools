@{
    RootModule            = 'PSTools.psm1'

    # Versioning: Semantic Versioning (MAJOR.MINOR.PATCH). This is the ONLY place
    # the module version is defined; do not add per-function version notes.
    # Pre-1.0: bump MINOR for new commands / breaking changes, PATCH for fixes.
    # Record every change in CHANGELOG.md and tag releases as vX.Y.Z.
    ModuleVersion         = '0.8.0'

    GUID                  = 'b7c1f6a2-3d54-4e8f-9a1b-6c2e0d7f4a93'

    Author                = 'Trevor Cooper'
    CompanyName           = 'Community'
    Copyright             = '(c) Trevor Cooper. All rights reserved.'
    Description           = 'PowerShell IT toolkit: Hyper-V provisioning, Microsoft 365 administration, Intune device cleanup, user deprovisioning, Active Directory and Entra ID export, disk usage reporting and more.'

    PowerShellVersion     = '5.1'
    CompatiblePSEditions  = @('Desktop', 'Core')

    RequiredModules       = @()

    # Export explicitly (faster command discovery than wildcards).
    # Keep this list in sync with the files in Public\ (including subfolders).
    # Each file must be named after the function it defines.
    FunctionsToExport     = @(
        # ActiveDirectory
        'Disable-ADUser'
        'Export-ADInventory'

        # EntraID
        'Export-EntraInventory'

        # FileSystem
        'Get-DiskUsageReport'

        # HyperV
        'New-DebianVM'
        'New-WindowsVM'

        # Intune
        'Remove-IntuneDevice'

        # M365
        'Disable-M365User'
        'Get-M365AdminMfaReport'
        'Get-M365GroupMember'
        'Get-M365License'
        'Get-M365MailboxSpaceReport'
        'Get-M365PasswordLastSet'
        'Get-M365Room'
        'Get-M365User'
        'New-M365User'
        'Set-M365UserPassword'

        # Network
        'Get-MerakiFirmware'
    )
    CmdletsToExport       = @()
    VariablesToExport     = @()
    AliasesToExport       = @()

    PrivateData           = @{
        PSData = @{
            Tags         = @('IT', 'Admin', 'HyperV', 'Debian', 'Automation', 'M365', 'ExchangeOnline', 'EntraID', 'MFA', 'Groups', 'DiskUsage', 'Storage', 'Meraki', 'Networking', 'ActiveDirectory', 'Password', 'Licensing', 'Intune', 'Autopilot', 'CSV', 'Inventory')
            ProjectUri   = 'https://github.com/13ruce1337/PSTools'
            ReleaseNotes = 'See https://github.com/13ruce1337/PSTools/blob/main/CHANGELOG.md'
        }
    }
}
