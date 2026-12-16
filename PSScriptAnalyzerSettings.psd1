@{
    # Report errors and warnings. Informational findings are mostly noise.
    Severity     = @('Error', 'Warning')

    # Add rule names here if you deliberately want to ignore them, e.g.
    # 'PSAvoidUsingWriteHost'
    ExcludeRules = @()

    Rules        = @{
        # Flag syntax that won't work on Windows PowerShell 5.1 or PowerShell 7
        PSUseCompatibleSyntax = @{
            Enable         = $true
            TargetVersions = @('5.1', '7.0')
        }
    }
}
