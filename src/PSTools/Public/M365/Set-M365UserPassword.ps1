function Set-M365UserPassword {
    <#
    .SYNOPSIS
    Resets the password of one or more Microsoft 365 (Entra ID) users.

    .DESCRIPTION
    Resets the password of each user through Microsoft Graph by updating the
    user's passwordProfile.

    If -Password is not given, a random password is generated for each user
    (16 characters by default, see -PasswordLength). It contains upper case,
    lower case, digit and symbol characters, avoids look-alike characters, and
    is returned once in the GeneratedPassword property of the result. Store or
    hand it over securely; it cannot be retrieved later.

    By default the user must change the password at the next sign-in. Use
    -NoPasswordChangeRequired to turn this off, or -RequireMfaBeforeChange to
    also require MFA before the user can change it.

    The user is looked up first. Users synced from on-premises Active Directory
    produce a warning, because the reset only succeeds when password writeback
    is enabled in Entra Connect / Cloud Sync.

    Each reset asks for confirmation (ConfirmImpact is High). Use -Force to skip
    the prompt, or -WhatIf to preview. One result object is written per user.

    .PARAMETER UserPrincipalName
    The user principal name (or object ID) of the user. Accepts pipeline input,
    including objects with a UserPrincipalName, UPN or Id property (for
    example from Get-M365User or Import-Csv).

    .PARAMETER Password
    The new password as a SecureString. If omitted, a random password is
    generated per user. When several users are processed, they all get this
    same password.

    .PARAMETER PasswordLength
    Length of generated passwords. Default 16, allowed range 12-256. Ignored
    when -Password is given.

    .PARAMETER NoPasswordChangeRequired
    Do not require the user to change the password at the next sign-in.

    .PARAMETER RequireMfaBeforeChange
    Require the user to complete MFA before changing the password at the next
    sign-in. Cannot be combined with -NoPasswordChangeRequired.

    .PARAMETER Force
    Reset without asking for confirmation.

    .EXAMPLE
    Set-M365UserPassword -UserPrincipalName jdoe@contoso.com

    Generates a random password for jdoe@contoso.com, returns it in
    GeneratedPassword, and requires a change at the next sign-in.

    .EXAMPLE
    Set-M365UserPassword -UserPrincipalName jdoe@contoso.com -Password (Read-Host -AsSecureString 'New password')

    Sets a password typed at the prompt.

    .EXAMPLE
    Import-Csv .\users.csv | Set-M365UserPassword -Force | Export-Csv .\reset-results.csv -NoTypeInformation

    Resets the password of every user in a CSV with a UserPrincipalName column,
    without prompting, and saves the results (including generated passwords).
    Protect or delete the results file afterwards.

    .EXAMPLE
    Set-M365UserPassword -UserPrincipalName jdoe@contoso.com -RequireMfaBeforeChange -WhatIf

    Shows what would happen without changing anything.

    .INPUTS
    System.String. Objects with a UserPrincipalName, UPN or Id property.

    .OUTPUTS
    PSCustomObject with UserPrincipalName, DisplayName, Id, Status
    (PasswordReset, NotFound or Failed), MustChangePassword, GeneratedPassword
    and Error.

    .NOTES
    Microsoft Graph permissions (delegated): User.ReadWrite.All

    The signed-in account also needs an Entra ID role that can reset the
    target user's password: Helpdesk Administrator or Password Administrator
    (non-admin users only), User Administrator or Authentication
    Administrator, or Privileged Authentication Administrator (any user,
    including admins).

    Synced users can only be reset when password writeback is enabled.
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute(
        'PSAvoidUsingUserNameAndPasswordParams', '',
        Justification = 'UserPrincipalName identifies the target account and Password is the new value (SecureString); they are not sign-in credentials, so PSCredential does not apply.'
    )]
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
        [Alias('UPN', 'Id', 'UserId', 'Identity')]
        [ValidateNotNullOrEmpty()]
        [string[]]$UserPrincipalName,

        [Parameter()]
        [securestring]$Password,

        [Parameter()]
        [ValidateRange(12, 256)]
        [int]$PasswordLength = 16,

        [Parameter()]
        [switch]$NoPasswordChangeRequired,

        [Parameter()]
        [switch]$RequireMfaBeforeChange,

        [Parameter()]
        [switch]$Force
    )

    begin {
        if ($NoPasswordChangeRequired -and $RequireMfaBeforeChange) {
            throw '-NoPasswordChangeRequired and -RequireMfaBeforeChange cannot be used together.'
        }

        if ($Force -and -not $PSBoundParameters.ContainsKey('Confirm')) {
            $ConfirmPreference = 'None'
        }

        Assert-MgGraphConnection -Scopes 'User.ReadWrite.All'

        $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()

        function Get-SecureRandomIndex {
            param([int]$Max)
            # Rejection sampling to avoid modulo bias.
            $range = [long][uint32]::MaxValue + 1
            $limit = $range - ($range % $Max)
            $bytes = [byte[]]::new(4)
            do {
                $rng.GetBytes($bytes)
                $value = [long][BitConverter]::ToUInt32($bytes, 0)
            } while ($value -ge $limit)
            [int]($value % $Max)
        }

        function New-RandomPassword {
            param([int]$Length)
            $upper   = 'ABCDEFGHJKLMNPQRSTUVWXYZ'
            $lower   = 'abcdefghijkmnpqrstuvwxyz'
            $digits  = '23456789'
            $symbols = '!@#$%^&*-_=+?'
            $all     = $upper + $lower + $digits + $symbols

            $chars = [System.Collections.Generic.List[char]]::new()
            foreach ($set in @($upper, $lower, $digits, $symbols)) {
                $chars.Add($set[(Get-SecureRandomIndex -Max $set.Length)])
            }
            while ($chars.Count -lt $Length) {
                $chars.Add($all[(Get-SecureRandomIndex -Max $all.Length)])
            }

            # Fisher-Yates shuffle so the guaranteed characters are not at the start.
            for ($i = $chars.Count - 1; $i -gt 0; $i--) {
                $j = Get-SecureRandomIndex -Max ($i + 1)
                $tmp = $chars[$i]
                $chars[$i] = $chars[$j]
                $chars[$j] = $tmp
            }
            -join $chars
        }

        $suppliedPassword = $null
        if ($PSBoundParameters.ContainsKey('Password')) {
            $suppliedPassword = [System.Net.NetworkCredential]::new('', $Password).Password
            if ([string]::IsNullOrEmpty($suppliedPassword)) {
                throw '-Password cannot be empty.'
            }
        }

        $mustChange = -not $NoPasswordChangeRequired
        $graphBase  = 'https://graph.microsoft.com/v1.0/users'
    }

    process {
        foreach ($upn in $UserPrincipalName) {
            $upn = $upn.Trim()
            $result = [ordered]@{
                UserPrincipalName  = $upn
                DisplayName        = $null
                Id                 = $null
                Status             = $null
                MustChangePassword = $mustChange
                GeneratedPassword  = $null
                Error              = $null
            }

            # Look up the user.
            $encoded = [uri]::EscapeDataString($upn)
            $lookupUri = "$graphBase/$encoded" + '?$select=id,userPrincipalName,displayName,onPremisesSyncEnabled'
            try {
                $user = Invoke-MgGraphRequest -Method GET -Uri $lookupUri -OutputType PSObject -ErrorAction Stop
            }
            catch {
                $message = $_.Exception.Message
                if ($message -match 'Request_ResourceNotFound|NotFound|does not exist') {
                    $result.Status = 'NotFound'
                    $result.Error  = "User '$upn' was not found."
                }
                else {
                    $result.Status = 'Failed'
                    $result.Error  = "Lookup failed: $message"
                }
                Write-Error -Message "${upn}: $($result.Error)" -TargetObject $upn
                [pscustomobject]$result
                continue
            }

            $result.UserPrincipalName = $user.userPrincipalName
            $result.DisplayName       = $user.displayName
            $result.Id                = $user.id

            if ($user.onPremisesSyncEnabled -eq $true) {
                Write-Warning "$($user.userPrincipalName) is synced from on-premises AD. The reset only succeeds if password writeback is enabled."
            }

            if (-not $PSCmdlet.ShouldProcess($user.userPrincipalName, 'Reset password')) {
                continue
            }

            $generated = $null
            if ($null -ne $suppliedPassword) {
                $newPassword = $suppliedPassword
            }
            else {
                $generated   = New-RandomPassword -Length $PasswordLength
                $newPassword = $generated
            }

            $passwordProfile = @{
                password                      = $newPassword
                forceChangePasswordNextSignIn = $mustChange
            }
            if ($RequireMfaBeforeChange) {
                $passwordProfile.forceChangePasswordNextSignInWithMfa = $true
            }
            $body = @{ passwordProfile = $passwordProfile } | ConvertTo-Json -Depth 3

            try {
                Invoke-MgGraphRequest -Method PATCH -Uri "$graphBase/$($user.id)" -Body $body -ContentType 'application/json' -ErrorAction Stop | Out-Null
                $result.Status            = 'PasswordReset'
                $result.GeneratedPassword = $generated
            }
            catch {
                $result.Status = 'Failed'
                $result.Error  = $_.Exception.Message
                Write-Error -Message "$($user.userPrincipalName): password reset failed: $($result.Error)" -TargetObject $upn
            }
            finally {
                $newPassword = $null
                $body = $null
            }

            [pscustomobject]$result
        }
    }

    end {
        if ($rng) { $rng.Dispose() }
        $suppliedPassword = $null
    }
}
