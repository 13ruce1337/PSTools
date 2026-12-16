function New-M365User {
    <#
    .SYNOPSIS
        Creates a new Microsoft 365 (Entra ID) user.

    .DESCRIPTION
        Creates a cloud user account through Microsoft Graph with the minimum
        required properties:

            UserPrincipalName   From -UserPrincipalName
            DisplayName         From -DisplayName, otherwise "<FirstName> <LastName>",
                                otherwise the part of the UPN before the @
            MailNickname        The part of the UPN before the @, with characters
                                that are not allowed removed
            Password            From -Password, otherwise a random 16-character
                                password is generated
            AccountEnabled      Always enabled

        Before creating the user, the function checks that no user with the same
        UPN exists. By default the user must change the password at the first
        sign-in.

        No licenses are assigned. Set -UsageLocation if you plan to assign
        licenses, because Microsoft 365 requires it for license assignment.

        Returns an object per created user. When the password was generated it is
        included, in plain text, in the GeneratedPassword property. It is not
        stored anywhere else, so save it before closing the session.

    .PARAMETER UserPrincipalName
        The sign-in name of the new user, for example jane.doe@contoso.com. The
        domain must be a verified domain in the tenant.

    .PARAMETER FirstName
        The user's first (given) name.

    .PARAMETER LastName
        The user's last name (surname).

    .PARAMETER DisplayName
        The name shown in the address book. Defaults to "<FirstName> <LastName>",
        or to the part of the UPN before the @ when no names are given.

    .PARAMETER Password
        The initial password, as a SecureString. It must meet the tenant's
        password complexity rules. When omitted, a random password is generated.
        When piping several users, every user gets this same password.

    .PARAMETER UsageLocation
        Two-letter country code (ISO 3166-1 alpha-2), for example US or GB.
        Required before licenses can be assigned.

    .PARAMETER NoPasswordChangeRequired
        Do not require the user to change the password at the first sign-in.

    .EXAMPLE
        New-M365User -UserPrincipalName jane.doe@contoso.com -FirstName Jane -LastName Doe

        Creates Jane Doe with a generated password that must be changed at first sign-in.

    .EXAMPLE
        New-M365User jane.doe@contoso.com -DisplayName 'Jane Doe (Sales)' -UsageLocation US

    .EXAMPLE
        $pw = Read-Host -AsSecureString -Prompt 'Password'
        New-M365User -UserPrincipalName jane.doe@contoso.com -Password $pw

    .EXAMPLE
        Import-Csv .\newusers.csv | New-M365User -UsageLocation US | Export-Csv .\created.csv -NoTypeInformation

        The CSV needs a UserPrincipalName column, and may have FirstName, LastName,
        DisplayName and UsageLocation columns. The output includes the generated
        passwords, so protect the resulting file.

    .EXAMPLE
        New-M365User -UserPrincipalName jane.doe@contoso.com -WhatIf

    .NOTES
        Requires the Microsoft.Graph.Authentication module and the delegated scope:
            User.ReadWrite.All
        The signed-in account needs a role that can create users, such as
        User Administrator.
        An existing Graph session is reused when it already has the scope.
    #>
    [CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'Medium')]
    param(
        [Parameter(Mandatory, Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
        [Alias('UPN')]
        [ValidateNotNullOrEmpty()]
        [string]$UserPrincipalName,

        [Parameter(ValueFromPipelineByPropertyName)]
        [Alias('GivenName')]
        [string]$FirstName,

        [Parameter(ValueFromPipelineByPropertyName)]
        [Alias('Surname')]
        [string]$LastName,

        [Parameter(ValueFromPipelineByPropertyName)]
        [string]$DisplayName,

        [securestring]$Password,

        [Parameter(ValueFromPipelineByPropertyName)]
        [string]$UsageLocation,

        [switch]$NoPasswordChangeRequired
    )

    begin {
        Assert-MgGraphConnection -Scopes @('User.ReadWrite.All')

        #----------------------------------------------------------[Inner helpers]----------------------------------------------------------
        # Defined inline so they are not exported as part of the module.

        # Reduces a Graph error to its core message (the "message" field of the JSON response).
        function Get-GraphErrorMessage {
            param($ErrorRecord)
            $text = "$([string]$ErrorRecord.ErrorDetails.Message) $([string]$ErrorRecord.Exception.Message)"
            Write-Verbose "Microsoft Graph error: $text"

            $match = [regex]::Match($text, '"message"\s*:\s*"((?:[^"\\]|\\.)*)"')
            if ($match.Success) {
                return ($match.Groups[1].Value -replace '\\"', '"')
            }
            return [string]$ErrorRecord.Exception.Message
        }

        # Returns a uniformly distributed random integer in [0, Max).
        function Get-RandomIndex {
            param($Rng, [int]$Max)
            $bytes = [byte[]]::new(4)
            $range = [uint64]4294967296
            $limit = $range - ($range % [uint64]$Max)
            do {
                $Rng.GetBytes($bytes)
                $value = [uint64][BitConverter]::ToUInt32($bytes, 0)
            } while ($value -ge $limit)
            return [int]($value % [uint64]$Max)
        }

        # Generates a random password with at least one upper case letter, lower case
        # letter, digit and symbol. Easily confused characters (0/O, 1/l/I) are left out.
        function New-RandomPassword {
            param([int]$Length = 16)
            $sets = @(
                'ABCDEFGHJKLMNPQRSTUVWXYZ'
                'abcdefghijkmnopqrstuvwxyz'
                '23456789'
                '!@#$%*-_=+?'
            )
            $all = -join $sets

            $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
            try {
                $chars = [System.Collections.Generic.List[char]]::new()
                foreach ($set in $sets) {
                    $chars.Add($set[(Get-RandomIndex -Rng $rng -Max $set.Length)])
                }
                while ($chars.Count -lt $Length) {
                    $chars.Add($all[(Get-RandomIndex -Rng $rng -Max $all.Length)])
                }

                # Fisher-Yates shuffle so the guaranteed characters are not always first.
                for ($i = $chars.Count - 1; $i -gt 0; $i--) {
                    $j = Get-RandomIndex -Rng $rng -Max ($i + 1)
                    $tmp       = $chars[$i]
                    $chars[$i] = $chars[$j]
                    $chars[$j] = $tmp
                }
                return (-join $chars)
            }
            finally {
                $rng.Dispose()
            }
        }

        #----------------------------------------------------------[Static data]----------------------------------------------------------

        $emailPattern = '^[^@\s]+@[^@\s]+\.[^@\s]+$'

        # Characters allowed in mailNickname; everything else is removed.
        $nicknameInvalidPattern = '[^A-Za-z0-9!#$%&''*+\-/=?^_`{|}~.]'
    }

    process {
        #----------------------------------------------------------[Validate input]----------------------------------------------------------

        $upn = $UserPrincipalName.Trim()
        if ($upn -notmatch $emailPattern) {
            Write-Error "'$upn' is not a valid user principal name. Use the form name@domain.com."
            return
        }

        $upnPrefix = $upn.Split('@')[0]

        $nickname = $upnPrefix -replace $nicknameInvalidPattern, ''
        $nickname = $nickname.Trim('.')
        if ($nickname.Length -gt 64) { $nickname = $nickname.Substring(0, 64) }
        if ([string]::IsNullOrWhiteSpace($nickname)) {
            Write-Error "Cannot build a mail nickname from '$upn'. Use a UPN that contains letters or digits before the @."
            return
        }

        $first = if (-not [string]::IsNullOrWhiteSpace($FirstName)) { $FirstName.Trim() } else { $null }
        $last  = if (-not [string]::IsNullOrWhiteSpace($LastName))  { $LastName.Trim() }  else { $null }

        $fullName = (@($first, $last) | Where-Object { $_ }) -join ' '
        $name = if (-not [string]::IsNullOrWhiteSpace($DisplayName)) { $DisplayName.Trim() }
                elseif ($fullName) { $fullName }
                else { $upnPrefix }

        $location = $null
        if (-not [string]::IsNullOrWhiteSpace($UsageLocation)) {
            $location = $UsageLocation.Trim().ToUpperInvariant()
            if ($location -notmatch '^[A-Z]{2}$') {
                Write-Error "Usage location '$UsageLocation' for '$upn' is not valid. Use a two-letter country code such as US or GB."
                return
            }
        }

        #----------------------------------------------------------[Check for existing user]----------------------------------------------------------

        $safeUpn  = $upn -replace "'", "''"
        $filter   = "userPrincipalName eq '$safeUpn'"
        $checkUri = "v1.0/users?`$filter=$([uri]::EscapeDataString($filter))&`$select=id,displayName"
        try {
            $existing = Invoke-MgGraphRequest -Method GET -Uri $checkUri -OutputType PSObject -ErrorAction Stop
        }
        catch {
            Write-Error "Unable to check whether '$upn' already exists: $(Get-GraphErrorMessage $_)"
            return
        }

        if ($existing.value -and @($existing.value).Count -gt 0) {
            Write-Error "A user with UPN '$upn' already exists ($(@($existing.value)[0].displayName))."
            return
        }

        #----------------------------------------------------------[Create user]----------------------------------------------------------

        if (-not $PSCmdlet.ShouldProcess($upn, "Create Microsoft 365 user '$name'")) {
            return
        }

        $generatedPassword = $null
        if ($Password) {
            $plainPassword = [System.Net.NetworkCredential]::new('', $Password).Password
        }
        else {
            $generatedPassword = New-RandomPassword
            $plainPassword     = $generatedPassword
        }

        $forceChange = -not $NoPasswordChangeRequired.IsPresent

        $body = @{
            accountEnabled    = $true
            displayName       = $name
            mailNickname      = $nickname
            userPrincipalName = $upn
            passwordProfile   = @{
                password                      = $plainPassword
                forceChangePasswordNextSignIn = $forceChange
            }
        }
        if ($first)    { $body.givenName     = $first }
        if ($last)     { $body.surname       = $last }
        if ($location) { $body.usageLocation = $location }

        try {
            $json = $body | ConvertTo-Json -Depth 5 -Compress
            $created = Invoke-MgGraphRequest -Method POST -Uri 'v1.0/users' -Body $json `
                -ContentType 'application/json' -OutputType PSObject -ErrorAction Stop
        }
        catch {
            Write-Error "Failed to create user '$upn': $(Get-GraphErrorMessage $_)"
            return
        }
        finally {
            $plainPassword = $null
            $json          = $null
            $body.passwordProfile.password = $null
        }

        Write-Host "Created user $upn ($name)" -ForegroundColor Green

        [pscustomobject][ordered]@{
            UserPrincipalName             = [string]$created.userPrincipalName
            Id                            = [string]$created.id
            DisplayName                   = [string]$created.displayName
            FirstName                     = $first
            LastName                      = $last
            MailNickname                  = $nickname
            UsageLocation                 = $location
            ForceChangePasswordNextSignIn = $forceChange
            GeneratedPassword             = $generatedPassword
        }
    }
}
