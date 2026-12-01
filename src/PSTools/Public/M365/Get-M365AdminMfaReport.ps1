function Get-M365AdminMfaReport {
    <#
    .SYNOPSIS
        Reports the MFA registration status of every Entra ID directory role holder.

    .DESCRIPTION
        Finds all users holding an Entra ID directory role (Global Administrator,
        Exchange Administrator, etc.), including users who receive a role through
        a role-assignable group, then checks their registered authentication
        methods and classifies their MFA strength:

            Phishing-resistant         FIDO2, Windows Hello for Business, platform credential, certificate
            Enabled                    Microsoft Authenticator, software/hardware OATH token
            Weak (phone only)          SMS / voice only
            Disabled                   Only password / email / Temporary Access Pass
            Unknown                    Authentication methods could not be read
            External (partner tenant)  Role held by a partner (CSP DAP/GDAP) group such as
                                       AdminAgents / HelpdeskAgents. Its members live in the
                                       partner's tenant, so their MFA cannot be read here.

        Each row also includes LastSignIn, the user's last interactive sign-in
        (local time). An empty LastSignIn means the user has never signed in, or
        sign-in data is not available in this tenant (a warning is shown). Use it
        to tell accounts that never set up MFA apart from accounts that are unused.

        Report objects are written to the pipeline. Use -Export to also save
        them to a CSV file in -OutputPath.

    .PARAMETER IncludeEligible
        Also include PIM eligible role assignments (requires Entra ID P2).

    .PARAMETER Export
        Also write the report to a CSV file in -OutputPath.

    .PARAMETER OutputPath
        Folder for the CSV export when -Export is used. Created if it does not exist.
        Default: $env:TEMP\PSTools

    .EXAMPLE
        Get-M365AdminMfaReport | Format-Table -AutoSize

    .EXAMPLE
        Get-M365AdminMfaReport -Export

        Exports the report to a CSV file in $env:TEMP\PSTools.

    .EXAMPLE
        Get-M365AdminMfaReport -IncludeEligible -Export -OutputPath C:\Temp

    .EXAMPLE
        Get-M365AdminMfaReport | Where-Object MfaStatus -notin 'Enabled', 'Phishing-resistant'

    .EXAMPLE
        Get-M365AdminMfaReport |
            Where-Object { $_.MfaStatus -in 'Disabled', 'Weak (phone only)' -and
                           (-not $_.LastSignIn -or $_.LastSignIn -lt (Get-Date).AddDays(-30)) }

        Lists admins without app/token-based MFA who have not signed in for 30 days
        (or ever). These are often accounts that were set up but never used.

    .NOTES
        Requires the Microsoft.Graph.Authentication module and the delegated scopes:
            User.Read.All, RoleManagement.Read.Directory, GroupMember.Read.All,
            UserAuthenticationMethod.Read.All, AuditLog.Read.All
        An existing Graph session with these scopes is reused.

        LastSignIn comes from the user's signInActivity, which requires an
        Entra ID P1/P2 license and a role that can read sign-in logs (for
        example Global Reader, Reports Reader or Security Reader). If it cannot
        be read, LastSignIn is left empty and the rest of the report still runs.
        Entra ID updates this value with a delay of up to a few hours.
    #>
    [CmdletBinding()]
    param(
        [switch]$IncludeEligible,

        [switch]$Export,

        [ValidateNotNullOrEmpty()]
        [string]$OutputPath = (Join-Path $env:TEMP 'PSTools')
    )

    if ($PSBoundParameters.ContainsKey('OutputPath') -and -not $Export) {
        Write-Warning '-OutputPath is only used with -Export. No CSV will be written.'
    }

    $graphScopes = @(
        'User.Read.All'
        'RoleManagement.Read.Directory'
        'GroupMember.Read.All'
        'UserAuthenticationMethod.Read.All'
        'AuditLog.Read.All'
    )
    Assert-MgGraphConnection -Scopes $graphScopes

    #----------------------------------------------------------[Inner helpers]----------------------------------------------------------

    # Emits every item from a paged Graph collection.
    function Invoke-GraphPagedRequest {
        param([Parameter(Mandatory)][string]$Uri)
        while ($Uri) {
            $page = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject -ErrorAction Stop
            if ($page.value) {
                foreach ($entry in @($page.value)) { $entry }
            }
            $Uri = $page.'@odata.nextLink'
        }
    }

    # Converts a Graph date value (string in Windows PowerShell, DateTime in
    # PowerShell 7) to a local DateTime, or $null if empty or unparseable.
    function ConvertTo-LocalDateTime {
        param($Value)
        if (-not $Value) { return $null }
        try {
            return ([datetime]$Value).ToLocalTime()
        }
        catch {
            return $null
        }
    }

    # Records a role label against a user id.
    function Add-AdminRole {
        param([string]$UserId, [string]$RoleLabel)
        if (-not $admins.ContainsKey($UserId)) {
            $admins[$UserId] = [System.Collections.Generic.List[string]]::new()
        }
        if (-not $admins[$UserId].Contains($RoleLabel)) {
            $admins[$UserId].Add($RoleLabel)
        }
    }

    # Records a role label against an external (partner tenant) group.
    function Add-ExternalRole {
        param([string]$GroupId, [string]$DisplayName, [string]$RoleLabel)
        if (-not $externalGroups.ContainsKey($GroupId)) {
            $externalGroups[$GroupId] = [pscustomobject]@{
                DisplayName = $DisplayName
                Roles       = [System.Collections.Generic.List[string]]::new()
            }
        }
        if (-not $externalGroups[$GroupId].Roles.Contains($RoleLabel)) {
            $externalGroups[$GroupId].Roles.Add($RoleLabel)
        }
    }

    # Returns the user ids of all (transitive) members of a group, or $null if
    # the group cannot be expanded. Results (including failures) are cached so
    # each group is queried at most once.
    function Get-GroupUserIds {
        param([string]$GroupId, [string]$DisplayName)

        if ($groupMemberCache.ContainsKey($GroupId)) {
            return $groupMemberCache[$GroupId]
        }

        try {
            $uri = "v1.0/groups/$($GroupId)/transitiveMembers?`$select=id"
            $memberIds = @(Invoke-GraphPagedRequest -Uri $uri |
                Where-Object { $_.'@odata.type' -eq '#microsoft.graph.user' } |
                ForEach-Object { $_.id })
            $groupMemberCache[$GroupId] = $memberIds
        }
        catch {
            $groupMemberCache[$GroupId] = $null
            $message = [string]$_.Exception.Message

            if ($message -match 'NotFound|404') {
                # Partner (CSP DAP/GDAP) groups such as AdminAgents / HelpdeskAgents live in
                # the partner's tenant and cannot be expanded from the customer tenant.
                $externalGroupIds[$GroupId] = $true
                Write-Verbose "Group '$DisplayName' ($GroupId) is not in this tenant; treating it as an external partner group."
            }
            else {
                Write-Warning "Could not expand members of role group '$DisplayName': $message"
            }
        }

        return $groupMemberCache[$GroupId]
    }

    # Resolves an assignment's principal to user(s) and records the role.
    function Register-RoleAssignment {
        param($Assignment, [switch]$Eligible)

        $roleName = $roleNames[[string]$Assignment.roleDefinitionId]
        if (-not $roleName) { $roleName = [string]$Assignment.roleDefinitionId }

        $label = $roleName
        if ($Assignment.directoryScopeId -and $Assignment.directoryScopeId -ne '/') { $label += ' [scoped]' }
        if ($Eligible) { $label += ' (Eligible)' }

        $principal = $Assignment.principal
        if (-not $principal) {
            try {
                $principal = Invoke-MgGraphRequest -Method GET -Uri "v1.0/directoryObjects/$($Assignment.principalId)" -OutputType PSObject -ErrorAction Stop
            }
            catch {
                Write-Verbose "Could not resolve principal $($Assignment.principalId): $($_.Exception.Message)"
                return
            }
        }

        switch ([string]$principal.'@odata.type') {
            '#microsoft.graph.user' {
                Add-AdminRole -UserId $Assignment.principalId -RoleLabel $label
            }
            '#microsoft.graph.group' {
                $groupId   = [string]$Assignment.principalId
                $groupName = [string]$principal.displayName
                $memberIds = Get-GroupUserIds -GroupId $groupId -DisplayName $groupName

                if ($null -eq $memberIds) {
                    if ($externalGroupIds.ContainsKey($groupId)) {
                        Add-ExternalRole -GroupId $groupId -DisplayName $groupName -RoleLabel $label
                    }
                    return
                }

                $groupLabel = "$label via $groupName"
                foreach ($memberId in $memberIds) {
                    Add-AdminRole -UserId $memberId -RoleLabel $groupLabel
                }
            }
            default {
                Write-Verbose "Skipping non-user principal $($Assignment.principalId) ($($principal.'@odata.type')) for role '$roleName'."
            }
        }
    }

    #----------------------------------------------------------[Method catalog]----------------------------------------------------------

    # Strength: 3 = phishing-resistant, 2 = app/token MFA, 1 = phone (weak), 0 = not MFA
    $methodCatalog = @{
        '#microsoft.graph.fido2AuthenticationMethod'                          = @{ Name = 'FIDO2 Security Key';                         Strength = 3 }
        '#microsoft.graph.windowsHelloForBusinessAuthenticationMethod'        = @{ Name = 'Windows Hello for Business';                 Strength = 3 }
        '#microsoft.graph.platformCredentialAuthenticationMethod'             = @{ Name = 'Platform Credential';                        Strength = 3 }
        '#microsoft.graph.x509CertificateAuthenticationMethod'                = @{ Name = 'Certificate (CBA)';                          Strength = 3 }
        '#microsoft.graph.passwordlessMicrosoftAuthenticatorAuthenticationMethod' = @{ Name = 'Microsoft Authenticator App (Passwordless)'; Strength = 2 }
        '#microsoft.graph.microsoftAuthenticatorAuthenticationMethod'         = @{ Name = 'Microsoft Authenticator App';                Strength = 2 }
        '#microsoft.graph.softwareOathAuthenticationMethod'                   = @{ Name = 'Software OATH Token';                        Strength = 2 }
        '#microsoft.graph.hardwareOathAuthenticationMethod'                   = @{ Name = 'Hardware OATH Token';                        Strength = 2 }
        '#microsoft.graph.phoneAuthenticationMethod'                          = @{ Name = 'Phone (SMS/Voice)';                          Strength = 1 }
        '#microsoft.graph.emailAuthenticationMethod'                          = @{ Name = 'Email (SSPR only)';                          Strength = 0 }
        '#microsoft.graph.temporaryAccessPassAuthenticationMethod'            = @{ Name = 'Temporary Access Pass';                      Strength = 0 }
        '#microsoft.graph.passwordAuthenticationMethod'                       = @{ Name = 'Password';                                   Strength = 0 }
    }

    $strengthLabels = @{
        3 = 'Phishing-resistant'
        2 = 'Enabled'
        1 = 'Weak (phone only)'
        0 = 'Disabled'
    }

    #----------------------------------------------------------[Collect role holders]----------------------------------------------------------

    $admins           = @{}
    $groupMemberCache = @{}
    $externalGroupIds = @{}
    $externalGroups   = @{}
    $roleNames        = @{}

    Write-Host 'Reading directory role definitions...'
    foreach ($definition in (Invoke-GraphPagedRequest -Uri 'v1.0/roleManagement/directory/roleDefinitions?$select=id,displayName')) {
        $roleNames[[string]$definition.id] = $definition.displayName
    }

    Write-Host 'Reading active role assignments...'
    $activeAssignments = @(Invoke-GraphPagedRequest -Uri 'v1.0/roleManagement/directory/roleAssignments?$expand=principal')
    foreach ($assignment in $activeAssignments) {
        Register-RoleAssignment -Assignment $assignment
    }

    if ($IncludeEligible) {
        Write-Host 'Reading PIM eligible role assignments...'
        try {
            $eligibleAssignments = @(Invoke-GraphPagedRequest -Uri 'v1.0/roleManagement/directory/roleEligibilitySchedules?$expand=principal')
            foreach ($assignment in $eligibleAssignments) {
                Register-RoleAssignment -Assignment $assignment -Eligible
            }
        }
        catch {
            Write-Warning "Could not read PIM eligible assignments (requires Entra ID P2): $($_.Exception.Message)"
        }
    }

    if ($externalGroups.Count -gt 0) {
        Write-Host "$($externalGroups.Count) role-holding group(s) belong to a partner tenant (CSP DAP/GDAP); their members' MFA is managed by the partner and is listed as 'External (partner tenant)'." -ForegroundColor Yellow
    }

    if ($admins.Count -eq 0 -and $externalGroups.Count -eq 0) {
        Write-Warning 'No users with directory roles were found.'
        return
    }

    #----------------------------------------------------------[Check MFA]----------------------------------------------------------

    Write-Host "Checking MFA status for $($admins.Count) administrative user(s)..."

    $report = [System.Collections.Generic.List[object]]::new()

    $userSelect = 'id,displayName,userPrincipalName,accountEnabled'

    # signInActivity needs Entra ID P1/P2, AuditLog.Read.All and a role that can
    # read sign-in logs. If it fails once for a reason other than "user not
    # found", stop requesting it and continue without LastSignIn.
    $signInActivityAvailable = $true

    foreach ($userId in @($admins.Keys)) {
        $displayName    = $userId
        $upn            = $null
        $accountEnabled = $null
        $lastSignIn     = $null
        $user           = $null

        if ($signInActivityAvailable) {
            try {
                $user = Invoke-MgGraphRequest -Method GET -Uri "v1.0/users/$($userId)?`$select=$userSelect,signInActivity" -OutputType PSObject -ErrorAction Stop
            }
            catch {
                $message = [string]$_.Exception.Message
                if ($message -notmatch 'NotFound|404') {
                    $signInActivityAvailable = $false
                    Write-Warning "Last sign-in data is not available (requires Entra ID P1/P2, AuditLog.Read.All and a role that can read sign-in logs). LastSignIn will be empty. Details: $message"
                }
            }
        }

        if (-not $user) {
            try {
                $user = Invoke-MgGraphRequest -Method GET -Uri "v1.0/users/$($userId)?`$select=$userSelect" -OutputType PSObject -ErrorAction Stop
            }
            catch {
                Write-Warning "Could not read user $($userId): $($_.Exception.Message)"
            }
        }

        if ($user) {
            $displayName    = $user.displayName
            $upn            = $user.userPrincipalName
            $accountEnabled = $user.accountEnabled
            if ($user.signInActivity) {
                $lastSignIn = ConvertTo-LocalDateTime $user.signInActivity.lastSignInDateTime
            }
        }

        Write-Verbose "Checking authentication methods for $(if ($upn) { $upn } else { $userId })"

        $mfaStatus       = 'Unknown'
        $strongestMethod = $null
        $methodNames     = @()

        try {
            $methods = @(Invoke-GraphPagedRequest -Uri "v1.0/users/$($userId)/authentication/methods")

            $bestStrength = 0
            $names = [System.Collections.Generic.List[string]]::new()

            foreach ($method in $methods) {
                $type  = [string]$method.'@odata.type'
                $entry = $methodCatalog[$type]
                if (-not $entry) {
                    $friendly = $type -replace '^#microsoft\.graph\.', '' -replace 'AuthenticationMethod$', ''
                    $entry = @{ Name = $friendly; Strength = 0 }
                }

                if (-not $names.Contains($entry.Name)) { $names.Add($entry.Name) }

                if ($entry.Strength -gt $bestStrength) {
                    $bestStrength    = $entry.Strength
                    $strongestMethod = $entry.Name
                }
            }

            $mfaStatus   = $strengthLabels[$bestStrength]
            $methodNames = @($names)
            if (-not $strongestMethod) { $strongestMethod = 'None' }
        }
        catch {
            Write-Warning "Could not read authentication methods for $(if ($upn) { $upn } else { $userId }): $($_.Exception.Message)"
        }

        $report.Add([pscustomobject]@{
            DisplayName       = $displayName
            UserPrincipalName = $upn
            AccountEnabled    = $accountEnabled
            LastSignIn        = $lastSignIn
            Roles             = (@($admins[$userId]) | Sort-Object) -join '; '
            MfaStatus         = $mfaStatus
            StrongestMethod   = $strongestMethod
            RegisteredMethods = $methodNames -join '; '
        })
    }

    # Partner (CSP) groups: one row per group, MFA is enforced by the partner tenant.
    foreach ($external in $externalGroups.Values) {
        $report.Add([pscustomobject]@{
            DisplayName       = $external.DisplayName
            UserPrincipalName = $null
            AccountEnabled    = $null
            LastSignIn        = $null
            Roles             = (@($external.Roles) | Sort-Object) -join '; '
            MfaStatus         = 'External (partner tenant)'
            StrongestMethod   = $null
            RegisteredMethods = $null
        })
    }

    $sorted = @($report | Sort-Object -Property DisplayName)

    #----------------------------------------------------------[Summary / export]----------------------------------------------------------

    $atRisk = @($sorted | Where-Object { $_.MfaStatus -eq 'Disabled' -or $_.MfaStatus -eq 'Weak (phone only)' })
    if ($atRisk.Count -gt 0) {
        Write-Warning "$($atRisk.Count) admin(s) have no app/token-based MFA registered."
    }

    if ($Export) {
        if (-not (Test-Path -LiteralPath $OutputPath)) {
            $null = New-Item -ItemType Directory -Path $OutputPath -Force
        }
        $exportPath = Join-Path $OutputPath "AdminMfaStatus_$(Get-Date -Format 'yyyyMMdd_HHmm').csv"
        $sorted | Export-Csv -Path $exportPath -NoTypeInformation
        Write-Host "Admin MFA report exported to: $exportPath" -ForegroundColor Green
    }

    $sorted
}
