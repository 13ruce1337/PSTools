function Export-ADInventory
{
    <#
    .SYNOPSIS
        Exports users, groups, group memberships, computers, OUs and contacts from Active Directory to CSV.

    .DESCRIPTION
        Reads objects from on-premises Active Directory and writes one CSV file per
        object type into a new, timestamped folder under -OutputPath (the current
        directory by default), for example:

            .\ADInventory_contoso.com_20250101_120000\Users.csv

        Object types (select with -Include; all are exported by default):

            Users         Get-ADUser
            Groups        Get-ADGroup
            GroupMembers  One row per group/member pair, for every group in scope
            Computers     Get-ADComputer
            OUs           Get-ADOrganizationalUnit
            Contacts      Objects with objectClass=contact

        By default a curated, readable set of properties is exported per type.
        Use -AllProperties to export every attribute as well (the curated
        columns always come first, followed by the rest in alphabetical order).

        Values are converted so they are readable in a spreadsheet:
        multi-valued properties (such as MemberOf and ProxyAddresses) are
        joined with '; ', dates use 'yyyy-MM-dd HH:mm:ss' (local time), binary
        values are shown as '[binary: N bytes]' and security descriptors as
        SDDL.

        Comparing with Entra ID: these columns match properties of the synced
        objects in Entra ID (Microsoft Graph names):

            ImmutableId        (Users)                   onPremisesImmutableId
            SID                (Users, Groups, Computers) onPremisesSecurityIdentifier
            UserPrincipalName  (Users)                   onPremisesUserPrincipalName
            ProxyAddresses     (Users, Groups, Contacts) proxyAddresses

        ImmutableId is calculated the same way as the default Entra Connect
        source anchor: the base64 of mS-DS-ConsistencyGuid when it is set,
        otherwise the base64 of ObjectGUID. If your Entra Connect installation
        uses a different source anchor attribute, ImmutableId will not match.

        GroupMembers lists the direct members of each group in scope; members
        are found anywhere in the domain. It is based on the memberOf
        attribute, so primary-group membership (typically "Domain Users" and
        "Domain Computers") is not included, and there is no 5000-member limit
        as with Get-ADGroupMember.

        If one object type cannot be exported (for example, access is denied),
        a warning is shown and the remaining types are still exported.

        CSV files are written as UTF-8 with a byte order mark, so Excel opens
        them with the correct characters.

        Running from a computer that is not joined to the domain (for example,
        an Entra ID joined computer or a computer in another domain): pass
        -Server and -Credential. The ActiveDirectory module connects to
        Active Directory Web Services (ADWS) on TCP port 9389 of the domain
        controller, so that port must be reachable; a working ping is not
        enough. If the connection fails, the error includes hints for the
        likely cause.

    .PARAMETER Include
        Object types to export. Default: all of Users, Groups, GroupMembers,
        Computers, OUs and Contacts.

    .PARAMETER OutputPath
        Folder in which the timestamped export folder is created. Created if
        it does not exist. Default: the current file system directory (also
        when the current location is the AD: drive).

    .PARAMETER SearchBase
        Distinguished name of an OU or container to limit Users, Groups,
        Computers, OUs and Contacts to. GroupMembers covers the groups found
        under it.

    .PARAMETER Server
        Domain controller or domain to query: the fully qualified name of a
        domain controller (for example dc01.corp.contoso.com) or the domain's
        DNS name (for example corp.contoso.com). Prefer a fully qualified name
        over a short host name or IP address; with an IP address Kerberos
        cannot be used. Required when this computer is not joined to the
        domain. Default: a domain controller in the current user's domain.

    .PARAMETER Credential
        Credentials for Active Directory queries, as DOMAIN\user or
        user@domain.fqdn. Required when this computer is not joined to the
        domain, because your current sign-in is not valid there.
        Default: the current user.

    .PARAMETER AllProperties
        Export every attribute of each object in addition to the curated set.
        Not applied to GroupMembers. Files can be large.

    .EXAMPLE
        Export-ADInventory

        Exports all object types from the current domain to a new folder in
        the current directory and returns a summary per object type.

    .EXAMPLE
        Export-ADInventory -Include Users, Computers -OutputPath C:\Reports

        Exports only users and computers to a new folder under C:\Reports.

    .EXAMPLE
        Export-ADInventory -SearchBase 'OU=Sales,DC=contoso,DC=com' -AllProperties

        Exports every attribute of the objects under the Sales OU.

    .EXAMPLE
        Export-ADInventory -Server dc01.contoso.com -Credential (Get-Credential)

        Exports from a specific domain controller using other credentials.

    .EXAMPLE
        Test-NetConnection dc01.corp.contoso.com -Port 9389
        Export-ADInventory -Server dc01.corp.contoso.com -Credential (Get-Credential 'CORP\username')

        From a computer that is not joined to the domain (for example, Entra ID
        joined): checks that Active Directory Web Services is reachable, then
        exports using an account from that domain.

    .EXAMPLE
        $export = Export-ADInventory -Include Users
        $adUsers = Import-Csv ($export | Where-Object ObjectType -eq 'Users').Path
        $adUsers | Where-Object ImmutableId -eq 'Ab12Cd34Ef56Gh78Ij90Kl=='

        Exports users and finds the AD user matching an Entra ID user's
        onPremisesImmutableId.

    .OUTPUTS
        PSCustomObject with ObjectType, Count, Path and Error for each exported object type.

    .NOTES
        Requires the ActiveDirectory module (RSAT: Active Directory Domain
        Services tools), and network access to Active Directory Web Services
        (TCP 9389) on a domain controller.

        Read access is enough; no changes are made to Active Directory. Most
        attributes can be read by any authenticated domain user, but some
        (such as confidential or LAPS attributes) are only returned with
        additional rights.

        No Microsoft Graph permissions are required.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [ValidateSet('Users', 'Groups', 'GroupMembers', 'Computers', 'OUs', 'Contacts')]
        [string[]]$Include = @('Users', 'Groups', 'GroupMembers', 'Computers', 'OUs', 'Contacts'),

        # Current file system directory, even if the current location is on another
        # provider's drive (such as AD: from the ActiveDirectory module).
        [ValidateNotNullOrEmpty()]
        [string]$OutputPath = (Get-Location -PSProvider FileSystem).ProviderPath,

        [ValidateNotNullOrEmpty()]
        [string]$SearchBase,

        [ValidateNotNullOrEmpty()]
        [string]$Server,

        [System.Management.Automation.PSCredential]
        [System.Management.Automation.Credential()]
        $Credential = [System.Management.Automation.PSCredential]::Empty,

        [switch]$AllProperties
    )

    #region Helpers

    function ConvertTo-CsvValue
    {
        param($Value)

        if ($null -eq $Value) { return $null }
        if ($Value -is [string]) { return $Value }
        if ($Value -is [byte[]]) { return "[binary: $($Value.Length) bytes]" }
        if ($Value -is [datetime]) { return $Value.ToString('yyyy-MM-dd HH:mm:ss') }
        if ($Value.GetType().FullName -eq 'System.DirectoryServices.ActiveDirectorySecurity') { return $Value.Sddl }

        if ($Value -is [System.Collections.IEnumerable])
        {
            $items = foreach ($item in $Value) { ConvertTo-CsvValue -Value $item }
            return (@($items | Where-Object { -not [string]::IsNullOrEmpty($_) }) -join '; ')
        }

        return [string]$Value
    }

    function ConvertTo-ImmutableId
    {
        # Same as the default Entra Connect source anchor:
        # mS-DS-ConsistencyGuid when set, otherwise ObjectGUID.
        param($Record)

        $consistencyGuid = $Record.'mS-DS-ConsistencyGuid'
        if ($consistencyGuid -isnot [byte[]] -and $consistencyGuid -is [System.Collections.IList] -and $consistencyGuid.Count -gt 0)
        {
            $consistencyGuid = $consistencyGuid[0]
        }
        if ($consistencyGuid -is [byte[]] -and $consistencyGuid.Length -eq 16)
        {
            return [Convert]::ToBase64String($consistencyGuid)
        }

        if ($Record.ObjectGUID -is [guid])
        {
            return [Convert]::ToBase64String($Record.ObjectGUID.ToByteArray())
        }

        return $null
    }

    function Get-InventoryColumn
    {
        param(
            [object[]]$Records,
            [string[]]$Default,
            [switch]$All
        )

        if (-not $All) { return $Default }

        $set = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
        foreach ($record in $Records)
        {
            foreach ($propertyName in $record.PropertyNames) { [void]$set.Add($propertyName) }
        }

        # Curated columns always come first (including computed ones and those
        # no object has a value for), then every other attribute alphabetically.
        $rest = @($set | Where-Object { $Default -notcontains $_ } | Sort-Object)
        return @($Default + $rest)
    }

    function Write-InventoryCsv
    {
        param(
            [object[]]$Records,
            [string[]]$Columns,
            [string]$Path,
            [string]$Encoding,
            # Column name -> script block that receives the record and returns the value.
            [hashtable]$Computed = @{}
        )

        if (@($Records).Count -eq 0)
        {
            # Export-Csv writes nothing for empty input; write a header-only file instead.
            $header = @($Columns | ForEach-Object { '"' + ($_ -replace '"', '""') + '"' }) -join ','
            Set-Content -Path $Path -Value $header -Encoding $Encoding
            return
        }

        $csvParams = @{ Path = $Path; Encoding = $Encoding }

        # Windows PowerShell 5.1 writes a '#TYPE' line unless -NoTypeInformation
        # is given. PowerShell 7 never writes it, and newer versions warn that
        # the parameter is obsolete, so only pass it on Windows PowerShell.
        if ($PSVersionTable.PSEdition -ne 'Core') { $csvParams.NoTypeInformation = $true }

        $Records |
            ForEach-Object {
                $source = $_
                $row = [ordered]@{}
                foreach ($column in $Columns)
                {
                    $value = if ($Computed.ContainsKey($column)) { & $Computed[$column] $source } else { $source.$column }
                    $row[$column] = ConvertTo-CsvValue -Value $value
                }
                [pscustomobject]$row
            } |
            Export-Csv @csvParams
    }

    function ConvertTo-LdapFilterValue
    {
        param([string]$Value)

        $escaped = foreach ($char in $Value.ToCharArray())
        {
            switch ([int]$char)
            {
                0x5C    { '\5c' }   # \
                0x2A    { '\2a' }   # *
                0x28    { '\28' }   # (
                0x29    { '\29' }   # )
                0x00    { '\00' }   # NUL
                default { [string]$char }
            }
        }
        return (-join $escaped)
    }

    function Get-ADConnectionHint
    {
        # Returns troubleshooting hints for a failed connection to Active Directory.
        param(
            [System.Exception]$Exception,
            [string]$Server,
            [bool]$HasCredential
        )

        $hints      = [System.Collections.Generic.List[string]]::new()
        $typeName   = $Exception.GetType().FullName
        $message    = $Exception.Message
        $target     = if ($Server) { $Server } else { '<domain controller FQDN>' }
        $serverDown = $typeName -eq 'Microsoft.ActiveDirectory.Management.ADServerDownException' -or
                      $message -match 'Unable to contact the server|Web Services|default server'
        $authFailed = $Exception -is [System.Security.Authentication.AuthenticationException] -or
                      $typeName -eq 'System.UnauthorizedAccessException' -or
                      $message -match 'credentials|logon failure|user name or password|target name'

        if (-not $Server)
        {
            $hints.Add('No -Server was given. If this computer is not joined to that domain, pass -Server with a domain controller FQDN (for example dc01.corp.contoso.com) or the domain DNS name.')
        }

        if ($serverDown)
        {
            $hints.Add("The ActiveDirectory module connects to Active Directory Web Services on TCP port 9389, not LDAP or ICMP, so a working ping is not enough. Check with: Test-NetConnection $target -Port 9389")
        }

        if ($authFailed)
        {
            $hints.Add('Authentication failed. Use an account from the target domain, as DOMAIN\user or user@domain.fqdn, and check that this computer''s clock is within 5 minutes of the domain controller''s.')
        }

        if (-not $HasCredential)
        {
            $hints.Add("No -Credential was given, so your current sign-in was used. On a computer that is not joined to that domain (for example, Entra ID joined), pass -Credential (Get-Credential 'DOMAIN\username').")
        }

        if ($Server)
        {
            $hostPart = ($Server -split ':')[0]
            $parsed   = $null
            if ([System.Net.IPAddress]::TryParse($hostPart, [ref]$parsed))
            {
                $hints.Add('-Server is an IP address, so Kerberos cannot be used and NTLM may be blocked. Use the domain controller''s fully qualified name instead.')
            }
            elseif ($hostPart -notmatch '\.')
            {
                $hints.Add('-Server is a short host name. Use the domain controller''s fully qualified name (for example dc01.corp.contoso.com) so Kerberos can find it.')
            }
        }

        return $hints.ToArray()
    }

    #endregion

    # The ActiveDirectory module ships with RSAT, not the PowerShell Gallery.
    if (-not (Get-Module -ListAvailable -Name ActiveDirectory -ErrorAction SilentlyContinue))
    {
        throw ("The ActiveDirectory module (RSAT) is not installed. " +
            "On Windows 10/11 run (elevated): Add-WindowsCapability -Online -Name 'Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0'. " +
            "On Windows Server run: Install-WindowsFeature RSAT-AD-PowerShell.")
    }
    Import-Module ActiveDirectory -ErrorAction Stop -Verbose:$false

    $hasCredential = $Credential -ne [System.Management.Automation.PSCredential]::Empty

    $adParams = @{ ErrorAction = 'Stop' }
    if ($Server) { $adParams.Server = $Server }
    if ($hasCredential) { $adParams.Credential = $Credential }

    $searchParams = $adParams.Clone()
    if ($SearchBase) { $searchParams.SearchBase = $SearchBase }

    try
    {
        $domain = Get-ADDomain @adParams
    }
    catch
    {
        $hints = @(Get-ADConnectionHint -Exception $_.Exception -Server $Server -HasCredential $hasCredential)
        $lines = @("Could not connect to Active Directory: $($_.Exception.Message)")
        if ($hints.Count -gt 0)
        {
            $lines += ''
            $lines += 'Things to check:'
            $lines += @($hints | ForEach-Object { "  - $_" })
        }
        throw ($lines -join [Environment]::NewLine)
    }

    $encoding = if ($PSVersionTable.PSEdition -eq 'Core') { 'utf8BOM' } else { 'UTF8' }

    $stamp  = Get-Date -Format 'yyyyMMdd_HHmmss'
    $folder = Join-Path $OutputPath "ADInventory_$($domain.DNSRoot)_$stamp"
    $null = New-Item -Path $folder -ItemType Directory -Force -ErrorAction Stop
    Write-Verbose "Exporting Active Directory inventory of '$($domain.DNSRoot)' to '$folder'."

    # Columns written to each CSV, in order.
    $userColumns = @(
        'Name', 'SamAccountName', 'UserPrincipalName', 'GivenName', 'Surname', 'DisplayName',
        'EmailAddress', 'ProxyAddresses', 'Title', 'Department', 'Company', 'Office', 'OfficePhone',
        'MobilePhone', 'Manager', 'Enabled', 'LockedOut', 'PasswordNeverExpires', 'PasswordLastSet',
        'LastLogonDate', 'AccountExpirationDate', 'WhenCreated', 'WhenChanged', 'Description', 'MemberOf',
        'DistinguishedName', 'ObjectGUID', 'SID', 'ImmutableId'
    )
    $groupColumns = @(
        'Name', 'SamAccountName', 'GroupCategory', 'GroupScope', 'Mail', 'ProxyAddresses', 'Description',
        'ManagedBy', 'MemberOf', 'WhenCreated', 'WhenChanged', 'DistinguishedName', 'ObjectGUID', 'SID'
    )
    $groupMemberColumns = @(
        'GroupName', 'GroupSamAccountName', 'GroupDistinguishedName',
        'MemberName', 'MemberSamAccountName', 'MemberObjectClass', 'MemberDistinguishedName'
    )
    $computerColumns = @(
        'Name', 'DNSHostName', 'Enabled', 'OperatingSystem', 'OperatingSystemVersion', 'LastLogonDate',
        'PasswordLastSet', 'Description', 'ManagedBy', 'MemberOf', 'WhenCreated', 'WhenChanged',
        'DistinguishedName', 'ObjectGUID', 'SID'
    )
    $ouColumns = @(
        'Name', 'Description', 'ManagedBy', 'ProtectedFromAccidentalDeletion', 'LinkedGroupPolicyObjects',
        'WhenCreated', 'WhenChanged', 'DistinguishedName', 'ObjectGUID'
    )
    $contactColumns = @(
        'Name', 'DisplayName', 'GivenName', 'Sn', 'Mail', 'ProxyAddresses', 'TelephoneNumber', 'Company',
        'Department', 'Title', 'Description', 'MemberOf', 'WhenCreated', 'WhenChanged', 'DistinguishedName',
        'ObjectGUID'
    )

    # Columns calculated from other attributes; they are not AD attributes
    # themselves, so they must not be passed to -Properties.
    $userComputed = @{ ImmutableId = ${function:ConvertTo-ImmutableId} }

    # Attributes requested from AD in curated mode.
    $userProperties = @($userColumns | Where-Object { -not $userComputed.ContainsKey($_) }) + 'mS-DS-ConsistencyGuid'

    # Fixed order, so Groups is exported (and cached) before GroupMembers.
    $allTypes = @('Users', 'Groups', 'GroupMembers', 'Computers', 'OUs', 'Contacts')
    $types    = @($allTypes | Where-Object { $Include -contains $_ })

    $groupCache = $null
    $results    = [System.Collections.Generic.List[object]]::new()
    $step       = 0

    foreach ($type in $types)
    {
        $step++
        Write-Progress -Id 0 -Activity 'Exporting Active Directory' -Status $type -PercentComplete ((($step - 1) / $types.Count) * 100)

        $path     = Join-Path $folder "$type.csv"
        $computed = @{}

        try
        {
            switch ($type)
            {
                'Users'
                {
                    $properties = if ($AllProperties) { '*' } else { $userProperties }
                    $records = @(Get-ADUser -Filter * -Properties $properties @searchParams | Sort-Object -Property Name)
                    $columns = @(Get-InventoryColumn -Records $records -Default $userColumns -All:$AllProperties)
                    $computed = $userComputed
                }

                'Groups'
                {
                    $properties = if ($AllProperties) { '*' } else { $groupColumns }
                    $records = @(Get-ADGroup -Filter * -Properties $properties @searchParams | Sort-Object -Property Name)
                    $columns = @(Get-InventoryColumn -Records $records -Default $groupColumns -All:$AllProperties)
                    $groupCache = $records
                }

                'GroupMembers'
                {
                    $groups = if ($null -ne $groupCache) { $groupCache } else { @(Get-ADGroup -Filter * @searchParams | Sort-Object -Property Name) }

                    $rows = [System.Collections.Generic.List[object]]::new()
                    $index = 0
                    foreach ($group in $groups)
                    {
                        $index++
                        Write-Progress -Id 1 -ParentId 0 -Activity 'Reading group members' -Status $group.Name -PercentComplete (($index / [math]::Max($groups.Count, 1)) * 100)

                        $filter  = "(memberOf=$(ConvertTo-LdapFilterValue -Value $group.DistinguishedName))"
                        $members = @(Get-ADObject -LDAPFilter $filter -Properties sAMAccountName @adParams | Sort-Object -Property Name)

                        foreach ($member in $members)
                        {
                            $rows.Add([pscustomobject][ordered]@{
                                GroupName               = $group.Name
                                GroupSamAccountName     = $group.SamAccountName
                                GroupDistinguishedName  = $group.DistinguishedName
                                MemberName              = $member.Name
                                MemberSamAccountName    = $member.sAMAccountName
                                MemberObjectClass       = $member.ObjectClass
                                MemberDistinguishedName = $member.DistinguishedName
                            })
                        }
                    }
                    Write-Progress -Id 1 -ParentId 0 -Activity 'Reading group members' -Completed

                    $records = $rows.ToArray()
                    $columns = $groupMemberColumns
                }

                'Computers'
                {
                    $properties = if ($AllProperties) { '*' } else { $computerColumns }
                    $records = @(Get-ADComputer -Filter * -Properties $properties @searchParams | Sort-Object -Property Name)
                    $columns = @(Get-InventoryColumn -Records $records -Default $computerColumns -All:$AllProperties)
                }

                'OUs'
                {
                    $properties = if ($AllProperties) { '*' } else { $ouColumns }
                    $records = @(Get-ADOrganizationalUnit -Filter * -Properties $properties @searchParams | Sort-Object -Property DistinguishedName)
                    $columns = @(Get-InventoryColumn -Records $records -Default $ouColumns -All:$AllProperties)
                }

                'Contacts'
                {
                    $properties = if ($AllProperties) { '*' } else { $contactColumns }
                    $records = @(Get-ADObject -LDAPFilter '(objectClass=contact)' -Properties $properties @searchParams | Sort-Object -Property Name)
                    $columns = @(Get-InventoryColumn -Records $records -Default $contactColumns -All:$AllProperties)
                }
            }

            Write-InventoryCsv -Records $records -Columns $columns -Path $path -Encoding $encoding -Computed $computed
            Write-Verbose "Exported $(@($records).Count) $type to '$path'."

            $results.Add([pscustomobject][ordered]@{
                ObjectType = $type
                Count      = @($records).Count
                Path       = $path
                Error      = $null
            })
        }
        catch
        {
            Write-Warning "Could not export $($type): $($_.Exception.Message)"
            $results.Add([pscustomobject][ordered]@{
                ObjectType = $type
                Count      = $null
                Path       = $null
                Error      = $_.Exception.Message
            })
        }
    }

    Write-Progress -Id 0 -Activity 'Exporting Active Directory' -Completed

    Write-Host "Active Directory inventory exported to: $folder" -ForegroundColor Green
    $results
}
