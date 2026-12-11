function Export-ADInventory
{
    <#
    .SYNOPSIS
        Exports users, groups, group memberships, computers, OUs, contacts and GPOs from Active Directory to CSV.

    .DESCRIPTION
        Reads objects from on-premises Active Directory and writes one CSV file per
        object type into a new, timestamped folder under -OutputPath, for example:

            $env:TEMP\PSTools\ADInventory_contoso.com_20250101_120000\Users.csv

        Object types (select with -Include; all are exported by default):

            Users         Get-ADUser
            Groups        Get-ADGroup
            GroupMembers  One row per group/member pair, for every group in scope
            Computers     Get-ADComputer
            OUs           Get-ADOrganizationalUnit
            Contacts      Objects with objectClass=contact
            GPOs          Get-GPO (requires the GroupPolicy module)

        By default a curated, readable set of properties is exported per type.
        Use -AllProperties to export every attribute instead (the curated
        columns come first, followed by the rest in alphabetical order).

        Values are converted so they are readable in a spreadsheet:
        multi-valued properties (such as MemberOf) are joined with '; ',
        dates use 'yyyy-MM-dd HH:mm:ss' (local time), binary values are shown
        as '[binary: N bytes]' and security descriptors as SDDL.

        GroupMembers lists the direct members of each group in scope; members
        are found anywhere in the domain. It is based on the memberOf
        attribute, so primary-group membership (typically "Domain Users" and
        "Domain Computers") is not included, and there is no 5000-member limit
        as with Get-ADGroupMember.

        If one object type cannot be exported (for example, access is denied
        or the GroupPolicy module is missing), a warning is shown and the
        remaining types are still exported.

        CSV files are written as UTF-8 with a byte order mark, so Excel opens
        them with the correct characters.

    .PARAMETER Include
        Object types to export. Default: all of Users, Groups, GroupMembers,
        Computers, OUs, Contacts and GPOs.

    .PARAMETER OutputPath
        Folder in which the timestamped export folder is created. Created if
        it does not exist. Default: $env:TEMP\PSTools.

    .PARAMETER SearchBase
        Distinguished name of an OU or container to limit Users, Groups,
        Computers, OUs and Contacts to. GroupMembers covers the groups found
        under it. Does not apply to GPOs.

    .PARAMETER Server
        Domain controller or domain to query. Default: a domain controller in
        the current user's domain.

    .PARAMETER Credential
        Credentials for Active Directory queries. GPOs are always read with the
        current user's credentials, because Get-GPO does not accept -Credential.

    .PARAMETER AllProperties
        Export every attribute of each object instead of the curated set.
        Not applied to GroupMembers or GPOs. Files can be large.

    .EXAMPLE
        Export-ADInventory

        Exports all object types from the current domain to a new folder under
        $env:TEMP\PSTools and returns a summary per object type.

    .EXAMPLE
        Export-ADInventory -Include Users, Computers -OutputPath C:\Reports

        Exports only users and computers to a new folder under C:\Reports.

    .EXAMPLE
        Export-ADInventory -SearchBase 'OU=Sales,DC=contoso,DC=com' -AllProperties

        Exports every attribute of the objects under the Sales OU.

    .EXAMPLE
        Export-ADInventory -Server dc01.contoso.com -Credential (Get-Credential)

        Exports from a specific domain controller using other credentials.

    .OUTPUTS
        PSCustomObject with ObjectType, Count, Path and Error for each exported object type.

    .NOTES
        Requires the ActiveDirectory module (RSAT: Active Directory Domain
        Services tools). GPO export requires the GroupPolicy module (RSAT:
        Group Policy Management tools).

        Read access is enough; no changes are made to Active Directory. Most
        attributes can be read by any authenticated domain user, but some
        (such as confidential or LAPS attributes) are only returned with
        additional rights.

        No Microsoft Graph permissions are required.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [ValidateSet('Users', 'Groups', 'GroupMembers', 'Computers', 'OUs', 'Contacts', 'GPOs')]
        [string[]]$Include = @('Users', 'Groups', 'GroupMembers', 'Computers', 'OUs', 'Contacts', 'GPOs'),

        [ValidateNotNullOrEmpty()]
        [string]$OutputPath = (Join-Path $env:TEMP 'PSTools'),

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

        $first = @($Default | Where-Object { $set.Contains($_) })
        $rest  = @($set | Where-Object { $first -notcontains $_ } | Sort-Object)
        return @($first + $rest)
    }

    function Write-InventoryCsv
    {
        param(
            [object[]]$Records,
            [string[]]$Columns,
            [string]$Path,
            [string]$Encoding
        )

        if (@($Records).Count -eq 0)
        {
            # Export-Csv writes nothing for empty input; write a header-only file instead.
            $header = @($Columns | ForEach-Object { '"' + ($_ -replace '"', '""') + '"' }) -join ','
            Set-Content -Path $Path -Value $header -Encoding $Encoding
            return
        }

        $Records |
            ForEach-Object {
                $source = $_
                $row = [ordered]@{}
                foreach ($column in $Columns)
                {
                    $row[$column] = ConvertTo-CsvValue -Value $source.$column
                }
                [pscustomobject]$row
            } |
            Export-Csv -Path $Path -NoTypeInformation -Encoding $Encoding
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

    #endregion

    # The ActiveDirectory module ships with RSAT, not the PowerShell Gallery.
    if (-not (Get-Module -ListAvailable -Name ActiveDirectory -ErrorAction SilentlyContinue))
    {
        throw ("The ActiveDirectory module (RSAT) is not installed. " +
            "On Windows 10/11 run (elevated): Add-WindowsCapability -Online -Name 'Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0'. " +
            "On Windows Server run: Install-WindowsFeature RSAT-AD-PowerShell.")
    }
    Import-Module ActiveDirectory -ErrorAction Stop -Verbose:$false

    $adParams = @{ ErrorAction = 'Stop' }
    if ($Server) { $adParams.Server = $Server }
    if ($Credential -ne [System.Management.Automation.PSCredential]::Empty) { $adParams.Credential = $Credential }

    $searchParams = $adParams.Clone()
    if ($SearchBase) { $searchParams.SearchBase = $SearchBase }

    try
    {
        $domain = Get-ADDomain @adParams
    }
    catch
    {
        throw "Could not connect to Active Directory: $($_.Exception.Message)"
    }

    $encoding = if ($PSVersionTable.PSEdition -eq 'Core') { 'utf8BOM' } else { 'UTF8' }

    $stamp  = Get-Date -Format 'yyyyMMdd_HHmmss'
    $folder = Join-Path $OutputPath "ADInventory_$($domain.DNSRoot)_$stamp"
    $null = New-Item -Path $folder -ItemType Directory -Force -ErrorAction Stop
    Write-Verbose "Exporting Active Directory inventory of '$($domain.DNSRoot)' to '$folder'."

    $userColumns = @(
        'Name', 'SamAccountName', 'UserPrincipalName', 'GivenName', 'Surname', 'DisplayName',
        'EmailAddress', 'Title', 'Department', 'Company', 'Office', 'OfficePhone', 'MobilePhone',
        'Manager', 'Enabled', 'LockedOut', 'PasswordNeverExpires', 'PasswordLastSet', 'LastLogonDate',
        'AccountExpirationDate', 'WhenCreated', 'WhenChanged', 'Description', 'MemberOf',
        'DistinguishedName', 'ObjectGUID', 'SID'
    )
    $groupColumns = @(
        'Name', 'SamAccountName', 'GroupCategory', 'GroupScope', 'Mail', 'Description', 'ManagedBy',
        'MemberOf', 'WhenCreated', 'WhenChanged', 'DistinguishedName', 'ObjectGUID', 'SID'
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
        'Name', 'DisplayName', 'GivenName', 'Sn', 'Mail', 'TelephoneNumber', 'Company', 'Department',
        'Title', 'Description', 'MemberOf', 'WhenCreated', 'WhenChanged', 'DistinguishedName', 'ObjectGUID'
    )
    $gpoColumns = @(
        'DisplayName', 'Id', 'GpoStatus', 'Description', 'Owner', 'CreationTime', 'ModificationTime',
        'UserDSVersion', 'UserSysvolVersion', 'ComputerDSVersion', 'ComputerSysvolVersion', 'WmiFilter'
    )

    # Fixed order, so Groups is exported (and cached) before GroupMembers.
    $allTypes = @('Users', 'Groups', 'GroupMembers', 'Computers', 'OUs', 'Contacts', 'GPOs')
    $types    = @($allTypes | Where-Object { $Include -contains $_ })

    $groupCache = $null
    $results    = [System.Collections.Generic.List[object]]::new()
    $step       = 0

    foreach ($type in $types)
    {
        $step++
        Write-Progress -Id 0 -Activity 'Exporting Active Directory' -Status $type -PercentComplete ((($step - 1) / $types.Count) * 100)

        $path = Join-Path $folder "$type.csv"

        try
        {
            switch ($type)
            {
                'Users'
                {
                    $properties = if ($AllProperties) { '*' } else { $userColumns }
                    $records = @(Get-ADUser -Filter * -Properties $properties @searchParams | Sort-Object -Property Name)
                    $columns = @(Get-InventoryColumn -Records $records -Default $userColumns -All:$AllProperties)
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

                'GPOs'
                {
                    if (-not (Get-Module -ListAvailable -Name GroupPolicy -ErrorAction SilentlyContinue))
                    {
                        throw ("The GroupPolicy module (RSAT) is not installed. " +
                            "On Windows 10/11 run (elevated): Add-WindowsCapability -Online -Name 'Rsat.GroupPolicy.Management.Tools~~~~0.0.1.0'. " +
                            "On Windows Server run: Install-WindowsFeature GPMC.")
                    }
                    Import-Module GroupPolicy -ErrorAction Stop -Verbose:$false

                    if ($adParams.ContainsKey('Credential'))
                    {
                        Write-Warning 'GPOs are read with your current credentials, because Get-GPO does not support -Credential.'
                    }

                    $gpoParams = @{ All = $true; Domain = $domain.DNSRoot; ErrorAction = 'Stop' }
                    if ($Server) { $gpoParams.Server = $Server }

                    $records = @(Get-GPO @gpoParams | Sort-Object -Property DisplayName | ForEach-Object {
                        [pscustomobject][ordered]@{
                            DisplayName           = $_.DisplayName
                            Id                    = $_.Id
                            GpoStatus             = [string]$_.GpoStatus
                            Description           = $_.Description
                            Owner                 = $_.Owner
                            CreationTime          = $_.CreationTime
                            ModificationTime      = $_.ModificationTime
                            UserDSVersion         = $_.User.DSVersion
                            UserSysvolVersion     = $_.User.SysvolVersion
                            ComputerDSVersion     = $_.Computer.DSVersion
                            ComputerSysvolVersion = $_.Computer.SysvolVersion
                            WmiFilter             = if ($_.WmiFilter) { $_.WmiFilter.Name } else { $null }
                        }
                    })
                    $columns = $gpoColumns
                }
            }

            Write-InventoryCsv -Records $records -Columns $columns -Path $path -Encoding $encoding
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
