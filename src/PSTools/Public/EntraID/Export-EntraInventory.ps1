function Export-EntraInventory
{
    <#
    .SYNOPSIS
        Exports users, groups, group memberships, devices and contacts from Entra ID to CSV.

    .DESCRIPTION
        Reads objects from Entra ID through Microsoft Graph and writes one CSV
        file per object type into a new, timestamped folder under -OutputPath
        (the current directory by default), for example:

            .\EntraInventory_contoso.com_20250101_120000\Users.csv

        It is the Entra ID counterpart of Export-ADInventory, so the two
        exports can be compared.

        Object types (select with -Include; all are exported by default):

            Users         /users (members and guests)
            Groups        /groups
            GroupMembers  One row per group/member pair (direct members), for every group in scope
            Devices       /devices
            Contacts      /contacts (organizational contacts)

        Values are converted so they are readable in a spreadsheet:
        multi-valued properties (such as ProxyAddresses) are joined with '; '
        and dates use 'yyyy-MM-dd HH:mm:ss' (local time).

        Groups include a calculated GroupType column: Microsoft 365, Security,
        Mail-enabled security or Distribution, with ' (dynamic)' appended for
        dynamic membership groups.

        Comparing with Export-ADInventory: these columns match columns of the
        Active Directory export:

            Entra ID column                AD column         Object types
            OnPremisesImmutableId          ImmutableId       Users
            OnPremisesSecurityIdentifier   SID               Users, Groups, Devices (Computers)
            OnPremisesSamAccountName       SamAccountName    Users, Groups
            OnPremisesUserPrincipalName    UserPrincipalName Users
            OnPremisesDistinguishedName    DistinguishedName Users
            ProxyAddresses                 ProxyAddresses    Users, Groups, Contacts

        In GroupMembers, MemberObjectType is user, group, device or
        orgContact (AD uses user, group, computer and contact). Entra ID has
        no organizational units.

        Use -SyncedOnly to export only objects synced from on-premises Active
        Directory. Without it, cloud-only objects and guests are included too,
        which shows what exists only in Entra ID.

        If one object type cannot be exported (for example, a permission is
        missing), a warning is shown and the remaining types are still
        exported.

        CSV files are written as UTF-8 with a byte order mark, so Excel opens
        them with the correct characters.

    .PARAMETER Include
        Object types to export. Default: all of Users, Groups, GroupMembers,
        Devices and Contacts. Only the Graph permissions needed for these
        types are requested.

    .PARAMETER OutputPath
        Folder in which the timestamped export folder is created. Created if
        it does not exist. Default: the current file system directory.

    .PARAMETER SyncedOnly
        Export only objects synced from on-premises Active Directory
        (onPremisesSyncEnabled is true). GroupMembers then covers synced
        groups only.

    .EXAMPLE
        Export-EntraInventory

        Exports all object types from the connected tenant to a new folder
        in the current directory and returns a summary per object type.

    .EXAMPLE
        Export-EntraInventory -Include Users, Groups -SyncedOnly -OutputPath C:\Reports

        Exports only synced users and groups to a new folder under C:\Reports.

    .EXAMPLE
        $ad    = Export-ADInventory -Include Users
        $entra = Export-EntraInventory -Include Users
        $adUsers    = Import-Csv ($ad    | Where-Object ObjectType -eq 'Users').Path
        $entraUsers = Import-Csv ($entra | Where-Object ObjectType -eq 'Users').Path

        $synced = @{}
        $entraUsers | Where-Object OnPremisesImmutableId | ForEach-Object { $synced[$_.OnPremisesImmutableId] = $_ }

        $adUsers | Where-Object { -not $synced.ContainsKey($_.ImmutableId) } |
            Select-Object Name, SamAccountName, UserPrincipalName, Enabled, DistinguishedName

        Exports users from both directories and lists the AD users that have
        no synced counterpart in Entra ID.

    .OUTPUTS
        PSCustomObject with ObjectType, Count, Path and Error for each exported object type.

    .NOTES
        Requires the Microsoft.Graph.Authentication module.

        Microsoft Graph permissions (delegated), requested per object type:

            Users         User.Read.All
            Groups        GroupMember.Read.All
            GroupMembers  GroupMember.Read.All, User.Read.All
            Devices       Device.Read.All
            Contacts      OrgContact.Read.All

        These permissions may need admin consent. Read access is enough; no
        changes are made to Entra ID.
    #>
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [ValidateSet('Users', 'Groups', 'GroupMembers', 'Devices', 'Contacts')]
        [string[]]$Include = @('Users', 'Groups', 'GroupMembers', 'Devices', 'Contacts'),

        # Current file system directory, even if the current location is on another
        # provider's drive (such as AD: or HKLM:).
        [ValidateNotNullOrEmpty()]
        [string]$OutputPath = (Get-Location -PSProvider FileSystem).ProviderPath,

        [switch]$SyncedOnly
    )

    #region Helpers

    function ConvertTo-CsvValue
    {
        param($Value)

        if ($null -eq $Value) { return $null }
        if ($Value -is [string]) { return $Value }
        if ($Value -is [byte[]]) { return "[binary: $($Value.Length) bytes]" }
        if ($Value -is [DateTimeOffset]) { return $Value.LocalDateTime.ToString('yyyy-MM-dd HH:mm:ss') }
        if ($Value -is [datetime])
        {
            if ($Value.Kind -eq [DateTimeKind]::Utc) { $Value = $Value.ToLocalTime() }
            return $Value.ToString('yyyy-MM-dd HH:mm:ss')
        }

        if ($Value -is [System.Collections.IEnumerable])
        {
            $items = foreach ($item in $Value) { ConvertTo-CsvValue -Value $item }
            return (@($items | Where-Object { -not [string]::IsNullOrEmpty($_) }) -join '; ')
        }

        return [string]$Value
    }

    function ConvertTo-LocalDate
    {
        # Graph returns dates as ISO 8601 strings in UTC; show them in local time like the AD export.
        param([string]$Value)

        $parsed = [DateTimeOffset]::MinValue
        $styles = [System.Globalization.DateTimeStyles]::AssumeUniversal
        if ([DateTimeOffset]::TryParse($Value, [System.Globalization.CultureInfo]::InvariantCulture, $styles, [ref]$parsed))
        {
            return $parsed
        }
        return $Value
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
                    if ($value -is [string] -and $column -like '*DateTime') { $value = ConvertTo-LocalDate -Value $value }
                    $row[$column] = ConvertTo-CsvValue -Value $value
                }
                [pscustomobject]$row
            } |
            Export-Csv @csvParams
    }

    function Get-GraphCollection
    {
        # Returns every item of a Graph collection, following @odata.nextLink.
        param([string]$Uri)

        $next = $Uri
        while ($next)
        {
            $response = Invoke-MgGraphRequest -Method GET -Uri $next -OutputType PSObject -ErrorAction Stop
            foreach ($item in @($response.value))
            {
                if ($null -ne $item) { $item }
            }
            $next = $response.'@odata.nextLink'
        }
    }

    function ConvertTo-ColumnName
    {
        # Graph property name (camelCase) -> CSV column name (PascalCase).
        param([string]$Name)
        return $Name.Substring(0, 1).ToUpperInvariant() + $Name.Substring(1)
    }

    function Get-GroupType
    {
        param($Record)

        $groupTypes = @($Record.groupTypes)
        $type = if ($groupTypes -contains 'Unified') { 'Microsoft 365' }
                elseif ($Record.securityEnabled -and $Record.mailEnabled) { 'Mail-enabled security' }
                elseif ($Record.securityEnabled) { 'Security' }
                else { 'Distribution' }

        if ($groupTypes -contains 'DynamicMembership') { $type += ' (dynamic)' }
        return $type
    }

    #endregion

    # Fixed order, so Groups is exported (and cached) before GroupMembers.
    $allTypes = @('Users', 'Groups', 'GroupMembers', 'Devices', 'Contacts')
    $types    = @($allTypes | Where-Object { $Include -contains $_ })

    $typeScopes = @{
        Users        = @('User.Read.All')
        Groups       = @('GroupMember.Read.All')
        GroupMembers = @('GroupMember.Read.All', 'User.Read.All')
        Devices      = @('Device.Read.All')
        Contacts     = @('OrgContact.Read.All')
    }
    $scopes = @($types | ForEach-Object { $typeScopes[$_] } | Select-Object -Unique)

    Assert-MgGraphConnection -Scopes $scopes

    # Name the folder after the tenant's default domain (fall back to the tenant ID).
    $tenantName = $null
    try
    {
        $organization = @(Get-GraphCollection -Uri 'https://graph.microsoft.com/v1.0/organization?$select=id,displayName,verifiedDomains')
        if ($organization.Count -gt 0)
        {
            $tenantName = @($organization[0].verifiedDomains | Where-Object { $_.isDefault } | ForEach-Object { $_.name })[0]
        }
    }
    catch
    {
        Write-Verbose "Could not read the tenant's default domain: $($_.Exception.Message)"
    }
    if (-not $tenantName)
    {
        $context = Get-MgContext
        $tenantName = if ($context -and $context.TenantId) { $context.TenantId } else { 'tenant' }
    }
    $tenantName = $tenantName -replace '[\\/:*?"<>|]', '_'

    $encoding = if ($PSVersionTable.PSEdition -eq 'Core') { 'utf8BOM' } else { 'UTF8' }

    $stamp  = Get-Date -Format 'yyyyMMdd_HHmmss'
    $folder = Join-Path $OutputPath "EntraInventory_$($tenantName)_$stamp"
    $null = New-Item -Path $folder -ItemType Directory -Force -ErrorAction Stop
    Write-Verbose "Exporting Entra ID inventory of '$tenantName' to '$folder'."

    # Graph properties requested per type; the CSV columns use the same names in PascalCase, in this order.
    $userProperties = @(
        'displayName', 'userPrincipalName', 'givenName', 'surname', 'mail', 'proxyAddresses', 'jobTitle',
        'department', 'companyName', 'officeLocation', 'businessPhones', 'mobilePhone', 'accountEnabled',
        'userType', 'createdDateTime', 'lastPasswordChangeDateTime', 'onPremisesSyncEnabled',
        'onPremisesLastSyncDateTime', 'onPremisesImmutableId', 'onPremisesSecurityIdentifier',
        'onPremisesSamAccountName', 'onPremisesUserPrincipalName', 'onPremisesDomainName',
        'onPremisesDistinguishedName', 'id'
    )
    $groupProperties = @(
        'displayName', 'description', 'mail', 'mailNickname', 'proxyAddresses', 'mailEnabled',
        'securityEnabled', 'groupTypes', 'membershipRule', 'createdDateTime', 'onPremisesSyncEnabled',
        'onPremisesLastSyncDateTime', 'onPremisesSamAccountName', 'onPremisesSecurityIdentifier',
        'onPremisesDomainName', 'onPremisesNetBiosName', 'id'
    )
    $deviceProperties = @(
        'displayName', 'operatingSystem', 'operatingSystemVersion', 'trustType', 'accountEnabled',
        'isCompliant', 'isManaged', 'approximateLastSignInDateTime', 'registrationDateTime',
        'onPremisesSyncEnabled', 'onPremisesLastSyncDateTime', 'onPremisesSecurityIdentifier',
        'deviceId', 'id'
    )
    $contactProperties = @(
        'displayName', 'givenName', 'surname', 'mail', 'proxyAddresses', 'companyName', 'department',
        'jobTitle', 'onPremisesSyncEnabled', 'onPremisesLastSyncDateTime', 'id'
    )
    $memberProperties = @(
        'id', 'displayName', 'userPrincipalName', 'mail', 'onPremisesSamAccountName', 'onPremisesSecurityIdentifier'
    )

    $userColumns    = @($userProperties    | ForEach-Object { ConvertTo-ColumnName -Name $_ })
    $deviceColumns  = @($deviceProperties  | ForEach-Object { ConvertTo-ColumnName -Name $_ })
    $contactColumns = @($contactProperties | ForEach-Object { ConvertTo-ColumnName -Name $_ })

    # GroupType is calculated, so it is a column but not a Graph property; place it after DisplayName.
    $groupColumns = @(
        @($groupProperties | ForEach-Object { ConvertTo-ColumnName -Name $_ }) | ForEach-Object {
            $_
            if ($_ -eq 'DisplayName') { 'GroupType' }
        }
    )
    $groupComputed = @{ GroupType = ${function:Get-GroupType} }

    $groupMemberColumns = @(
        'GroupDisplayName', 'GroupOnPremisesSamAccountName', 'GroupId',
        'MemberDisplayName', 'MemberUserPrincipalName', 'MemberMail', 'MemberObjectType',
        'MemberOnPremisesSamAccountName', 'MemberOnPremisesSecurityIdentifier', 'MemberId'
    )

    $graphBase = 'https://graph.microsoft.com/v1.0'

    $groupCache = $null
    $results    = [System.Collections.Generic.List[object]]::new()
    $step       = 0

    foreach ($type in $types)
    {
        $step++
        Write-Progress -Id 0 -Activity 'Exporting Entra ID' -Status $type -PercentComplete ((($step - 1) / $types.Count) * 100)

        $path     = Join-Path $folder "$type.csv"
        $computed = @{}

        try
        {
            switch ($type)
            {
                'Users'
                {
                    $uri = "$graphBase/users?`$select=$($userProperties -join ',')&`$top=999"
                    $records = @(Get-GraphCollection -Uri $uri)
                    if ($SyncedOnly) { $records = @($records | Where-Object { $_.onPremisesSyncEnabled -eq $true }) }
                    $records = @($records | Sort-Object -Property userPrincipalName)
                    $columns = $userColumns
                }

                'Groups'
                {
                    $uri = "$graphBase/groups?`$select=$($groupProperties -join ',')&`$top=999"
                    $records = @(Get-GraphCollection -Uri $uri)
                    if ($SyncedOnly) { $records = @($records | Where-Object { $_.onPremisesSyncEnabled -eq $true }) }
                    $records = @($records | Sort-Object -Property displayName)
                    $columns = $groupColumns
                    $computed = $groupComputed
                    $groupCache = $records
                }

                'GroupMembers'
                {
                    $groups = $groupCache
                    if ($null -eq $groups)
                    {
                        $uri = "$graphBase/groups?`$select=id,displayName,onPremisesSamAccountName,onPremisesSyncEnabled&`$top=999"
                        $groups = @(Get-GraphCollection -Uri $uri)
                        if ($SyncedOnly) { $groups = @($groups | Where-Object { $_.onPremisesSyncEnabled -eq $true }) }
                        $groups = @($groups | Sort-Object -Property displayName)
                    }

                    $rows = [System.Collections.Generic.List[object]]::new()
                    $index = 0
                    foreach ($group in $groups)
                    {
                        $index++
                        Write-Progress -Id 1 -ParentId 0 -Activity 'Reading group members' -Status $group.displayName -PercentComplete (($index / [math]::Max($groups.Count, 1)) * 100)

                        $uri = "$graphBase/groups/$($group.id)/members?`$select=$($memberProperties -join ',')&`$top=999"
                        $members = @(Get-GraphCollection -Uri $uri | Sort-Object -Property displayName)

                        foreach ($member in $members)
                        {
                            # Calculated outside the hashtable: a comma inside a hashtable
                            # literal passed directly to a method call (such as
                            # $rows.Add(@{ ... })) is parsed as a method argument separator.
                            $memberType = ([string]$member.'@odata.type') -replace '^#microsoft\.graph\.', ''

                            $row = [pscustomobject][ordered]@{
                                GroupDisplayName                   = $group.displayName
                                GroupOnPremisesSamAccountName      = $group.onPremisesSamAccountName
                                GroupId                            = $group.id
                                MemberDisplayName                  = $member.displayName
                                MemberUserPrincipalName            = $member.userPrincipalName
                                MemberMail                         = $member.mail
                                MemberObjectType                   = $memberType
                                MemberOnPremisesSamAccountName     = $member.onPremisesSamAccountName
                                MemberOnPremisesSecurityIdentifier = $member.onPremisesSecurityIdentifier
                                MemberId                           = $member.id
                            }
                            $rows.Add($row)
                        }
                    }
                    Write-Progress -Id 1 -ParentId 0 -Activity 'Reading group members' -Completed

                    $records = $rows.ToArray()
                    $columns = $groupMemberColumns
                }

                'Devices'
                {
                    $uri = "$graphBase/devices?`$select=$($deviceProperties -join ',')&`$top=999"
                    $records = @(Get-GraphCollection -Uri $uri)
                    if ($SyncedOnly) { $records = @($records | Where-Object { $_.onPremisesSyncEnabled -eq $true }) }
                    $records = @($records | Sort-Object -Property displayName)
                    $columns = $deviceColumns
                }

                'Contacts'
                {
                    $uri = "$graphBase/contacts?`$select=$($contactProperties -join ',')&`$top=999"
                    $records = @(Get-GraphCollection -Uri $uri)
                    if ($SyncedOnly) { $records = @($records | Where-Object { $_.onPremisesSyncEnabled -eq $true }) }
                    $records = @($records | Sort-Object -Property displayName)
                    $columns = $contactColumns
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
            $message = $_.Exception.Message
            if ($message -match '403|Forbidden|Authorization_RequestDenied|Insufficient privileges')
            {
                $message += " Check that the $($typeScopes[$type] -join ', ') permission(s) were granted (admin consent may be required)."
            }

            Write-Warning "Could not export $($type): $message"
            $results.Add([pscustomobject][ordered]@{
                ObjectType = $type
                Count      = $null
                Path       = $null
                Error      = $message
            })
        }
    }

    Write-Progress -Id 0 -Activity 'Exporting Entra ID' -Completed

    Write-Host "Entra ID inventory exported to: $folder" -ForegroundColor Green
    $results
}
