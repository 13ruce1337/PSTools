# Export-EntraInventory

## SYNOPSIS

Exports users, groups, group memberships, devices and contacts from Entra ID to CSV.

## SYNTAX

### __AllParameterSets

```
Export-EntraInventory [[-Include] <string[]>] [[-OutputPath] <string>] [-SyncedOnly]
 [<CommonParameters>]
```

## ALIASES

This cmdlet has the following aliases,
  {{Insert list of aliases}}

## DESCRIPTION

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
orgContact (AD uses user, group, computer and contact).
Entra ID has
no organizational units.

Use -SyncedOnly to export only objects synced from on-premises Active
Directory.
Without it, cloud-only objects and guests are included too,
which shows what exists only in Entra ID.

If one object type cannot be exported (for example, a permission is
missing), a warning is shown and the remaining types are still
exported.

CSV files are written as UTF-8 with a byte order mark, so Excel opens
them with the correct characters.

## EXAMPLES

### EXAMPLE 1

Export-EntraInventory

Exports all object types from the connected tenant to a new folder
in the current directory and returns a summary per object type.

### EXAMPLE 2

Export-EntraInventory -Include Users, Groups -SyncedOnly -OutputPath C:\Reports

Exports only synced users and groups to a new folder under C:\Reports.

### EXAMPLE 3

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

## PARAMETERS

### -Include

Object types to export.
Default: all of Users, Groups, GroupMembers,
Devices and Contacts.
Only the Graph permissions needed for these
types are requested.

```yaml
Type: System.String[]
DefaultValue: "@('Users', 'Groups', 'GroupMembers', 'Devices', 'Contacts')"
SupportsWildcards: false
Aliases: []
ParameterSets:
- Name: (All)
  Position: 0
  IsRequired: false
  ValueFromPipeline: false
  ValueFromPipelineByPropertyName: false
  ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -OutputPath

Folder in which the timestamped export folder is created.
Created if
it does not exist.
Default: the current file system directory.

```yaml
Type: System.String
DefaultValue: (Get-Location -PSProvider FileSystem).ProviderPath
SupportsWildcards: false
Aliases: []
ParameterSets:
- Name: (All)
  Position: 1
  IsRequired: false
  ValueFromPipeline: false
  ValueFromPipelineByPropertyName: false
  ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -SyncedOnly

Export only objects synced from on-premises Active Directory
(onPremisesSyncEnabled is true).
GroupMembers then covers synced
groups only.

```yaml
Type: System.Management.Automation.SwitchParameter
DefaultValue: False
SupportsWildcards: false
Aliases: []
ParameterSets:
- Name: (All)
  Position: Named
  IsRequired: false
  ValueFromPipeline: false
  ValueFromPipelineByPropertyName: false
  ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### CommonParameters

This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable,
-InformationAction, -InformationVariable, -OutBuffer, -OutVariable, -PipelineVariable,
-ProgressAction, -Verbose, -WarningAction, and -WarningVariable. For more information, see
[about_CommonParameters](https://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

## OUTPUTS

### PSCustomObject with ObjectType

{{ Fill in the Description }}

### System.Management.Automation.PSObject

{{ Fill in the Description }}

## NOTES

Requires the Microsoft.Graph.Authentication module.

Microsoft Graph permissions (delegated), requested per object type:

    Users         User.Read.All
    Groups        GroupMember.Read.All
    GroupMembers  GroupMember.Read.All, User.Read.All
    Devices       Device.Read.All
    Contacts      OrgContact.Read.All

These permissions may need admin consent.
Read access is enough; no
changes are made to Entra ID.


## RELATED LINKS

{{ Fill in the related links here }}

