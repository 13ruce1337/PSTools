# Export-ADInventory

## SYNOPSIS

Exports users, groups, group memberships, computers, OUs and contacts from Active Directory to CSV.

## SYNTAX

### __AllParameterSets

```
Export-ADInventory [[-Include] <string[]>] [[-OutputPath] <string>] [[-SearchBase] <string>]
 [[-Server] <string>] [[-Credential] <pscredential>] [-AllProperties] [<CommonParameters>]
```

## ALIASES

This cmdlet has the following aliases,
  {{Insert list of aliases}}

## DESCRIPTION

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
otherwise the base64 of ObjectGUID.
If your Entra Connect installation
uses a different source anchor attribute, ImmutableId will not match.

GroupMembers lists the direct members of each group in scope; members
are found anywhere in the domain.
It is based on the memberOf
attribute, so primary-group membership (typically "Domain Users" and
"Domain Computers") is not included, and there is no 5000-member limit
as with Get-ADGroupMember.

If one object type cannot be exported (for example, access is denied),
a warning is shown and the remaining types are still exported.

CSV files are written as UTF-8 with a byte order mark, so Excel opens
them with the correct characters.

Running from a computer that is not joined to the domain (for example,
an Entra ID joined computer or a computer in another domain): pass
-Server and -Credential.
The ActiveDirectory module connects to
Active Directory Web Services (ADWS) on TCP port 9389 of the domain
controller, so that port must be reachable; a working ping is not
enough.
If the connection fails, the error includes hints for the
likely cause.

## EXAMPLES

### EXAMPLE 1

Export-ADInventory

Exports all object types from the current domain to a new folder in
the current directory and returns a summary per object type.

### EXAMPLE 2

Export-ADInventory -Include Users, Computers -OutputPath C:\Reports

Exports only users and computers to a new folder under C:\Reports.

### EXAMPLE 3

Export-ADInventory -SearchBase 'OU=Sales,DC=contoso,DC=com' -AllProperties

Exports every attribute of the objects under the Sales OU.

### EXAMPLE 4

Export-ADInventory -Server dc01.contoso.com -Credential (Get-Credential)

Exports from a specific domain controller using other credentials.

### EXAMPLE 5

Test-NetConnection dc01.corp.contoso.com -Port 9389
Export-ADInventory -Server dc01.corp.contoso.com -Credential (Get-Credential 'CORP\username')

From a computer that is not joined to the domain (for example, Entra ID
joined): checks that Active Directory Web Services is reachable, then
exports using an account from that domain.

### EXAMPLE 6

$export = Export-ADInventory -Include Users
$adUsers = Import-Csv ($export | Where-Object ObjectType -eq 'Users').Path
$adUsers | Where-Object ImmutableId -eq 'Ab12Cd34Ef56Gh78Ij90Kl=='

Exports users and finds the AD user matching an Entra ID user's
onPremisesImmutableId.

## PARAMETERS

### -AllProperties

Export every attribute of each object in addition to the curated set.
Not applied to GroupMembers.
Files can be large.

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

### -Credential

Credentials for Active Directory queries, as DOMAIN\user or
user@domain.fqdn.
Required when this computer is not joined to the
domain, because your current sign-in is not valid there.
Default: the current user.

```yaml
Type: System.Management.Automation.PSCredential
DefaultValue: '[System.Management.Automation.PSCredential]::Empty'
SupportsWildcards: false
Aliases: []
ParameterSets:
- Name: (All)
  Position: 4
  IsRequired: false
  ValueFromPipeline: false
  ValueFromPipelineByPropertyName: false
  ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -Include

Object types to export.
Default: all of Users, Groups, GroupMembers,
Computers, OUs and Contacts.

```yaml
Type: System.String[]
DefaultValue: "@('Users', 'Groups', 'GroupMembers', 'Computers', 'OUs', 'Contacts')"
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
Default: the current file system directory (also
when the current location is the AD: drive).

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

### -SearchBase

Distinguished name of an OU or container to limit Users, Groups,
Computers, OUs and Contacts to.
GroupMembers covers the groups found
under it.

```yaml
Type: System.String
DefaultValue: ''
SupportsWildcards: false
Aliases: []
ParameterSets:
- Name: (All)
  Position: 2
  IsRequired: false
  ValueFromPipeline: false
  ValueFromPipelineByPropertyName: false
  ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -Server

Domain controller or domain to query: the fully qualified name of a
domain controller (for example dc01.corp.contoso.com) or the domain's
DNS name (for example corp.contoso.com).
Prefer a fully qualified name
over a short host name or IP address; with an IP address Kerberos
cannot be used.
Required when this computer is not joined to the
domain.
Default: a domain controller in the current user's domain.

```yaml
Type: System.String
DefaultValue: ''
SupportsWildcards: false
Aliases: []
ParameterSets:
- Name: (All)
  Position: 3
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

Requires the ActiveDirectory module (RSAT: Active Directory Domain
Services tools), and network access to Active Directory Web Services
(TCP 9389) on a domain controller.

Read access is enough; no changes are made to Active Directory.
Most
attributes can be read by any authenticated domain user, but some
(such as confidential or LAPS attributes) are only returned with
additional rights.

No Microsoft Graph permissions are required.


## RELATED LINKS

{{ Fill in the related links here }}

