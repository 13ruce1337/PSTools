# Get-M365Room

## SYNOPSIS

Gets Microsoft 365 room mailboxes and the room lists they belong to.

## SYNTAX

### Rooms (Default)

```
Get-M365Room [[-RoomList] <string[]>] [-Name <string>] [-Basic] [-UserPrincipalName <string>]
 [<CommonParameters>]
```

### RoomLists

```
Get-M365Room [[-RoomList] <string[]>] -ListRoomLists [-UserPrincipalName <string>]
 [<CommonParameters>]
```

## ALIASES

This cmdlet has the following aliases,
  {{Insert list of aliases}}

## DESCRIPTION

Returns room mailboxes from Exchange Online with the room lists
(locations/buildings) each room belongs to and, by default, room details
(capacity, building, floor, city) from Get-Place.

Every row has the same columns.
RoomList contains all room lists the room
belongs to, joined with '; ', and is empty when the room is not in any
room list.

Use -RoomList to only return rooms in matching room lists, and
-ListRoomLists to return the room lists themselves instead of rooms.

## EXAMPLES

### EXAMPLE 1

Get-M365Room

Lists all rooms with their room lists and room details.

### EXAMPLE 2

Get-M365Room -Name '*Conf*'

Lists rooms whose name contains "Conf".

### EXAMPLE 3

Get-M365Room -RoomList '*Dallas*'

Lists the rooms in every room list whose name contains "Dallas".

### EXAMPLE 4

Get-M365Room -ListRoomLists

Lists all room lists with the number of rooms in each.

### EXAMPLE 5

Get-M365Room -Basic | Export-Csv -Path .\rooms.csv -NoTypeInformation

Exports room names, addresses and room lists without the Get-Place lookup.

## PARAMETERS

### -Basic

Skips the Get-Place lookup and omits the Capacity, Building, Floor and
City columns.
Faster on large tenants.

```yaml
Type: System.Management.Automation.SwitchParameter
DefaultValue: False
SupportsWildcards: false
Aliases: []
ParameterSets:
- Name: Rooms
  Position: Named
  IsRequired: false
  ValueFromPipeline: false
  ValueFromPipelineByPropertyName: false
  ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -ListRoomLists

Returns room lists (Name, DisplayName, PrimarySmtpAddress, RoomCount)
instead of rooms, including room lists with no rooms.

```yaml
Type: System.Management.Automation.SwitchParameter
DefaultValue: False
SupportsWildcards: false
Aliases: []
ParameterSets:
- Name: RoomLists
  Position: Named
  IsRequired: true
  ValueFromPipeline: false
  ValueFromPipelineByPropertyName: false
  ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -Name

Wildcard filter matched against the room Name or DisplayName.

```yaml
Type: System.String
DefaultValue: '*'
SupportsWildcards: false
Aliases: []
ParameterSets:
- Name: Rooms
  Position: Named
  IsRequired: false
  ValueFromPipeline: false
  ValueFromPipelineByPropertyName: false
  ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -RoomList

One or more wildcard patterns matched against the room list Name,
DisplayName or PrimarySmtpAddress.
Only rooms in a matching room list are
returned.
With -ListRoomLists, filters the room lists that are returned.
Accepts pipeline input by property name (RoomList).

```yaml
Type: System.String[]
DefaultValue: ''
SupportsWildcards: false
Aliases: []
ParameterSets:
- Name: (All)
  Position: 0
  IsRequired: false
  ValueFromPipeline: false
  ValueFromPipelineByPropertyName: true
  ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -UserPrincipalName

Optional UPN used if a new Exchange Online connection is required.

```yaml
Type: System.String
DefaultValue: ''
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

### System.String[]

{{ Fill in the Description }}

## OUTPUTS

### System.Management.Automation.PSCustomObject

Rooms: Name

{{ Fill in the Description }}

## NOTES

## RELATED LINKS

{{ Fill in the related links here }}

