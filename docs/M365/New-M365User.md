# New-M365User

## SYNOPSIS

Creates a new Microsoft 365 (Entra ID) user.

## SYNTAX

### __AllParameterSets

```
New-M365User [-UserPrincipalName] <string> [-FirstName <string>] [-LastName <string>]
 [-DisplayName <string>] [-Password <securestring>] [-UsageLocation <string>]
 [-NoPasswordChangeRequired] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## ALIASES

This cmdlet has the following aliases,
  {{Insert list of aliases}}

## DESCRIPTION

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
UPN exists.
By default the user must change the password at the first
sign-in.

No licenses are assigned.
Set -UsageLocation if you plan to assign
licenses, because Microsoft 365 requires it for license assignment.

Returns an object per created user.
When the password was generated it is
included, in plain text, in the GeneratedPassword property.
It is not
stored anywhere else, so save it before closing the session.

## EXAMPLES

### EXAMPLE 1

New-M365User -UserPrincipalName jane.doe@contoso.com -FirstName Jane -LastName Doe

Creates Jane Doe with a generated password that must be changed at first sign-in.

### EXAMPLE 2

New-M365User jane.doe@contoso.com -DisplayName 'Jane Doe (Sales)' -UsageLocation US

### EXAMPLE 3

$pw = Read-Host -AsSecureString -Prompt 'Password'
New-M365User -UserPrincipalName jane.doe@contoso.com -Password $pw

### EXAMPLE 4

Import-Csv .\newusers.csv | New-M365User -UsageLocation US | Export-Csv .\created.csv -NoTypeInformation

The CSV needs a UserPrincipalName column, and may have FirstName, LastName,
DisplayName and UsageLocation columns.
The output includes the generated
passwords, so protect the resulting file.

### EXAMPLE 5

New-M365User -UserPrincipalName jane.doe@contoso.com -WhatIf

## PARAMETERS

### -Confirm

Prompts you for confirmation before running the cmdlet.

```yaml
Type: System.Management.Automation.SwitchParameter
DefaultValue: ''
SupportsWildcards: false
Aliases:
- cf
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

### -DisplayName

The name shown in the address book.
Defaults to "<FirstName> <LastName>",
or to the part of the UPN before the @ when no names are given.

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
  ValueFromPipelineByPropertyName: true
  ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -FirstName

The user's first (given) name.

```yaml
Type: System.String
DefaultValue: ''
SupportsWildcards: false
Aliases:
- GivenName
ParameterSets:
- Name: (All)
  Position: Named
  IsRequired: false
  ValueFromPipeline: false
  ValueFromPipelineByPropertyName: true
  ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -LastName

The user's last name (surname).

```yaml
Type: System.String
DefaultValue: ''
SupportsWildcards: false
Aliases:
- Surname
ParameterSets:
- Name: (All)
  Position: Named
  IsRequired: false
  ValueFromPipeline: false
  ValueFromPipelineByPropertyName: true
  ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -NoPasswordChangeRequired

Do not require the user to change the password at the first sign-in.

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

### -Password

The initial password, as a SecureString.
It must meet the tenant's
password complexity rules.
When omitted, a random password is generated.
When piping several users, every user gets this same password.

```yaml
Type: System.Security.SecureString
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

### -UsageLocation

Two-letter country code (ISO 3166-1 alpha-2), for example US or GB.
Required before licenses can be assigned.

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
  ValueFromPipelineByPropertyName: true
  ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -UserPrincipalName

The sign-in name of the new user, for example jane.doe@contoso.com.
The
domain must be a verified domain in the tenant.

```yaml
Type: System.String
DefaultValue: ''
SupportsWildcards: false
Aliases:
- UPN
ParameterSets:
- Name: (All)
  Position: 0
  IsRequired: true
  ValueFromPipeline: true
  ValueFromPipelineByPropertyName: true
  ValueFromRemainingArguments: false
DontShow: false
AcceptedValues: []
HelpMessage: ''
```

### -WhatIf

Runs the command in a mode that only reports what would happen without performing the actions.

```yaml
Type: System.Management.Automation.SwitchParameter
DefaultValue: ''
SupportsWildcards: false
Aliases:
- wi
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

### System.String

{{ Fill in the Description }}

## OUTPUTS

## NOTES

Requires the Microsoft.Graph.Authentication module and the delegated scope:
    User.ReadWrite.All
The signed-in account needs a role that can create users, such as
User Administrator.
An existing Graph session is reused when it already has the scope.


## RELATED LINKS

{{ Fill in the related links here }}

