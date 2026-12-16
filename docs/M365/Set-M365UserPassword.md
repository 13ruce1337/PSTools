# Set-M365UserPassword

## SYNOPSIS

Resets the password of one or more Microsoft 365 (Entra ID) users.

## SYNTAX

### __AllParameterSets

```
Set-M365UserPassword [-UserPrincipalName] <string[]> [-Password <securestring>]
 [-PasswordLength <int>] [-NoPasswordChangeRequired] [-RequireMfaBeforeChange] [-Force] [-WhatIf]
 [-Confirm] [<CommonParameters>]
```

## ALIASES

This cmdlet has the following aliases,
  {{Insert list of aliases}}

## DESCRIPTION

Resets the password of each user through Microsoft Graph by updating the
user's passwordProfile.

If -Password is not given, a random password is generated for each user
(16 characters by default, see -PasswordLength).
It contains upper case,
lower case, digit and symbol characters, avoids look-alike characters, and
is returned once in the GeneratedPassword property of the result.
Store or
hand it over securely; it cannot be retrieved later.

By default the user must change the password at the next sign-in.
Use
-NoPasswordChangeRequired to turn this off, or -RequireMfaBeforeChange to
also require MFA before the user can change it.

The user is looked up first.
Users synced from on-premises Active Directory
produce a warning, because the reset only succeeds when password writeback
is enabled in Entra Connect / Cloud Sync.

Each reset asks for confirmation (ConfirmImpact is High).
Use -Force to skip
the prompt, or -WhatIf to preview.
One result object is written per user.

## EXAMPLES

### EXAMPLE 1

Set-M365UserPassword -UserPrincipalName jdoe@contoso.com

Generates a random password for jdoe@contoso.com, returns it in
GeneratedPassword, and requires a change at the next sign-in.

### EXAMPLE 2

Set-M365UserPassword -UserPrincipalName jdoe@contoso.com -Password (Read-Host -AsSecureString 'New password')

Sets a password typed at the prompt.

### EXAMPLE 3

Import-Csv .\users.csv | Set-M365UserPassword -Force | Export-Csv .\reset-results.csv -NoTypeInformation

Resets the password of every user in a CSV with a UserPrincipalName column,
without prompting, and saves the results (including generated passwords).
Protect or delete the results file afterwards.

### EXAMPLE 4

Set-M365UserPassword -UserPrincipalName jdoe@contoso.com -RequireMfaBeforeChange -WhatIf

Shows what would happen without changing anything.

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

### -Force

Reset without asking for confirmation.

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

### -NoPasswordChangeRequired

Do not require the user to change the password at the next sign-in.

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

The new password as a SecureString.
If omitted, a random password is
generated per user.
When several users are processed, they all get this
same password.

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

### -PasswordLength

Length of generated passwords.
Default 16, allowed range 12-256.
Ignored
when -Password is given.

```yaml
Type: System.Int32
DefaultValue: 16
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

### -RequireMfaBeforeChange

Require the user to complete MFA before changing the password at the next
sign-in.
Cannot be combined with -NoPasswordChangeRequired.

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

### -UserPrincipalName

The user principal name (or object ID) of the user.
Accepts pipeline input,
including objects with a UserPrincipalName, UPN or Id property (for
example from Get-M365User or Import-Csv).

```yaml
Type: System.String[]
DefaultValue: ''
SupportsWildcards: false
Aliases:
- UPN
- Id
- UserId
- Identity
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

### System.String. Objects with a UserPrincipalName

{{ Fill in the Description }}

### System.String[]

{{ Fill in the Description }}

## OUTPUTS

### PSCustomObject with UserPrincipalName

{{ Fill in the Description }}

### System.Management.Automation.PSObject

{{ Fill in the Description }}

## NOTES

Microsoft Graph permissions (delegated): User.ReadWrite.All

The signed-in account also needs an Entra ID role that can reset the
target user's password: Helpdesk Administrator or Password Administrator
(non-admin users only), User Administrator or Authentication
Administrator, or Privileged Authentication Administrator (any user,
including admins).

Synced users can only be reset when password writeback is enabled.


## RELATED LINKS

{{ Fill in the related links here }}

