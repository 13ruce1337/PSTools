# Get-M365AdminMfaReport

## SYNOPSIS

Reports the MFA registration status of every Entra ID directory role holder.

## SYNTAX

### __AllParameterSets

```
Get-M365AdminMfaReport [[-OutputPath] <string>] [-IncludeEligible] [-Export] [<CommonParameters>]
```

## ALIASES

This cmdlet has the following aliases,
  {{Insert list of aliases}}

## DESCRIPTION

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
                               AdminAgents / HelpdeskAgents.
Its members live in the
                               partner's tenant, so their MFA cannot be read here.

Each row also includes LastSignIn, the user's last interactive sign-in
(local time).
An empty LastSignIn means the user has never signed in, or
sign-in data is not available in this tenant (a warning is shown).
Use it
to tell accounts that never set up MFA apart from accounts that are unused.

Report objects are written to the pipeline.
Use -Export to also save
them to a CSV file in -OutputPath.

## EXAMPLES

### EXAMPLE 1

Get-M365AdminMfaReport | Format-Table -AutoSize

### EXAMPLE 2

Get-M365AdminMfaReport -Export

Exports the report to a CSV file in $env:TEMP\PSTools.

### EXAMPLE 3

Get-M365AdminMfaReport -IncludeEligible -Export -OutputPath C:\Temp

### EXAMPLE 4

Get-M365AdminMfaReport | Where-Object MfaStatus -notin 'Enabled', 'Phishing-resistant'

### EXAMPLE 5

Get-M365AdminMfaReport |
    Where-Object { $_.MfaStatus -in 'Disabled', 'Weak (phone only)' -and
                   (-not $_.LastSignIn -or $_.LastSignIn -lt (Get-Date).AddDays(-30)) }

Lists admins without app/token-based MFA who have not signed in for 30 days
(or ever).
These are often accounts that were set up but never used.

## PARAMETERS

### -Export

Also write the report to a CSV file in -OutputPath.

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

### -IncludeEligible

Also include PIM eligible role assignments (requires Entra ID P2).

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

### -OutputPath

Folder for the CSV export when -Export is used.
Created if it does not exist.
Default: $env:TEMP\PSTools

```yaml
Type: System.String
DefaultValue: (Join-Path $env:TEMP 'PSTools')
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

### CommonParameters

This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable,
-InformationAction, -InformationVariable, -OutBuffer, -OutVariable, -PipelineVariable,
-ProgressAction, -Verbose, -WarningAction, and -WarningVariable. For more information, see
[about_CommonParameters](https://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

## OUTPUTS

## NOTES

Requires the Microsoft.Graph.Authentication module and the delegated scopes:
    User.Read.All, RoleManagement.Read.Directory, GroupMember.Read.All,
    UserAuthenticationMethod.Read.All, AuditLog.Read.All
An existing Graph session with these scopes is reused.

LastSignIn comes from the user's signInActivity, which requires an
Entra ID P1/P2 license and a role that can read sign-in logs (for
example Global Reader, Reports Reader or Security Reader).
If it cannot
be read, LastSignIn is left empty and the rest of the report still runs.
Entra ID updates this value with a delay of up to a few hours.


## RELATED LINKS

{{ Fill in the related links here }}

