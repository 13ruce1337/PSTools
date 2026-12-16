# Changelog

## [Unreleased]

### Added
- M365: `New-M365User`. Creates a cloud user through Microsoft Graph from a
  `-UserPrincipalName`, with optional `-FirstName`, `-LastName`,
  `-DisplayName`, `-Password` and `-UsageLocation`. The display name defaults
  to first and last name, or to the UPN prefix, and the mail nickname is built
  from the UPN prefix. When `-Password` is not given, a random 16-character
  password is generated and returned once in the `GeneratedPassword` property.
  Users must change the password at first sign-in unless
  `-NoPasswordChangeRequired` is used. Checks that the UPN is not already in
  use, supports `-WhatIf` / `-Confirm`, accepts pipeline input by property
  name (for example from `Import-Csv`), and requests the `User.ReadWrite.All`
  Graph scope. No licenses are assigned.
- ActiveDirectory: `Export-ADInventory`. Exports users, groups, group
  memberships, computers, OUs and contacts to one CSV file per object type in
  a new, timestamped folder under `-OutputPath` (default
  `$env:TEMP\PSTools`). Exports a curated set of properties by default, or
  every attribute as well with `-AllProperties` (curated columns always come
  first). Multi-valued properties are joined with `; `, and files are UTF-8
  with BOM so Excel opens them correctly. Supports `-Include`, `-SearchBase`,
  `-Server` and `-Credential`. If one object type fails, for example because
  access is denied, a warning is shown and the other types are still
  exported. Returns a summary object per object type.
  For comparing with Entra ID, users include an `ImmutableId` column (base64
  of `mS-DS-ConsistencyGuid`, or of `ObjectGUID` when that is not set, as
  Entra Connect does by default) that matches `onPremisesImmutableId`, and
  users, groups and contacts include `ProxyAddresses`. The `SID` column
  matches `onPremisesSecurityIdentifier`.
  If the connection to Active Directory fails, the error lists likely causes,
  such as a missing `-Server` or `-Credential` on a computer that is not
  joined to the domain, Active Directory Web Services (TCP 9389) not being
  reachable, or an IP address or short host name passed to `-Server`.
- EntraID: `Export-EntraInventory`, the Entra ID counterpart of
  `Export-ADInventory`. Exports users, groups, group memberships, devices and
  organizational contacts through Microsoft Graph to one CSV file per object
  type in a new, timestamped folder under `-OutputPath` (default
  `$env:TEMP\PSTools`). Columns such as `OnPremisesImmutableId`,
  `OnPremisesSecurityIdentifier`, `OnPremisesSamAccountName` and
  `ProxyAddresses` match columns of the AD export for comparison. Groups get a
  calculated `GroupType` column. `-SyncedOnly` limits the export to objects
  synced from on-premises AD. Only the Graph permissions needed for the types
  in `-Include` are requested (`User.Read.All`, `GroupMember.Read.All`,
  `Device.Read.All`, `OrgContact.Read.All`). If one object type fails, a
  warning naming the required permission is shown and the other types are
  still exported. Returns a summary object per object type.
- `Get-M365AdminMfaReport`: new `LastSignIn` column with each admin's last
  interactive sign-in (local time), so accounts that never set up MFA can be
  told apart from accounts that are unused. It is empty when the user has
  never signed in or sign-in data is unavailable. Reading it adds the
  `AuditLog.Read.All` Graph scope and needs Entra ID P1/P2 and a role that can
  read sign-in logs; without these, a warning is shown and the rest of the
  report still runs.
- `Get-M365Room`: rooms now include a `RoomList` column listing every room
  list the room belongs to (joined with `; `, empty when none) and, by default,
  `Capacity`, `Building`, `Floor` and `City` from `Get-Place`. If `Get-Place`
  fails, a warning is shown and those columns are empty.
- `Get-M365Room`: new `-Basic` switch that skips the `Get-Place` lookup and
  omits the room detail columns.
- `Get-M365Room`: new `-ListRoomLists` switch that returns the room lists
  themselves (`Name`, `DisplayName`, `PrimarySmtpAddress`, `RoomCount`),
  including room lists with no rooms.

### Changed
- `Get-M365AdminMfaReport` no longer writes a CSV file by default. The report
  is always written to the pipeline; use the new `-Export` switch to also save
  it as CSV in `-OutputPath` (default still `$env:TEMP\PSTools`). Passing
  `-OutputPath` without `-Export` shows a warning and writes no file.
- `Get-M365Room`: every row now has the same columns, whether or not
  `-RoomList` is used, and rows are sorted by `DisplayName`. A room in several
  matching room lists is returned once instead of once per list.
- `Get-M365Room`: `-RoomList` now takes wildcard patterns matched against the
  room list `Name`, `DisplayName` or `PrimarySmtpAddress`, and warns when a
  pattern matches no room list. Other identity forms (such as alias or GUID)
  are no longer accepted, and `-RoomList` no longer binds from a piped
  `PrimarySmtpAddress` property.

### Removed
- `Get-M365AdminMfaReport`: the `-NoExport` switch, since not exporting is now
  the default. Scripts that pass `-NoExport` must remove it.
- `Get-M365RoomList`: removed from `FunctionsToExport` in `PSTools.psd1`. The
  manifest still listed it, but no `Public\` file defined it. Use
  `Get-M365Room -ListRoomLists` instead.

## [0.8.0]

### Added
- Command reference in `docs/`, one Markdown page per command, grouped by
  category (`docs/<Category>/<Command>.md`), with an index at
  `docs/README.md`. Pages are generated from each command's comment-based help
  with `Microsoft.PowerShell.PlatyPS`, so the help is the single source.
- `Build-Docs.ps1`: generates `docs/`. Fails if the files in `Public\`
  and `FunctionsToExport` in `PSTools.psd1` are out of sync, and warns about
  commands with incomplete help.
- GitHub Action (`.github/workflows/docs.yml`): on pushes to `main` that change
  the module, runs `Build-Docs.ps1` and opens or updates a pull request
  with the regenerated docs.

### Changed
- README restructured: intro, installation, categories (linking to `docs/`),
  requirements and getting help. Per-command tables and the Graph permissions
  table were removed; that detail now lives in each command's help and in
  `docs/`.

## [0.7.0]

### Added
- Intune: `Remove-IntuneDevice`. Removes devices from Intune by serial number,
  with an optional hostname safety check. `-IncludeAutopilot` also deregisters
  the device from Windows Autopilot, and `-IncludeEntra` also deletes the Entra
  ID device (and implies `-IncludeAutopilot`). Records are removed in the order
  Microsoft recommends (Intune, Autopilot, Entra ID); the Entra step only runs
  once the Autopilot identity is confirmed gone. `-TimeoutSeconds` (default
  600) is one shared limit for the whole run's Autopilot wait, whether one
  device or a batch, and covers retrying deletes Autopilot has not accepted yet.
  Accepts a CSV (`-CsvPath`) or pipeline input for batches, supports `-WhatIf` /
  `-Confirm` / `-Force`, skips synced (hybrid joined) Entra devices, and outputs
  a result object per device.

## [0.6.0]

First tracked version. Earlier per-function version numbers have been retired
in favor of a single module version. History from those notes is summarized below.

### Added
- ActiveDirectory: `Disable-ADUser`.
- FileSystem: `Get-DiskUsageReport`.
- HyperV: `New-DebianVM`, `New-WindowsVM`.
- M365: `Disable-M365User`, `Get-M365AdminMfaReport`, `Get-M365GroupMember`,
  `Get-M365License`, `Get-M365MailboxSpaceReport`,
  `Get-M365PasswordLastSet`, `Get-M365Room`, `Get-M365RoomList`,
  `Get-M365User`.
- Network: `Get-MerakiFirmware`.
- Private helpers: `Assert-ExchangeOnlineConnection`, `Assert-MgGraphConnection`,
  `Assert-Module`, `Test-IsAdmin`.

### Changed
- Missing modules: instead of failing (Graph / Exchange Online commands) or
  installing silently (`Disable-M365User`), commands now say which modules are
  missing and ask whether to install them from the PowerShell Gallery.
  `Assert-Module` prompts by default and gains `-Force` to install without
  prompting; `Assert-MgGraphConnection` and `Assert-ExchangeOnlineConnection`
  now use it instead of throwing.
- Versioning reset to SemVer `0.x` with the manifest as the single source of truth
  (the manifest previously said `2.6.0`).
- `Disable-ADUser`: split from the original `Disable-User` script into an AD-only
  function; renamed from `Disable-ADUserAccount` to match its file name.
- `Disable-M365User`: split from the original `Disable-User` script into an
  M365-only function; replaced AzureAD with Microsoft Graph; uses
  `Assert-ExchangeOnlineConnection` and `Assert-MgGraphConnection`; uses
  `Invoke-MgGraphRequest` for user/group lookups (SDK-version independent,
  paged, UPN-encoded); accepts CSV/pipeline input.

### Fixed
- Microsoft Graph sign-in (`Assert-MgGraphConnection`) no longer fails with a
  `NullReferenceException` in the Windows Web Account Manager (WAM) broker
  (`RuntimeBroker`) in hosts such as Windows Terminal, the VS Code terminal, or
  elevated/remote sessions. WAM is now disabled with
  `Set-MgGraphOption -DisableLoginByWAM $true` before connecting, when the
  installed `Microsoft.Graph.Authentication` supports it. A new `-UseWAM` switch
  leaves the setting unchanged. If sign-in still fails in the broker, a short,
  actionable error is shown instead of the raw MSAL stack trace.
  Note: `Set-MgGraphOption` saves this setting to the Graph SDK profile
  (`~/.mg`), so it also applies to later `Connect-MgGraph` calls outside this
  module. Run `Set-MgGraphOption -DisableLoginByWAM $false` to re-enable WAM.
- Exchange Online sign-in (`Assert-ExchangeOnlineConnection`) now calls
  `Connect-ExchangeOnline` with `-DisableWAM` when the installed
  `ExchangeOnlineManagement` supports it (3.7.2 and later), to avoid the same
  WAM broker `NullReferenceException`. A new `-UseWAM` switch opts back into
  broker sign-in. If sign-in still fails in the broker, a short, actionable
  error is shown instead of the raw MSAL stack trace.
- `Get-M365User` connects to Microsoft Graph before Exchange Online, like
  `Disable-M365User`. Once `Connect-ExchangeOnline` has signed in, its MSAL
  assembly is loaded and `Connect-MgGraph` fails with
  `Method not found ... WithLogging` (seen with `Microsoft.Graph.Authentication`
  2.34.0 and `ExchangeOnlineManagement` 3.10.1).
- The MSAL-conflict error from `Assert-MgGraphConnection` now says when Exchange
  Online caused it and no longer suggests a connection order that fails.

### Known issues
- `Get-MerakiFirmware` uses the deprecated `/networks/{id}/devices` endpoint.
- Microsoft Graph sign-in fails with `Method not found` if Exchange Online was
  connected earlier in the same PowerShell session (for example by running
  `Get-M365MailboxSpaceReport` or `Get-M365Room` first). Open a new session, or
  run `Connect-MgGraph` before any Exchange Online command.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).
