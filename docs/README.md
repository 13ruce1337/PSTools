# PSTools command reference

## Active Directory

| Command | Synopsis |
|---|---|
| [Disable-ADUser](ActiveDirectory/Disable-ADUser.md) | Deprovisions a user in on-premises Active Directory. |
| [Export-ADInventory](ActiveDirectory/Export-ADInventory.md) | Exports users, groups, group memberships, computers, OUs and contacts from Active Directory to CSV. |

## Entra ID

| Command | Synopsis |
|---|---|
| [Export-EntraInventory](EntraID/Export-EntraInventory.md) | Exports users, groups, group memberships, devices and contacts from Entra ID to CSV. |

## File System

| Command | Synopsis |
|---|---|
| [Get-DiskUsageReport](FileSystem/Get-DiskUsageReport.md) | Shows the largest folders (recursively) and the largest files under a path. |

## Hyper-V

| Command | Synopsis |
|---|---|
| [New-DebianVM](HyperV/New-DebianVM.md) | Creates and starts a Generation 2 Hyper-V VM from a Debian cloud image. |
| [New-WindowsVM](HyperV/New-WindowsVM.md) |  |

## Intune

| Command | Synopsis |
|---|---|
| [Remove-IntuneDevice](Intune/Remove-IntuneDevice.md) | Removes devices from Intune by serial number, and optionally from Windows Autopilot and Entra ID. |

## Microsoft 365

| Command | Synopsis |
|---|---|
| [Disable-M365User](M365/Disable-M365User.md) | Deprovisions a user in Microsoft 365 (Exchange Online + Entra ID). |
| [Get-M365AdminMfaReport](M365/Get-M365AdminMfaReport.md) | Reports the MFA registration status of every Entra ID directory role holder. |
| [Get-M365GroupMember](M365/Get-M365GroupMember.md) | Lists the user members of an Entra ID / Microsoft 365 group, optionally exporting them to CSV. |
| [Get-M365License](M365/Get-M365License.md) | Reports the last sign-in of licensed Microsoft 365 users, to find licenses that are assigned but not used. |
| [Get-M365MailboxSpaceReport](M365/Get-M365MailboxSpaceReport.md) | Analyzes where space is being used in an Exchange Online mailbox. |
| [Get-M365PasswordLastSet](M365/Get-M365PasswordLastSet.md) | Shows the Microsoft 365 users whose password was set longest ago. |
| [Get-M365Room](M365/Get-M365Room.md) | Gets Microsoft 365 room mailboxes and the room lists they belong to. |
| [Get-M365User](M365/Get-M365User.md) | Shows a brief overview of a Microsoft 365 user, similar to the user page in the Microsoft 365 admin center. |
| [New-M365User](M365/New-M365User.md) | Creates a new Microsoft 365 (Entra ID) user. |
| [Set-M365UserPassword](M365/Set-M365UserPassword.md) | Resets the password of one or more Microsoft 365 (Entra ID) users. |

## Network

| Command | Synopsis |
|---|---|
| [Get-MerakiFirmware](Network/Get-MerakiFirmware.md) | Get Meraki Firmware |
