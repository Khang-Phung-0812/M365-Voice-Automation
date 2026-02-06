# AA/CQ PowerShell Toolkit

This folder contains PowerShell scripts for Microsoft Teams Auto Attendant (AA), Call Queue (CQ), Resource Account (RA), voicemail group, and schedule operations.

## Recommended Entry Script

Use `Centralize-AA-CQ-Interaction.ps1` as the main entrypoint.

```powershell
.\Centralize-AA-CQ-Interaction.ps1
```

It provides an interactive menu for common tasks.

## Prerequisites

- PowerShell 7 recommended (`pwsh`)
- Microsoft Teams PowerShell module
- Microsoft Graph PowerShell module (for group/licensing operations)
- Exchange Online module (for unified group / shared voicemail resolution)
- Permissions to:
  - manage Teams AA/CQ/RA
  - read/update Microsoft 365 groups
  - manage licensing group membership

## Change These Before Use

The scripts include a few environment defaults. Review and update these values for your tenant:

- `Teams-EnableEntVoice-Resource.ps1`
  - `$baseNumber = '+1555123'`
  - This script assumes a fixed base and asks for a 4-digit extension.
  - Change the base number (and extension rules if needed) to match your numbering plan.
- `Add-Resource-Account-to-Licensing-Group.ps1`
  - Default parameter: `$GroupName = 'teams_resource_accounts'`
  - Change to your actual licensing security group display name.
- `Teams-EnableEntVoice-Resource.ps1`
  - Default parameter: `$LicensingGroupName = 'teams_resource_accounts'`
  - Keep this aligned with the same licensing group used above.
- `Teams-EnableEntVoice-Resource.ps1`
  - RA type auto-detection uses UPN suffix conventions:
    - `-aa` => AA resource account
    - `-cq` => CQ resource account
  - If your naming standard differs, pass `-RaType` explicitly or adjust the detection logic.
- All scripts and templates
  - Example domains use `contoso.com` / `my.contoso.com`.
  - Replace any sample UPNs, domains, aliases, and display names with your own values.

## Main Menu Actions

When running `Centralize-AA-CQ-Interaction.ps1`, these actions are available:

1. `CreateAA`
2. `CreateCQ`
3. `CreateAAandCQ`
4. `CreateVoicemailGroup`
5. `AssignVoicemailGroup`
6. `EnableEntVoiceRA` (assign phone number to AA/CQ RA)
7. `AddRAtoLicensingGroup`
8. `AddUsersToCQ`
9. `RemoveUsersFromCQ`
10. `CreateHolidaySchedule`
11. `UpdateAABusinessHours`
12. `UpdateAAHolidaySchedule`

## Non-Interactive Usage

You can call the central script directly with an action:

```powershell
.\Centralize-AA-CQ-Interaction.ps1 -Action CreateCQ
```

Or pass config JSON:

```powershell
.\Centralize-AA-CQ-Interaction.ps1 -Action CreateCQ -ConfigPath .\ConfigTemplates\CreateCQ.json
```

Dry-run (show resolved args, no changes):

```powershell
.\Centralize-AA-CQ-Interaction.ps1 -Action CreateAA -ConfigPath .\ConfigTemplates\CreateAA.json -DryRun
```

## Direct Script Usage (Examples)

Create or update CQ:

```powershell
.\Create-CQ.ps1 -CqName "Admissions CQ" -CqRaUpn "admissions-cq@contoso.com"
```

Create or update AA:

```powershell
.\Create-AA.ps1 -AaName "Admissions AA" -RaUpn "admissions-aa@contoso.com"
```

Create voicemail group:

```powershell
.\Create-Voicemail-Group.ps1 -DisplayName "Admissions VM" -MailNickname "admissions-vm"
```

Assign voicemail to AA/CQ:

```powershell
.\Assign-Voicemail-Group.ps1 -VoicemailGroupInput "Admissions VM" -TargetType Both
```

Assign phone number to RA:

```powershell
.\Teams-EnableEntVoice-Resource.ps1 -ResourceUpn "admissions-cq@contoso.com" -Extension 1234 -RaType CQ
```

## Config Templates

Templates are in `.\ConfigTemplates`.

Start with:

- `ConfigTemplates\README.md`
- `ConfigTemplates\CreateAA.json`
- `ConfigTemplates\CreateCQ.json`
- `ConfigTemplates\CreateAAandCQ.json`
- `ConfigTemplates\CreateVoicemailGroup.json`
- `ConfigTemplates\AddUsersToCQ.json`
- `ConfigTemplates\RemoveUsersFromCQ.json`
- `ConfigTemplates\UpdateAABusinessHours.json`
- `ConfigTemplates\UpdateAAHolidaySchedule.json`

## Notes

- Most scripts are idempotent and include update/skip behavior when objects already exist.
- Shared voicemail operations rely on Exchange Online unified group resolution.
- CQ user management scripts use Out-GridView when available, with text fallback.
- If module behavior differs by environment (especially Teams module versions), use the central script first and test in a non-production queue before broad rollout.

