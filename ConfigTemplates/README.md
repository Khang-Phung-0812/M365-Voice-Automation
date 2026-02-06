# ConfigTemplates README

This folder contains JSON templates you can pass to `Centralize-AA-CQ-Creation.ps1` via `-ConfigPath`.

## Usage

```
.\Centralize-AA-CQ-Creation.ps1 -Action CreateCQ -ConfigPath .\ConfigTemplates\CreateCQ.json
```

You can still override any values with `-ScriptArgs`.

## Actions and fields

### CreateAA
- AaName (string, required): Auto Attendant display name
- RaUpn (string, required): AA resource account UPN
- Language (string, optional, default: en-US)
- TimeZone (string, optional, default: Central Standard Time)
- SharedVoicemailGroupId (string, optional): Group Id for shared voicemail
- SharedVoicemailGroupInput (string, optional): Group Display Name or Email
- BusinessHours (object, optional):
  - UseStandard (bool, optional): If true, apply OpenTime/CloseTime to listed Days (default Mon-Fri)
  - OpenTime (string, optional): 24h format, e.g. 08:00
  - CloseTime (string, optional): 24h format, e.g. 17:00
  - Days (array, optional): e.g. ["Monday","Tuesday","Wednesday","Thursday","Friday"]
  - Days (object, optional): per-day ranges, e.g. {"Monday":[{"Start":"08:00","End":"12:00"},{"Start":"13:00","End":"17:00"}]}

### CreateCQ
- CqName (string, required): Call Queue display name
- CqRaUpn (string, required): CQ resource account UPN
- TeamName (string, optional): Team display name to pull agents from
- AgentUpns (array, optional): UPNs for individual agents (used if TeamName not set)
- RoutingMethod (string, optional): Attendant | Serial | RoundRobin | LongestIdle
- AlertTime (int, optional): Agent alert time in seconds
- AllowOptOut (bool, optional)
- EnableCallback (bool, optional)
- MusicOnHoldFileName (string, optional)
- MusicOnHoldPath (string, optional): Full file path to WAV/MP3
- OverflowThreshold (int, optional)
- TimeoutThreshold (int, optional)
- NoAnswerAction (string, optional): Disconnect | Forward | SharedVoicemail
- ForwardTargetCqRaUpn (string, optional): Target CQ RA UPN when NoAnswerAction is Forward
- SharedVoicemailTeamName (string, optional): Team display name for shared voicemail
- SharedVoicemailPrompt (string, optional)
- SharedVoicemailGroupId (string, optional): Group Id for shared voicemail
- SharedVoicemailGroupInput (string, optional): Group Display Name or Email

### CreateAAandCQ
Includes all fields from CreateAA and CreateCQ, plus resource account creation inputs:
- Domain (string, required): Tenant domain for RA creation
- AaPrefix (string, required): UPN prefix for AA RA
- CqPrefix (string, required): UPN prefix for CQ RA

### CreateVoicemailGroup
- DisplayName (string, required)
- MailNickname (string, required)
- Description (string, optional)
- OwnerUpns (array, optional)
- MemberUpns (array, optional)

### EnableEntVoiceRA
- ResourceUpn (string, required)
- Extension (string, required, 4 digits)
- RaType (string, optional): AA | CQ (auto-detects from UPN suffix -aa / -cq)
- RaDisplayName (string, optional)
- LicensingGroupName (string, optional, default: teams_resource_accounts)
- DryRun (bool, optional)

### AddRAtoLicensingGroup
- RaUpn (string, required)
- GroupName (string, optional, default: teams_resource_accounts)

### AddUsersToCQ
- CqName (string, required)
- UserUpns (array, required)

### RemoveUsersFromCQ
- CqName (string, required)
- UserUpns (array, required)

### CreateHolidaySchedule
- Args (array, optional): Raw arguments passed to `Interactive-HolidaySchedule-Creation.ps1`

### UpdateAABusinessHours
- AaName (string, optional): Auto Attendant name (preferred if both provided)
- RaUpn (string, optional): AA resource account UPN
- Mode (string, optional): Add | Replace
- BusinessHours (object, optional):
  - UseStandard (bool, optional): If true, apply OpenTime/CloseTime to listed Days (default Mon-Fri)
  - OpenTime (string, optional): 24h format, e.g. 08:00
  - CloseTime (string, optional): 24h format, e.g. 17:00
  - Days (array, optional): e.g. ["Monday","Tuesday","Wednesday","Thursday","Friday"]
  - Days (object, optional): per-day ranges, e.g. {"Monday":[{"Start":"08:00","End":"12:00"}]}

### UpdateAAHolidaySchedule
- AaName (string, optional): Auto Attendant name (preferred if both provided)
- RaUpn (string, optional): AA resource account UPN
- Mode (string, optional): Attach | Replace | UpdateExisting
- ScheduleName (string, required): Holiday schedule name
- HolidayRanges (object, optional):
  - Ranges (array, optional): [{"Start":"YYYY-MM-DDTHH:MM:SS","End":"YYYY-MM-DDTHH:MM:SS"}]
- HolidayCallFlowName (string, optional): Call flow name to use for holidays
- HolidayCallFlowId (string, optional): Call flow Id to use for holidays

## Notes
- If a field is omitted, the script will prompt interactively.
- Values are case-insensitive where applicable, but keep the exact spelling for routing methods and actions.
- If both AaName and RaUpn are provided, AaName is used.

