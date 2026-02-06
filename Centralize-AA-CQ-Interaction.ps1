<#
.SYNOPSIS
Central entrypoint for AA/CQ lifecycle operations.
.DESCRIPTION
Provides menu and config-driven execution for creating and updating Teams AA/CQ resources.
#>
[CmdletBinding()]
param(
    [ValidateSet(
        'CreateAA',
        'CreateCQ',
        'CreateAAandCQ',
        'CreateVoicemailGroup',
        'AssignVoicemailGroup',
        'EnableEntVoiceRA',
        'AddRAtoLicensingGroup',
        'AddUsersToCQ',
        'RemoveUsersFromCQ',
        'CreateHolidaySchedule',
        'UpdateAABusinessHours',
        'UpdateAAHolidaySchedule'
    )]
    [string]$Action,

    [string[]]$ScriptArgs,

    [string]$ConfigPath,

    [switch]$NonInteractive,

    [switch]$DryRun,

    [switch]$ListActions
)

$ErrorActionPreference = 'Stop'

function Write-ActionList {
    # Renders the numbered action menu shown in interactive mode.
    Write-Host 'Available actions:' -ForegroundColor Cyan
    Write-Host ''
    $actions = @(
        @{ Key = 'CreateAA'; Label = 'Create AA' }
        @{ Key = 'CreateCQ'; Label = 'Create CQ' }
        @{ Key = 'CreateAAandCQ'; Label = 'Create AA and CQ' }
        @{ Key = 'CreateVoicemailGroup'; Label = 'Create Voicemail Group' }
        @{ Key = 'AssignVoicemailGroup'; Label = 'Assign Voicemail Group to AA/CQ' }
        @{ Key = 'EnableEntVoiceRA'; Label = 'Assign Phone Number to RA' }
        @{ Key = 'AddRAtoLicensingGroup'; Label = 'Add RA to Licensing Group' }
        @{ Key = 'AddUsersToCQ'; Label = 'Add Users to CQ' }
        @{ Key = 'RemoveUsersFromCQ'; Label = 'Remove Users from CQ' }
        @{ Key = 'CreateHolidaySchedule'; Label = 'Create Holiday Schedule' }
        @{ Key = 'UpdateAABusinessHours'; Label = 'Update AA Business Hours' }
        @{ Key = 'UpdateAAHolidaySchedule'; Label = 'Update AA Holiday Schedule' }
    )
    $i = 1
    foreach ($action in $actions) {
        Write-Host ("{0,2}) {1}" -f $i, $action.Label)
        $i++
    }
    Write-Host ''
}

function Get-ActionFromMenu {
    # Prompts for a menu choice and maps the selected number to an action key.
    Write-Host '=== Centralized AA/CQ Creation ===' -ForegroundColor Cyan
    Write-ActionList
    $choice = Read-Host 'Select an action (1-12)'

    switch ($choice) {
        '1' { return 'CreateAA' }
        '2' { return 'CreateCQ' }
        '3' { return 'CreateAAandCQ' }
        '4' { return 'CreateVoicemailGroup' }
        '5' { return 'AssignVoicemailGroup' }
        '6' { return 'EnableEntVoiceRA' }
        '7' { return 'AddRAtoLicensingGroup' }
        '8' { return 'AddUsersToCQ' }
        '9' { return 'RemoveUsersFromCQ' }
        '10' { return 'CreateHolidaySchedule' }
        '11' { return 'UpdateAABusinessHours' }
        '12' { return 'UpdateAAHolidaySchedule' }
        default { throw "Invalid selection: $choice" }
    }
}

function Initialize-ExchangeOnlineConnection {
    # Ensures an active EXO session for unified group lookups.
    try {
        $null = Get-UnifiedGroup -ResultSize 1 -ErrorAction Stop
        return
    } catch {
        $userEmail = Read-Host "Enter your email address for Exchange Online sign-in"
        if ($PSVersionTable.PSEdition -eq "Core") {
            Connect-ExchangeOnline -UserPrincipalName $userEmail -Device -ShowBanner:$false -ErrorAction Stop
        } else {
            Connect-ExchangeOnline -UserPrincipalName $userEmail -UseWebLogin -ShowBanner:$false -ErrorAction Stop
        }
    }
}

function Get-SharedVoicemailGroupId {
    # Resolves a shared voicemail group display name/email to Entra object ID.
    param([string]$GroupInput)

    Initialize-ExchangeOnlineConnection

    if (-not $GroupInput) { return $null }

    $group = Get-UnifiedGroup -Identity $GroupInput -ErrorAction SilentlyContinue
    if (-not $group) {
        $filterValue = $GroupInput.Replace("'", "''")
        $group = Get-UnifiedGroup -Filter "DisplayName eq '$filterValue'" -ErrorAction SilentlyContinue | Select-Object -First 1
    }
    if ($group) { return $group.ExternalDirectoryObjectId }

    Write-Host "Shared voicemail group not found: $GroupInput" -ForegroundColor Yellow
    return $null
}

function Initialize-GraphConnection {
    # Ensures Microsoft Graph session before group membership queries.
    try {
        $ctx = Get-MgContext -ErrorAction Stop
        if (-not $ctx.Account) { throw "No Graph context" }
        return
    } catch {
        Connect-MgGraph -ErrorAction Stop
    }
}

function Get-GroupByDisplayOrMail {
    # Looks up a group by display name or primary mail address.
    param([string]$InputValue)

    Initialize-GraphConnection

    $escaped = $InputValue.Replace("'", "''")
    $filter = "displayName eq '$escaped' or mail eq '$escaped'"
    return Get-MgGroup -Filter $filter | Select-Object -First 1
}

function Get-IfExistsChoice {
    # Standardized prompt for duplicate handling across resources.
    param(
        [string]$ItemLabel
    )

    while ($true) {
        Write-Host "!!! $ItemLabel already exists !!!" -ForegroundColor Red
        $choice = Read-Host "Update or Skip? (U/S)"
        if ($choice -match '^[Uu]') { return 'Update' }
        if ($choice -match '^[Ss]') { return 'Skip' }
        Write-Host "Please enter U or S." -ForegroundColor Yellow
    }
}

function Get-ArgValue {
    # Reads a value for a specific switch from script-style argument arrays.
    param(
        [string[]]$ArgList,
        [string]$Key
    )

    for ($i = 0; $i -lt $ArgList.Count; $i++) {
        if ($ArgList[$i] -eq $Key -and $i + 1 -lt $ArgList.Count) {
            return $ArgList[$i + 1]
        }
    }

    return $null
}

function Invoke-Action {
    # Dispatches to the target script and orchestrates multi-step AA/CQ creation.
    param(
        [Parameter(Mandatory = $true)][string]$ActionName,
        [string[]]$ArgsToPass
    )

    $root = $PSScriptRoot
    $holidayScript = Join-Path (Split-Path -Parent $root) 'Interactive-HolidaySchedule-Creation.ps1'

    switch ($ActionName) {
        'CreateAA' {
            if ($ArgsToPass) { & (Join-Path $root 'Create-AA.ps1') @ArgsToPass } else { & (Join-Path $root 'Create-AA.ps1') }
        }
        'CreateCQ' {
            if ($ArgsToPass) { & (Join-Path $root 'Create-CQ.ps1') @ArgsToPass } else { & (Join-Path $root 'Create-CQ.ps1') }
        }
        'CreateAAandCQ' {
            Write-Host "=== Create AA RA and CQ RA ===" -ForegroundColor Cyan

            $domain = $null
            $aaPrefix = $null
            $cqPrefix = $null
            $aaName = $null
            $cqName = $null
            $sharedVmInput = $null

            if ($ArgsToPass) {
                $domain = Get-ArgValue -ArgList $ArgsToPass -Key '-Domain'
                $aaPrefix = Get-ArgValue -ArgList $ArgsToPass -Key '-AaPrefix'
                $cqPrefix = Get-ArgValue -ArgList $ArgsToPass -Key '-CqPrefix'
                $aaName = Get-ArgValue -ArgList $ArgsToPass -Key '-AaName'
                $cqName = Get-ArgValue -ArgList $ArgsToPass -Key '-CqName'
                $sharedVmInput = Get-ArgValue -ArgList $ArgsToPass -Key '-SharedVoicemailGroupInput'
            }

            if (-not $domain) { $domain = Read-Host "Enter tenant domain (e.g., contoso.com)" }
            if (-not $aaPrefix) { $aaPrefix = Read-Host "Enter AA UPN prefix (before the @)" }
            if (-not $cqPrefix) { $cqPrefix = Read-Host "Enter CQ UPN prefix (before the @)" }
            if ($aaPrefix -match '@') { $aaPrefix = $aaPrefix.Split('@')[0] }
            if ($cqPrefix -match '@') { $cqPrefix = $cqPrefix.Split('@')[0] }

            $aaRaUpn = "$aaPrefix@$domain"
            $cqRaUpn = "$cqPrefix@$domain"

            if (-not $aaName) { $aaName = Read-Host "Enter Auto Attendant RA display name" }
            if (-not $cqName) { $cqName = Read-Host "Enter Call Queue RA display name" }

            $aaRaExists = Get-CsOnlineApplicationInstance -Identity $aaRaUpn -ErrorAction SilentlyContinue
            $cqRaExists = Get-CsOnlineApplicationInstance -Identity $cqRaUpn -ErrorAction SilentlyContinue
            $aaExists = Get-CsAutoAttendant -Name $aaName -ErrorAction SilentlyContinue
            $cqExists = Get-CsCallQueue -Name $cqName -ErrorAction SilentlyContinue

            $aaRaIfExists = 'Update'
            if ($aaRaExists) { $aaRaIfExists = Get-IfExistsChoice -ItemLabel "AA Resource Account ($aaRaUpn)" }
            $cqRaIfExists = 'Update'
            if ($cqRaExists) { $cqRaIfExists = Get-IfExistsChoice -ItemLabel "CQ Resource Account ($cqRaUpn)" }
            $aaIfExists = 'Update'
            if ($aaExists) { $aaIfExists = Get-IfExistsChoice -ItemLabel "Auto Attendant ($aaName)" }
            $cqIfExists = 'Update'
            if ($cqExists) { $cqIfExists = Get-IfExistsChoice -ItemLabel "Call Queue ($cqName)" }

            $vmGroup = $null
            $sharedVmId = $null
            $vmIfExists = 'Prompt'
            if ($sharedVmInput) {
                $vmExisting = Get-GroupByDisplayOrMail -InputValue $sharedVmInput
                if ($vmExisting) {
                    $vmIfExists = Get-IfExistsChoice -ItemLabel "Voicemail Group ($sharedVmInput)"
                    if ($vmIfExists -eq 'Skip') {
                        $sharedVmId = $vmExisting.Id
                        $vmGroup = $vmExisting
                    }
                }
            }

            if ($ArgsToPass) {
                Write-Host "=== Create Voicemail Group ===" -ForegroundColor Cyan
                if ($vmIfExists -ne 'Skip') {
                    $vmGroup = & (Join-Path $root 'Create-Voicemail-Group.ps1') @ArgsToPass -IfExists $vmIfExists
                } else {
                    Write-Host "Voicemail Group already exists. Skipping creation." -ForegroundColor Yellow
                }
                if (-not $sharedVmInput -and $vmGroup) {
                    $sharedVmInput = if ($vmGroup.Mail) { $vmGroup.Mail } else { $vmGroup.DisplayName }
                }
                if (-not $sharedVmId -and $vmGroup -and $vmGroup.Id) { $sharedVmId = $vmGroup.Id }
                if (-not $sharedVmId -and $sharedVmInput) { $sharedVmId = Get-SharedVoicemailGroupId -GroupInput $sharedVmInput }

                if ($aaRaIfExists -ne 'Skip' -or $cqRaIfExists -ne 'Skip') {
                    & (Join-Path $root 'Create-AA-and-CQ-Resource-Accounts.ps1') @ArgsToPass -IfExistsAA $aaRaIfExists -IfExistsCQ $cqRaIfExists
                } else {
                    Write-Host "AA/CQ Resource Accounts already exist. Skipping RA creation." -ForegroundColor Yellow
                }
                if ($aaIfExists -ne 'Skip') {
                    & (Join-Path $root 'Create-AA.ps1') @ArgsToPass -AaName $aaName -RaUpn $aaRaUpn -CqRaUpnForAA $cqRaUpn -SharedVoicemailGroupId $sharedVmId -SharedVoicemailGroupInput $sharedVmInput -IfExists $aaIfExists
                } else {
                    Write-Host "Auto Attendant already exists. Skipping AA creation." -ForegroundColor Yellow
                }
                if ($cqIfExists -ne 'Skip') {
                    & (Join-Path $root 'Create-CQ.ps1') @ArgsToPass -CqName $cqName -CqRaUpn $cqRaUpn -SharedVoicemailGroupId $sharedVmId -SharedVoicemailGroupInput $sharedVmInput -IfExists $cqIfExists
                } else {
                    Write-Host "Call Queue already exists. Skipping CQ creation." -ForegroundColor Yellow
                }
            } else {
                Write-Host "=== Create Voicemail Group ===" -ForegroundColor Cyan
                if ($vmIfExists -ne 'Skip') {
                    $vmGroup = & (Join-Path $root 'Create-Voicemail-Group.ps1') -IfExists $vmIfExists
                } else {
                    Write-Host "Voicemail Group already exists. Skipping creation." -ForegroundColor Yellow
                }
                if (-not $sharedVmInput -and $vmGroup) {
                    $sharedVmInput = if ($vmGroup.Mail) { $vmGroup.Mail } else { $vmGroup.DisplayName }
                }
                if (-not $sharedVmId -and $vmGroup -and $vmGroup.Id) { $sharedVmId = $vmGroup.Id }
                if (-not $sharedVmId -and $sharedVmInput) { $sharedVmId = Get-SharedVoicemailGroupId -GroupInput $sharedVmInput }

                if ($aaRaIfExists -ne 'Skip' -or $cqRaIfExists -ne 'Skip') {
                    & (Join-Path $root 'Create-AA-and-CQ-Resource-Accounts.ps1') -Domain $domain -AaPrefix $aaPrefix -CqPrefix $cqPrefix -AaName $aaName -CqName $cqName -IfExistsAA $aaRaIfExists -IfExistsCQ $cqRaIfExists
                } else {
                    Write-Host "AA/CQ Resource Accounts already exist. Skipping RA creation." -ForegroundColor Yellow
                }
                if ($aaIfExists -ne 'Skip') {
                    & (Join-Path $root 'Create-AA.ps1') -AaName $aaName -RaUpn $aaRaUpn -CqRaUpnForAA $cqRaUpn -SharedVoicemailGroupId $sharedVmId -SharedVoicemailGroupInput $sharedVmInput -IfExists $aaIfExists
                } else {
                    Write-Host "Auto Attendant already exists. Skipping AA creation." -ForegroundColor Yellow
                }
                if ($cqIfExists -ne 'Skip') {
                    & (Join-Path $root 'Create-CQ.ps1') -CqName $cqName -CqRaUpn $cqRaUpn -SharedVoicemailGroupId $sharedVmId -SharedVoicemailGroupInput $sharedVmInput -IfExists $cqIfExists
                } else {
                    Write-Host "Call Queue already exists. Skipping CQ creation." -ForegroundColor Yellow
                }
            }
        }
        'CreateVoicemailGroup' {
            if ($ArgsToPass) { & (Join-Path $root 'Create-Voicemail-Group.ps1') @ArgsToPass } else { & (Join-Path $root 'Create-Voicemail-Group.ps1') }
        }
        'AssignVoicemailGroup' {
            if ($ArgsToPass) { & (Join-Path $root 'Assign-Voicemail-Group.ps1') @ArgsToPass } else { & (Join-Path $root 'Assign-Voicemail-Group.ps1') }
        }
        'EnableEntVoiceRA' {
            if ($ArgsToPass) { & (Join-Path $root 'Teams-EnableEntVoice-Resource.ps1') @ArgsToPass } else { & (Join-Path $root 'Teams-EnableEntVoice-Resource.ps1') }
        }
        'AddRAtoLicensingGroup' {
            if ($ArgsToPass) { & (Join-Path $root 'Add-Resource-Account-to-Licensing-Group.ps1') @ArgsToPass } else { & (Join-Path $root 'Add-Resource-Account-to-Licensing-Group.ps1') }
        }
        'AddUsersToCQ' {
            if ($ArgsToPass) { & (Join-Path $root 'Add-More-Users-to-Existing-CQ.ps1') @ArgsToPass } else { & (Join-Path $root 'Add-More-Users-to-Existing-CQ.ps1') }
        }
        'RemoveUsersFromCQ' {
            if ($ArgsToPass) { & (Join-Path $root 'Remove-Users-from-Existing-CQ.ps1') @ArgsToPass } else { & (Join-Path $root 'Remove-Users-from-Existing-CQ.ps1') }
        }
        'CreateHolidaySchedule' {
            if (-not (Test-Path $holidayScript)) {
                throw "Holiday schedule script not found at: $holidayScript"
            }
            if ($ArgsToPass) { & $holidayScript @ArgsToPass } else { & $holidayScript }
        }
        'UpdateAABusinessHours' {
            if ($ArgsToPass) { & (Join-Path $root 'Update-AA-BusinessHours.ps1') @ArgsToPass } else { & (Join-Path $root 'Update-AA-BusinessHours.ps1') }
        }
        'UpdateAAHolidaySchedule' {
            if ($ArgsToPass) { & (Join-Path $root 'Update-AA-HolidaySchedule.ps1') @ArgsToPass } else { & (Join-Path $root 'Update-AA-HolidaySchedule.ps1') }
        }
        default {
            throw "Unknown action: $ActionName"
        }
    }
}

function Convert-ConfigToArgs {
    # Translates JSON config objects into script argument arrays per action.
    param(
        [Parameter(Mandatory = $true)][string]$ActionName,
        [Parameter(Mandatory = $true)][object]$Config
    )

    $argList = @()

    switch ($ActionName) {
        'CreateAA' {
            if ($Config.AaName) { $argList += @('-AaName', $Config.AaName) }
            if ($Config.RaUpn) { $argList += @('-RaUpn', $Config.RaUpn) }
            if ($Config.Language) { $argList += @('-Language', $Config.Language) }
            if ($Config.TimeZone) { $argList += @('-TimeZone', $Config.TimeZone) }
            if ($Config.BusinessHours) { $argList += @('-HoursJson', ($Config.BusinessHours | ConvertTo-Json -Compress)) }
            if ($Config.SharedVoicemailGroupId) { $argList += @('-SharedVoicemailGroupId', $Config.SharedVoicemailGroupId) }
            if ($Config.SharedVoicemailGroupInput) { $argList += @('-SharedVoicemailGroupInput', $Config.SharedVoicemailGroupInput) }
        }
        'CreateCQ' {
            if ($Config.CqName) { $argList += @('-CqName', $Config.CqName) }
            if ($Config.CqRaUpn) { $argList += @('-CqRaUpn', $Config.CqRaUpn) }
            if ($Config.TeamName) { $argList += @('-TeamName', $Config.TeamName) }
            if ($Config.AgentUpns) { $argList += @('-AgentUpns', $Config.AgentUpns) }
            if ($Config.RoutingMethod) { $argList += @('-RoutingMethod', $Config.RoutingMethod) }
            if ($Config.AlertTime) { $argList += @('-AlertTime', $Config.AlertTime) }
            if ($null -ne $Config.AllowOptOut) { $argList += @('-AllowOptOut', $Config.AllowOptOut) }
            if ($null -ne $Config.EnableCallback) { $argList += @('-EnableCallback', $Config.EnableCallback) }
            if ($Config.MusicOnHoldFileName) { $argList += @('-MusicOnHoldFileName', $Config.MusicOnHoldFileName) }
            if ($Config.MusicOnHoldPath) { $argList += @('-MusicOnHoldPath', $Config.MusicOnHoldPath) }
            if ($Config.OverflowThreshold) { $argList += @('-OverflowThreshold', $Config.OverflowThreshold) }
            if ($Config.TimeoutThreshold) { $argList += @('-TimeoutThreshold', $Config.TimeoutThreshold) }
            if ($Config.NoAnswerAction) { $argList += @('-NoAnswerAction', $Config.NoAnswerAction) }
            if ($Config.ForwardTargetCqRaUpn) { $argList += @('-ForwardTargetCqRaUpn', $Config.ForwardTargetCqRaUpn) }
            if ($Config.SharedVoicemailTeamName) { $argList += @('-SharedVoicemailTeamName', $Config.SharedVoicemailTeamName) }
            if ($Config.SharedVoicemailPrompt) { $argList += @('-SharedVoicemailPrompt', $Config.SharedVoicemailPrompt) }
            if ($Config.SharedVoicemailGroupId) { $argList += @('-SharedVoicemailGroupId', $Config.SharedVoicemailGroupId) }
            if ($Config.SharedVoicemailGroupInput) { $argList += @('-SharedVoicemailGroupInput', $Config.SharedVoicemailGroupInput) }
        }
        'CreateAAandCQ' {
            if ($Config.Domain) { $argList += @('-Domain', $Config.Domain) }
            if ($Config.AaName) { $argList += @('-AaName', $Config.AaName) }
            if ($Config.AaPrefix) { $argList += @('-AaPrefix', $Config.AaPrefix) }
            if ($Config.CqName) { $argList += @('-CqName', $Config.CqName) }
            if ($Config.CqPrefix) { $argList += @('-CqPrefix', $Config.CqPrefix) }
            if ($Config.RaUpn) { $argList += @('-RaUpn', $Config.RaUpn) }
            if ($Config.Language) { $argList += @('-Language', $Config.Language) }
            if ($Config.TimeZone) { $argList += @('-TimeZone', $Config.TimeZone) }
            if ($Config.BusinessHours) { $argList += @('-HoursJson', ($Config.BusinessHours | ConvertTo-Json -Compress)) }
            if ($Config.CqRaUpn) { $argList += @('-CqRaUpn', $Config.CqRaUpn) }
            if ($Config.TeamName) { $argList += @('-TeamName', $Config.TeamName) }
            if ($Config.AgentUpns) { $argList += @('-AgentUpns', $Config.AgentUpns) }
            if ($Config.RoutingMethod) { $argList += @('-RoutingMethod', $Config.RoutingMethod) }
            if ($Config.AlertTime) { $argList += @('-AlertTime', $Config.AlertTime) }
            if ($null -ne $Config.AllowOptOut) { $argList += @('-AllowOptOut', $Config.AllowOptOut) }
            if ($null -ne $Config.EnableCallback) { $argList += @('-EnableCallback', $Config.EnableCallback) }
            if ($Config.MusicOnHoldFileName) { $argList += @('-MusicOnHoldFileName', $Config.MusicOnHoldFileName) }
            if ($Config.MusicOnHoldPath) { $argList += @('-MusicOnHoldPath', $Config.MusicOnHoldPath) }
            if ($Config.OverflowThreshold) { $argList += @('-OverflowThreshold', $Config.OverflowThreshold) }
            if ($Config.TimeoutThreshold) { $argList += @('-TimeoutThreshold', $Config.TimeoutThreshold) }
            if ($Config.NoAnswerAction) { $argList += @('-NoAnswerAction', $Config.NoAnswerAction) }
            if ($Config.ForwardTargetCqRaUpn) { $argList += @('-ForwardTargetCqRaUpn', $Config.ForwardTargetCqRaUpn) }
            if ($Config.SharedVoicemailTeamName) { $argList += @('-SharedVoicemailTeamName', $Config.SharedVoicemailTeamName) }
            if ($Config.SharedVoicemailPrompt) { $argList += @('-SharedVoicemailPrompt', $Config.SharedVoicemailPrompt) }
            if ($Config.SharedVoicemailGroupId) { $argList += @('-SharedVoicemailGroupId', $Config.SharedVoicemailGroupId) }
            if ($Config.SharedVoicemailGroupInput) { $argList += @('-SharedVoicemailGroupInput', $Config.SharedVoicemailGroupInput) }
        }
        'CreateVoicemailGroup' {
            if ($Config.DisplayName) { $argList += @('-DisplayName', $Config.DisplayName) }
            if ($Config.MailNickname) { $argList += @('-MailNickname', $Config.MailNickname) }
            if ($Config.Description) { $argList += @('-Description', $Config.Description) }
            if ($Config.OwnerUpns) { $argList += @('-OwnerUpns', $Config.OwnerUpns) }
            if ($Config.MemberUpns) { $argList += @('-MemberUpns', $Config.MemberUpns) }
        }
        'AssignVoicemailGroup' {
            if ($Config.VoicemailGroupInput) { $argList += @('-VoicemailGroupInput', $Config.VoicemailGroupInput) }
            if ($Config.TargetType) { $argList += @('-TargetType', $Config.TargetType) }
            if ($Config.AaName) { $argList += @('-AaName', $Config.AaName) }
            if ($Config.CqName) { $argList += @('-CqName', $Config.CqName) }
        }
        'EnableEntVoiceRA' {
            if ($Config.ResourceUpn) { $argList += @('-ResourceUpn', $Config.ResourceUpn) }
            if ($Config.Extension) { $argList += @('-Extension', $Config.Extension) }
            if ($Config.RaType) { $argList += @('-RaType', $Config.RaType) }
            if ($Config.RaDisplayName) { $argList += @('-RaDisplayName', $Config.RaDisplayName) }
            if ($Config.LicensingGroupName) { $argList += @('-LicensingGroupName', $Config.LicensingGroupName) }
            if ($null -ne $Config.DryRun) { $argList += @('-DryRun', $Config.DryRun) }
        }
        'AddRAtoLicensingGroup' {
            if ($Config.RaUpn) { $argList += @('-RaUpn', $Config.RaUpn) }
            if ($Config.GroupName) { $argList += @('-GroupName', $Config.GroupName) }
        }
        'AddUsersToCQ' {
            if ($Config.CqName) { $argList += @('-CqName', $Config.CqName) }
            if ($Config.UserUpns) { $argList += @('-UserUpns', $Config.UserUpns) }
        }
        'RemoveUsersFromCQ' {
            if ($Config.CqName) { $argList += @('-CqName', $Config.CqName) }
            if ($Config.UserUpns) { $argList += @('-UserUpns', $Config.UserUpns) }
        }
        'CreateHolidaySchedule' {
            if ($Config.Args) { $argList += $Config.Args }
        }
        'UpdateAABusinessHours' {
            if ($Config.AaName) { $argList += @('-AaName', $Config.AaName) }
            if ($Config.RaUpn) { $argList += @('-RaUpn', $Config.RaUpn) }
            if ($Config.Mode) { $argList += @('-Mode', $Config.Mode) }
            if ($Config.BusinessHours) { $argList += @('-HoursJson', ($Config.BusinessHours | ConvertTo-Json -Compress)) }
        }
        'UpdateAAHolidaySchedule' {
            if ($Config.AaName) { $argList += @('-AaName', $Config.AaName) }
            if ($Config.RaUpn) { $argList += @('-RaUpn', $Config.RaUpn) }
            if ($Config.Mode) { $argList += @('-Mode', $Config.Mode) }
            if ($Config.ScheduleName) { $argList += @('-ScheduleName', $Config.ScheduleName) }
            if ($Config.HolidayRanges) { $argList += @('-HolidayRangesJson', ($Config.HolidayRanges | ConvertTo-Json -Compress)) }
            if ($Config.HolidayCallFlowName) { $argList += @('-HolidayCallFlowName', $Config.HolidayCallFlowName) }
            if ($Config.HolidayCallFlowId) { $argList += @('-HolidayCallFlowId', $Config.HolidayCallFlowId) }
        }
        default {
            throw "Unsupported action for config mapping: $ActionName"
        }
    }

    return $argList
}

if ($ListActions) {
    Write-ActionList
    return
}

if (-not $Action) {
    if ($NonInteractive) {
        throw 'NonInteractive requires -Action.'
    }

    $Action = Get-ActionFromMenu
}

$finalArgs = @()
if ($ConfigPath) {
    if (-not (Test-Path $ConfigPath)) {
        throw "Config file not found: $ConfigPath"
    }
    $configJson = Get-Content -Path $ConfigPath -Raw | ConvertFrom-Json
    $finalArgs += Convert-ConfigToArgs -ActionName $Action -Config $configJson
}
if ($ScriptArgs) {
    $finalArgs += $ScriptArgs
}

if ($DryRun) {
    Write-Host "=== Dry Run Summary ===" -ForegroundColor Cyan
    Write-Host "Action: $Action"
    if ($ConfigPath) { Write-Host "ConfigPath: $ConfigPath" }
    if ($finalArgs.Count -gt 0) {
        Write-Host "Arguments:"
        foreach ($arg in $finalArgs) {
            Write-Host "  $arg"
        }
    } else {
        Write-Host "Arguments: (none)"
    }
    Write-Host "No changes were applied." -ForegroundColor Yellow
    return
}

Invoke-Action -ActionName $Action -ArgsToPass $finalArgs


