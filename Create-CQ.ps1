<#
.SYNOPSIS
Creates or updates a Teams Call Queue.
.DESCRIPTION
Collects agent/routing/overflow settings, applies CQ configuration, and links the CQ resource account.
#>
param(
    [string]$CqName,
    [string]$CqRaUpn,
    [string]$TeamName,
    [string[]]$AgentUpns,
    [ValidateSet('Attendant','Serial','RoundRobin','LongestIdle')]
    [string]$RoutingMethod,
    [int]$AlertTime,
    [Nullable[bool]]$AllowOptOut,
    [Nullable[bool]]$EnableCallback,
    [string]$MusicOnHoldFileName,
    [string]$MusicOnHoldPath,
    [int]$OverflowThreshold,
    [int]$TimeoutThreshold,
    [ValidateSet('Disconnect','Forward','SharedVoicemail')]
    [string]$NoAnswerAction,
    [string]$ForwardTargetCqRaUpn,
    [string]$SharedVoicemailTeamName,
    [string]$SharedVoicemailPrompt,
    [ValidateSet('Update','Skip','Fail')]
    [string]$IfExists = 'Update',
    [string]$SharedVoicemailGroupId,
    [string]$SharedVoicemailGroupInput
)

$ErrorActionPreference = 'Stop'

function Read-RequiredInput {
    # Prompts for mandatory input only when a parameter was not provided.
    param(
        [string]$Prompt,
        [string]$CurrentValue
    )

    if ($CurrentValue) { return $CurrentValue }
    return (Read-Host $Prompt)
}

function Read-OptionalInput {
    # Prompts for optional input only when a parameter was not provided.
    param(
        [string]$Prompt,
        [string]$CurrentValue
    )

    if ($CurrentValue) { return $CurrentValue }
    return (Read-Host $Prompt)
}

function Read-YesNo {
    # Normalizes yes/no prompts to boolean values with parameter override support.
    param(
        [string]$Prompt,
        [Nullable[bool]]$CurrentValue
    )

    if ($null -ne $CurrentValue) { return [bool]$CurrentValue }
    return ((Read-Host $Prompt) -match '^y')
}

function Test-Upn {
    # Lightweight UPN format check used before Teams lookups.
    param([string]$Value)
    return ($Value -match '^[^@\s]+@[^@\s]+\.[^@\s]+$')
}

function Test-UpnOrThrow {
    # Enforces UPN format and stops execution on invalid values.
    param(
        [string]$Value,
        [string]$Label
    )
    if (-not (Test-Upn -Value $Value)) {
        throw "Invalid UPN for ${Label}: $Value"
    }
}

function Initialize-ExchangeOnlineConnection {
    # Ensures EXO connectivity for shared voicemail group resolution.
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

function Resolve-VoicemailGroupIdWithPrompt {
    # Resolves a shared voicemail group to an EXO external directory object ID.
    # If the group does not exist, offers to create one and returns the new group ID.
    param(
        [string]$GroupId,
        [string]$GroupInput
    )
    Initialize-ExchangeOnlineConnection

    if ($GroupId) { return $GroupId }
    if (-not $GroupInput) {
        $GroupInput = Read-Host "Enter Shared Voicemail Group Display Name or Email"
    }
    if (-not $GroupInput) { return $null }

    $group = Get-UnifiedGroup -Identity $GroupInput -ErrorAction SilentlyContinue
    if (-not $group) {
        $filterValue = $GroupInput.Replace("'", "''")
        $group = Get-UnifiedGroup -Filter "DisplayName eq '$filterValue'" -ErrorAction SilentlyContinue | Select-Object -First 1
    }
    if (-not $group -and $GroupInput -match '@') {
        $filterValue = $GroupInput.Replace("'", "''")
        $group = Get-UnifiedGroup -Filter "PrimarySmtpAddress -eq '$filterValue'" -ErrorAction SilentlyContinue | Select-Object -First 1
    }

    if ($group) { return $group.ExternalDirectoryObjectId }

    Write-Host "Shared voicemail group not found: $GroupInput" -ForegroundColor Yellow
    $create = Read-Host "Create voicemail group now? (Y/N)"
    if ($create -match '^y') {
        $createdGroup = & (Join-Path $PSScriptRoot 'Create-Voicemail-Group.ps1')
        if ($createdGroup -and $createdGroup.Id) {
            Write-Host "Using shared voicemail group: $($createdGroup.DisplayName)" -ForegroundColor Green
            return $createdGroup.Id
        }
    }

    return $null
}

function Resolve-CqResourceAccount {
    # Resolves a CQ resource account with retries to handle post-create replication lag in Teams backend.
    param(
        [Parameter(Mandatory = $true)]
        [string]$Upn,
        [int]$MaxAttempts = 12,
        [int]$DelaySeconds = 5
    )

    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        try {
            $ra = Get-CsOnlineApplicationInstance -Identity $Upn -ErrorAction Stop
            if ($ra) { return $ra }
        } catch {
            # Ignore transient userId/replication errors while retrying.
        }

        Start-Sleep -Seconds $DelaySeconds
    }

    throw "CQ Resource Account is not resolvable yet: $Upn. Wait a minute and retry."
}

function Read-TimeoutThresholdSeconds {
    # Collects timeout as minutes + allowed seconds (0/15/30/45), matching TAC behavior.
    param(
        [int]$AlertTimeSeconds,
        [int]$CurrentValueSeconds
    )

    if ($CurrentValueSeconds -gt 0) {
        if (($CurrentValueSeconds % 15) -ne 0) {
            throw "Timeout threshold must be in 15-second increments."
        }
        if ($CurrentValueSeconds -le $AlertTimeSeconds) {
            throw "Timeout threshold must be greater than agent alert time."
        }
        return $CurrentValueSeconds
    }

    while ($true) {
        [int]$minutes = Read-Host "Enter maximum wait time minutes (0 or greater)"
        if ($minutes -lt 0) {
            Write-Host "Minutes must be 0 or greater." -ForegroundColor Yellow
            continue
        }

        Write-Host "Select wait-time seconds:" -ForegroundColor Cyan
        Write-Host "1. 0"
        Write-Host "2. 15"
        Write-Host "3. 30"
        Write-Host "4. 45"
        $secondsChoice = Read-Host "Enter 1-4"
        $seconds = switch ($secondsChoice) {
            '1' { 0 }
            '2' { 15 }
            '3' { 30 }
            '4' { 45 }
            default { -1 }
        }

        if ($seconds -lt 0) {
            Write-Host "Invalid seconds selection." -ForegroundColor Yellow
            continue
        }

        $total = ($minutes * 60) + $seconds
        if ($total -le $AlertTimeSeconds) {
            Write-Host "Total wait time must be greater than the agent alert time ($AlertTimeSeconds seconds)." -ForegroundColor Yellow
            continue
        }

        return $total
    }
}

function Add-IfCallQueueParamSupported {
    # Adds a parameter only when supported by current New/Set-CsCallQueue cmdlets.
    param(
        [hashtable]$TargetParams,
        [string]$Name,
        [object]$Value
    )

    if ($null -eq $Value) { return }
    if (-not $script:NewCallQueueCmd -or -not $script:SetCallQueueCmd) { return }

    if ($script:NewCallQueueCmd.Parameters.ContainsKey($Name) -and $script:SetCallQueueCmd.Parameters.ContainsKey($Name)) {
        $TargetParams[$Name] = $Value
    }
}

# Check Teams connectivity
try {
    $null = Get-CsTenant -ErrorAction Stop
    Write-Host "Connected to Microsoft Teams PowerShell." -ForegroundColor Green
}
catch {
    Write-Host "Not connected to Microsoft Teams. Establishing connection..." -ForegroundColor Yellow
    Connect-MicrosoftTeams

    try {
        $null = Get-CsTenant -ErrorAction Stop
        Write-Host "Connection established successfully." -ForegroundColor Green
    }
    catch {
        Write-Host "Failed to connect to Microsoft Teams. Please verify your credentials or network access." -ForegroundColor Red
        throw
    }
}

Write-Host "=== Create Call Queue ===" -ForegroundColor Cyan

# -------------------------
# Inputs
# -------------------------
$cqName = Read-RequiredInput -Prompt "Enter the Call Queue display name" -CurrentValue $CqName
$cqRaUpn = Read-RequiredInput -Prompt "Enter the UPN of the Call Queue Resource Account (e.g. admissions-cq@contoso.com)" -CurrentValue $CqRaUpn
Test-UpnOrThrow -Value $cqRaUpn -Label 'Call Queue Resource Account'

# Get or create Resource Account
$cqRA = Get-CsOnlineApplicationInstance -Identity $cqRaUpn -ErrorAction SilentlyContinue
if (-not $cqRA) {
    $create = Read-Host "CQ Resource Account not found. Create it now? (Y/N)"
    if ($create -notmatch '^y') {
        throw "Call Queue Resource Account not found: $cqRaUpn"
    }
    $domain = Read-Host "Enter tenant domain for CQ RA (e.g., contoso.com)"
    $prefix = $cqRaUpn.Split('@')[0]
    & (Join-Path $PSScriptRoot 'Create-AA-and-CQ-Resource-Accounts.ps1') `
        -Domain $domain `
        -CqName $cqName `
        -CqPrefix $prefix `
        -OnlyCQ
    $cqRA = Resolve-CqResourceAccount -Upn $cqRaUpn
    Write-Host "Created Call Queue Resource Account: $($cqRA.DisplayName) ($($cqRA.UserPrincipalName))" -ForegroundColor Green
} else {
    $cqRA = Resolve-CqResourceAccount -Upn $cqRaUpn
    Write-Host "Found Call Queue Resource Account: $($cqRA.DisplayName)" -ForegroundColor Green
}

# ---------------------------------------------------------------------
# Agents
# ---------------------------------------------------------------------
Write-Host "`nSelect how calls will be answered:" -ForegroundColor Cyan
Write-Host "1. Team"
Write-Host "2. Individual Users / Groups"
$ansType = if ($TeamName) { '1' } elseif ($AgentUpns) { '2' } else { Read-Host "Enter 1 or 2" }

$agents = @()

switch ($ansType) {
    '1' {
        $teamName = Read-RequiredInput -Prompt "Enter the Team display name" -CurrentValue $TeamName
        $team = Get-Team -DisplayName $teamName -ErrorAction Stop
        $agents = (Get-TeamUser -GroupId $team.GroupId | ForEach-Object {
                (Get-CsOnlineUser $_.User).Identity
            })
    }
    '2' {
        $upns = if ($AgentUpns -and $AgentUpns.Count -gt 0) {
            $AgentUpns
        } else {
            (Read-Host "Enter user UPNs separated by commas (e.g., user1@contoso.com or user2@my.contoso.com)") -split ',' | ForEach-Object { $_.Trim() }
        }
        foreach ($upn in $upns) {
            Test-UpnOrThrow -Value $upn -Label 'Agent UPN'
            $user = Get-CsOnlineUser -Identity $upn -ErrorAction SilentlyContinue
            if ($user) { $agents += $user.Identity; Write-Host "Added $upn" -ForegroundColor Green }
            else { Write-Host "Not found: $upn" -ForegroundColor Yellow }
        }
    }
    default { throw "Invalid selection." }
}

if (-not $agents) { throw "No valid users found." }

# -------------------------
# Routing method
# -------------------------
Write-Host "Choose routing method:"
Write-Host "1. Attendant (When attendant routing is used, the first call in the queue will ring all of the call agents at the same time. The first call agent to pick up the call gets the call.)"
Write-Host "2. Serial (When serial routing is used, incoming calls will ring call agents one by one, starting from the beginning of the call agent list.)"
Write-Host "3. RoundRobin (When round robin routing is used, each call agent will get the same number of calls from the queue.)"
Write-Host "4. LongestIdle (When longest idle routing is used, the next call in the queue will ring the opted-in call agent that has been in presence state Available the longest.)"
$routingMethod = if ($RoutingMethod) {
    $RoutingMethod
} else {
    $routingChoice = Read-Host "Enter choice (1-4)"
    switch ($routingChoice) {
        1 { "Attendant" }
        2 { "Serial" }
        3 { "RoundRobin" }
        4 { "LongestIdle" }
        Default {
            Write-Host "Invalid choice. Exiting." -ForegroundColor Red
            throw "Invalid routing method choice."
        }
    }
}

# Cache cmdlet metadata for module-safe parameter adds.
$script:NewCallQueueCmd = Get-Command New-CsCallQueue -ErrorAction Stop
$script:SetCallQueueCmd = Get-Command Set-CsCallQueue -ErrorAction Stop

# === Agent Alert Time ===

[int]$alertTime = if ($AlertTime) { $AlertTime } else { Read-Host "Agent alert time (seconds, 5-180)" }
if ($alertTime -lt 5 -or $alertTime -gt 180) { throw "Agent alert time must be between 5 and 180 seconds." }
$optOut = Read-YesNo -Prompt "Allow agents to opt out? (yes/no)" -CurrentValue $AllowOptOut
$callback = Read-YesNo -Prompt "Enable caller callback? (yes/no)" -CurrentValue $EnableCallback

# ---------------------------------------------------------------------
# Music on hold
# ---------------------------------------------------------------------
Write-Host "`nMusic on hold:" -ForegroundColor Cyan
Write-Host "1. Default music"
Write-Host "2. Upload custom audio file"
$musicChoice = if ($MusicOnHoldPath) { '2' } else { Read-Host "Enter 1 or 2" }

if ($musicChoice -eq '2') {
    $fileName = Read-RequiredInput -Prompt "Enter the file name" -CurrentValue $MusicOnHoldFileName
    $path = Read-RequiredInput -Prompt "Enter full path to WAV or MP3 file" -CurrentValue $MusicOnHoldPath
    $content = [System.IO.File]::ReadAllBytes($path)
    $audioFileSalesHoldInQueueMusicID = (Import-CsOnlineAudioFile -ApplicationID HuntGroup -FileName $fileName -Content $content).ID
}

# --- Overflow / Timeout thresholds ---

[int]$overFlowThreshold = if ($OverflowThreshold) { $OverflowThreshold } else { Read-Host "Enter the maximum calls in the CQ (e.g., 50)" }
[int]$timeOutThreshold = Read-TimeoutThresholdSeconds -AlertTimeSeconds $alertTime -CurrentValueSeconds $TimeoutThreshold
if ($overFlowThreshold -le 0) { throw "Overflow threshold must be greater than 0." }
if ($timeOutThreshold -le $alertTime) { throw "Timeout threshold must be greater than agent alert time." }

# --- Select action for both overflow and timeout ---

try {
    Write-Host "`nSelect action when no one answers the call:" -ForegroundColor Cyan
    Write-Host "1. Disconnect the call"
    Write-Host "2. Transfer to another Call Queue"
    Write-Host "3. Send to Shared Voicemail"
    $choice = if ($NoAnswerAction) {
        switch ($NoAnswerAction) {
            'Disconnect' { '1' }
            'Forward' { '2' }
            'SharedVoicemail' { '3' }
        }
    } else {
        Read-Host "Enter 1 to 3"
    }
    
    # defaults
    $overFlowActionTarget = $null
    $timeOutActionTarget = $null

    # Voicemail prompts should be NULL unless SharedVoicemail is chosen
    $overflowVmPrompt = $null
    $timeoutVMPrompt = $null

    switch ($choice) {
        '1' {
            # --- Disconnect Call ---
            $overFlowAction = "DisconnectWithBusy"
            $timeOutAction = "Disconnect"
        }
        '2' {
            # --- Forward to another CQ ---

            $forwardTargetUpn = Read-RequiredInput -Prompt "Enter CQ Resource Account UPN (e.g., admissions-cq@contoso.com)" -CurrentValue $ForwardTargetCqRaUpn
            Test-UpnOrThrow -Value $forwardTargetUpn -Label 'Forward Target CQ RA'

            # Get CQ Resource Account ID
            $cqIdentity = (Get-CsOnlineUser $forwardTargetUpn).Identity

            if (-not $cqIdentity) {
                throw "Unable to find Call Queue Resource Account."
            }

            Write-Host "Call Queue found: $cqIdentity" -ForegroundColor Green

            $overFlowAction = "Forward"
            $timeOutAction = "Forward"

            $overFlowActionTarget = $cqIdentity
            $timeOutActionTarget = $cqIdentity
        }
        '3' {
            # --- Send to Voicemail ---
            $vmText = Read-OptionalInput -Prompt "Enter the prompt if no one answers the phone" -CurrentValue $SharedVoicemailPrompt
            $vmIdentity = Resolve-VoicemailGroupIdWithPrompt -GroupId $SharedVoicemailGroupId -GroupInput $SharedVoicemailGroupInput
            if (-not $vmIdentity) {
                throw "Shared voicemail was selected but no group was provided. Pass -SharedVoicemailGroupInput or -SharedVoicemailGroupId."
            }

            $overFlowAction = "SharedVoicemail"
            $timeOutAction = "SharedVoicemail"

            $overFlowActionTarget = $vmIdentity
            $timeOutActionTarget = $vmIdentity

            # Only now do we set the Voicemail prompts
            $overflowVmPrompt = $vmText
            $timeoutVMPrompt = $vmText
        }
        default { throw "Invalid selection" }
    }
}

catch {
    Write-Host "Failed to get the information for the CQ: $($_.Exception.Message)" -ForegroundColor Red
    throw
}

# --- No agents opted out/signed in handling ---
$noAgentAction = $null
$noAgentActionTarget = $null
$noAgentVmPrompt = $null
if ($optOut) {
    Write-Host "`nNo agents opted out/signed in handling (applies when all agents are unavailable):" -ForegroundColor Cyan
    Write-Host "1. Queue call"
    Write-Host "2. Disconnect"
    Write-Host "3. Redirect to another Call Queue"
    Write-Host "4. Redirect to Shared Voicemail"
    $noAgentChoice = Read-Host "Enter 1 to 4"

    switch ($noAgentChoice) {
        '1' {
            # Queue call is default behavior in many tenants; leave no-agent params unset.
        }
        '2' {
            $noAgentAction = 'Disconnect'
        }
        '3' {
            $noAgentTargetUpn = Read-Host "Enter CQ Resource Account UPN for no-agent redirect (e.g., admissions-cq@contoso.com)"
            Test-UpnOrThrow -Value $noAgentTargetUpn -Label 'No-Agent Target CQ RA'
            $noAgentTargetIdentity = (Get-CsOnlineUser -Identity $noAgentTargetUpn -ErrorAction Stop).Identity
            if (-not $noAgentTargetIdentity) {
                throw "Unable to find Call Queue Resource Account for no-agent redirect."
            }
            $noAgentAction = 'Forward'
            $noAgentActionTarget = $noAgentTargetIdentity
        }
        '4' {
            $noAgentVmPrompt = Read-Host "Enter no-agent shared voicemail prompt"
            $noAgentVmId = Resolve-VoicemailGroupIdWithPrompt -GroupId $SharedVoicemailGroupId -GroupInput $SharedVoicemailGroupInput
            if (-not $noAgentVmId) {
                throw "No-agent shared voicemail selected but no group was provided."
            }
            $noAgentAction = 'SharedVoicemail'
            $noAgentActionTarget = $noAgentVmId
        }
        default {
            throw "Invalid no-agent action selection."
        }
    }
}

# ---------------------------------------------------------------------
# Base CQ creation
# ---------------------------------------------------------------------
$params = @{
    Name                 = $cqName
    LanguageId           = "en-US"
    Users                = $agents
    RoutingMethod        = $routingMethod
    OverflowThreshold    = $overFlowThreshold
    OverflowAction       = $overFlowAction
    OverflowActionTarget = $overFlowActionTarget
    TimeoutThreshold     = $timeOutThreshold
    TimeoutAction        = $timeOutAction
    TimeoutActionTarget  = $timeOutActionTarget
    AgentAlertTime       = $alertTime
    AllowOptOut          = $optOut
    IsCallbackEnabled    = $callback
    PresenceBasedRouting = $false
    ConferenceMode       = $true
}

# Add Music On Hold setting
if ($audioFileSalesHoldInQueueMusicID) { $params.MusicOnHoldAudioFileId = $audioFileSalesHoldInQueueMusicID }
else { $params.UseDefaultMusicOnHold = $true }

# Add VM TTS prompts ONLY if action is SharedVoicemail
if ($overFlowAction -eq 'SharedVoicemail' -and $overflowVmPrompt) {
    $params.OverflowSharedVoicemailTextToSpeechPrompt = $overflowVmPrompt
    $params.EnableOverflowSharedVoicemailTranscription = $true
    $params.EnableOverflowSharedVoicemailSystemPromptSuppression = $true
}
if ($timeOutAction -eq 'SharedVoicemail' -and $timeoutVmPrompt) {
    $params.TimeoutSharedVoicemailTextToSpeechPrompt = $timeoutVmPrompt
    $params.EnableTimeoutSharedVoicemailTranscription = $true
    $params.EnableTimeoutSharedVoicemailSystemPromptSuppression = $true
}

# Add no-agent handling only if supported by current Teams module.
if ($noAgentAction) {
    Add-IfCallQueueParamSupported -TargetParams $params -Name 'NoAgentAction' -Value $noAgentAction
    Add-IfCallQueueParamSupported -TargetParams $params -Name 'NoAgentActionTarget' -Value $noAgentActionTarget
    if ($noAgentAction -eq 'SharedVoicemail' -and $noAgentVmPrompt) {
        Add-IfCallQueueParamSupported -TargetParams $params -Name 'NoAgentSharedVoicemailTextToSpeechPrompt' -Value $noAgentVmPrompt
        Add-IfCallQueueParamSupported -TargetParams $params -Name 'EnableNoAgentSharedVoicemailTranscription' -Value $true
        Add-IfCallQueueParamSupported -TargetParams $params -Name 'EnableNoAgentSharedVoicemailSystemPromptSuppression' -Value $true
    }
}

 # Create or update the CQ
$existingCq = Get-CsCallQueue -Name $cqName -ErrorAction SilentlyContinue
if ($existingCq) {
    switch ($IfExists) {
        'Skip' {
            Write-Host "Call Queue already exists. Skipping: $cqName" -ForegroundColor Yellow
            $cq = $existingCq
        }
        'Fail' { throw "Call Queue already exists: $cqName" }
        'Update' {
            Set-CsCallQueue -Identity $existingCq.Identity @params
            $cq = Get-CsCallQueue -Name $cqName
            Write-Host "`nUpdated Call Queue $($cq.Name)" -ForegroundColor Green
        }
    }
} else {
    $cq = New-CsCallQueue @params
    Write-Host "`nCreated Call Queue $($cq.Name)" -ForegroundColor Green
    $cq = Get-CsCallQueue -Name $cqName
}

if ($null -eq $cq.Identity -or $cq.Identity -eq "") {
    Write-Host "Could not retrieve CQ Identity. Run Get-CsCallQueue manually to confirm." -ForegroundColor Red
    throw "Could not retrieve CQ Identity."
}

# Link RA to CQ
 $cqAssoc = Get-CsOnlineApplicationInstanceAssociation -Identity $cqRA.ObjectId -ErrorAction SilentlyContinue
if (-not $cqAssoc -or $cqAssoc.ConfigurationId -ne $cq.Identity) {
    New-CsOnlineApplicationInstanceAssociation -Identities @($cqRA.ObjectId) `
        -ConfigurationId $cq.Identity -ConfigurationType CallQueue
}

Write-Host "Linked $($cqRA.UserPrincipalName) to Call Queue $($cq.Name)" -ForegroundColor Green

# -------------------------
# Verify users in the CQ
# -------------------------
$updatedCQ = Get-CsCallQueue -Name $cqName
Write-Host "`nCurrent assigned users:" -ForegroundColor Cyan
$updatedCQ.Users | ForEach-Object { Write-Host "  → $_" }



