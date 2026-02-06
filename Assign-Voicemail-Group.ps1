<#
.SYNOPSIS
Assigns a shared voicemail group to selected Auto Attendants and/or Call Queues.
.DESCRIPTION
Lets you select targets, detects missing voicemail wiring, and applies voicemail settings with prompts.
#>
param(
    [string]$VoicemailGroupInput,
    [ValidateSet('AA','CQ','Both')]
    [string]$TargetType = 'Both',
    [string]$AaName,
    [string]$CqName
)

$ErrorActionPreference = 'Stop'

function Initialize-ExchangeOnlineConnection {
    # Ensures EXO connectivity for shared voicemail group lookup.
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

function Resolve-VoicemailGroupId {
    # Resolves display name/email input to external directory object ID.
    param([string]$GroupInput)

    if (-not $GroupInput) {
        $GroupInput = Read-Host "Enter Shared Voicemail Group Display Name or Email"
    }

    Initialize-ExchangeOnlineConnection

    $group = Get-UnifiedGroup -Identity $GroupInput -ErrorAction SilentlyContinue
    if (-not $group) {
        $filterValue = $GroupInput.Replace("'", "''")
        $group = Get-UnifiedGroup -Filter "DisplayName eq '$filterValue'" -ErrorAction SilentlyContinue | Select-Object -First 1
    }
    if (-not $group) { throw "Shared voicemail group not found: $GroupInput" }
    return $group.ExternalDirectoryObjectId
}

function Initialize-TeamsConnection {
    # Ensures Teams PowerShell connectivity before AA/CQ operations.
    try {
        $null = Get-CsTenant -ErrorAction Stop
        Write-Host "Connected to Microsoft Teams PowerShell." -ForegroundColor Green
    } catch {
        Write-Host "Not connected to Microsoft Teams. Establishing connection..." -ForegroundColor Yellow
        Connect-MicrosoftTeams
        $null = Get-CsTenant -ErrorAction Stop
        Write-Host "Connection established successfully." -ForegroundColor Green
    }
}

function Select-Items {
    # Selects AA/CQ targets via Out-GridView with text fallback.
    param(
        [object[]]$Items,
        [string]$Title
    )

    if (Get-Command Out-GridView -ErrorAction SilentlyContinue) {
        return $Items | Out-GridView -Title $Title -PassThru
    }

    Write-Host "Out-GridView is not available. Falling back to text selection." -ForegroundColor Yellow
    $i = 1
    foreach ($item in $Items) {
        Write-Host ("{0,2}) [{1}] {2}" -f $i, $item.Type, $item.Name)
        $i++
    }
    $choice = Read-Host "Enter selection numbers (comma-separated)"
    $indices = $choice -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^\d+$' } | ForEach-Object { [int]$_ }
    return $indices | ForEach-Object { $Items[$_ - 1] } | Where-Object { $_ }
}

function Test-AaHasVoicemail {
    # Checks whether an AA configuration already references the target voicemail group.
    param(
        [object]$Aa,
        [string]$VmId
    )
    $json = $Aa | ConvertTo-Json -Depth 12
    return ($json -match [regex]::Escape($VmId))
}

function Update-VoicemailForAAAfterHours {
    # Rebuilds/attaches After Hours flow so calls route to shared voicemail.
    param(
        [object]$Aa,
        [string]$VmId
    )

    $afterHoursAssoc = $Aa.CallHandlingAssociations | Where-Object { $_.Type -eq 'AfterHours' } | Select-Object -First 1
    $scheduleId = $null
    if ($afterHoursAssoc) { $scheduleId = $afterHoursAssoc.ScheduleId }
    elseif ($Aa.BusinessHoursScheduleId) { $scheduleId = $Aa.BusinessHoursScheduleId }
    elseif ($Aa.CallHandlingAssociations) {
        $scheduleId = ($Aa.CallHandlingAssociations | Select-Object -First 1).ScheduleId
    }
    if (-not $scheduleId) { throw "Unable to determine schedule ID for After Hours on AA: $($Aa.Name)" }

    $vmTarget = New-CsAutoAttendantCallableEntity -Identity $VmId -Type SharedVoicemail -EnableTranscription -EnableSharedVoicemailSystemPromptSuppression
    $menuOption = New-CsAutoAttendantMenuOption -Action TransferCallToTarget -CallTarget $vmTarget -DtmfResponse Automatic
    $menu = New-CsAutoAttendantMenu -Name "AfterHours_SharedVoicemail" -MenuOptions @($menuOption)
    $afterHoursFlow = New-CsAutoAttendantCallFlow -Name "After Hours Shared Voicemail" -Greetings @() -Menu $menu

    $callFlows = @($Aa.CallFlows)
    if ($afterHoursAssoc -and $afterHoursAssoc.CallFlowId) {
        $callFlows = $callFlows | Where-Object { $_.Id -ne $afterHoursAssoc.CallFlowId }
    }
    $callFlows += $afterHoursFlow

    $associations = @($Aa.CallHandlingAssociations | Where-Object { $_.Type -ne 'AfterHours' })
    $associations += New-CsAutoAttendantCallHandlingAssociation -Type AfterHours -ScheduleId $scheduleId -CallFlowId $afterHoursFlow.Id

    Set-CsAutoAttendant -Identity $Aa.Identity `
        -LanguageId $Aa.LanguageId `
        -TimeZoneId $Aa.TimeZoneId `
        -DefaultCallFlow $Aa.DefaultCallFlow `
        -CallFlows $callFlows `
        -CallHandlingAssociations $associations
}

function Update-VoicemailForCQ {
    # Applies shared voicemail settings for CQ timeout and overflow actions.
    param(
        [object]$Cq,
        [string]$VmId,
        [string]$VmPrompt
    )

    Set-CsCallQueue -Identity $Cq.Identity `
        -OverflowAction SharedVoicemail `
        -OverflowActionTarget $VmId `
        -TimeoutAction SharedVoicemail `
        -TimeoutActionTarget $VmId `
        -OverflowSharedVoicemailTextToSpeechPrompt $VmPrompt `
        -TimeoutSharedVoicemailTextToSpeechPrompt $VmPrompt `
        -EnableOverflowSharedVoicemailTranscription:$true `
        -EnableTimeoutSharedVoicemailTranscription:$true `
        -EnableOverflowSharedVoicemailSystemPromptSuppression:$true `
        -EnableTimeoutSharedVoicemailSystemPromptSuppression:$true
}

Initialize-TeamsConnection
$vmId = Resolve-VoicemailGroupId -GroupInput $VoicemailGroupInput

$items = @()
if ($TargetType -eq 'AA' -or $TargetType -eq 'Both') {
    $aaList = Get-CsAutoAttendant | Select-Object Name, Identity
    foreach ($aa in $aaList) {
        $items += [pscustomobject]@{
            Type = 'AA'
            Name = $aa.Name
            Identity = $aa.Identity
        }
    }
}
if ($TargetType -eq 'CQ' -or $TargetType -eq 'Both') {
    $cqList = Get-CsCallQueue | Select-Object Name, Identity, OverflowAction, OverflowActionTarget, TimeoutAction, TimeoutActionTarget
    foreach ($cq in $cqList) {
        $items += [pscustomobject]@{
            Type = 'CQ'
            Name = $cq.Name
            Identity = $cq.Identity
            OverflowAction = $cq.OverflowAction
            TimeoutAction = $cq.TimeoutAction
            OverflowTarget = $cq.OverflowActionTarget
            TimeoutTarget = $cq.TimeoutActionTarget
        }
    }
}

if ($AaName) {
    $items = $items | Where-Object { $_.Type -eq 'AA' -and $_.Name -eq $AaName }
}
if ($CqName) {
    $items = $items | Where-Object { $_.Type -eq 'CQ' -and $_.Name -eq $CqName }
}

if (-not $items -or $items.Count -eq 0) {
    throw "No AA/CQ items found for selection."
}

$selected = Select-Items -Items $items -Title "Select AA/CQ to apply shared voicemail"
if (-not $selected) { throw "No selection made." }

$cqPrompt = Read-Host "Enter the shared voicemail prompt to use for CQ timeout/overflow"

foreach ($item in $selected) {
    if ($item.Type -eq 'AA') {
        $aa = Get-CsAutoAttendant -Identity $item.Identity
        $hasVm = Test-AaHasVoicemail -Aa $aa -VmId $vmId
        if ($hasVm) {
            Write-Host "AA already references shared voicemail. Skipping: $($aa.Name)" -ForegroundColor Yellow
            continue
        }
        $choice = Read-Host "AA '$($aa.Name)' has no shared voicemail. Apply to After Hours? (Y/N)"
        if ($choice -match '^y') {
            Update-VoicemailForAAAfterHours -Aa $aa -VmId $vmId
            Write-Host "Applied shared voicemail to AA After Hours: $($aa.Name)" -ForegroundColor Green
        } else {
            Write-Host "Skipped AA: $($aa.Name)" -ForegroundColor Yellow
        }
    }

    if ($item.Type -eq 'CQ') {
        $cq = Get-CsCallQueue -Identity $item.Identity
        $needsVm = ($cq.OverflowAction -ne 'SharedVoicemail' -or $cq.OverflowActionTarget -ne $vmId -or
            $cq.TimeoutAction -ne 'SharedVoicemail' -or $cq.TimeoutActionTarget -ne $vmId)
        if (-not $needsVm) {
            Write-Host "CQ already references shared voicemail. Skipping: $($cq.Name)" -ForegroundColor Yellow
            continue
        }
        $choice = Read-Host "CQ '$($cq.Name)' is missing shared voicemail for timeout/overflow. Apply? (Y/N)"
        if ($choice -match '^y') {
            Update-VoicemailForCQ -Cq $cq -VmId $vmId -VmPrompt $cqPrompt
            Write-Host "Applied shared voicemail to CQ timeout/overflow: $($cq.Name)" -ForegroundColor Green
        } else {
            Write-Host "Skipped CQ: $($cq.Name)" -ForegroundColor Yellow
        }
    }
}

