<#
.SYNOPSIS
Updates holiday schedule associations for an existing Auto Attendant.
.DESCRIPTION
Finds target AA, resolves holiday schedule and call flow changes, and applies requested holiday mode.
#>
param(
    [string]$AaName,
    [string]$RaUpn,
    [ValidateSet('Attach', 'Replace', 'UpdateExisting')]
    [string]$Mode = 'Attach',
    [string]$ScheduleName,
    [string]$HolidayRangesJson,
    [string]$HolidayCallFlowName,
    [string]$HolidayCallFlowId
)

$ErrorActionPreference = 'Stop'

function Read-DateInput {
    # Re-prompts until a valid date is provided.
    param([string]$Prompt)
    while ($true) {
        $userInput = Read-Host $Prompt
        try {
            return [datetime]::Parse($userInput, [System.Globalization.CultureInfo]::InvariantCulture)
        } catch {
            Write-Host "Invalid date format. Please use MM/DD/YYYY." -ForegroundColor Red
        }
    }
}

function Read-TimeInput {
    # Re-prompts until a valid time is provided.
    param([string]$Prompt)
    while ($true) {
        $userInput = Read-Host $Prompt
        try {
            $parsed = [datetime]::Parse($userInput, [System.Globalization.CultureInfo]::InvariantCulture)
            return $parsed.TimeOfDay
        } catch {
            Write-Host "Invalid time format. Please use HH:MM AM/PM." -ForegroundColor Red
        }
    }
}

function Resolve-AutoAttendant {
    # Resolves AA by name or by RA association when UPN is provided.
    param(
        [string]$AaNameValue,
        [string]$RaUpnValue
    )

    if (-not $AaNameValue -and -not $RaUpnValue) {
        $AaNameValue = Read-Host "Enter Auto Attendant Name (or leave blank to use RA UPN)"
        if (-not $AaNameValue) {
            $RaUpnValue = Read-Host "Enter AA Resource Account UPN (e.g., admissions-aa@contoso.com)"
        }
    }

    if ($AaNameValue) {
        return Get-CsAutoAttendant -Name $AaNameValue -ErrorAction Stop
    }

    $ra = Get-CsOnlineApplicationInstance -Identity $RaUpnValue -ErrorAction Stop
    $assoc = Get-CsOnlineApplicationInstanceAssociation -Identity $ra.ObjectId -ErrorAction Stop
    if ($assoc.ConfigurationType -ne 'AutoAttendant') {
        throw "Resource account $RaUpnValue is not associated with an Auto Attendant."
    }
    return Get-CsAutoAttendant -Identity $assoc.ConfigurationId -ErrorAction Stop
}

function Resolve-CallFlowId {
    # Resolves holiday call flow by explicit ID, name, or interactive selection.
    param(
        [object]$AutoAttendant,
        [string]$FlowName,
        [string]$FlowId
    )

    if ($FlowId) { return $FlowId }

    if ($FlowName) {
        if ($AutoAttendant.DefaultCallFlow -and $AutoAttendant.DefaultCallFlow.Name -eq $FlowName) {
            return $AutoAttendant.DefaultCallFlow.Id
        }
        foreach ($flow in $AutoAttendant.CallFlows) {
            if ($flow.Name -eq $FlowName) { return $flow.Id }
        }
        throw "Call flow not found: $FlowName"
    }

    Write-Host "Select a call flow to use for holiday handling:" -ForegroundColor Cyan
    Write-Host "1) Default Call Flow"
    $index = 2
    foreach ($flow in $AutoAttendant.CallFlows) {
        Write-Host "$index) $($flow.Name)"
        $index++
    }
    $choice = Read-Host "Enter selection"
    if ($choice -eq '1') { return $AutoAttendant.DefaultCallFlow.Id }

    $choiceIndex = [int]$choice - 2
    if ($choiceIndex -ge 0 -and $choiceIndex -lt $AutoAttendant.CallFlows.Count) {
        return $AutoAttendant.CallFlows[$choiceIndex].Id
    }

    throw "Invalid call flow selection."
}

function Build-HolidayRanges {
    # Builds fixed holiday date/time ranges from config or interactive prompts.
    param([object]$Config)

    $ranges = @()
    if ($Config -and $Config.Ranges) {
        foreach ($r in $Config.Ranges) {
            $ranges += New-CsOnlineDateTimeRange -Start $r.Start -End $r.End
        }
        return $ranges
    }

    $continuous = Read-Host "Create a continuous holiday schedule date range? (yes/no)"
    if ($continuous.Trim().ToLower() -in @("yes","y")) {
        $startDate = Read-DateInput "Enter the start date (e.g., MM/DD/YYYY)"
        $startTime = Read-TimeInput "Enter the start time (12h format e.g., HH:MM AM/PM)"
        $endDate   = Read-DateInput "Enter the end date (e.g., MM/DD/YYYY)"
        $endTime   = Read-TimeInput "Enter the end time (12h format e.g., HH:MM AM/PM)"

        $startDateTime = $startDate.Date + $startTime
        $endDateTime   = $endDate.Date + $endTime

        if ($endDateTime -le $startDateTime) {
            throw "End date/time must be after start date/time for a continuous schedule."
        }

        $ranges += New-CsOnlineDateTimeRange `
            -Start $startDateTime.ToString("yyyy-MM-ddTHH:mm:ss") `
            -End $endDateTime.ToString("yyyy-MM-ddTHH:mm:ss")
        return $ranges
    }

    $startDate = Read-DateInput "Enter the start date (e.g., MM/DD/YYYY)"
    $endDate   = Read-DateInput "Enter the end date (e.g., MM/DD/YYYY)"
    $startTime = Read-TimeInput "Enter the start time (12h format e.g., HH:MM AM/PM)"
    $endTime   = Read-TimeInput "Enter the end time (12h format e.g., HH:MM AM/PM)"
    $crossDay = Read-Host "Does the end time occur on the next day? (yes/no)"

    $currentDate = $startDate
    while ($currentDate -le $endDate) {
        $startDateTime = $currentDate.Date + $startTime
        $endDateTime = if ($crossDay -match '^y') { $currentDate.AddDays(1).Date + $endTime } else { $currentDate.Date + $endTime }

        if (($crossDay -notmatch '^y') -and ($endDateTime -le $startDateTime)) {
            throw "End time must be after start time for same-day schedules."
        }

        $ranges += New-CsOnlineDateTimeRange `
            -Start $startDateTime.ToString("yyyy-MM-ddTHH:mm:ss") `
            -End $endDateTime.ToString("yyyy-MM-ddTHH:mm:ss")

        $currentDate = $currentDate.AddDays(1)
    }

    return $ranges
}

Write-Host "=== Update Auto Attendant Holiday Schedule ===" -ForegroundColor Cyan

$aa = Resolve-AutoAttendant -AaNameValue $AaName -RaUpnValue $RaUpn
$holidayAssocs = $aa.CallHandlingAssociations | Where-Object { $_.Type -eq 'Holiday' }

$scheduleName = if ($ScheduleName) { $ScheduleName } else { Read-Host "Enter holiday schedule name" }
$rangesConfig = if ($HolidayRangesJson) { $HolidayRangesJson | ConvertFrom-Json } else { $null }
$ranges = Build-HolidayRanges -Config $rangesConfig

if ($Mode -eq 'UpdateExisting') {
    if (-not $holidayAssocs) { throw "No holiday associations found on Auto Attendant $($aa.Name)." }

    $targetAssoc = $null
    foreach ($assoc in $holidayAssocs) {
        $sched = Get-CsOnlineSchedule -Identity $assoc.ScheduleId -ErrorAction Stop
        if ($sched.Name -eq $scheduleName) { $targetAssoc = $assoc; break }
    }
    if (-not $targetAssoc) { throw "Holiday schedule not found on AA: $scheduleName" }

    try {
        Set-CsOnlineSchedule -Identity $targetAssoc.ScheduleId -FixedSchedule -DateTimeRanges $ranges -ErrorAction Stop
        Write-Host "Holiday schedule updated: $scheduleName" -ForegroundColor Green
        return
    } catch {
        Write-Host "Set-CsOnlineSchedule failed; creating a new schedule and updating association." -ForegroundColor Yellow
        $holidaySchedule = New-CsOnlineSchedule -Name $scheduleName -FixedSchedule -DateTimeRanges $ranges
        $callFlowId = Resolve-CallFlowId -AutoAttendant $aa -FlowName $HolidayCallFlowName -FlowId $HolidayCallFlowId
        $newAssoc = New-CsAutoAttendantCallHandlingAssociation -Type Holiday -ScheduleId $holidaySchedule.Id -CallFlowId $callFlowId

        $newAssocs = @()
        foreach ($assoc in $aa.CallHandlingAssociations) {
            if ($assoc.ScheduleId -ne $targetAssoc.ScheduleId) { $newAssocs += $assoc }
        }
        $newAssocs += $newAssoc

        Set-CsAutoAttendant -Identity $aa.Id `
            -LanguageId $aa.LanguageId `
            -TimeZoneId $aa.TimeZoneId `
            -DefaultCallFlow $aa.DefaultCallFlow `
            -CallFlows $aa.CallFlows `
            -CallHandlingAssociations $newAssocs

        Write-Host "Holiday schedule replaced and updated for AA: $($aa.Name)" -ForegroundColor Green
        return
    }
}

$callFlowId = Resolve-CallFlowId -AutoAttendant $aa -FlowName $HolidayCallFlowName -FlowId $HolidayCallFlowId
$holidaySchedule = New-CsOnlineSchedule -Name $scheduleName -FixedSchedule -DateTimeRanges $ranges
$newHolidayAssoc = New-CsAutoAttendantCallHandlingAssociation -Type Holiday -ScheduleId $holidaySchedule.Id -CallFlowId $callFlowId

$updatedAssocs = @()
if ($Mode -eq 'Replace' -and $aa.CallHandlingAssociations) {
    $updatedAssocs = $aa.CallHandlingAssociations | Where-Object { $_.Type -ne 'Holiday' }
} elseif ($aa.CallHandlingAssociations) {
    $updatedAssocs = $aa.CallHandlingAssociations
}
$updatedAssocs += $newHolidayAssoc

Set-CsAutoAttendant -Identity $aa.Id `
    -LanguageId $aa.LanguageId `
    -TimeZoneId $aa.TimeZoneId `
    -DefaultCallFlow $aa.DefaultCallFlow `
    -CallFlows $aa.CallFlows `
    -CallHandlingAssociations $updatedAssocs

Write-Host "Holiday schedule updated for Auto Attendant: $($aa.Name)" -ForegroundColor Green


