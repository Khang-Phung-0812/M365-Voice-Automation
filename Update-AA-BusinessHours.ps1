<#
.SYNOPSIS
Updates business hours for an existing Auto Attendant.
.DESCRIPTION
Finds target AA, builds schedule updates, and applies add/replace business-hours behavior.
#>
param(
    [string]$AaName,
    [string]$RaUpn,
    [ValidateSet('Add', 'Replace')]
    [string]$Mode = 'Replace',
    [string]$HoursJson
)

$ErrorActionPreference = 'Stop'

function Read-RequiredInput {
    # Prompts for required values only when not provided as parameters.
    param(
        [string]$Prompt,
        [string]$CurrentValue
    )

    if ($CurrentValue) { return $CurrentValue }
    return (Read-Host $Prompt)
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

function Build-WeeklyHours {
    # Builds validated weekly business-hour ranges from config or interactive input.
    param([object]$Config)

    $dayNames = @('Monday','Tuesday','Wednesday','Thursday','Friday','Saturday','Sunday')
    $weekly = @{}
    foreach ($d in $dayNames) { $weekly[$d] = @() }

    $spanMap = @{}
    foreach ($d in $dayNames) { $spanMap[$d] = @() }

    function Read-TimeValue {
        # Re-prompts until a valid HH:MM value is provided.
        param([string]$Prompt)
        while ($true) {
            $value = Read-Host $Prompt
            try {
                [void][TimeSpan]::Parse($value)
                return $value
            } catch {
                Write-Host "Invalid time format. Use 24h HH:MM (e.g., 08:00)." -ForegroundColor Yellow
            }
        }
    }

    function Add-ValidatedRange {
        # Prevents invalid or overlapping day ranges before schedule creation.
        param(
            [string]$Day,
            [string]$StartStr,
            [string]$EndStr
        )

        $start = [TimeSpan]::Parse($StartStr)
        $end = [TimeSpan]::Parse($EndStr)

        if ($end -le $start) { throw "End time must be after start time for $Day ($StartStr - $EndStr)." }

        foreach ($span in $spanMap[$Day]) {
            if ($start -lt $span.End -and $end -gt $span.Start) {
                throw "Overlapping time range on ${Day}: $StartStr - $EndStr."
            }
        }

        $spanMap[$Day] += [pscustomobject]@{ Start = $start; End = $end }
        $weekly[$Day] += New-CsOnlineTimeRange -Start $StartStr -End $EndStr
    }

    if ($Config -and $Config.UseStandard) {
        $days = if ($Config.Days) { $Config.Days } else { @('Monday','Tuesday','Wednesday','Thursday','Friday') }
        foreach ($d in $days) {
            Add-ValidatedRange -Day $d -StartStr $Config.OpenTime -EndStr $Config.CloseTime
        }
    }

    if ($Config -and $Config.Days) {
        foreach ($prop in $Config.Days.PSObject.Properties) {
            $day = $prop.Name
            foreach ($range in $prop.Value) {
                Add-ValidatedRange -Day $day -StartStr $range.Start -EndStr $range.End
            }
        }
    }

    if (-not $Config) {
        $useStandard = Read-Host "Use same hours Monday to Friday? (Y/N)"
        if ($useStandard -match '^y') {
            $openTime = Read-TimeValue -Prompt "Enter opening time (24h format, e.g., 08:00)"
            $closeTime = Read-TimeValue -Prompt "Enter closing time (24h format, e.g., 17:00)"
            foreach ($d in @('Monday','Tuesday','Wednesday','Thursday','Friday')) {
                Add-ValidatedRange -Day $d -StartStr $openTime -EndStr $closeTime
            }
        } else {
            foreach ($d in $dayNames) {
                $addMore = $true
                while ($addMore) {
                    $open = Read-Host "Enter opening time for $d (24h format or 'closed')"
                    if ($open -eq 'closed') { break }
                    while ($true) {
                        $close = Read-TimeValue -Prompt "Enter closing time for $d"
                        try {
                            Add-ValidatedRange -Day $d -StartStr $open -EndStr $close
                            break
                        } catch {
                            Write-Host $_.Exception.Message -ForegroundColor Yellow
                            $open = Read-TimeValue -Prompt "Enter opening time for $d (24h format, e.g., 08:00)"
                        }
                    }
                    $more = Read-Host "Add another time range for $d? (yes/no)"
                    $addMore = ($more -match '^y')
                }
            }
        }
    }

    return $weekly
}

function Merge-WeeklyHours {
    # Merges existing and new day ranges for Add mode.
    param(
        [hashtable]$Existing,
        [hashtable]$New
    )

    $merged = @{}
    foreach ($day in $Existing.Keys) {
        $merged[$day] = @()
        if ($Existing[$day]) { $merged[$day] += $Existing[$day] }
        if ($New[$day]) { $merged[$day] += $New[$day] }
    }
    return $merged
}

Write-Host "=== Update Auto Attendant Business Hours ===" -ForegroundColor Cyan

$aa = Resolve-AutoAttendant -AaNameValue $AaName -RaUpnValue $RaUpn
$afterHours = $aa.CallHandlingAssociations | Where-Object { $_.Type -eq 'AfterHours' }
if (-not $afterHours) {
    throw "No AfterHours association found on Auto Attendant $($aa.Name)."
}

$hoursConfig = if ($HoursJson) { $HoursJson | ConvertFrom-Json } else { $null }
$newWeekly = Build-WeeklyHours -Config $hoursConfig

if ($Mode -eq 'Add') {
    $existingSchedule = Get-CsOnlineSchedule -Identity $afterHours[0].ScheduleId -ErrorAction Stop
    $existingWeekly = @{
        Monday    = @($existingSchedule.MondayHours)
        Tuesday   = @($existingSchedule.TuesdayHours)
        Wednesday = @($existingSchedule.WednesdayHours)
        Thursday  = @($existingSchedule.ThursdayHours)
        Friday    = @($existingSchedule.FridayHours)
        Saturday  = @($existingSchedule.SaturdayHours)
        Sunday    = @($existingSchedule.SundayHours)
    }
    $newWeekly = Merge-WeeklyHours -Existing $existingWeekly -New $newWeekly
}

$timestamp = Get-Date -Format 'yyyyMMddHHmmss'
$scheduleName = "$($aa.Name) Business Hours $timestamp"
$businessHours = New-CsOnlineSchedule -Name $scheduleName `
    -WeeklyRecurrentSchedule `
    -MondayHours @($newWeekly['Monday']) `
    -TuesdayHours @($newWeekly['Tuesday']) `
    -WednesdayHours @($newWeekly['Wednesday']) `
    -ThursdayHours @($newWeekly['Thursday']) `
    -FridayHours @($newWeekly['Friday']) `
    -SaturdayHours @($newWeekly['Saturday']) `
    -SundayHours @($newWeekly['Sunday']) `
    -Complement

$newAfterHours = @()
foreach ($assoc in $afterHours) {
    $newAfterHours += New-CsAutoAttendantCallHandlingAssociation `
        -Type AfterHours -ScheduleId $businessHours.Id -CallFlowId $assoc.CallFlowId
}

$otherAssocs = $aa.CallHandlingAssociations | Where-Object { $_.Type -ne 'AfterHours' }
$newAssocs = @()
if ($otherAssocs) { $newAssocs += $otherAssocs }
$newAssocs += $newAfterHours

Set-CsAutoAttendant -Identity $aa.Id `
    -LanguageId $aa.LanguageId `
    -TimeZoneId $aa.TimeZoneId `
    -DefaultCallFlow $aa.DefaultCallFlow `
    -CallFlows $aa.CallFlows `
    -CallHandlingAssociations $newAssocs

Write-Host "Business hours updated for Auto Attendant: $($aa.Name)" -ForegroundColor Green


