<#
.SYNOPSIS
Creates or updates a Teams Auto Attendant.
.DESCRIPTION
Builds schedules and call flows, applies configuration, and links the AA resource account.
#>
param(
    [string]$AaName,
    [string]$RaUpn,
    [string]$Language = 'en-US',
    [string]$TimeZone = 'Central Standard Time',
    [string]$HoursJson,
    [ValidateSet('Update','Skip','Fail')]
    [string]$IfExists = 'Update',
    [string]$SharedVoicemailGroupId,
    [string]$SharedVoicemailGroupInput,
    [string]$CqRaUpnForAA
)

$ErrorActionPreference = 'Stop'

function Read-RequiredInput {
    # Prompts for required values only when not supplied via parameters.
    param(
        [string]$Prompt,
        [string]$CurrentValue
    )

    if ($CurrentValue) { return $CurrentValue }
    return (Read-Host $Prompt)
}

function Find-AppInstanceByUpn {
    # Finds an application instance by UPN with retry and broad fallback search.
    param([string]$Upn)

    $attempts = 3
    for ($i = 1; $i -le $attempts; $i++) {
        $ra = Get-CsOnlineApplicationInstance -Identity $Upn -ErrorAction SilentlyContinue
        if ($ra) { return $ra }
        Start-Sleep -Seconds 2
    }

    try {
        $all = Get-CsOnlineApplicationInstance -ResultSize 2000 -WarningAction SilentlyContinue
        return $all | Where-Object { $_.UserPrincipalName -eq $Upn } | Select-Object -First 1
    } catch {
        return $null
    }
}

function Resolve-ResourceAccount {
    # Wrapper for resource account lookup used by interactive and non-interactive paths.
    param(
        [string]$Upn
    )

    $ra = Find-AppInstanceByUpn -Upn $Upn
    return $ra
}

function Resolve-ResourceAccountWithPrompt {
    # Re-prompts until a valid AA resource account is found or user aborts.
    param(
        [string]$InitialUpn
    )

    $current = $InitialUpn
    while ($true) {
        $ra = Resolve-ResourceAccount -Upn $current
        if ($ra) { return $ra }
        Write-Host "Resource account not found: $current" -ForegroundColor Red
        $current = Read-Host "Re-enter AA Resource Account UPN (or type 'q' to quit)"
        if ($current -eq 'q') { throw "Resource account not found. Aborting." }
    }
}

function Resolve-AppInstanceId {
    # Resolves a resource account UPN to object ID for callable entities.
    param(
        [string]$Upn,
        [string]$Label
    )

    $app = Find-AppInstanceByUpn -Upn $Upn
    if ($app) { return $app.ObjectId }

    throw "Unable to find $Label resource account: $Upn"
}

function Resolve-AppInstanceIdWithPrompt {
    # Re-prompts for RA UPN when object ID resolution fails.
    param(
        [string]$InitialUpn,
        [string]$Label
    )

    $current = $InitialUpn
    while ($true) {
        try {
            return Resolve-AppInstanceId -Upn $current -Label $Label
        } catch {
            Write-Host $_.Exception.Message -ForegroundColor Red
            $current = Read-Host "Re-enter $Label Resource Account UPN (or type 'q' to quit)"
            if ($current -eq 'q') { throw "Resource account not found. Aborting." }
        }
    }
}
function Initialize-ExchangeOnlineConnection {
    # Ensures EXO session is available for voicemail group discovery.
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
    # Resolves shared voicemail target to external directory object ID.
    param(
        [string]$Label,
        [string]$GroupId,
        [string]$GroupInput
    )

    Initialize-ExchangeOnlineConnection

    if ($GroupId) { return $GroupId }

    if ($GroupInput) {
        $group = Get-UnifiedGroup -Identity $GroupInput -ErrorAction SilentlyContinue
        if (-not $group) {
            $filterValue = $GroupInput.Replace("'", "''")
            $group = Get-UnifiedGroup -Filter "DisplayName eq '$filterValue'" -ErrorAction SilentlyContinue | Select-Object -First 1
        }
        if ($group) { return $group.ExternalDirectoryObjectId }
    }

    while ($true) {
        $inputValue = Read-Host "Enter $Label Group Display Name or Email"
        if ($inputValue -eq 'q') { throw "Voicemail group not found. Aborting." }

        $group = Get-UnifiedGroup -Identity $inputValue -ErrorAction SilentlyContinue
        if (-not $group) {
            $filterValue = $inputValue.Replace("'", "''")
            $group = Get-UnifiedGroup -Filter "DisplayName eq '$filterValue'" -ErrorAction SilentlyContinue | Select-Object -First 1
        }

        if ($group) { return $group.ExternalDirectoryObjectId }

        Write-Host "Group not found: $inputValue" -ForegroundColor Red
        Write-Host "Type 'q' to quit or re-enter." -ForegroundColor Yellow
    }
}

function Build-WeeklyHours {
    # Builds validated weekly time ranges (including multi-range per day support).
    param([object]$Config)

    $dayNames = @('Monday','Tuesday','Wednesday','Thursday','Friday','Saturday','Sunday')
    $weekly = @{}
    foreach ($d in $dayNames) { $weekly[$d] = @() }

    $spanMap = @{}
    foreach ($d in $dayNames) { $spanMap[$d] = @() }

    function Read-TimeValue {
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
        Write-Host "`n=== Configure Business Hours ===" -ForegroundColor Cyan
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

Write-Host "=== Create Auto Attendant ===" -ForegroundColor Cyan

# --- Basic input ---
$aaName = Read-RequiredInput -Prompt "Enter Auto Attendant Name" -CurrentValue $AaName
$language = $Language
$timeZone = $TimeZone
$raUpn = Read-RequiredInput -Prompt "Enter AA Resource Account UPN (e.g., admissions-aa@contoso.com)" -CurrentValue $RaUpn

# --- Verify Resource Account ---
try {
    $ra = Resolve-ResourceAccountWithPrompt -InitialUpn $raUpn
    Write-Host "Resource account found: $($ra.DisplayName)" -ForegroundColor Green
}
catch {
    Write-Host "Resource account not found: $raUpn" -ForegroundColor Red
    throw
}

# --- Build Business Hours Schedule ---
try {
    $hoursConfig = if ($HoursJson) { $HoursJson | ConvertFrom-Json } else { $null }
    $weekly = Build-WeeklyHours -Config $hoursConfig

    # Create business hours object
    $scheduleName = "$aaName Business Hours $(Get-Date -Format 'yyyyMMddHHmmss')"
    $businessHours = New-CsOnlineSchedule -Name $scheduleName `
        -WeeklyRecurrentSchedule `
        -MondayHours @($weekly['Monday']) `
        -TuesdayHours @($weekly['Tuesday']) `
        -WednesdayHours @($weekly['Wednesday']) `
        -ThursdayHours @($weekly['Thursday']) `
        -FridayHours @($weekly['Friday']) `
        -SaturdayHours @($weekly['Saturday']) `
        -SundayHours @($weekly['Sunday']) `
        -Complement

    Write-Host "Business hours schedule created successfully." -ForegroundColor Green
}
catch {
    Write-Host "Failed to create business hours: $($_.Exception.Message)" -ForegroundColor Red
    throw
}

# --- Build default call flow ---
try {
    # Greeting prompt
    $greetingText = Read-Host "Please enter the greeting message"
    $greetingPrompt = New-CsAutoAttendantPrompt -TextToSpeechPrompt $greetingText

    # Ask user what they want to do after greeting
    Write-Host "`nSelect call flow action:" -ForegroundColor Cyan
    Write-Host "1. Disconnect the call"
    Write-Host "2. Redirect call to a Call Queue"
    Write-Host "3. Play a menu option"
    $actionChoice = Read-Host "Enter your choice (1, 2, or 3)"

    switch ($actionChoice) {
        '1' {
            # --- DISCONNECT CALL ---
            Write-Host "Configuring call flow to disconnect the call..." -ForegroundColor Yellow
            $menuOption = New-CsAutoAttendantMenuOption `
                -Action DisconnectCall `
                -DtmfResponse Automatic

            $menu = New-CsAutoAttendantMenu -Name "DisconnectMenu" -MenuOptions @($menuOption)

            $defaultFlow = New-CsAutoAttendantCallFlow `
                -Name "Disconnect Flow" `
                -Greetings @($greetingPrompt) `
                -Menu $menu
        }
    
        '2' {
            # --- TRANSFER TO CALL QUEUE ---
            $cqRA = Read-RequiredInput -Prompt "Enter CQ Resource Account UPN (e.g., admissions-cq@contoso.com)" -CurrentValue $CqRaUpnForAA

            # Get CQ Resource Account ID
            $cqIdentity = Resolve-AppInstanceIdWithPrompt -InitialUpn $cqRA -Label 'Call Queue'

            if (-not $cqIdentity) {
                throw "Unable to find Call Queue Resource Account."
            }

            Write-Host "Call Queue found: $cqIdentity" -ForegroundColor Green

            # Make the CQ RD ID callable
            $cqTarget = New-CsAutoAttendantCallableEntity -Identity $cqIdentity -Type ApplicationEndpoint

            # Build a menu option
            $menuOption = New-CsAutoAttendantMenuOption `
                -Action TransferCallToTarget `
                -CallTarget $cqTarget `
                -DtmfResponse Automatic

            # Build a menu
            $menu = New-CsAutoAttendantMenu -Name "TransferMenu" -MenuOptions @($menuOption)

            $defaultFlow = New-CsAutoAttendantCallFlow `
                -Name "Transfer Flow" `
                -Greetings @($greetingPrompt) `
                -Menu $menu
        }
        '3' {
            # --- PLAY MENU OPTION ---
            Write-Host "Configuring a menu with multiple options..." -ForegroundColor Yellow

            # Menu introduction text
            $menuPromptText = Read-Host "Enter text for the menu prompt (e.g., 'Press 1 for Admissions, 2 for Financial Aid, etc.')"
            $menuPrompt = New-CsAutoAttendantPrompt -TextToSpeechPrompt $menuPromptText

            # How many dial keys to configure
            [int]$optionCount = Read-Host "How many dial key options do you want to configure?"

            $menuOptions = @()

            for ($i = 1; $i -le $optionCount; $i++) {
                Write-Host "`n--- Configuring Menu Option #$i ---" -ForegroundColor Yellow
                $dtmf = Read-Host "Enter DTMF key for this option (e.g., 1, 2, 3)"
                $description = Read-Host "Enter a short description for this option (e.g., Admissions, IT Helpdesk)"

                Write-Host "`nSelect action for '$description' (dial key $dtmf):" -ForegroundColor Cyan
                Write-Host "1. Transfer to a Person (User)"
                Write-Host "2. Transfer to a Call Queue"
                Write-Host "3. Transfer to another Auto Attendant"
                Write-Host "4. Send to Voicemail"
                Write-Host "5. Transfer to an External Phone Number"
                $actionChoice = Read-Host "Enter your choice (1-5)"

                $menuOption = $null

                switch ($actionChoice) {
                    '1' {
                        # --- Transfer to Person ---
                        $userUpn = Read-Host "Enter the User UPN to transfer to (e.g., user1@contoso.com or user2@my.contoso.com)"
                        $userIdentity = (Get-CsOnlineUser $userUpn).Identity
                        if (-not $userIdentity) {
                            throw "User not found: $userUpn"
                        }
                        $target = New-CsAutoAttendantCallableEntity -Identity $userIdentity -Type User
                        $menuOption = New-CsAutoAttendantMenuOption `
                            -Action TransferCallToTarget `
                            -CallTarget $target `
                            -DtmfResponse $dtmf
                    }

                    '2' {
                        # --- Transfer to Call Queue ---
                        $cqRA = Read-RequiredInput -Prompt "Enter the Call Queue Resource Account UPN (e.g., admissions-cq@contoso.com)" -CurrentValue $CqRaUpnForAA
                        $cqIdentity = Resolve-AppInstanceIdWithPrompt -InitialUpn $cqRA -Label 'Call Queue'
                        if (-not $cqIdentity) {
                            throw "Call Queue Resource Account not found: $cqRA"
                        }
                        $target = New-CsAutoAttendantCallableEntity -Identity $cqIdentity -Type ApplicationEndpoint
                        $menuOption = New-CsAutoAttendantMenuOption `
                            -Action TransferCallToTarget `
                            -CallTarget $target `
                            -DtmfResponse $dtmf
                    }

                    '3' {
                        # --- Transfer to another Auto Attendant ---
                        $aaRA = Read-Host "Enter the Auto Attendant Resource Account UPN (e.g., admissions-aa@contoso.com)"
                        $aaIdentity = (Get-CsOnlineUser $aaRA).Identity
                        if (-not $aaIdentity) {
                            throw "Auto Attendant Resource Account not found: $aaRA"
                        }
                        $target = New-CsAutoAttendantCallableEntity -Identity $aaIdentity -Type ApplicationEndpoint
                        $menuOption = New-CsAutoAttendantMenuOption `
                            -Action TransferCallToTarget `
                            -CallTarget $target `
                            -DtmfResponse $dtmf
                    }

                    '4' {
                        # --- Send to Voicemail ---
                        $vmIdentity = Resolve-VoicemailGroupIdWithPrompt -Label 'Shared Voicemail' -GroupId $SharedVoicemailGroupId -GroupInput $SharedVoicemailGroupInput

                        $vmTarget = New-CsAutoAttendantCallableEntity -Identity $vmIdentity -Type SharedVoicemail -EnableTranscription -EnableSharedVoicemailSystemPromptSuppression
                        $menuOption = New-CsAutoAttendantMenuOption `
                            -Action TransferCallToTarget `
                            -CallTarget $vmTarget `
                            -DtmfResponse $dtmf
                    }

                    '5' {
                        # --- Transfer to External PSTN Number ---
                        $phoneNumber = Read-Host "Enter the external phone number in E.164 format (e.g., +17155551234)"
                        if ($phoneNumber -notmatch "^\+\d+$") {
                            throw "Invalid phone number format. Must be E.164 (e.g., +17155551234)"
                        }
                        $pstnTarget = New-CsAutoAttendantCallableEntity -Identity $phoneNumber -Type ExternalPstn
                        $menuOption = New-CsAutoAttendantMenuOption `
                            -Action TransferCallToTarget `
                            -CallTarget $pstnTarget `
                            -DtmfResponse $dtmf
                    }

                    Default {
                        throw "Invalid action selection for DTMF $dtmf. Please use 1 to 5."
                    }
                }

                $menuOptions += $menuOption
            }

            # Build the menu and call flow
            $menu = New-CsAutoAttendantMenu `
                -Name "DynamicActionMenu" `
                -Prompt $menuPrompt `
                -MenuOptions $menuOptions

            $defaultFlow = New-CsAutoAttendantCallFlow `
                -Name "Dynamic Menu Flow" `
                -Greetings @($greetingPrompt) `
                -Menu $menu
        }

        Default {
            throw "Invalid selection. Please run the script again and choose 1, 2, or 3."
        }
    }

    Write-Host "`nSuccessfully created a valid default call flow!" -ForegroundColor Green
}
catch {
    Write-Host "Failed to build Call Flow: $($_.Exception.Message)" -ForegroundColor Red
    throw
}

# --- Build a after hours call flow ---
try {
    # After Hours Greeting Prompt
    $afterHoursGreetingText = Read-Host "Please enter the After Hours greeting message"
    $afterHoursGreetingPrompt = New-CsAutoAttendantPrompt -TextToSpeechPrompt $afterHoursGreetingText

    # Ask user how they want to handle after hours calls
    Write-Host "`nSelect After Hours call flow action:" -ForegroundColor Cyan
    Write-Host "1. Disconnect the call"
    Write-Host "2. Redirect call to a voicemail"
    Write-Host "3. Play a menu option"
    $afterHoursChoice = Read-Host "Enter your choice (1, 2, or 3)"

    switch ($afterHoursChoice) {
        '1' {
            # --- DISCONNECT CALL ---
            Write-Host "Configuring After Hours to disconnect calls..." -ForegroundColor Yellow
            $menuOption = New-CsAutoAttendantMenuOption `
                -Action DisconnectCall `
                -DtmfResponse Automatic

            $menu = New-CsAutoAttendantMenu -Name "AfterHours_DisconnectMenu" -MenuOptions @($menuOption)

            $afterHoursCallFlow = New-CsAutoAttendantCallFlow `
                -Name "After Hours Disconnect Flow" `
                -Greetings @($afterHoursGreetingPrompt) `
                -Menu $menu
        }

        '2' {
            # --- TRANSFER TO A VOICEMAIL ---
            $vmIdentity = Resolve-VoicemailGroupIdWithPrompt -Label 'Shared Voicemail' -GroupId $SharedVoicemailGroupId -GroupInput $SharedVoicemailGroupInput
            $vmTarget = New-CsAutoAttendantCallableEntity -Identity $vmIdentity -Type SharedVoicemail -EnableTranscription -EnableSharedVoicemailSystemPromptSuppression
            $menuOption = New-CsAutoAttendantMenuOption `
                -Action TransferCallToTarget `
                -CallTarget $vmTarget `
                -DtmfResponse Automatic

            $menu = New-CsAutoAttendantMenu -Name "AfterHours_TransferMenu" -MenuOptions @($menuOption)

            $afterHoursCallFlow = New-CsAutoAttendantCallFlow `
                -Name "After Hours Transfer Flow" `
                -Greetings @($afterHoursGreetingPrompt) `
                -Menu $menu
        }

        '3' {
            # --- PLAY MENU OPTION ---
            Write-Host "Configuring After Hours menu options..." -ForegroundColor Yellow

            $menuPromptText = Read-Host "Enter text for the After Hours menu prompt (e.g., 'Press 1 for Security, 2 for Maintenance, etc.')"
            $menuPrompt = New-CsAutoAttendantPrompt -TextToSpeechPrompt $menuPromptText

            [int]$optionCount = Read-Host "How many After Hours dial key options do you want to configure?"
            $menuOptions = @()

            for ($i = 1; $i -le $optionCount; $i++) {
                Write-Host "`n--- Configuring After Hours Menu Option #$i ---" -ForegroundColor Yellow
                $dtmf = Read-Host "Enter DTMF key for this option (e.g., 1, 2, 3)"
                $description = Read-Host "Enter a short description for this option (e.g., Security, Facilities, etc.)"

                Write-Host "`nSelect action for '$description' (dial key $dtmf):" -ForegroundColor Cyan
                Write-Host "1. Transfer to a Person (User)"
                Write-Host "2. Transfer to a Call Queue"
                Write-Host "3. Transfer to another Auto Attendant"
                Write-Host "4. Send to Voicemail"
                Write-Host "5. Transfer to an External Phone Number"
                $actionChoice = Read-Host "Enter your choice (1-5)"

                $menuOption = $null

                switch ($actionChoice) {
                    '1' {
                        $userUpn = Read-Host "Enter the User UPN to transfer to (e.g., user1@contoso.com or user2@my.contoso.com)"
                        $userIdentity = (Get-CsOnlineUser $userUpn).Identity
                        if (-not $userIdentity) {
                            throw "User not found: $userUpn"
                        }
                        $target = New-CsAutoAttendantCallableEntity -Identity $userIdentity -Type User
                        $menuOption = New-CsAutoAttendantMenuOption `
                            -Action TransferCallToTarget `
                            -CallTarget $target `
                            -DtmfResponse $dtmf
                    }

                    '2' {
                        $cqRA = Read-RequiredInput -Prompt "Enter the Call Queue Resource Account UPN (e.g., admissions-cq@contoso.com)" -CurrentValue $CqRaUpnForAA
                        $cqIdentity = Resolve-AppInstanceIdWithPrompt -InitialUpn $cqRA -Label 'Call Queue'
                        if (-not $cqIdentity) {
                            throw "Call Queue Resource Account not found: $cqRA"
                        }
                        $target = New-CsAutoAttendantCallableEntity -Identity $cqIdentity -Type ApplicationEndpoint
                        $menuOption = New-CsAutoAttendantMenuOption `
                            -Action TransferCallToTarget `
                            -CallTarget $target `
                            -DtmfResponse $dtmf
                    }

                    '3' {
                        $aaRA = Read-Host "Enter the Auto Attendant Resource Account UPN (e.g., admissions-aa@contoso.com)"
                        $aaIdentity = (Get-CsOnlineUser $aaRA).Identity
                        if (-not $aaIdentity) {
                            throw "Auto Attendant Resource Account not found: $aaRA"
                        }
                        $target = New-CsAutoAttendantCallableEntity -Identity $aaIdentity -Type ApplicationEndpoint
                        $menuOption = New-CsAutoAttendantMenuOption `
                            -Action TransferCallToTarget `
                            -CallTarget $target `
                            -DtmfResponse $dtmf
                    }

                    '4' {
                        $vmIdentity = Resolve-VoicemailGroupIdWithPrompt -Label 'Shared Voicemail' -GroupId $SharedVoicemailGroupId -GroupInput $SharedVoicemailGroupInput
                        $vmTarget = New-CsAutoAttendantCallableEntity -Identity $vmIdentity -Type SharedVoicemail -EnableTranscription -EnableSharedVoicemailSystemPromptSuppression
                        $menuOption = New-CsAutoAttendantMenuOption `
                            -Action TransferCallToTarget `
                            -CallTarget $vmTarget `
                            -DtmfResponse $dtmf
                    }

                    '5' {
                        $phoneNumber = Read-Host "Enter the external phone number in E.164 format (e.g., +17155551234)"
                        if ($phoneNumber -notmatch "^\+\d+$") {
                            throw "Invalid phone number format. Must be E.164 (e.g., +17155551234)"
                        }
                        $pstnTarget = New-CsAutoAttendantCallableEntity -Identity $phoneNumber -Type ExternalPstn
                        $menuOption = New-CsAutoAttendantMenuOption `
                            -Action TransferCallToTarget `
                            -CallTarget $pstnTarget `
                            -DtmfResponse $dtmf
                    }

                    Default {
                        throw "Invalid action selection for DTMF $dtmf. Please use 1 to 5."
                    }
                }

                $menuOptions += $menuOption
            }

            $afterHoursMenu = New-CsAutoAttendantMenu `
                -Name "AfterHours_DynamicMenu" `
                -Prompt $menuPrompt `
                -MenuOptions $menuOptions

            $afterHoursCallFlow = New-CsAutoAttendantCallFlow `
                -Name "After Hours Dynamic Flow" `
                -Greetings @($afterHoursGreetingPrompt) `
                -Menu $afterHoursMenu
        }

        Default {
            throw "Invalid After Hours selection. Please run the script again and choose 1, 2, or 3."
        }
    }
    
    $afterHoursCallHandlingAssociation = New-CsAutoAttendantCallHandlingAssociation `
        -Type AfterHours -ScheduleId $businessHours.Id -CallFlowId $afterHoursCallFlow.Id
        
    Write-Host "`nSuccessfully created a valid After Hours call flow!" -ForegroundColor Green

 
}
catch {
    Write-Host "Failed to build After Hours Call Flow: $($_.Exception.Message)" -ForegroundColor Red
    throw
}

# --- Create or Update Auto Attendant ---
try {
    $existingAa = Get-CsAutoAttendant -Name $aaName -ErrorAction SilentlyContinue
    if ($existingAa) {
        switch ($IfExists) {
            'Skip' {
                Write-Host "Auto Attendant already exists. Skipping: $aaName" -ForegroundColor Yellow
                $aa = $existingAa
            }
            'Fail' { throw "Auto Attendant already exists: $aaName" }
            'Update' {
                Set-CsAutoAttendant -Identity $existingAa.Id `
                    -LanguageId $language `
                    -TimeZoneId $timeZone `
                    -DefaultCallFlow $defaultFlow `
                    -CallFlows @($afterHoursCallFlow) `
                    -CallHandlingAssociations @($afterHoursCallHandlingAssociation) -ErrorAction Stop
                $aa = Get-CsAutoAttendant -Identity $existingAa.Id
                Write-Host "Auto Attendant updated successfully." -ForegroundColor Green
            }
        }
    } else {
        $aa = New-CsAutoAttendant -Name $aaName `
            -LanguageId $language `
            -TimeZoneId $timeZone `
            -DefaultCallFlow $defaultFlow -ErrorAction Stop `
            -CallFlows @($afterHoursCallFlow) `
            -CallHandlingAssociations @($afterHoursCallHandlingAssociation)
        Write-Host "Auto Attendant created successfully." -ForegroundColor Green
    }
}
catch {
    Write-Host "Failed to create/update Auto Attendant: $($_.Exception.Message)" -ForegroundColor Red
    throw
}

# --- Link Resource Account ---
try {
    $assoc = Get-CsOnlineApplicationInstanceAssociation -Identity $ra.ObjectId -ErrorAction SilentlyContinue
    if (-not $assoc -or $assoc.ConfigurationId -ne $aa.Id) {
        New-CsOnlineApplicationInstanceAssociation `
            -Identities @($ra.ObjectId) `
            -ConfigurationId $aa.Id `
            -ConfigurationType AutoAttendant -ErrorAction Stop
    }

    Write-Host "`nLinked Resource Account: $($ra.UserPrincipalName)" -ForegroundColor Green
}
catch {
    Write-Host "Failed to link Resource Account: $($_.Exception.Message)" -ForegroundColor Red
    throw
}

# --- Summary ---
Write-Host "------------------------------------" -ForegroundColor Gray
Write-Host "AA Name: $($aa.Name)" -ForegroundColor Cyan
Write-Host "Language: $language" -ForegroundColor Cyan
Write-Host "Time Zone: $timeZone" -ForegroundColor Cyan
Write-Host "Resource Account: $($ra.DisplayName)" -ForegroundColor Cyan
Write-Host "------------------------------------" -ForegroundColor Gray
Write-Host "Auto Attendant $($aa.Name) created successfully and linked." -ForegroundColor Green


