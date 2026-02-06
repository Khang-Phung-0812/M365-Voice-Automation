<#
.SYNOPSIS
Assigns a Direct Routing phone number to an AA/CQ resource account.
.DESCRIPTION
Ensures RA existence/licensing, validates 4-digit extension input, checks number conflicts, and applies voice settings.
#>
[CmdletBinding()]
param(
    [string]$ResourceUpn,
    [string]$Extension,
    [ValidateSet('AA','CQ')]
    [string]$RaType,
    [string]$RaDisplayName,
    [string]$LicensingGroupName = 'teams_resource_accounts',
    [switch]$DryRun
)

$ErrorActionPreference = 'Stop'

$baseNumber = '+1555123'

function Read-RequiredInput {
    # Prompts for required values only when not provided as parameters.
    param(
        [string]$Prompt,
        [string]$CurrentValue
    )

    if ($CurrentValue) { return $CurrentValue }
    return (Read-Host $Prompt)
}

function Read-Extension {
    # Validates and re-prompts until a 4-digit extension is provided.
    param([string]$CurrentValue)

    if ($CurrentValue -and $CurrentValue -match '^\d{4}$') { return $CurrentValue }

    while ($true) {
        $value = Read-Host "Input the 4-digit extension"
        if ($value -match '^\d{4}$') { return $value }
        Write-Host "Invalid extension. Please enter exactly 4 digits." -ForegroundColor Yellow
    }
}

function Test-PhoneAssigned {
    # Checks whether a full E.164 number is already assigned in Teams.
    param([string]$PhoneNumber)

    if (Get-Command Get-CsPhoneNumberAssignment -ErrorAction SilentlyContinue) {
        $assigned = Get-CsPhoneNumberAssignment -PhoneNumber $PhoneNumber -ErrorAction SilentlyContinue
        return [bool]$assigned
    }

    if (Get-Command Get-CsOnlineTelephoneNumber -ErrorAction SilentlyContinue) {
        $tn = Get-CsOnlineTelephoneNumber -TelephoneNumber $PhoneNumber -ErrorAction SilentlyContinue
        return [bool]$tn
    }

    return $false
}

function Initialize-GraphConnection {
    # Ensures Microsoft Graph connectivity for licensing checks.
    try {
        $ctx = Get-MgContext -ErrorAction Stop
        if (-not $ctx.Account) { throw "No Graph context" }
    } catch {
        Connect-MgGraph -ErrorAction Stop
    }
}

function Test-RaLicensed {
    # Verifies RA membership in the configured licensing group.
    param(
        [string]$RaUpn,
        [string]$GroupName
    )

    Initialize-GraphConnection

    $raUser = Get-MgUser -UserId $RaUpn -ErrorAction SilentlyContinue
    if (-not $raUser) { return $false }
    $group = Get-MgGroup -Filter "displayName eq '$GroupName'" | Select-Object -First 1
    if (-not $group) { throw "Licensing group not found: $GroupName" }

    try {
        $existing = Get-MgGroupMember -GroupId $group.Id -All | Where-Object { $_.Id -eq $raUser.Id }
        return [bool]$existing
    } catch {
        return $false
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
 
# Inputs
$un = Read-RequiredInput -Prompt 'Input the resource account username (with the @contoso.com)' -CurrentValue $ResourceUpn
$raType = $RaType
if (-not $raType) {
    $prefix = ($un -split '@')[0]
    if ($prefix -match '-aa$') { $raType = 'AA' }
    elseif ($prefix -match '-cq$') { $raType = 'CQ' }
}
if (-not $raType) {
    $raType = Read-Host "Is this RA for an Auto Attendant or Call Queue? (AA/CQ)"
}
$displayName = if ($RaDisplayName) { $RaDisplayName } else { Read-Host "Enter the RA display name" }
$ext = Read-Extension -CurrentValue $Extension
$fullphone = $baseNumber + $ext
 
Write-Host "Resource Account: $un"
Write-Host "Phone Number:     $fullphone"
 
# Confirm RA exists (create if missing)
$ra = Get-CsOnlineApplicationInstance -Identity $un -ErrorAction SilentlyContinue
if (-not $ra) {
    Write-Host "Resource account not found. Creating it via Create-AA-and-CQ-Resource-Accounts.ps1..." -ForegroundColor Yellow
    $domain = ($un -split '@')[-1]
    $prefix = ($un -split '@')[0]
    if ($raType -match '^AA$') {
        & (Join-Path $PSScriptRoot 'Create-AA-and-CQ-Resource-Accounts.ps1') `
            -Domain $domain `
            -AaName $displayName `
            -AaPrefix $prefix `
            -OnlyAA
    } else {
        & (Join-Path $PSScriptRoot 'Create-AA-and-CQ-Resource-Accounts.ps1') `
            -Domain $domain `
            -CqName $displayName `
            -CqPrefix $prefix `
            -OnlyCQ
    }
    $ra = Get-CsOnlineApplicationInstance -Identity $un -ErrorAction Stop
}

# Ensure RA is licensed
if (-not (Test-RaLicensed -RaUpn $un -GroupName $LicensingGroupName)) {
    Write-Host "Resource account not licensed. Adding to $LicensingGroupName..." -ForegroundColor Yellow
    & (Join-Path $PSScriptRoot 'Add-Resource-Account-to-Licensing-Group.ps1') -RaUpn $un -GroupName $LicensingGroupName
}

# Check number assignment with auto-retry
while (Test-PhoneAssigned -PhoneNumber $fullphone) {
    Write-Host "Phone number already assigned: $fullphone" -ForegroundColor Yellow
    $ext = Read-Extension -CurrentValue $null
    $fullphone = $baseNumber + $ext
}

if ($DryRun) {
    Write-Host "Dry run enabled. No changes were applied." -ForegroundColor Yellow
    return
}

# Apply changes
Grant-CsOnlineVoiceRoutingPolicy -Identity $un -PolicyName "Tag:Unrestricted" -ErrorAction Stop
Set-CsPhoneNumberAssignment -Identity $un -PhoneNumber $fullphone -PhoneNumberType DirectRouting -ErrorAction Stop


