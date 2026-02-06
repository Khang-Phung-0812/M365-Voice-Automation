<#
.SYNOPSIS
Creates or updates Teams resource accounts for Auto Attendants and Call Queues.
.DESCRIPTION
Builds AA/CQ resource account UPNs from domain/prefix inputs and applies idempotent create/update logic.
#>
param(
    [string]$Domain,
    [string]$AaName,
    [string]$AaPrefix,
    [string]$CqName,
    [string]$CqPrefix,
    [switch]$OnlyAA,
    [switch]$OnlyCQ,
    [ValidateSet('Update','Skip','Fail')]
    [string]$IfExists = 'Update',
    [ValidateSet('Update','Skip','Fail')]
    [string]$IfExistsAA,
    [ValidateSet('Update','Skip','Fail')]
    [string]$IfExistsCQ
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

# Ask user for domain
$domain = Read-RequiredInput -Prompt "Enter your tenant domain (e.g. contoso.com)" -CurrentValue $Domain

if (-not $OnlyCQ) {
    # Ask user for Auto Attendant details
    $aaName = Read-RequiredInput -Prompt "Enter the Auto Attendant display name" -CurrentValue $AaName
    $aaPrefix = Read-RequiredInput -Prompt "Enter the Auto Attendant UPN prefix (before the @)" -CurrentValue $AaPrefix
    if ($aaPrefix -match '@') {
        Write-Host "It looks like you entered a full UPN. Using the part before '@' as the prefix." -ForegroundColor Yellow
        $aaPrefix = $aaPrefix.Split('@')[0]
    }
    $aaUpn = "$aaPrefix@$domain"
}

# Ask user for Call Queue details
$cqName = Read-RequiredInput -Prompt "Enter the Call Queue display name" -CurrentValue $CqName
$cqPrefix = Read-RequiredInput -Prompt "Enter the Call Queue UPN prefix (before the @)" -CurrentValue $CqPrefix
if ($cqPrefix -match '@') {
    Write-Host "It looks like you entered a full UPN. Using the part before '@' as the prefix." -ForegroundColor Yellow
    $cqPrefix = $cqPrefix.Split('@')[0]
}
$cqUpn = "$cqPrefix@$domain"

# Resolve per-item IfExists
if (-not $IfExistsAA) { $IfExistsAA = $IfExists }
if (-not $IfExistsCQ) { $IfExistsCQ = $IfExists }

if (-not $OnlyCQ) {
    # Create Auto Attendant Resource Account
    $existingAaRa = Get-CsOnlineApplicationInstance -Identity $aaUpn -ErrorAction SilentlyContinue
    if ($existingAaRa) {
        switch ($IfExistsAA) {
            'Skip' { Write-Host "AA Resource Account already exists. Skipping: $aaUpn" -ForegroundColor Yellow; $aaRA = $existingAaRa }
            'Fail' { throw "AA Resource Account already exists: $aaUpn" }
            'Update' {
                Set-CsOnlineApplicationInstance -Identity $existingAaRa.ObjectId -DisplayName $aaName -ApplicationId $existingAaRa.ApplicationId
                $aaRA = Get-CsOnlineApplicationInstance -Identity $aaUpn
                Write-Host "AA Resource Account updated: $($aaRA.DisplayName)" -ForegroundColor Green
            }
        }
    } else {
        $aaRA = New-CsOnlineApplicationInstance -UserPrincipalName $aaUpn `
            -DisplayName $aaName `
            -ApplicationId "ce933385-9390-45d1-9512-c8d228074e07"
        Write-Host "Created Auto Attendant Resource Account:" $aaRA.DisplayName "(" $aaRA.UserPrincipalName ")" -ForegroundColor Green
    }
}

# If OnlyAA is specified, skip CQ creation entirely
if ($OnlyAA) { return }

# Create Call Queue Resource Account
$existingCqRa = Get-CsOnlineApplicationInstance -Identity $cqUpn -ErrorAction SilentlyContinue
if ($existingCqRa) {
    switch ($IfExistsCQ) {
        'Skip' { Write-Host "CQ Resource Account already exists. Skipping: $cqUpn" -ForegroundColor Yellow; $cqRA = $existingCqRa }
        'Fail' { throw "CQ Resource Account already exists: $cqUpn" }
        'Update' {
            Set-CsOnlineApplicationInstance -Identity $existingCqRa.ObjectId -DisplayName $cqName -ApplicationId $existingCqRa.ApplicationId
            $cqRA = Get-CsOnlineApplicationInstance -Identity $cqUpn
            Write-Host "CQ Resource Account updated: $($cqRA.DisplayName)" -ForegroundColor Green
        }
    }
} else {
    $cqRA = New-CsOnlineApplicationInstance -UserPrincipalName $cqUpn `
        -DisplayName $cqName `
        -ApplicationId "11cd3e2e-fccb-42ad-ad00-878b93575e07"
    Write-Host "Created Call Queue Resource Account:" $cqRA.DisplayName "(" $cqRA.UserPrincipalName ")" -ForegroundColor Green
}


