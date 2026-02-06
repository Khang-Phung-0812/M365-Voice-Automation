<#
.SYNOPSIS
Removes one or more users from an existing Teams Call Queue.
.DESCRIPTION
Selects a queue, resolves target users, subtracts them from current members, and updates the queue.
#>
param(
    [string]$CqName,
    [string[]]$UserUpns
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

function Read-UpnList {
    # Converts interactive comma-separated UPN input into a clean string array.
    param([string[]]$CurrentValues)

    if ($CurrentValues -and $CurrentValues.Count -gt 0) { return $CurrentValues }
    $userList = Read-Host "Enter user UPNs to remove (comma-separated) (e.g. user1@contoso.com or user2@my.contoso.com)"
    return $userList -split "," | ForEach-Object { $_.Trim() } | Where-Object { $_ }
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

function Select-CallQueueFromList {
    # Selects a CQ with Out-GridView when available, or text fallback otherwise.
    param([object[]]$Queues)

    if (Get-Command Out-GridView -ErrorAction SilentlyContinue) {
        $selected = $Queues | Select-Object Name, Identity | Out-GridView -Title "Select Call Queue" -PassThru
        if ($selected) { return $selected.Name }
        return $null
    }

    Write-Host "Out-GridView is not available. Falling back to text selection." -ForegroundColor Yellow
    $i = 1
    foreach ($q in $Queues) {
        Write-Host ("{0,2}) {1}" -f $i, $q.Name)
        $i++
    }
    $choice = Read-Host "Enter selection number"
    if ($choice -match '^\d+$') {
        $index = [int]$choice - 1
        if ($index -ge 0 -and $index -lt $Queues.Count) { return $Queues[$index].Name }
    }
    return $null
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

Write-Host "=== Remove Users from Existing Call Queue ===" -ForegroundColor Cyan

$allQueues = Get-CsCallQueue
if (-not $allQueues -or $allQueues.Count -eq 0) {
    throw "No Call Queues found."
}
$selectedName = Select-CallQueueFromList -Queues $allQueues
if ($selectedName) {
    $cqName = $selectedName
} elseif ($CqName) {
    $cqName = $CqName
} else {
    $cqName = Read-RequiredInput -Prompt "Enter the Call Queue name" -CurrentValue $CqName
}
$cq = Get-CsCallQueue -Name $cqName -ErrorAction SilentlyContinue

if (-not $cq) {
    Write-Host "Call Queue not found: $cqName" -ForegroundColor Red
    throw "Call Queue not found: $cqName"
}

Write-Host "Found Call Queue: $($cq.Name)" -ForegroundColor Green

$userUPNs = Read-UpnList -CurrentValues $UserUpns
$removeUserIds = @()

foreach ($upn in $userUPNs) {
    Test-UpnOrThrow -Value $upn -Label 'User UPN'
    $user = Get-CsOnlineUser -Identity $upn -ErrorAction SilentlyContinue
    if ($user) {
        $removeUserIds += $user.Identity
        Write-Host "Found: $upn" -ForegroundColor Green
    } else {
        Write-Host "Could not find: $upn" -ForegroundColor Yellow
    }
}

if ($removeUserIds.Count -eq 0) {
    Write-Host "No valid users found. Exiting." -ForegroundColor Red
    throw "No valid users found."
}

$existingUsers = @()
if ($cq.Users) { $existingUsers = $cq.Users }

$updatedUsers = $existingUsers | Where-Object { $_ -notin $removeUserIds }

Set-CsCallQueue -Identity $cq.Identity -Users $updatedUsers

Write-Host "Users successfully removed from Call Queue: $($cq.Name)" -ForegroundColor Green

$updatedCQ = Get-CsCallQueue -Name $cqName
Write-Host "`nCurrent assigned users:" -ForegroundColor Cyan
$updatedCQ.Users | ForEach-Object { Write-Host "  → $_" }



