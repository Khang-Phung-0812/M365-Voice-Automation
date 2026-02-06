<#
.SYNOPSIS
Adds one or more users to an existing Teams Call Queue.
.DESCRIPTION
Selects a Call Queue, resolves user identities, merges them with current members, and updates the queue.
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
    $userList = Read-Host "Enter user UPNs to add (comma-separated) (e.g. user1@contoso.com or user2@my.contoso.com)"
    return $userList -split "," | ForEach-Object { $_.Trim() } | Where-Object { $_ }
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

Write-Host "=== Add Users to Existing Call Queue ===" -ForegroundColor Cyan

# -------------------------
# Step 1: Select Call Queue
# -------------------------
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

# -------------------------
# Step 2: Add users
# -------------------------
$userUPNs = Read-UpnList -CurrentValues $UserUpns

$newUserIds = @()
foreach ($upn in $userUPNs) {
    $user = Get-CsOnlineUser -Identity $upn -ErrorAction SilentlyContinue
    if ($user) {
        $newUserIds += $user.Identity   # ← use Identity instead of ObjectId
        Write-Host "Found: $upn" -ForegroundColor Green
    } else {
        Write-Host "Could not find: $upn" -ForegroundColor Yellow
    }
}

if ($newUserIds.Count -eq 0) {
    Write-Host "No valid users found. Exiting." -ForegroundColor Red
    throw "No valid users found."
}

# -------------------------
# Step 3: Merge existing + new users
# -------------------------
$existingUsers = @()
if ($cq.Users) { $existingUsers = $cq.Users }

$combinedUsers = ($existingUsers + $newUserIds) | Sort-Object -Unique

# -------------------------
# Step 4: Update the CQ
# -------------------------
Set-CsCallQueue -Identity $cq.Identity -Users $combinedUsers

Write-Host "Users successfully added to Call Queue: $($cq.Name)" -ForegroundColor Green

# -------------------------
# Step 5: Verify
# -------------------------
$updatedCQ = Get-CsCallQueue -Name $cqName
Write-Host "`nCurrent assigned users:" -ForegroundColor Cyan
$updatedCQ.Users | ForEach-Object { Write-Host "  → $_" }


