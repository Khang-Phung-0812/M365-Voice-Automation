<#
.SYNOPSIS
Creates or updates the shared voicemail Microsoft 365 group used by AA/CQ flows.
.DESCRIPTION
Manages group existence, owners/members, and subscription settings for mailbox delivery behavior.
#>
param(
    [string]$DisplayName,
    [string]$MailNickname,
    [string]$Description,
    [string[]]$OwnerUpns,
    [string[]]$MemberUpns,
    [ValidateSet('Update','Skip','Fail','Prompt')]
    [string]$IfExists = 'Prompt'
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
    param(
        [string]$Prompt,
        [string[]]$CurrentValues
    )

    if ($CurrentValues -and $CurrentValues.Count -gt 0) { return $CurrentValues }
    $raw = Read-Host $Prompt
    if (-not $raw) { return @() }
    return $raw -split "," | ForEach-Object { $_.Trim() } | Where-Object { $_ }
}

function Test-Upn {
    # Lightweight UPN format check used before Graph user lookups.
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

function Test-MailNicknameOrThrow {
    # Validates mail nickname characters before group creation/update.
    param([string]$Value)
    if ($Value -notmatch '^[A-Za-z0-9._-]+$') {
        throw "Invalid mail nickname: $Value"
    }
}

# ==========================================
# Ensure connection to Microsoft Graph
# ==========================================
try {
    # Try simple Graph command to test connection
    $null = Get-MgContext -ErrorAction Stop
    if (-not $null.Account) { throw "No valid Graph context" }
    Write-Host "Connected to Microsoft Graph." -ForegroundColor Green
}
catch {
    Write-Host "Not connected to Microsoft Graph. Establishing connection..." -ForegroundColor Yellow
    try {
        Connect-MgGraph -ErrorAction Stop
        Write-Host "Connection to Microsoft Graph established successfully." -ForegroundColor Green
    }
    catch {
        Write-Host "Failed to connect to Microsoft Graph. Please check your permissions or tenant access." -ForegroundColor Red
        throw
    }
}

# ==========================================
# Ensure connection to Exchange Online
# ==========================================
try {
    # Quick test: check tenant mailboxes
    $null = Get-EXOMailbox -ResultSize 1 -ErrorAction Stop
    Write-Host "Connected to Exchange Online PowerShell." -ForegroundColor Green
}
catch {
    Write-Host "Not connected to Exchange Online." -ForegroundColor Yellow

    # Ask for email address for authentication
    $userEmail = Read-Host "Enter your email address for Exchange Online sign-in"

    Write-Host "Connecting to Exchange Online for user $userEmail ..." -ForegroundColor Cyan
    try {
        if ($PSVersionTable.PSEdition -eq "Core") {
            # PowerShell 7: prefer device code to avoid broker/WAM issues
            Connect-ExchangeOnline -UserPrincipalName $userEmail -Device -ShowBanner:$false -ErrorAction Stop
        } else {
            # Windows PowerShell 5.1: use web login for interactive auth
            Connect-ExchangeOnline -UserPrincipalName $userEmail -UseWebLogin -ShowBanner:$false -ErrorAction Stop
        }
        $null = Get-EXOMailbox -ResultSize 1 -ErrorAction Stop
        Write-Host "Connection to Exchange Online established successfully." -ForegroundColor Green
    }
    catch {
        Write-Host "Failed to connect to Exchange Online. Please verify your credentials or network connection." -ForegroundColor Red
        throw
    }
}

# Prompt for input
$displayName  = Read-RequiredInput -Prompt "Enter display name for the new Voicemail Group" -CurrentValue $DisplayName
$mailNickname = Read-RequiredInput -Prompt "Enter email alias (no @domain part)" -CurrentValue $MailNickname
$description  = Read-RequiredInput -Prompt "Enter description for the group" -CurrentValue $Description
Test-MailNicknameOrThrow -Value $mailNickname

# Resolve owners
$owners = @()
$ownerList = Read-UpnList -Prompt "Enter owner UPN(s), comma-separated (or press Enter to skip) (e.g. user1@contoso.com or user2@my.contoso.com)" -CurrentValues $OwnerUpns
if ($ownerList.Count -gt 0) {
    foreach ($u in $ownerList) {
        Test-UpnOrThrow -Value $u -Label 'Owner UPN'
        $user = Get-MgUser -UserId $u -ErrorAction SilentlyContinue
        if ($user) { 
            $owners += $user.Id
            Write-Host "Resolved owner: $u"
        } else {
            Write-Host "Warning: Could not find owner $u" -ForegroundColor Red
        }
    }
}

# Resolve members
$members = @()
$memberList = Read-UpnList -Prompt "Enter member UPN(s), comma-separated (or press Enter to skip) (e.g. user1@contoso.com or user2@my.contoso.com)" -CurrentValues $MemberUpns
if ($memberList.Count -gt 0) {
    foreach ($u in $memberList) {
        Test-UpnOrThrow -Value $u -Label 'Member UPN'
        $user = Get-MgUser -UserId $u -ErrorAction SilentlyContinue
        if ($user) { 
            $members += $user.Id
            Write-Host "Resolved member: $u"
        } else {
            Write-Host "Warning: Could not find member $u" -ForegroundColor Red
        }
    }
}

# Group properties
$groupBody = @{
    DisplayName     = $displayName
    MailNickname    = $mailNickname
    Description     = $description
    GroupTypes      = @("Unified")
    MailEnabled     = $true
    SecurityEnabled = $false
    Visibility      = "Private"
}

Write-Host "Creating Microsoft 365 Group..." -ForegroundColor Cyan
$existingGroup = $null

# Prefer EXO lookup to avoid Graph filter gaps
try {
    $exoGroup = Get-UnifiedGroup -Identity $displayName -ErrorAction SilentlyContinue
    if (-not $exoGroup) {
        $filterValue = $displayName.Replace("'", "''")
        $exoGroup = Get-UnifiedGroup -Filter "DisplayName eq '$filterValue'" -ErrorAction SilentlyContinue | Select-Object -First 1
    }
    if (-not $exoGroup) {
        $filterValue = $mailNickname.Replace("'", "''")
        $exoGroup = Get-UnifiedGroup -Filter "Alias eq '$filterValue'" -ErrorAction SilentlyContinue | Select-Object -First 1
    }
    if (-not $exoGroup -and $displayName -match '@') {
        $exoGroup = Get-UnifiedGroup -Identity $displayName -ErrorAction SilentlyContinue
    }
    if (-not $exoGroup -and $mailNickname -match '@') {
        $exoGroup = Get-UnifiedGroup -Identity $mailNickname -ErrorAction SilentlyContinue
    }
    if ($exoGroup) {
        $existingGroup = Get-MgGroup -GroupId $exoGroup.ExternalDirectoryObjectId -ErrorAction SilentlyContinue
        if (-not $existingGroup) {
            $existingGroup = [pscustomobject]@{
                DisplayName = $exoGroup.DisplayName
                Mail        = $exoGroup.PrimarySmtpAddress.ToString()
                Id          = $exoGroup.ExternalDirectoryObjectId
            }
        }
    }
} catch {
    # Continue with Graph-only lookup if EXO lookup fails for any reason
}

if (-not $existingGroup) {
    $filterParts = @("mailNickname eq '$mailNickname'", "displayName eq '$displayName'")
    if ($displayName -match '@') { $filterParts += "mail eq '$displayName'" }
    if ($mailNickname -match '@') { $filterParts += "mail eq '$mailNickname'" }
    $existingGroup = Get-MgGroup -Filter ($filterParts -join ' or ') | Select-Object -First 1
}

if ($existingGroup) {
    if ($IfExists -eq 'Prompt') {
        while ($true) {
            Write-Host "!!! Voicemail Group ($displayName) already exists !!!" -ForegroundColor Red
            $choice = Read-Host "Update or Skip? (U/S)"
            if ($choice -match '^[Uu]') { $IfExists = 'Update'; break }
            if ($choice -match '^[Ss]') { $IfExists = 'Skip'; break }
            Write-Host "Please enter U or S." -ForegroundColor Yellow
        }
    }
    switch ($IfExists) {
        'Skip' {
            Write-Host "Group already exists. Skipping: $($existingGroup.DisplayName)" -ForegroundColor Yellow
            return [pscustomobject]@{
                DisplayName = $existingGroup.DisplayName
                Mail        = $existingGroup.Mail
                Id          = $existingGroup.Id
            }
        }
        'Fail' { throw "Group already exists: $mailNickname" }
        'Update' {
            Update-MgGroup -GroupId $existingGroup.Id -DisplayName $displayName -Description $description
            $newGroup = Get-MgGroup -GroupId $existingGroup.Id
            Write-Host "Group updated successfully." -ForegroundColor Green
        }
    }
} else {
    $newGroup = New-MgGroup -BodyParameter $groupBody
if (-not $newGroup) {
    Write-Host "Failed to create group. Exiting." -ForegroundColor Red
    throw "Failed to create group."
}
}

Write-Host "`nMicrosoft 365 Group created successfully:" -ForegroundColor Green
Write-Host "Display Name: $($newGroup.DisplayName)" -ForegroundColor Green
Write-Host "Email:        $($newGroup.Mail)" -ForegroundColor Green
Write-Host "Group ID:     $($newGroup.Id)" -ForegroundColor Green
Write-Host ""

# Add Owners
if ($owners.Count -gt 0) {
    Write-Host "Adding owners..."
    $currentOwners = (Get-MgGroupOwner -GroupId $newGroup.Id -ErrorAction SilentlyContinue).Id
    $ownersToAdd = $owners | Where-Object { $_ -notin $currentOwners }

    foreach ($ownerId in $ownersToAdd) {
        try {
            New-MgGroupOwnerByRef -GroupId $newGroup.Id -BodyParameter @{
                "@odata.id" = "https://graph.microsoft.com/v1.0/directoryObjects/$ownerId"
            } -ErrorAction Stop
            Write-Host "Added owner ID: $ownerId" -ForegroundColor Green
        }
        catch {
            if ($_.Exception.Message -match "already exist") {
                Write-Host "Owner already exists, skipping."
            } else {
                Write-Host "Error adding owner: $($_.Exception.Message)"
            }
        }
    }
}

# Add Members
if ($members.Count -gt 0) {
    Write-Host "Adding members..."
    $currentMembers = (Get-MgGroupMember -GroupId $newGroup.Id -ErrorAction SilentlyContinue).Id
    $membersToAdd = $members | Where-Object { $_ -notin $currentMembers }

    foreach ($memberId in $membersToAdd) {
        try {
            New-MgGroupMemberByRef -GroupId $newGroup.Id -BodyParameter @{
                "@odata.id" = "https://graph.microsoft.com/v1.0/directoryObjects/$memberId"
            } -ErrorAction Stop
            Write-Host "Added member ID: $memberId" -ForegroundColor Green
        }
        catch {
            if ($_.Exception.Message -match "already exist") {
                Write-Host "Member already exists, skipping."
            } else {
                Write-Host "Error adding member: $($_.Exception.Message)"
            }
        }
    }
}

Write-Host "`nMicrosoft 365 Group setup completed successfully." -ForegroundColor Green

# ==========================================
# Enable group conversation & calendar copies
# ==========================================
Start-Sleep -Seconds 5 # Pauses the script for 5 seconds

$groupName = $($newGroup.DisplayName)

try {
    $group = Get-UnifiedGroup -Identity $groupName -ErrorAction Stop
}
catch {
    Write-Host "Could not find group: $groupName" -ForegroundColor Red
    throw
}

Write-Host "Found group: $($group.DisplayName)" -ForegroundColor Green

# Enable inbox delivery for group conversations & calendar events (retry for propagation)
for ($i = 1; $i -le 3; $i++) {
    try {
        Set-UnifiedGroup -Identity $group.Identity `
            -AlwaysSubscribeMembersToCalendarEvents:$true `
            -AutoSubscribeNewMembers:$true `
            -SubscriptionEnabled:$true
        break
    } catch {
        Start-Sleep -Seconds 10
    }
}

Write-Host "`nGroup updated successfully!" -ForegroundColor Green
Write-Host "Members will now receive group emails and event invitations in their personal inboxes." -ForegroundColor Cyan

$verifyGroup = Get-UnifiedGroup -Identity $group.Identity -ErrorAction SilentlyContinue
if ($verifyGroup) {
    if (-not $verifyGroup.AutoSubscribeNewMembers -or -not $verifyGroup.AlwaysSubscribeMembersToCalendarEvents -or -not $verifyGroup.SubscriptionEnabled) {
        Write-Host "Warning: One or more subscription settings did not apply yet. It can take a few minutes to reflect in the UI." -ForegroundColor Yellow
    }
}

if ($memberList -or $ownerList) {
    $subscriberUpns = @($memberList + $ownerList) | Where-Object { $_ } | Sort-Object -Unique
    if ($subscriberUpns.Count -gt 0) {
        try {
            Add-UnifiedGroupLinks -Identity $group.Identity -LinkType Subscribers -Links $subscriberUpns -ErrorAction Stop
        } catch {
            Write-Host "Warning: Failed to add subscribers. Members may need to be subscribed manually." -ForegroundColor Yellow
        }
    }
}

return [pscustomobject]@{
    DisplayName = $newGroup.DisplayName
    Mail        = $newGroup.Mail
    Id          = $newGroup.Id
}



