<#
.SYNOPSIS
Adds a Teams Resource Account to the licensing group in Entra ID.
.DESCRIPTION
Finds the target group and resource account via Microsoft Graph, then adds membership if missing.
#>
param(
    [string]$RaUpn,
    [string]$GroupName = 'teams_resource_accounts'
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

# Connect to Graph with the necessary scopes
Connect-MgGraph

# Ask for inputs
$raUpn = Read-RequiredInput -Prompt "Enter the UPN of the Resource Account (e.g. admissions-aa@contoso.com)" -CurrentValue $RaUpn
$groupName = $GroupName

# Get the Resource Account (user object in AAD)
$ra = Get-MgUser -UserId $raUpn -ErrorAction Stop

# Get the Security Group
$group = Get-MgGroup -Filter "displayName eq '$groupName'" | Select-Object -First 1

if (-not $group) {
    Write-Host "Group not found: $groupName" -ForegroundColor Red
    throw "Group not found: $groupName"
}

# Add RA to the group
try {
    $existing = Get-MgGroupMember -GroupId $group.Id -All | Where-Object { $_.Id -eq $ra.Id }
    if ($existing) {
        Write-Host "Resource account is already a member of $($group.DisplayName)." -ForegroundColor Yellow
        return
    }
} catch {
    # fallback: proceed to add if membership query fails
}

New-MgGroupMember -GroupId $group.Id -DirectoryObjectId $ra.Id

Write-Host "Added $($ra.UserPrincipalName) to group $($group.DisplayName)" -ForegroundColor Green


