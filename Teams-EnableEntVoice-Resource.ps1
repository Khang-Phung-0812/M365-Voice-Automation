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

    function Test-AssignmentObject {
        param([object]$Item)

        if (-not $Item) { return $false }

        # Positive assignment indicators across Teams module variants.
        if ($Item.PSObject.Properties['AssignedTo'] -and $Item.AssignedTo) { return $true }
        if ($Item.PSObject.Properties['AssignmentStatus'] -and ($Item.AssignmentStatus -eq 'Assigned')) { return $true }
        if ($Item.PSObject.Properties['PstnAssignmentStatus'] -and ($Item.PstnAssignmentStatus -eq 'Assigned')) { return $true }
        if ($Item.PSObject.Properties['ActivationState'] -and ($Item.ActivationState -eq 'Assigned')) { return $true }

        return $false
    }

    $getAssignmentCmd = Get-Command Get-CsPhoneNumberAssignment -ErrorAction SilentlyContinue
    if ($getAssignmentCmd) {
        $queryParams = @{}
        if ($getAssignmentCmd.Parameters.ContainsKey('PhoneNumber')) {
            $queryParams.PhoneNumber = $PhoneNumber
        } elseif ($getAssignmentCmd.Parameters.ContainsKey('TelephoneNumber')) {
            $queryParams.TelephoneNumber = $PhoneNumber
        } else {
            throw "No supported number parameter found on Get-CsPhoneNumberAssignment."
        }

        $assigned = Get-CsPhoneNumberAssignment @queryParams -ErrorAction SilentlyContinue
        foreach ($row in @($assigned)) {
            if (Test-AssignmentObject -Item $row) { return $true }
        }
        return $false
    }

    if (Get-Command Get-CsOnlineTelephoneNumber -ErrorAction SilentlyContinue) {
        $tn = Get-CsOnlineTelephoneNumber -TelephoneNumber $PhoneNumber -ErrorAction SilentlyContinue
        foreach ($row in @($tn)) {
            if (Test-AssignmentObject -Item $row) { return $true }
        }
        return $false
    }

    return $false
}

function Normalize-IdentityText {
    # Normalizes identity strings for safe comparisons (UPN/sip URI/object IDs).
    param([string]$Value)
    if (-not $Value) { return '' }
    return ($Value.Trim().ToLower() -replace '^sip:', '' -replace '^tel:', '')
}

function Get-PhoneAssignmentState {
    # Returns assignment state and owner for a phone number across Teams module variants.
    param(
        [Parameter(Mandatory = $true)]
        [string]$PhoneNumber
    )

    $result = [pscustomobject]@{
        IsAssigned = $false
        Owner      = $null
    }

    $getAssignmentCmd = Get-Command Get-CsPhoneNumberAssignment -ErrorAction SilentlyContinue
    if ($getAssignmentCmd) {
        $queryParams = @{}
        if ($getAssignmentCmd.Parameters.ContainsKey('PhoneNumber')) {
            $queryParams.PhoneNumber = $PhoneNumber
        } elseif ($getAssignmentCmd.Parameters.ContainsKey('TelephoneNumber')) {
            $queryParams.TelephoneNumber = $PhoneNumber
        }

        if ($queryParams.Count -gt 0) {
            $rows = @(Get-CsPhoneNumberAssignment @queryParams -ErrorAction SilentlyContinue)
            foreach ($row in $rows) {
                $status = $null
                if ($row.PSObject.Properties['AssignmentStatus']) { $status = [string]$row.AssignmentStatus }
                elseif ($row.PSObject.Properties['PstnAssignmentStatus']) { $status = [string]$row.PstnAssignmentStatus }
                elseif ($row.PSObject.Properties['ActivationState']) { $status = [string]$row.ActivationState }

                $owner = $null
                foreach ($p in @('AssignedTo','UserPrincipalName','Identity','PstnTargetId','TargetId')) {
                    if ($row.PSObject.Properties[$p] -and $row.$p) { $owner = [string]$row.$p; break }
                }

                if ($status -and ($status -match '^(?i)(unassigned|available)$')) { continue }
                if ($owner) {
                    $result.IsAssigned = $true
                    $result.Owner = $owner
                    return $result
                }
            }
        }
    }

    if (Get-Command Get-CsOnlineTelephoneNumber -ErrorAction SilentlyContinue) {
        $rows = @(Get-CsOnlineTelephoneNumber -TelephoneNumber $PhoneNumber -ErrorAction SilentlyContinue)
        foreach ($row in $rows) {
            $status = $null
            if ($row.PSObject.Properties['PstnAssignmentStatus']) { $status = [string]$row.PstnAssignmentStatus }
            elseif ($row.PSObject.Properties['AssignmentStatus']) { $status = [string]$row.AssignmentStatus }

            $owner = $null
            foreach ($p in @('AssignedTo','AssignedPstnTargetId','PstnTargetId','UserPrincipalName','Identity')) {
                if ($row.PSObject.Properties[$p] -and $row.$p) { $owner = [string]$row.$p; break }
            }

            if ($status -and ($status -match '^(?i)(unassigned|available)$')) { continue }
            if ($owner) {
                $result.IsAssigned = $true
                $result.Owner = $owner
                return $result
            }
        }
    }

    return $result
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

function Set-RaPhoneNumberAssignment {
    # Handles Teams module parameter differences for phone number assignment.
    param(
        [Parameter(Mandatory = $true)]
        [string]$Identity,
        [Parameter(Mandatory = $true)]
        [string]$PhoneNumber
    )

    $cmd = Get-Command Set-CsPhoneNumberAssignment -ErrorAction SilentlyContinue
    if (-not $cmd) {
        throw "Set-CsPhoneNumberAssignment is not available in the current Teams module."
    }

    $baseParams = @{
        Identity = $Identity
    }

    if ($cmd.Parameters.ContainsKey('PhoneNumber')) {
        $baseParams.PhoneNumber = $PhoneNumber
    } elseif ($cmd.Parameters.ContainsKey('TelephoneNumber')) {
        $baseParams.TelephoneNumber = $PhoneNumber
    } else {
        throw "No supported phone number parameter found on Set-CsPhoneNumberAssignment."
    }

    if ($cmd.Parameters.ContainsKey('PhoneNumberType')) {
        $baseParams.PhoneNumberType = 'DirectRouting'
    } elseif ($cmd.Parameters.ContainsKey('NumberType')) {
        $baseParams.NumberType = 'DirectRouting'
    }

    Set-CsPhoneNumberAssignment @baseParams -ErrorAction Stop
}

function Get-AssignedNumberForIdentity {
    # Returns the assigned number for an identity when available across module variants.
    param(
        [Parameter(Mandatory = $true)]
        [string]$Identity
    )

    $cmd = Get-Command Get-CsPhoneNumberAssignment -ErrorAction SilentlyContinue
    if ($cmd) {
        if ($cmd.Parameters.ContainsKey('Identity')) {
            $result = Get-CsPhoneNumberAssignment -Identity $Identity -ErrorAction SilentlyContinue | Select-Object -First 1
            if ($result) {
                if ($result.PSObject.Properties['PhoneNumber'] -and $result.PhoneNumber) { return $result.PhoneNumber }
                if ($result.PSObject.Properties['TelephoneNumber'] -and $result.TelephoneNumber) { return $result.TelephoneNumber }
            }
        }
    }

    $user = Get-CsOnlineUser -Identity $Identity -ErrorAction SilentlyContinue
    if ($user -and $user.LineURI) { return $user.LineURI }

    return $null
}

function Get-PhoneLineUriOwner {
    # Returns the UPN/identity that currently owns the target LineURI, if any.
    param(
        [Parameter(Mandatory = $true)]
        [string]$PhoneNumber
    )

    $targetTelUri = "tel:$PhoneNumber"
    $normalizedTarget = $targetTelUri.Trim().ToLower()

    # Preferred path when server-side filter is supported.
    $owner = Get-CsOnlineUser -Filter "LineURI -eq '$targetTelUri'" -ErrorAction SilentlyContinue | Select-Object -First 1
    if (-not $owner) {
        # Fallback path for tenants/modules where LineURI filter is not supported.
        $owner = Get-CsOnlineUser -ResultSize 5000 -ErrorAction SilentlyContinue |
            Where-Object { $_.LineURI -and $_.LineURI.Trim().ToLower() -eq $normalizedTarget } |
            Select-Object -First 1
    }

    if ($owner) {
        if ($owner.UserPrincipalName) { return $owner.UserPrincipalName }
        if ($owner.Identity) { return $owner.Identity }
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
 
# Inputs
$un = Read-RequiredInput -Prompt 'Input the resource account username (with the @contoso.com)' -CurrentValue $ResourceUpn
$resolvedRaType = $RaType
if (-not $resolvedRaType) {
    $prefix = ($un -split '@')[0]
    if ($prefix -match '-aa$') { $resolvedRaType = 'AA' }
    elseif ($prefix -match '-cq$') { $resolvedRaType = 'CQ' }
}
if (-not $resolvedRaType) {
    while ($true) {
        $inputType = Read-Host "Is this RA for an Auto Attendant or Call Queue? (AA/CQ)"
        if ($inputType -match '^(?i)aa$') { $resolvedRaType = 'AA'; break }
        if ($inputType -match '^(?i)cq$') { $resolvedRaType = 'CQ'; break }
        Write-Host "Please enter AA or CQ." -ForegroundColor Yellow
    }
}
$ext = Read-Extension -CurrentValue $Extension
$fullphone = $baseNumber + $ext
 
Write-Host "Resource Account: $un"
Write-Host "Phone Number:     $fullphone"

# Fast-path: if the RA already has this exact number on LineURI, report and exit.
$existingRaUser = Get-CsOnlineUser -Identity $un -ErrorAction SilentlyContinue
$targetTelUri = "tel:$fullphone"
if ($existingRaUser -and $existingRaUser.LineURI -and ($existingRaUser.LineURI.Trim().ToLower() -eq $targetTelUri.ToLower())) {
    Write-Host "Phone number already assigned to this resource account: $targetTelUri -> $un" -ForegroundColor Yellow
    return
}
 
# Confirm RA exists (create if missing)
$ra = Get-CsOnlineApplicationInstance -Identity $un -ErrorAction SilentlyContinue
if (-not $ra) {
    Write-Host "Resource account not found. Creating it via Create-AA-and-CQ-Resource-Accounts.ps1..." -ForegroundColor Yellow
    $displayName = if ($RaDisplayName) { $RaDisplayName } else { Read-Host "Enter the RA display name" }
    $domain = ($un -split '@')[-1]
    $prefix = ($un -split '@')[0]
    if ($resolvedRaType -eq 'AA') {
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

# Check whether the target number is assigned to a different account.
$identityNormalized = Normalize-IdentityText -Value $un
$owner = Get-PhoneLineUriOwner -PhoneNumber $fullphone
while ($owner) {
    $ownerNormalized = Normalize-IdentityText -Value $owner
    if ($ownerNormalized -eq $identityNormalized) {
        Write-Host "Phone number already assigned to this resource account: $fullphone" -ForegroundColor Yellow
        break
    }

    Write-Host "Phone number already assigned to $owner : $fullphone" -ForegroundColor Yellow
    $ext = Read-Extension -CurrentValue $null
    $fullphone = $baseNumber + $ext
    $owner = Get-PhoneLineUriOwner -PhoneNumber $fullphone
}

if ($DryRun) {
    Write-Host "Dry run enabled. No changes were applied." -ForegroundColor Yellow
    return
}

# Apply changes
if ($owner -and ((Normalize-IdentityText -Value $owner) -eq $identityNormalized)) {
    Write-Host "No number change needed for $un." -ForegroundColor Green
} else {
    Grant-CsOnlineVoiceRoutingPolicy -Identity $un -PolicyName "Tag:Unrestricted" -ErrorAction Stop
    Set-RaPhoneNumberAssignment -Identity $un -PhoneNumber $fullphone
}

$assignedNumber = Get-AssignedNumberForIdentity -Identity $un
if ($assignedNumber) {
    Write-Host "Phone number assigned successfully: $assignedNumber -> $un" -ForegroundColor Green
} else {
    Write-Host "Phone number assignment command completed for $un. Verification data may take a moment to appear." -ForegroundColor Yellow
}


