#Requires -Version 7.2
#Requires -Modules Microsoft.Graph.Authentication, Microsoft.Graph.Users, Microsoft.Graph.Users.Actions, Microsoft.Graph.Groups
<#
.SYNOPSIS
    Offboards a leaver from Microsoft 365 in a safe, logged, repeatable order.

.DESCRIPTION
    Order matters, so the script always runs the steps like this:
      1. Snapshot  - saves the user's groups and licences to JSON (audit trail and rollback reference).
      2. Block     - disables sign-in (cloud-only accounts; synced accounts must be disabled in AD).
      3. Revoke    - revokes all refresh tokens so existing sessions end.
      4. Mailbox   - optional: converts the mailbox to shared and hides it from the address list
                     (needs Exchange Online; runs BEFORE licence removal so no mail is lost).
      5. Groups    - removes cloud group memberships (skips dynamic, synced and mail-enabled groups,
                     which have to be handled elsewhere).
      6. Licences  - removes directly assigned licences (group-based ones drop when group
                     membership is removed).
    Use -WhatIf to preview every step without changing anything.

.PARAMETER UserPrincipalName
    The leaver's UPN.

.PARAMETER ConvertMailboxToShared
    Converts the mailbox to a shared mailbox and hides it from the GAL. Requires an
    existing Connect-ExchangeOnline session.

.EXAMPLE
    ./Invoke-UserOffboarding.ps1 -UserPrincipalName alex.chen@contoso.com -WhatIf

.EXAMPLE
    ./Invoke-UserOffboarding.ps1 -UserPrincipalName alex.chen@contoso.com -ConvertMailboxToShared
#>
[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Interactive')]
param(
    [Parameter(Mandatory)][string]$UserPrincipalName,
    [switch]$ConvertMailboxToShared,

    [Parameter(Mandatory, ParameterSetName = 'App')][string]$TenantId,
    [Parameter(Mandatory, ParameterSetName = 'App')][string]$ClientId,
    [Parameter(Mandatory, ParameterSetName = 'App')][string]$CertificateThumbprint
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'LifecycleCommon.psm1') -Force

$upn = $UserPrincipalName.Trim()
$logPath = Start-LifecycleLog -Operation 'offboarding'
if ($PSCmdlet.ParameterSetName -eq 'App') {
    Connect-LifecycleGraph -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint
}
else {
    Connect-LifecycleGraph
}

if ($ConvertMailboxToShared) {
    $exo = if (Get-Command Get-ConnectionInformation -ErrorAction SilentlyContinue) { Get-ConnectionInformation } else { $null }
    if (-not $exo) { throw 'ConvertMailboxToShared needs Exchange Online. Run Connect-ExchangeOnline first.' }
}

$user = Get-LifecycleUser -UserPrincipalName $upn
if (-not $user) { throw "User '$upn' not found." }
$isSynced = [bool]$user.OnPremisesSyncEnabled

# ---- 1. Snapshot -----------------------------------------------------------
$groups = @(Get-MgUserMemberOfAsGroup -UserId $user.Id -All -Property 'id,displayName,groupTypes,onPremisesSyncEnabled,mailEnabled,securityEnabled')
$snapshot = [ordered]@{
    UserPrincipalName = $upn
    UserId            = $user.Id
    TakenAt           = (Get-Date).ToString('o')
    SyncedFromOnPrem  = $isSynced
    Groups            = $groups | ForEach-Object { [ordered]@{ Id = $_.Id; DisplayName = $_.DisplayName } }
    Licenses          = $user.LicenseAssignmentStates | ForEach-Object {
        [ordered]@{ SkuId = $_.SkuId; AssignedByGroup = $_.AssignedByGroup }
    }
}
$snapshotPath = $logPath -replace '\.csv$', "-$($upn.Split('@')[0])-snapshot.json"
$snapshot | ConvertTo-Json -Depth 5 | Set-Content -Path $snapshotPath -Encoding utf8
Write-LifecycleLog -Level OK -User $upn -Step 'Snapshot' -Message "Saved $($groups.Count) group(s) and licences to $(Split-Path $snapshotPath -Leaf)."

# ---- 2. Block sign-in ------------------------------------------------------
if ($isSynced) {
    Write-LifecycleLog -Level WARN -User $upn -Step 'Block' -Message 'Account is synced from on-prem AD: disable it in AD (Disable-ADAccount); the change will sync up.'
}
elseif ($PSCmdlet.ShouldProcess($upn, 'Block sign-in')) {
    Update-MgUser -UserId $user.Id -AccountEnabled:$false
    Write-LifecycleLog -Level OK -User $upn -Step 'Block' -Message 'Sign-in blocked.'
}
else { Write-LifecycleLog -Level WHATIF -User $upn -Step 'Block' -Message 'Would block sign-in.' }

# ---- 3. Revoke sessions ----------------------------------------------------
if ($PSCmdlet.ShouldProcess($upn, 'Revoke sign-in sessions')) {
    Revoke-MgUserSignInSession -UserId $user.Id | Out-Null
    Write-LifecycleLog -Level OK -User $upn -Step 'Revoke' -Message 'Refresh tokens revoked; active sessions will end.'
}
else { Write-LifecycleLog -Level WHATIF -User $upn -Step 'Revoke' -Message 'Would revoke all sessions.' }

# ---- 4. Mailbox (before licences, so nothing is lost) ----------------------
if ($ConvertMailboxToShared) {
    if ($PSCmdlet.ShouldProcess($upn, 'Convert mailbox to shared and hide from GAL')) {
        try {
            Set-Mailbox -Identity $upn -Type Shared
            Write-LifecycleLog -Level OK -User $upn -Step 'Mailbox' -Message 'Converted to shared mailbox.'
            if ($isSynced) {
                Write-LifecycleLog -Level WARN -User $upn -Step 'Mailbox' -Message 'Hide from GAL on-prem (msExchHideFromAddressLists) for synced users.'
            }
            else {
                Set-Mailbox -Identity $upn -HiddenFromAddressListsEnabled $true
                Write-LifecycleLog -Level OK -User $upn -Step 'Mailbox' -Message 'Hidden from the global address list.'
            }
        }
        catch {
            # Stop here: removing licences next would put an unconverted mailbox at risk.
            Write-LifecycleLog -Level ERROR -User $upn -Step 'Mailbox' -Message "$($_.Exception.Message) Stopping before licence removal."
            throw
        }
    }
    else { Write-LifecycleLog -Level WHATIF -User $upn -Step 'Mailbox' -Message 'Would convert to shared and hide from GAL.' }
}

# ---- 5. Groups -------------------------------------------------------------
foreach ($g in $groups) {
    if ($g.GroupTypes -contains 'DynamicMembership') {
        Write-LifecycleLog -Level SKIP -User $upn -Step 'Group' -Message "'$($g.DisplayName)' is dynamic; the user drops out when attributes change."
    }
    elseif ($g.OnPremisesSyncEnabled) {
        Write-LifecycleLog -Level SKIP -User $upn -Step 'Group' -Message "'$($g.DisplayName)' is synced from AD; remove membership on-prem."
    }
    elseif ($g.MailEnabled -and -not ($g.GroupTypes -contains 'Unified')) {
        Write-LifecycleLog -Level SKIP -User $upn -Step 'Group' -Message "'$($g.DisplayName)' is a distribution or mail-enabled security group; remove it in Exchange (Remove-DistributionGroupMember)."
    }
    elseif ($PSCmdlet.ShouldProcess("$upn in $($g.DisplayName)", 'Remove group membership')) {
        try {
            Remove-MgGroupMemberByRef -GroupId $g.Id -DirectoryObjectId $user.Id
            Write-LifecycleLog -Level OK -User $upn -Step 'Group' -Message "Removed from '$($g.DisplayName)'."
        }
        catch {
            Write-LifecycleLog -Level ERROR -User $upn -Step 'Group' -Message "'$($g.DisplayName)': $($_.Exception.Message)"
        }
    }
    else { Write-LifecycleLog -Level WHATIF -User $upn -Step 'Group' -Message "Would remove from '$($g.DisplayName)'." }
}

# ---- 6. Licences -----------------------------------------------------------
$direct = @($user.LicenseAssignmentStates | Where-Object { -not $_.AssignedByGroup } | Select-Object -ExpandProperty SkuId -Unique)
$viaGroup = @($user.LicenseAssignmentStates | Where-Object { $_.AssignedByGroup })
if ($viaGroup.Count) {
    Write-LifecycleLog -Level INFO -User $upn -Step 'License' -Message "$($viaGroup.Count) licence(s) come from groups and drop once group membership is removed."
}
if ($direct.Count) {
    if ($PSCmdlet.ShouldProcess($upn, "Remove $($direct.Count) direct licence(s)")) {
        Set-MgUserLicense -UserId $user.Id -AddLicenses @() -RemoveLicenses $direct | Out-Null
        Write-LifecycleLog -Level OK -User $upn -Step 'License' -Message "Removed $($direct.Count) direct licence(s)."
    }
    else { Write-LifecycleLog -Level WHATIF -User $upn -Step 'License' -Message "Would remove $($direct.Count) direct licence(s)." }
}
else {
    Write-LifecycleLog -Level SKIP -User $upn -Step 'License' -Message 'No directly assigned licences.'
}

Write-Host "`nDone. Log: $logPath`nSnapshot: $snapshotPath" -ForegroundColor White
