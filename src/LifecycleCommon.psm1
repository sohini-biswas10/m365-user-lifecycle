#Requires -Version 7.2
<#
.SYNOPSIS
    Shared helpers for the M365 user lifecycle scripts: connection, logging, lookups.
#>

Set-StrictMode -Version Latest

$script:LogFile = $null

function Start-LifecycleLog {
    <#
    .SYNOPSIS
        Creates a timestamped CSV log file under ./logs and returns its path.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Operation,
        [string]$LogFolder = (Join-Path $PSScriptRoot '..' 'logs')
    )
    if (-not (Test-Path $LogFolder)) { New-Item -ItemType Directory -Path $LogFolder | Out-Null }
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $script:LogFile = Join-Path $LogFolder "$Operation-$stamp.csv"
    'Timestamp,Level,User,Step,Message' | Set-Content -Path $script:LogFile -Encoding utf8
    return $script:LogFile
}

function Write-LifecycleLog {
    <#
    .SYNOPSIS
        Writes one line to the console and to the CSV log. Never pass secrets to this function.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][ValidateSet('INFO', 'OK', 'WARN', 'ERROR', 'SKIP', 'WHATIF')][string]$Level,
        [Parameter(Mandatory)][string]$User,
        [Parameter(Mandatory)][string]$Step,
        [Parameter(Mandatory)][string]$Message
    )
    $ts = Get-Date -Format 'yyyy-MM-ddTHH:mm:ss'
    $colour = switch ($Level) {
        'OK' { 'Green' } 'WARN' { 'Yellow' } 'ERROR' { 'Red' } 'SKIP' { 'DarkGray' } 'WHATIF' { 'Cyan' } default { 'Gray' }
    }
    Write-Host ("[{0}] {1,-6} {2} | {3}: {4}" -f $ts, $Level, $User, $Step, $Message) -ForegroundColor $colour
    if ($script:LogFile) {
        $safe = { param($s) '"' + ($s -replace '"', '""') + '"' }
        $line = '{0},{1},{2},{3},{4}' -f $ts, $Level, (& $safe $User), (& $safe $Step), (& $safe $Message)
        Add-Content -Path $script:LogFile -Value $line -Encoding utf8
    }
}

function Connect-LifecycleGraph {
    <#
    .SYNOPSIS
        Connects to Microsoft Graph, either app-only with a certificate (recommended
        for automation) or interactively with delegated scopes (handy for a lab).
    #>
    [CmdletBinding(DefaultParameterSetName = 'Interactive')]
    param(
        [Parameter(Mandatory, ParameterSetName = 'App')][string]$TenantId,
        [Parameter(Mandatory, ParameterSetName = 'App')][string]$ClientId,
        [Parameter(Mandatory, ParameterSetName = 'App')][string]$CertificateThumbprint,
        [Parameter(ParameterSetName = 'Interactive')][string]$InteractiveTenantId
    )

    # Least privilege: only what the scripts actually call.
    $scopes = @('User.ReadWrite.All', 'GroupMember.ReadWrite.All', 'Group.Read.All', 'Organization.Read.All')

    if (Get-MgContext) { return }

    if ($PSCmdlet.ParameterSetName -eq 'App') {
        Connect-MgGraph -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint -NoWelcome
    }
    elseif ($InteractiveTenantId) {
        Connect-MgGraph -TenantId $InteractiveTenantId -Scopes $scopes -NoWelcome
    }
    else {
        Connect-MgGraph -Scopes $scopes -NoWelcome
    }
}

function Get-LifecycleUser {
    <#
    .SYNOPSIS
        Returns a user by UPN, or $null if it does not exist.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$UserPrincipalName)
    $upn = $UserPrincipalName.Replace("'", "''")
    Get-MgUser -Filter "userPrincipalName eq '$upn'" `
        -Property 'id,displayName,userPrincipalName,accountEnabled,onPremisesSyncEnabled,assignedLicenses,licenseAssignmentStates,usageLocation' `
        -ErrorAction Stop | Select-Object -First 1
}

function Get-LifecycleSkuMap {
    <#
    .SYNOPSIS
        Returns a hashtable of SkuPartNumber -> @{ SkuId; Available } for the tenant.
    #>
    [CmdletBinding()]
    param()
    $map = @{}
    foreach ($sku in Get-MgSubscribedSku -All -ErrorAction Stop) {
        $map[$sku.SkuPartNumber] = [pscustomobject]@{
            SkuId     = $sku.SkuId
            Available = [int]$sku.PrepaidUnits.Enabled - [int]$sku.ConsumedUnits
        }
    }
    return $map
}

function New-LifecycleTempPassword {
    <#
    .SYNOPSIS
        Generates a random temporary password (user must change it at first sign-in).
    #>
    [CmdletBinding()]
    param([int]$Length = 16)
    $sets = @('ABCDEFGHJKLMNPQRSTUVWXYZ', 'abcdefghijkmnopqrstuvwxyz', '23456789', '!@#$%*-_=+?')
    $chars = foreach ($set in $sets) { $set[[System.Security.Cryptography.RandomNumberGenerator]::GetInt32($set.Length)] }
    $all = -join $sets
    $chars += 1..($Length - $sets.Count) | ForEach-Object { $all[[System.Security.Cryptography.RandomNumberGenerator]::GetInt32($all.Length)] }
    return -join ($chars | Sort-Object { [System.Security.Cryptography.RandomNumberGenerator]::GetInt32([int]::MaxValue) })
}

function Invoke-WithRetry {
    <#
    .SYNOPSIS
        Retries a script block a few times. New users can take a few seconds to
        replicate before licence or group calls succeed.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][scriptblock]$ScriptBlock,
        [int]$Attempts = 4,
        [int]$DelaySeconds = 5
    )
    for ($i = 1; $i -le $Attempts; $i++) {
        try { return & $ScriptBlock }
        catch {
            if ($i -eq $Attempts) { throw }
            Start-Sleep -Seconds ($DelaySeconds * $i)
        }
    }
}

Export-ModuleMember -Function Start-LifecycleLog, Write-LifecycleLog, Connect-LifecycleGraph, Get-LifecycleUser,
    Get-LifecycleSkuMap, New-LifecycleTempPassword, Invoke-WithRetry
