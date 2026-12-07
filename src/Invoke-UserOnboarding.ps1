#Requires -Version 7.2
#Requires -Modules Microsoft.Graph.Authentication, Microsoft.Graph.Users, Microsoft.Graph.Groups, Microsoft.Graph.Identity.DirectoryManagement
<#
.SYNOPSIS
    Onboards new hires into Microsoft 365 from a CSV file.

.DESCRIPTION
    For each row in the CSV, the script:
      1. Skips the user if the UPN already exists (safe to re-run).
      2. Creates the account with a random temporary password (must change at first sign-in).
      3. Sets the usage location and assigns the licence, after checking seats are available.
      4. Adds the user to the listed groups.
      5. Sets the user's manager.
    Every step is logged to ./logs. Use -WhatIf to see what would happen without changing anything.

    Cloud-only accounts only. In a hybrid tenant, accounts synced from on-prem AD should be
    created in AD instead; the script never touches synced objects.

.PARAMETER CsvPath
    Path to the new-hire CSV. See samples/new-hires.csv for the columns.

.PARAMETER DefaultUsageLocation
    Two-letter country code used when a row has no UsageLocation. Required before a licence can be assigned.

.EXAMPLE
    ./Invoke-UserOnboarding.ps1 -CsvPath ../samples/new-hires.csv -WhatIf

.EXAMPLE
    ./Invoke-UserOnboarding.ps1 -CsvPath ./hires.csv -TenantId <id> -ClientId <id> -CertificateThumbprint <thumbprint>
#>
[CmdletBinding(SupportsShouldProcess, DefaultParameterSetName = 'Interactive')]
param(
    [Parameter(Mandatory)][ValidateScript({ Test-Path $_ })][string]$CsvPath,
    [string]$DefaultUsageLocation = 'CA',

    [Parameter(Mandatory, ParameterSetName = 'App')][string]$TenantId,
    [Parameter(Mandatory, ParameterSetName = 'App')][string]$ClientId,
    [Parameter(Mandatory, ParameterSetName = 'App')][string]$CertificateThumbprint
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot 'LifecycleCommon.psm1') -Force

$logPath = Start-LifecycleLog -Operation 'onboarding'
if ($PSCmdlet.ParameterSetName -eq 'App') {
    Connect-LifecycleGraph -TenantId $TenantId -ClientId $ClientId -CertificateThumbprint $CertificateThumbprint
}
else {
    Connect-LifecycleGraph
}

$rows = Import-Csv -Path $CsvPath
$required = 'FirstName', 'LastName', 'UserPrincipalName', 'Department', 'JobTitle'
$missing = $required | Where-Object { $_ -notin $rows[0].PSObject.Properties.Name }
if ($missing) { throw "CSV is missing required column(s): $($missing -join ', ')" }

$skuMap = Get-LifecycleSkuMap
$results = [System.Collections.Generic.List[object]]::new()

foreach ($row in $rows) {
    $upn = $row.UserPrincipalName.Trim()
    $result = [ordered]@{ UserPrincipalName = $upn; Status = 'Pending'; TemporaryPassword = $null }

    try {
        # 1. Idempotency: never create a duplicate.
        if (Get-LifecycleUser -UserPrincipalName $upn) {
            Write-LifecycleLog -Level SKIP -User $upn -Step 'Create' -Message 'User already exists; no changes made.'
            $result.Status = 'Skipped (exists)'
            $results.Add([pscustomobject]$result); continue
        }

        # 2. Create the account.
        $displayName = if ($row.PSObject.Properties['DisplayName'] -and $row.DisplayName) { $row.DisplayName } else { "$($row.FirstName) $($row.LastName)" }
        $usage = if ($row.PSObject.Properties['UsageLocation'] -and $row.UsageLocation) { $row.UsageLocation } else { $DefaultUsageLocation }
        $tempPassword = New-LifecycleTempPassword

        $body = @{
            AccountEnabled    = $true
            DisplayName       = $displayName
            GivenName         = $row.FirstName
            Surname           = $row.LastName
            UserPrincipalName = $upn
            MailNickname      = ($upn.Split('@')[0] -replace '[^a-zA-Z0-9._-]', '')
            Department        = $row.Department
            JobTitle          = $row.JobTitle
            UsageLocation     = $usage
            PasswordProfile   = @{ Password = $tempPassword; ForceChangePasswordNextSignIn = $true }
        }

        if (-not $PSCmdlet.ShouldProcess($upn, 'Create user')) {
            Write-LifecycleLog -Level WHATIF -User $upn -Step 'Create' -Message "Would create '$displayName' in $($row.Department)."
            $result.Status = 'WhatIf'
            $results.Add([pscustomobject]$result); continue
        }
        $user = New-MgUser -BodyParameter $body
        $result.TemporaryPassword = $tempPassword
        Write-LifecycleLog -Level OK -User $upn -Step 'Create' -Message "Created (id $($user.Id))."

        # 3. Licence, only if a seat is free.
        if ($row.PSObject.Properties['License'] -and $row.License) {
            $sku = $skuMap[$row.License]
            if (-not $sku) {
                Write-LifecycleLog -Level WARN -User $upn -Step 'License' -Message "SKU '$($row.License)' not found in tenant."
            }
            elseif ($sku.Available -lt 1) {
                Write-LifecycleLog -Level WARN -User $upn -Step 'License' -Message "No free '$($row.License)' seats; licence not assigned."
            }
            else {
                Invoke-WithRetry { Set-MgUserLicense -UserId $user.Id -AddLicenses @(@{ SkuId = $sku.SkuId }) -RemoveLicenses @() | Out-Null }
                $sku.Available--
                Write-LifecycleLog -Level OK -User $upn -Step 'License' -Message "Assigned $($row.License)."
            }
        }

        # 4. Groups (semicolon-separated display names).
        if ($row.PSObject.Properties['Groups'] -and $row.Groups) {
            foreach ($groupName in ($row.Groups -split ';' | ForEach-Object Trim | Where-Object { $_ })) {
                $safeName = $groupName.Replace("'", "''")
                $group = Get-MgGroup -Filter "displayName eq '$safeName'" -Property 'id,groupTypes,onPremisesSyncEnabled' | Select-Object -First 1
                if (-not $group) {
                    Write-LifecycleLog -Level WARN -User $upn -Step 'Group' -Message "Group '$groupName' not found."
                }
                elseif ($group.GroupTypes -contains 'DynamicMembership') {
                    Write-LifecycleLog -Level SKIP -User $upn -Step 'Group' -Message "'$groupName' is dynamic; membership is rule-based."
                }
                elseif ($group.OnPremisesSyncEnabled) {
                    Write-LifecycleLog -Level SKIP -User $upn -Step 'Group' -Message "'$groupName' is synced from on-prem AD; manage it there."
                }
                else {
                    Invoke-WithRetry { New-MgGroupMember -GroupId $group.Id -DirectoryObjectId $user.Id }
                    Write-LifecycleLog -Level OK -User $upn -Step 'Group' -Message "Added to '$groupName'."
                }
            }
        }

        # 5. Manager.
        if ($row.PSObject.Properties['ManagerUPN'] -and $row.ManagerUPN) {
            $manager = Get-LifecycleUser -UserPrincipalName $row.ManagerUPN.Trim()
            if ($manager) {
                $ref = @{ '@odata.id' = "https://graph.microsoft.com/v1.0/users/$($manager.Id)" }
                Invoke-WithRetry { Set-MgUserManagerByRef -UserId $user.Id -BodyParameter $ref }
                Write-LifecycleLog -Level OK -User $upn -Step 'Manager' -Message "Manager set to $($row.ManagerUPN)."
            }
            else {
                Write-LifecycleLog -Level WARN -User $upn -Step 'Manager' -Message "Manager '$($row.ManagerUPN)' not found."
            }
        }

        $result.Status = 'Created'
    }
    catch {
        Write-LifecycleLog -Level ERROR -User $upn -Step 'Onboarding' -Message $_.Exception.Message
        $result.Status = 'Failed'
    }
    $results.Add([pscustomobject]$result)
}

# Temporary passwords are shown once on screen and never written to the log.
# Deliver them through a secure channel (or switch to Temporary Access Pass).
Write-Host "`nSummary (temporary passwords are not saved anywhere):" -ForegroundColor White
$results | Format-Table -AutoSize
Write-Host "Log: $logPath"
