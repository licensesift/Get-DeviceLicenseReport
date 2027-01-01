<#PSScriptInfo
.VERSION 1.0.0
.GUID 75d13506-e68b-4b9b-8a34-0bdfe2df8d89
.AUTHOR LicenseSift
.COPYRIGHT (c) 2026 LicenseSift
.TAGS Intune EntraID Microsoft365 MicrosoftGraph Licensing Devices Report PSEdition_Desktop PSEdition_Core
.LICENSEURI https://github.com/licensesift/Get-DeviceLicenseReport/blob/main/LICENSE
.PROJECTURI https://github.com/licensesift/Get-DeviceLicenseReport
.RELEASENOTES First release on PowerShell Gallery.
#>

#Requires -Modules Microsoft.Graph.Authentication

<#
.SYNOPSIS
    Joins Entra ID devices, Intune devices and Microsoft 365 licenses into one report.

.DESCRIPTION
    Shows who has each device, how it is joined, whether that user is licensed for Intune,
    and the list price of paid licenses that look unused.

    Read-only. Sends only GET requests to Microsoft Graph (some inside a $batch call)
    and writes three CSV files to a local folder:

      devices.csv              every device, its user, join type and license status
      license-waste.csv        users whose paid licenses look unused, with list price
      multi-device-users.csv   users who are primary user on two or more devices

    Needs one module, which Install-Script adds for you. To add it yourself:
    Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
    Works in Windows PowerShell 5.1 and PowerShell 7.

.PARAMETER StaleDays
    Days without activity before a device counts as stale. Default 90.

.PARAMETER OutputFolder
    Where the CSV files go. Default: .\device-license-report-<date and time>

.PARAMETER Prices
    Your own monthly prices by SKU part number. They are added to the defaults.

.PARAMETER TenantId
    Only sign in to this tenant, for example contoso.onmicrosoft.com. Use it if you have
    accounts in more than one tenant.

.EXAMPLE
    .\Get-DeviceLicenseReport.ps1

.EXAMPLE
    .\Get-DeviceLicenseReport.ps1 -StaleDays 60 -Prices @{ SPE_E3 = 33.50; INTUNE_A = 8 }
#>
[CmdletBinding()]
param(
    [ValidateRange(1, 3650)]
    [int]$StaleDays = 90,
    [string]$OutputFolder,
    [hashtable]$Prices = @{},
    [string]$TenantId
)

$ErrorActionPreference = 'Stop'

# --- Settings ---------------------------------------------------------------

$Scopes = @(
    'Device.Read.All'
    'DeviceManagementManagedDevices.Read.All'
    'User.Read.All'
    'Organization.Read.All'
)

# List price in USD per user per month, annual commitment, from July 1, 2026.
# Prices: https://www.microsoft.com/en-us/licensing/news/2026-m365-packaging-pricing-updates
# SKU part numbers: https://learn.microsoft.com/entra/identity/users/licensing-service-plan-reference
# European (EEA) versions are left out because that price table doesn't list them.
$ListPrices = @{
    'O365_BUSINESS_ESSENTIALS'                    = 7       # Microsoft 365 Business Basic
    'SMB_BUSINESS_ESSENTIALS'                     = 7       # Microsoft 365 Business Basic
    'Microsoft_365_Business_Basic_(no Teams)'     = 5.40
    'O365_BUSINESS_PREMIUM'                       = 14      # Microsoft 365 Business Standard (misleading name)
    'MICROSOFT_365_BUSINESS_STANDARD_NO_TEAMS'    = 10.79
    'SPB'                                         = 22      # Microsoft 365 Business Premium
    'Microsoft_365_ Business_ Premium_(no Teams)' = 18.79   # Microsoft's list has these spaces
    'STANDARDPACK'                                = 10      # Office 365 E1
    'Office_365_E1_(no_Teams)'                    = 6.79
    'ENTERPRISEPACK'                              = 26      # Office 365 E3
    'Office_365_E3_(no_Teams)'                    = 17.45
    'ENTERPRISEPREMIUM'                           = 41      # Office 365 E5
    'SPE_E3'                                      = 39      # Microsoft 365 E3
    'Microsoft_365_E3_(no_Teams)'                 = 30.45
    'SPE_E5'                                      = 60      # Microsoft 365 E5
    'Microsoft_365_E5_(no_Teams)'                 = 51.45
    'M365_F1'                                     = 3       # Microsoft 365 F1
    'M365_F1_COMM'                                = 3       # Microsoft 365 F1
    'SPE_F1'                                      = 10      # Microsoft 365 F3 (misleading name)
    'EMS'                                         = 12      # Enterprise Mobility + Security E3
    'EMSPREMIUM'                                  = 18      # Enterprise Mobility + Security E5
}

# A license covers Intune if it contains one of these service plans. This is safer than
# a list of license names, because "no Teams" and regional versions have their own names.
# INTUNE_O365 is left out on purpose: it is the basic MDM in Office 365, not Intune.
$IntunePlans = @('INTUNE_A', 'INTUNE_A_VL', 'INTUNE_A_GOV')

# Free and trial licenses. They never count as waste.
$FreeSkuPattern = 'viral|trial|_FREE$|^POWER_BI_STANDARD|^TEAMS_EXPLORATORY$|_Exploratory_|' +
    '^MS_TEAMS_IW$|^POWERAPPS_DEV$|^WINDOWS_STORE$|^RIGHTSMANAGEMENT_ADHOC$|^SMB_APPS$|^FORMS_PRO$'

# --- Small helpers ----------------------------------------------------------

function ConvertTo-UtcDate($Value) {
    # Graph dates arrive as text or as DateTime, depending on the PowerShell version.
    # Intune uses the year 0001 for "never".
    if (-not $Value) { return $null }
    if ($Value -is [datetime]) {
        $date = $Value.ToUniversalTime()
    }
    else {
        $date = [datetimeoffset]::Parse("$Value", [cultureinfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::AssumeUniversal).UtcDateTime
    }
    if ($date.Year -le 1601) { return $null }
    return $date
}

function Get-LatestDate($Values) {
    $latest = $null
    foreach ($value in $Values) {
        $date = ConvertTo-UtcDate $value
        if ($date -and (-not $latest -or $date -gt $latest)) { $latest = $date }
    }
    return $latest
}

function Format-Date($Date) {
    if ($Date) { return $Date.ToString('yyyy-MM-dd', [cultureinfo]::InvariantCulture) }
    return ''
}

function Protect-CsvText($Text) {
    # Users can name their own devices. Stop Excel from running a name as a formula.
    if ("$Text" -match '^[=+\-@]') { return "'$Text" }
    return "$Text"
}

# --- Microsoft Graph --------------------------------------------------------

function Get-GraphList([string]$Uri) {
    # Follows every page. Invoke-MgGraphRequest retries throttled (429) calls itself.
    while ($Uri) {
        $page = Invoke-MgGraphRequest -Method GET -Uri $Uri -OutputType PSObject
        $page.value
        $Uri = $page.'@odata.nextLink'
    }
}

function Get-PrimaryUserIds($IntuneDevices) {
    # The primary user takes one call per device, so send them 20 at a time.
    # Returns a hashtable: Intune device ID -> user ID, '' (none) or $null (lookup failed).
    $result = @{}
    $pending = @($IntuneDevices | ForEach-Object { $_.id })
    $total = $pending.Count
    $attempt = 0

    while ($pending.Count -gt 0 -and $attempt -lt 6) {
        $retry = @()
        $wait = 0

        for ($i = 0; $i -lt $pending.Count; $i += 20) {
            $ids = @($pending[$i..([Math]::Min($i + 19, $pending.Count - 1))])
            $requests = @($ids | ForEach-Object {
                @{ id = $_; method = 'GET'; url = "/deviceManagement/managedDevices/$_/users" }
            })
            $body = @{ requests = $requests } | ConvertTo-Json -Depth 5
            $batch = Invoke-MgGraphRequest -Method POST -Uri 'v1.0/$batch' -Body $body `
                -ContentType 'application/json' -OutputType PSObject

            foreach ($response in $batch.responses) {
                if ($response.status -eq 200) {
                    $user = @($response.body.value)[0]
                    if ($user) { $result[$response.id] = $user.id } else { $result[$response.id] = '' }
                }
                elseif ($response.status -eq 429 -or $response.status -ge 500) {
                    $retry += $response.id
                    $wait = [Math]::Max($wait, [int]$response.headers.'Retry-After')
                }
                else {
                    $result[$response.id] = $null
                }
            }
            Write-Progress -Activity 'Reading primary users' -Status "$($result.Count) of $total" `
                -PercentComplete ([Math]::Min(100, 100 * $result.Count / $total))
        }

        $pending = $retry
        $attempt++
        if ($pending.Count -gt 0 -and $attempt -lt 6) {
            Start-Sleep -Seconds ([Math]::Max($wait, [Math]::Pow(2, $attempt)))
        }
    }

    Write-Progress -Activity 'Reading primary users' -Completed
    foreach ($id in $pending) { $result[$id] = $null }
    return $result
}

# --- The join ---------------------------------------------------------------

function New-DeviceLicenseReport {
    # Works only on the data passed in: no Graph calls, no files, no clock.
    param(
        $EntraDevices,
        $IntuneDevices,
        $Users,
        $Skus,
        [hashtable]$PrimaryUserIds,
        [hashtable]$Prices,
        [int]$StaleDays,
        [datetime]$Now
    )

    $cutoff = $Now.ToUniversalTime().AddDays(-$StaleDays)

    # Lookups
    $userById = @{}
    foreach ($user in $Users) { $userById[$user.id] = $user }

    $skuById = @{}
    foreach ($sku in $Skus) { $skuById["$($sku.skuId)"] = $sku }

    $entraByDeviceId = @{}
    foreach ($device in $EntraDevices) {
        if ($device.deviceId) { $entraByDeviceId[$device.deviceId] = $device }
    }

    # Which users hold a license that covers Intune? An admin can switch off the Intune part
    # of a license for one user, so check the disabled plans too.
    $intuneLicensed = @{}
    foreach ($user in $Users) {
        foreach ($license in $user.assignedLicenses) {
            foreach ($plan in $skuById["$($license.skuId)"].servicePlans) {
                if ($IntunePlans -contains $plan.servicePlanName -and
                    $license.disabledPlans -notcontains $plan.servicePlanId) {
                    $intuneLicensed[$user.id] = $true
                }
            }
        }
    }

    $joinTypes = @{ AzureAd = 'Entra joined'; ServerAd = 'Hybrid joined'; Workplace = 'Registered' }
    $lastSeenByUser = @{}
    $matchedEntraIds = @{}
    $deviceRows = New-Object System.Collections.Generic.List[object]

    # One row per Intune device, then one per Entra device that Intune doesn't know.
    $pairs = New-Object System.Collections.Generic.List[object]
    foreach ($intune in $IntuneDevices) {
        $entra = $null
        if ($intune.azureADDeviceId) { $entra = $entraByDeviceId[$intune.azureADDeviceId] }
        if ($entra) { $matchedEntraIds[$entra.deviceId] = $true }
        $pairs.Add(@{ Intune = $intune; Entra = $entra })
    }
    foreach ($entra in $EntraDevices) {
        if (-not $entra.deviceId -or -not $matchedEntraIds[$entra.deviceId]) {
            $pairs.Add(@{ Intune = $null; Entra = $entra })
        }
    }

    foreach ($pair in $pairs) {
        $intune = $pair.Intune
        $entra = $pair.Entra

        # A device is only stale if both systems agree, so use the newest date from either.
        $lastSeen = Get-LatestDate @(
            $intune.lastSyncDateTime, $intune.enrolledDateTime,
            $entra.approximateLastSignInDateTime, $entra.registrationDateTime
        )

        # Primary user
        $primaryUser = ''
        $primaryUserStatus = ''
        $primaryUserId = ''
        $licensed = ''
        if ($intune) {
            $primaryUserId = $PrimaryUserIds[$intune.id]
            if ($null -eq $primaryUserId) {
                $primaryUserStatus = 'Lookup failed'
            }
            elseif ($primaryUserId -eq '') {
                $primaryUserStatus = 'None'
            }
            elseif ($userById[$primaryUserId]) {
                $primaryUserStatus = 'Set'
                $primaryUser = $userById[$primaryUserId].userPrincipalName
                if ($intuneLicensed[$primaryUserId]) { $licensed = 'Yes' } else { $licensed = 'No' }
            }
            else {
                $primaryUserStatus = 'User deleted'
                $primaryUser = $primaryUserId
                $licensed = 'No'
            }
        }

        # Remember when each user tied to this device was last active on any device.
        # The userId on the Intune record is whoever enrolled the device, who may have left,
        # so only fall back to it when the primary user couldn't be read.
        $enrollerId = ''
        if ($primaryUserStatus -eq 'Lookup failed') { $enrollerId = $intune.userId }
        $ownerIds = @($entra.registeredOwners | ForEach-Object { $_.id } | Where-Object { $_ })
        foreach ($id in (@($primaryUserId, $enrollerId) + $ownerIds)) {
            if ($id -and $lastSeen -and
                (-not $lastSeenByUser[$id] -or $lastSeen -gt $lastSeenByUser[$id])) {
                $lastSeenByUser[$id] = $lastSeen
            }
        }
        $owners = @($ownerIds | ForEach-Object {
            if ($userById[$_]) { $userById[$_].userPrincipalName } else { $_ }
        })

        if ($intune) { $name = $intune.deviceName } else { $name = $entra.displayName }
        if ($intune) { $system = $intune.operatingSystem } else { $system = $entra.operatingSystem }
        $joinType = ''
        if ($entra.trustType) {
            $joinType = $joinTypes[$entra.trustType]
            if (-not $joinType) { $joinType = $entra.trustType }
        }
        if ($intune -and $entra) { $foundIn = 'Both' }
        elseif ($intune) { $foundIn = 'Intune only' }
        else { $foundIn = 'Entra only' }
        if ($lastSeen -and $lastSeen -gt $cutoff) { $stale = 'No' } else { $stale = 'Yes' }

        $deviceRows.Add([pscustomobject]@{
            DeviceName        = Protect-CsvText $name
            OperatingSystem   = $system
            SerialNumber      = Protect-CsvText $intune.serialNumber
            JoinType          = $joinType
            FoundIn           = $foundIn
            PrimaryUser       = $primaryUser
            PrimaryUserStatus = $primaryUserStatus
            UserHasIntune     = $licensed
            EntraOwner        = $owners -join '; '
            LastSeen          = Format-Date $lastSeen
            Stale             = $stale
            EntraDeviceId     = if ($entra) { $entra.deviceId } else { $intune.azureADDeviceId }
            IntuneDeviceId    = $intune.id
        })
    }

    # Users whose paid licenses look unused. One row per user, so nobody is counted twice.
    $unpriced = @{}
    $wasteRows = foreach ($user in $Users) {
        $paid = @($user.assignedLicenses | ForEach-Object {
            $part = $skuById["$($_.skuId)"].skuPartNumber
            if (-not $part) { $part = "$($_.skuId)" }
            if ($part -and $part -notmatch $FreeSkuPattern) { $part }
        })
        if ($paid.Count -eq 0) { continue }

        $lastSeen = $lastSeenByUser[$user.id]
        $created = ConvertTo-UtcDate $user.createdDateTime
        if ($user.accountEnabled -eq $false) {
            $reason = 'Sign-in blocked'
        }
        elseif ((-not $lastSeen -or $lastSeen -le $cutoff) -and (-not $created -or $created -le $cutoff)) {
            # Accounts newer than the threshold are skipped: they may not have a device yet.
            $reason = "No device in $StaleDays+ days"
        }
        else { continue }

        $cost = [decimal]0
        $missing = @()
        foreach ($part in $paid) {
            if ($Prices.ContainsKey($part)) { $cost += [decimal]$Prices[$part] }
            else { $missing += $part; $unpriced[$part] = $true }
        }

        [pscustomobject]@{
            User             = $user.userPrincipalName
            DisplayName      = Protect-CsvText $user.displayName
            Reason           = $reason
            LastDeviceSeen   = Format-Date $lastSeen
            Licenses         = $paid -join '; '
            MonthlyListPrice = $cost
            NoPriceFor       = $missing -join '; '
        }
    }

    $multiRows = $deviceRows |
        Where-Object { $_.PrimaryUserStatus -eq 'Set' } |
        Group-Object PrimaryUser |
        Where-Object { $_.Count -ge 2 } |
        Sort-Object Count -Descending |
        ForEach-Object {
            [pscustomobject]@{
                User    = $_.Name
                Devices = $_.Count
                Names   = ($_.Group | ForEach-Object { $_.DeviceName }) -join '; '
            }
        }

    return [pscustomobject]@{
        Devices          = $deviceRows.ToArray()
        Waste            = @($wasteRows | Sort-Object MonthlyListPrice -Descending)
        MultiDeviceUsers = @($multiRows)
        UnpricedSkus     = @($unpriced.Keys | Sort-Object)
    }
}

# --- Output -----------------------------------------------------------------

function Export-ReportCsv($Rows, [string]$Path, [string[]]$Columns) {
    # Export-Csv writes a blank file when there are no rows, so write the headings ourselves.
    if (@($Rows).Count) { $Rows | Select-Object $Columns | Export-Csv $Path -NoTypeInformation -Encoding UTF8 }
    else { '"' + ($Columns -join '","') + '"' | Set-Content $Path -Encoding UTF8 }
}

function Write-Summary($Report, [int]$StaleDays) {
    $devices = $Report.Devices
    $blocked = @($Report.Waste | Where-Object { $_.Reason -eq 'Sign-in blocked' })
    $noDevice = @($Report.Waste | Where-Object { $_.Reason -ne 'Sign-in blocked' })
    $sum = { param($rows) [decimal]($rows | Measure-Object MonthlyListPrice -Sum).Sum }
    $money = { param($amount) '$' + $amount.ToString('N2', [cultureinfo]::InvariantCulture) }
    $line = { param($label, $value) Write-Host ('  {0,-46} {1}' -f $label, $value) }

    Write-Host ''
    Write-Host "Possible license waste: $(& $money (& $sum $Report.Waste)) per month at list price"
    & $line 'Blocked users still licensed' "$($blocked.Count) ($(& $money (& $sum $blocked)))"
    & $line "Licensed, no device in $StaleDays+ days" "$($noDevice.Count) ($(& $money (& $sum $noDevice)))"
    Write-Host ''
    Write-Host "Devices: $($devices.Count)"
    & $line 'Primary user has no Intune license' @($devices | Where-Object { $_.UserHasIntune -eq 'No' }).Count
    & $line 'Intune device with no primary user' @($devices | Where-Object { $_.PrimaryUserStatus -eq 'None' }).Count
    & $line 'In Entra but not Intune' @($devices | Where-Object { $_.FoundIn -eq 'Entra only' }).Count
    & $line 'In Intune but not Entra' @($devices | Where-Object { $_.FoundIn -eq 'Intune only' }).Count
    & $line "Entra devices with no activity in $StaleDays+ days" @($devices | Where-Object { $_.Stale -eq 'Yes' -and $_.FoundIn -ne 'Intune only' }).Count
    foreach ($group in ($devices | Where-Object { $_.JoinType } | Group-Object JoinType | Sort-Object Name)) {
        & $line $group.Name $group.Count
    }
    & $line 'Users with two or more primary devices' $Report.MultiDeviceUsers.Count

    $failed = @($devices | Where-Object { $_.PrimaryUserStatus -eq 'Lookup failed' }).Count
    if ($failed) { Write-Warning "Couldn't read the primary user of $failed device(s). They are marked 'Lookup failed' in devices.csv." }
    if ($Report.UnpricedSkus.Count) {
        Write-Warning "No price set for: $($Report.UnpricedSkus -join ', '). These count as `$0. Add them with -Prices."
    }
}

function Invoke-DeviceLicenseReport {
    # -ContextScope Process keeps the sign-in out of the token cache on disk.
    $connect = @{ Scopes = $Scopes; ContextScope = 'Process'; NoWelcome = $true }
    if ($TenantId) { $connect.TenantId = $TenantId }
    Connect-MgGraph @connect
    try {
        Write-Host "Signed in as $((Get-MgContext).Account)"
        Write-Host 'Reading licenses, users and devices...'
        $skus = @(Get-GraphList 'v1.0/subscribedSkus')
        $users = @(Get-GraphList 'v1.0/users?$select=id,userPrincipalName,displayName,accountEnabled,createdDateTime,assignedLicenses&$top=999')
        $entra = @(Get-GraphList 'v1.0/devices?$select=id,deviceId,displayName,operatingSystem,trustType,approximateLastSignInDateTime,registrationDateTime&$expand=registeredOwners($select=id)')
        $intune = @(Get-GraphList 'v1.0/deviceManagement/managedDevices?$select=id,deviceName,operatingSystem,serialNumber,azureADDeviceId,userId,lastSyncDateTime,enrolledDateTime')
        $primary = Get-PrimaryUserIds $intune
    }
    finally {
        Disconnect-MgGraph | Out-Null
    }

    $allPrices = $ListPrices.Clone()
    foreach ($part in $Prices.Keys) { $allPrices[$part] = $Prices[$part] }

    $report = New-DeviceLicenseReport -EntraDevices $entra -IntuneDevices $intune -Users $users `
        -Skus $skus -PrimaryUserIds $primary -Prices $allPrices -StaleDays $StaleDays -Now (Get-Date)

    $folder = $OutputFolder
    if (-not $folder) { $folder = Join-Path (Get-Location) ('device-license-report-' + (Get-Date -Format 'yyyyMMdd-HHmmss')) }
    New-Item -ItemType Directory -Path $folder -Force | Out-Null
    Export-ReportCsv $report.Devices (Join-Path $folder 'devices.csv') @(
        'DeviceName', 'OperatingSystem', 'SerialNumber', 'JoinType', 'FoundIn', 'PrimaryUser', 'PrimaryUserStatus',
        'UserHasIntune', 'EntraOwner', 'LastSeen', 'Stale', 'EntraDeviceId', 'IntuneDeviceId')
    Export-ReportCsv $report.Waste (Join-Path $folder 'license-waste.csv') @(
        'User', 'DisplayName', 'Reason', 'LastDeviceSeen', 'Licenses', 'MonthlyListPrice', 'NoPriceFor')
    Export-ReportCsv $report.MultiDeviceUsers (Join-Path $folder 'multi-device-users.csv') @('User', 'Devices', 'Names')

    Write-Summary $report $StaleDays
    Write-Host ''
    Write-Host "Saved to $folder"
}

# Run, unless the file was dot-sourced (the tests do that).
if ($MyInvocation.InvocationName -ne '.') { Invoke-DeviceLicenseReport }
