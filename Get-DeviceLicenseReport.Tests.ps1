# Tests for Get-DeviceLicenseReport.ps1. All data here is made up.
# Microsoft Graph is replaced by the fake functions below, so nothing goes over the network.
# Run: pwsh -NoProfile -File ./Get-DeviceLicenseReport.Tests.ps1

. "$PSScriptRoot/Get-DeviceLicenseReport.ps1"

$script:failures = 0
function Assert-Equal($Expected, $Actual, $Name) {
    if ("$Expected" -eq "$Actual") { Write-Host "ok    $Name" }
    else { $script:failures++; Write-Host "FAIL  $Name (expected '$Expected', got '$Actual')" -ForegroundColor Red }
}

# --- Fake tenant ------------------------------------------------------------

$now = [datetime]::UtcNow
function Ago([int]$Days) { $now.AddDays(-$Days).ToString('yyyy-MM-ddTHH:mm:ssZ') }

function New-Sku($Id, $Part, $Plans) {
    @{ skuId = $Id; skuPartNumber = $Part; servicePlans = @($Plans | ForEach-Object { @{ servicePlanId = "plan-$_"; servicePlanName = $_ } }) }
}
$skus = @(
    New-Sku 's-e3' 'SPE_E3' @('INTUNE_O365', 'INTUNE_A')
    New-Sku 's-o365' 'ENTERPRISEPACK' @('INTUNE_O365')
    New-Sku 's-e3nt' 'O365_w/o Teams Bundle_M3' @('INTUNE_O365', 'INTUNE_A')
    New-Sku 's-free' 'FLOW_FREE' @('FLOW_P2_VIRAL')
)

function New-User($Id, $Skus, $Enabled = $true, $Created = 400, $Disabled = @()) {
    @{
        id = $Id; userPrincipalName = "$Id@example.test"; displayName = $Id
        accountEnabled = $Enabled; createdDateTime = (Ago $Created)
        assignedLicenses = @($Skus | Where-Object { $_ } | ForEach-Object { @{ skuId = $_; disabledPlans = @($Disabled) } })
    }
}
$users = @(
    New-User 'active' @('s-e3')
    New-User 'blocked' @('s-e3', 's-free') $false          # blocked AND inactive: count once
    New-User 'idle' @('s-o365')                            # device last seen 200 days ago
    New-User 'newhire' @('s-e3') $true 5                   # no device yet, but a new account
    New-User 'freeonly' @('s-free') $false                 # free license is not waste
    New-User 'o365only' @('s-o365')                        # Office 365 E3 doesn't cover Intune
    New-User 'planoff' @('s-e3') $true 400 @('plan-INTUNE_A')
    New-User 'noteams' @('s-e3nt')                         # EEA no-Teams version: covers Intune, no price set
    New-User 'noteams-idle' @('s-e3nt')
    New-User 'owner' @('s-e3')                             # only tied to a device as Entra owner
    New-User 'leaver' @('s-o365')                          # enrolled i2, which has no primary user now
    New-User 'enroller' @('s-e3')                          # enrolled i9, whose primary user can't be read
    @{ id = 'nolicenses'; userPrincipalName = 'nolicenses@example.test'; accountEnabled = $false; createdDateTime = (Ago 400) }
)

function New-Entra($Id, $Trust, $Seen, $Owner, $Name = $Id) {
    @{
        id = "o-$Id"; deviceId = $Id; displayName = $Name; operatingSystem = 'Windows'; trustType = $Trust
        approximateLastSignInDateTime = $(if ($Seen -ge 0) { Ago $Seen }); registrationDateTime = (Ago 500)
        registeredOwners = @($Owner | Where-Object { $_ } | ForEach-Object { @{ id = $_ } })
    }
}
$entra = @(
    New-Entra 'd1' 'AzureAd' 2 'active'
    New-Entra 'd2' 'ServerAd' 300 $null                    # old in Entra, but synced yesterday in Intune
    New-Entra 'd3' 'AzureAd' 200 'idle'
    New-Entra 'e-only' 'Workplace' 10 'owner' '=cmd|calc'  # formula-style name
    New-Entra 'e-stale' 'Workplace' -1 $null               # never signed in
)

function New-Intune($Id, $EntraId, $Seen) {
    @{ id = $Id; deviceName = "PC-$Id"; operatingSystem = 'Windows'; serialNumber = "SN$Id"; azureADDeviceId = $EntraId; userId = ''; lastSyncDateTime = (Ago $Seen); enrolledDateTime = (Ago 500) }
}
$intune = @(
    New-Intune 'i1' 'D1' 1                                 # different letter case must still match
    New-Intune 'i2' 'd2' 1
    New-Intune 'i3' 'd3' 200
    New-Intune 'i4' 'gone' 1                               # not in Entra
    New-Intune 'i5' '00000000-0000-0000-0000-000000000000' 1
    New-Intune 'i6' 'x6' 1
    New-Intune 'i7' 'x7' 1
    New-Intune 'i8' 'x8' 1
    New-Intune 'i9' 'x9' 1
)
$intune[1].userId = 'leaver'
$intune[8].userId = 'enroller'
# Padding, so the primary-user lookup needs more than one batch of 20.
$intune += 10..30 | ForEach-Object { New-Intune "i$_" "x$_" 1 }
$primaryUsers = @{ i1 = 'active'; i3 = 'idle'; i4 = 'o365only'; i5 = 'planoff'; i6 = 'noteams'; i7 = 'active'; i8 = 'deleted-user' }

# --- Fake Microsoft Graph ---------------------------------------------------

$script:calls = New-Object System.Collections.Generic.List[string]
$script:batchSizes = @()
$script:throttled = $false
$script:connectedScopes = $null

function Connect-MgGraph { param($Scopes, $ContextScope, [switch]$NoWelcome, $TenantId) $script:connectedScopes = $Scopes; $script:connectedTenant = $TenantId }
function Get-MgContext { @{ Account = 'admin@example.test' } }
function Disconnect-MgGraph { $script:disconnected = $true }
function Start-Sleep { param($Seconds) $script:slept = $Seconds }

function Invoke-MgGraphRequest {
    param($Method, $Uri, $Body, $ContentType, $OutputType)
    $script:calls.Add("$Method $Uri")
    $reply = switch -Wildcard ($Uri) {
        'v1.0/subscribedSkus' { @{ value = $skus } }
        'v1.0/users`?*' { @{ value = $users[0..4]; '@odata.nextLink' = 'https://graph.test/users-page-2' } }
        'https://graph.test/users-page-2' { @{ value = $users[5..($users.Count - 1)] } }
        'v1.0/devices`?*' { @{ value = $entra } }
        'v1.0/deviceManagement/managedDevices`?*' { @{ value = $intune } }
        'v1.0/$batch' {
            $requests = @(($Body | ConvertFrom-Json).requests)
            $script:batchSizes += $requests.Count
            $responses = foreach ($request in $requests) {
                $script:calls.Add("$($request.method) $($request.url)")
                if ($request.id -eq 'i1' -and -not $script:throttled) {
                    $script:throttled = $true
                    @{ id = 'i1'; status = 429; headers = @{ 'Retry-After' = '7' } }
                }
                elseif ($request.id -eq 'i9') { @{ id = 'i9'; status = 403; body = @{} } }
                else {
                    $found = @($primaryUsers[$request.id] | Where-Object { $_ } | ForEach-Object { @{ id = $_ } })
                    @{ id = $request.id; status = 200; body = @{ value = $found } }
                }
            }
            [array]::Reverse($responses)                   # Graph may answer out of order
            @{ responses = @($responses) }
        }
        default { throw "Unexpected call: $Uri" }
    }
    # Same shape as the real thing: JSON turned into objects.
    $reply | ConvertTo-Json -Depth 10 | ConvertFrom-Json
}

# --- Run it end to end ------------------------------------------------------

$StaleDays = 90
$Prices = @{}
$TenantId = 'example.test'
$OutputFolder = Join-Path ([System.IO.Path]::GetTempPath()) "dlr-test-$PID"
try {
    Invoke-DeviceLicenseReport
    $devices = @(Import-Csv (Join-Path $OutputFolder 'devices.csv'))
    $waste = @(Import-Csv (Join-Path $OutputFolder 'license-waste.csv'))
    $multi = @(Import-Csv (Join-Path $OutputFolder 'multi-device-users.csv'))
}
finally {
    if (Test-Path $OutputFolder) { Remove-Item $OutputFolder -Recurse -Force }
}
function Find-Device($IntuneId) { $devices | Where-Object { $_.IntuneDeviceId -eq $IntuneId } }
function Find-Entra($EntraId) { $devices | Where-Object { $_.EntraDeviceId -eq $EntraId } }

Write-Host ''
# Graph access
Assert-Equal 0 @($script:calls | Where-Object { $_ -notmatch '^GET ' -and $_ -ne 'POST v1.0/$batch' }).Count 'only reads from Graph'
Assert-Equal 0 @($script:connectedScopes | Where-Object { $_ -notmatch '\.Read\.All$' }).Count 'asks for read-only permissions'
Assert-Equal 4 @($script:connectedScopes).Count 'asks for four permissions'
Assert-Equal '20 10 1' ($script:batchSizes -join ' ') 'batches of 20, then retries the throttled device'
Assert-Equal 7 $script:slept 'waits as long as Retry-After says'
Assert-Equal $true $script:disconnected 'signs out'
Assert-Equal 'example.test' $script:connectedTenant 'signs in to the chosen tenant only'

# Devices
Assert-Equal 32 $devices.Count 'one row per device, matched devices merged'
Assert-Equal 'Both' (Find-Device 'i1').FoundIn 'matches device IDs in any letter case'
Assert-Equal 'active@example.test' (Find-Device 'i1').PrimaryUser 'primary user found after retry'
Assert-Equal 'Yes' (Find-Device 'i1').UserHasIntune 'Microsoft 365 E3 covers Intune'
Assert-Equal 'No' (Find-Device 'i4').UserHasIntune 'Office 365 E3 does not cover Intune'
Assert-Equal 'No' (Find-Device 'i5').UserHasIntune 'Intune plan switched off for the user'
Assert-Equal 'Yes' (Find-Device 'i6').UserHasIntune 'no-Teams version covers Intune'
Assert-Equal 'User deleted' (Find-Device 'i8').PrimaryUserStatus 'deleted primary user'
Assert-Equal 'Lookup failed' (Find-Device 'i9').PrimaryUserStatus 'failed lookup is not reported as no user'
Assert-Equal 'None' (Find-Device 'i2').PrimaryUserStatus 'no primary user'
Assert-Equal 'Hybrid joined' (Find-Device 'i2').JoinType 'join type'
Assert-Equal 'No' (Find-Device 'i2').Stale 'recent Intune sync means not stale'
Assert-Equal 'Yes' (Find-Device 'i3').Stale 'old in both means stale'
Assert-Equal 'Intune only' (Find-Device 'i4').FoundIn 'Intune device not in Entra'
Assert-Equal 'Entra only' (Find-Entra 'e-only').FoundIn 'Entra device not in Intune'
Assert-Equal 'Yes' (Find-Entra 'e-stale').Stale 'never signed in means stale'
Assert-Equal "'=cmd|calc" (Find-Entra 'e-only').DeviceName 'device name cannot run as a formula'

# Waste
Assert-Equal 'blocked idle leaver noteams-idle' (($waste.User -replace '@.*' | Sort-Object) -join ' ') 'the right users are flagged, once each'
Assert-Equal 91 ($waste | Measure-Object MonthlyListPrice -Sum).Sum 'waste total: 39 + 26 + 26 + 0'
Assert-Equal 'SPE_E3' ($waste | Where-Object User -like 'blocked@*').Licenses 'free licenses left out'
Assert-Equal 'O365_w/o Teams Bundle_M3' ($waste | Where-Object User -like 'noteams-idle@*').NoPriceFor 'missing price is reported'

# Multiple devices
Assert-Equal 'active@example.test 2' "$($multi.User) $($multi.Devices)" 'user with two devices'

# Empty tenant
$empty = New-DeviceLicenseReport -EntraDevices @() -IntuneDevices @() -Users @() -Skus @() `
    -PrimaryUserIds @{} -Prices @{} -StaleDays 90 -Now $now
Assert-Equal '0 0 0' "$($empty.Devices.Count) $($empty.Waste.Count) $($empty.MultiDeviceUsers.Count)" 'empty tenant gives an empty report'
$emptyFile = Join-Path ([System.IO.Path]::GetTempPath()) "dlr-empty-$PID.csv"
Export-ReportCsv $empty.Waste $emptyFile @('User', 'Reason')
Assert-Equal '"User","Reason"' (Get-Content $emptyFile -Raw).Trim() 'empty list still has column headings'
Remove-Item $emptyFile

# The column lists must match the report, or a column would be lost or left blank.
$sample = New-DeviceLicenseReport -EntraDevices $entra -IntuneDevices $intune -Users $users -Skus $skus `
    -PrimaryUserIds $primaryUsers -Prices @{} -StaleDays 90 -Now $now
Assert-Equal ($sample.Devices[0].psobject.Properties.Name -join ',') ($devices[0].psobject.Properties.Name -join ',') 'devices.csv has every column'
Assert-Equal ($sample.Waste[0].psobject.Properties.Name -join ',') ($waste[0].psobject.Properties.Name -join ',') 'license-waste.csv has every column'
Assert-Equal ($sample.MultiDeviceUsers[0].psobject.Properties.Name -join ',') ($multi[0].psobject.Properties.Name -join ',') 'multi-device-users.csv has every column'

# Dates
Assert-Equal '' (Format-Date (ConvertTo-UtcDate '0001-01-01T00:00:00Z')) 'year 0001 means never'
Assert-Equal '2026-07-01' (Format-Date (ConvertTo-UtcDate '2026-07-01T23:30:00Z')) 'dates stay in UTC'

Write-Host ''
if ($script:failures) { Write-Host "$script:failures failed" -ForegroundColor Red; exit 1 }
Write-Host 'All passed'
