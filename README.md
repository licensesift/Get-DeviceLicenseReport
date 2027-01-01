# Get-DeviceLicenseReport

Joins Entra ID devices, Intune devices and Microsoft 365 licenses into one report:
who has each device, how it is joined, whether that user is licensed for Intune, and
the list price of paid licenses that look unused.

## Run it

```powershell
Install-Script Get-DeviceLicenseReport -Scope CurrentUser
Get-DeviceLicenseReport.ps1
```

That installs it from [PowerShell Gallery](https://www.powershellgallery.com/packages/Get-DeviceLicenseReport),
along with the Microsoft module it needs. If PowerShell can't find the script afterwards, open a new window.

Or download the file and run it yourself:

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
Unblock-File .\Get-DeviceLicenseReport.ps1   # only if you downloaded it with a browser
.\Get-DeviceLicenseReport.ps1
```

Options: `-TenantId contoso.onmicrosoft.com` (only sign in to that tenant), `-StaleDays 60`, `-OutputFolder C:\Reports`, `-Prices @{ SPE_E3 = 33.50; INTUNE_A = 8 }`.

## What it can access

It only reads, and it talks only to Microsoft Graph. An admin has to approve these
delegated permissions the first time:

| Permission | Used for |
| --- | --- |
| `Device.Read.All` | Entra devices and their owners |
| `DeviceManagementManagedDevices.Read.All` | Intune devices and primary users |
| `User.Read.All` | Users, blocked status, assigned licenses |
| `Organization.Read.All` | The licenses your company has |

The CSV files hold real names and devices, so store them accordingly.

## Output

| File | Contents |
| --- | --- |
| `devices.csv` | Every device. Filter on `PrimaryUserStatus`, `UserHasIntune`, `FoundIn` and `Stale` |
| `license-waste.csv` | Users whose paid licenses look unused, and why |
| `multi-device-users.csv` | Users who are primary user on two or more devices |

## Before you act on the results

- **Waste is a list to review, not a list to delete.** Shared mailboxes have sign-in blocked
  but sometimes need a license. Some people only use the web apps and never enroll a device.
- **Dollar figures are list prices.** Your contract may differ, and removing a license
  usually saves money only when you reduce the seat count.
- **Licenses with no price count as $0.** The script names them so you can add them with `-Prices`.
- **Stale means both systems agree.** The newest date from Entra or Intune is used.
- **New accounts are skipped** in the "no device" check until they are older than `-StaleDays`.
- **Office 365 E1/E3 include basic MDM, not Intune.** The script checks for the Intune service
  plan inside each license, including when it has been switched off for one user.

## Test it

The tests use made-up data and never contact Microsoft Graph.

```
pwsh -NoProfile -File ./Get-DeviceLicenseReport.Tests.ps1
```

## More

- [How it works, step by step](https://licensesift.com/guides/reconcile-entra-intune-licenses/),
  with seven things that make these reports wrong.
- [LicenseSift](https://licensesift.com/) makes a similar report in your browser from CSV exports.
  It's free, and your files aren't uploaded.

## Problems and ideas

Open an issue with the error message or the column that looks wrong. **Don't post your report files
or real names from your tenant.** Not affiliated with Microsoft.

## License

[MIT](LICENSE)
