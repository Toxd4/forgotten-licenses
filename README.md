# Forgotten Licenses

Finds Microsoft 365 accounts that are disabled, expired or deleted on-premises, but **still hold a paid license**. A read-only PowerShell script with an optional small window.

<picture>
  <source media="(prefers-color-scheme: dark)" srcset="docs/gui-dark.png">
  <img src="docs/gui-light.png" alt="Window with five fictional accounts that still hold a license">
</picture>

Fictional data from the built-in demo.

> The cloud check has been run successfully in a production tenant. The comparison with Active Directory has only been tested with simulated data so far, so check a few of those results by hand. Something off? Please [open an issue](https://github.com/Toxd4/forgotten-licenses/issues).

## Why not just filter for disabled users?

- **Expired AD accounts stay active in the cloud.** Entra Connect does not sync `accountExpires` ([Microsoft Learn](https://learn.microsoft.com/en-us/entra/identity/hybrid/connect/how-to-connect-password-hash-synchronization)). Someone whose account expired months ago may still be able to sign in to Microsoft 365.
- **Sync problems hide disabled accounts.** The script compares the cloud with your AD and warns if the last sync is more than 3 hours old.
- **Group-based licenses cannot be removed from the user.** The report shows whether a license comes from a group.
- **Shared mailboxes are not a mistake.** Their account should be disabled, and some of them need a license. They are rated `Review`, not `Alert`.

## Quick start

Run it without installing anything, in PowerShell on Windows:

```powershell
irm https://raw.githubusercontent.com/Toxd4/forgotten-licenses/main/start.ps1 | iex
```

[start.ps1](start.ps1) loads the latest release into a temporary folder, opens the window and deletes the folder when you close it. If the Microsoft Graph module is missing, it asks before installing it. As with any `irm | iex` command, read the script first. Click **Show demo** to try it without a tenant.

### Download it instead

Download the ZIP file from the [latest release](https://github.com/Toxd4/forgotten-licenses/releases/latest) and extract it. Then try it without a tenant:

```powershell
.\Start-Gui.ps1 -Demo
```

Or without the window:

```powershell
.\Find-ForgottenLicense.ps1 -Demo | Format-Table
```

Run it for real, in the window or in the console:

```powershell
Install-Module Microsoft.Graph.Authentication -Scope CurrentUser
.\Start-Gui.ps1
.\Find-ForgottenLicense.ps1 -TenantId contoso.com | Format-Table
```

With prices, as a CSV file:

```powershell
.\Find-ForgottenLicense.ps1 -TenantId contoso.com -Price @{ SPB = 20.60; EXCHANGESTANDARD = 3.70 } |
    Export-Csv report.csv -NoTypeInformation
```

If Windows blocks the downloaded script, read it first, then run `Unblock-File .\*.ps1`.

### Tell it about shared mailboxes

Graph does not list mailbox types, so export them once. Use a separate PowerShell window, because the Exchange and Graph modules can conflict:

```powershell
Connect-ExchangeOnline
Get-EXOMailbox -ResultSize Unlimited -RecipientTypeDetails SharedMailbox, RoomMailbox, EquipmentMailbox |
    Select-Object UserPrincipalName | Export-Csv shared.csv -NoTypeInformation
```

```powershell
.\Find-ForgottenLicense.ps1 -SharedMailbox (Import-Csv shared.csv).UserPrincipalName
```

## Requirements

| What | Needed for |
|---|---|
| Windows PowerShell 5.1 | everything |
| `Microsoft.Graph.Authentication` | everything except `-Demo` |
| Graph scopes `User.Read.All`, `LicenseAssignment.Read.All`, `Organization.Read.All`, `AuditLog.Read.All` (delegated, admin consent) | reading users, licenses, sync state and last sign-in |
| Entra ID P1 or P2 | the `LastSignIn` column only |
| A PC in the domain, signed in with a domain account | the on-premises comparison only |

Without a reachable domain you still get the cloud results, plus a warning about how many accounts were not compared.

## Files

| File | Purpose |
|---|---|
| `Find-ForgottenLicense.ps1` | Does all the work. Runs on its own, for example in a scheduled report |
| `Start-Gui.ps1` | Optional window: enter tenant and prices, sort the result, save it as CSV. Light and dark mode, starts with your Windows setting |
| `start.ps1` | Loads the latest release and opens the window, for the one-line start |
| `license-names.csv` | Product names by SKU ID, from [Microsoft's public list](https://learn.microsoft.com/en-us/entra/identity/users/licensing-service-plan-reference) (December 2026). Optional |

## Parameters

| Parameter | Meaning |
|---|---|
| `-TenantId` | Tenant ID or domain |
| `-SharedMailbox` | UPNs to rate as `Review` |
| `-Price` | Monthly price per SKU part number. The `Sku` column shows the part numbers |
| `-ExcludeSku` | SKUs to ignore, default: common free licenses |
| `-SkipActiveDirectory` | Cloud only |
| `-Demo` | Fictional data, no sign-in |

## Before you remove a license

**Removing the license starts a 30-day clock. After that the mailbox is deleted** ([Microsoft Learn](https://learn.microsoft.com/en-us/microsoft-365/admin/add-users/remove-former-employee)). If you still need the mail, convert the mailbox to a shared mailbox first. Up to 50 GB it needs no license, unless you use features such as an archive.

## Is it safe?

- Only GET requests to Microsoft Graph, only searches in Active Directory. A test checks for that.
- The sign-in is valid for this PowerShell process only, and the script signs out when it is done.
- Nothing is sent anywhere except to Microsoft Graph and your own domain controller.

## Limits

- Checks the domain of the signed-in Windows account, not a whole forest. Accounts from other domains are counted in the warning.
- `not found` can also mean that your account may not read that OU, so it is rated `Review`.
- Temporary lockouts after wrong passwords are ignored.
- Accounts that were already deleted in Entra ID are not listed.

## Tests

```powershell
powershell -ExecutionPolicy Bypass -File tests\Test.ps1
powershell -ExecutionPolicy Bypass -File tests\Test-Gui.ps1
```

They run without a tenant, a domain or extra modules.

## License

[MIT](LICENSE). More Microsoft 365 notes on [stacklog.net](https://stacklog.net/en/).
