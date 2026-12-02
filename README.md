# EWS Tenant Audit (free, read-only)

A single PowerShell script that shows which apps in your Microsoft 365 tenant still use Exchange Web Services (EWS), and which of them are about to break.

Microsoft started turning EWS off in Exchange Online in October 2026 and retires it completely in April 2027. Since October, `EWSEnabled = $true` only works for apps listed in `EWSAllowedAppIDs`. If Microsoft built that list for you, it used 60 days of usage, so it can miss apps that run rarely and include apps you no longer want.

## What it checks

- `EWSEnabled` and `EWSAllowedAppIDs` (read with `-RetrieveEwsOperationAccessPolicy`, which a plain `Get-OrganizationConfig` doesn't return)
- Apps holding the `full_access_as_app` application permission
- Apps holding delegated `EWS.AccessAsUser.All` grants (Exchange Online and Microsoft Graph resources)
- Exchange RBAC for Applications assignments of `Application EWS.AccessAsApp`, which don't show up in Entra
- Every app in Microsoft's EWS usage report, including Microsoft's own apps that have no grant you can see
- Optional: mailbox-level `EwsEnabled` overrides

It flags:

- **Apps calling EWS that aren't on the allow list.** They're being blocked now, or will be when Microsoft switches your tenant to `EWSEnabled = False`.
- **Allow-list entries nobody uses**, which are safe to remove.
- **Standing tenant-wide EWS permissions** on apps that no longer call EWS.

You get an HTML dashboard, a CSV and a JSON snapshot. The script is **read-only** and makes no changes. Nothing is sent anywhere.

## Quick start

1. Export the EWS usage report: Microsoft 365 admin center > **Reports** > **Usage** > **Exchange** > **EWS usage** tab > **90 days** > **Export**.
2. Install the modules if you don't have them:
   ```powershell
   Install-Module ExchangeOnlineManagement, Microsoft.Graph.Applications, Microsoft.Graph.Identity.SignIns -Scope CurrentUser
   ```
3. Read the script, then unblock and run it:
   ```powershell
   Unblock-File .\Invoke-EwsTenantAudit.ps1
   .\Invoke-EwsTenantAudit.ps1 -UsageReportCsvPath .\EWSUsageReport.csv -OutputDir .\Reports
   ```

Try it without a tenant first: `.\Invoke-EwsTenantAudit.ps1 -DemoMode`

**Several tenants?** The script reuses any Exchange Online and Graph session that's already open. Run `Disconnect-ExchangeOnline -Confirm:$false; Disconnect-MgGraph` between tenants, and check the tenant name at the top of each report.

**Permissions (read-only):** Directory Readers or Global Reader in Entra ID, and Global Reader or View-Only Organization Management in Exchange Online. Microsoft Graph PowerShell signs in with one scope, `Directory.Read.All`. If nobody in your tenant has used Graph PowerShell with that scope before, an admin has to consent to it once (read-only roles can't). If your role can't run the Exchange RBAC check, the report says so and the rest still completes.

**Tested on:** Windows PowerShell 5.1 and PowerShell 7.7.0, using mocked Exchange Online and Graph cmdlets. If something behaves differently in your tenant, please open an issue.

## Limits

- Microsoft's usage report covers at most 90 days, so apps that run quarterly or yearly can be missing.
- The script names Microsoft and Apple apps it recognizes, but it can't tell you a vendor's plans. Ask the vendor.

## Questions and bugs

Open a GitHub issue, or email hello@jonathancapone.com. Please remove tenant names and IDs from anything you share.

## The full kit

This script is part of the [EWS 2027 Shutdown Rescue Kit](https://capone48.gumroad.com/l/ews-2027-rescue-kit). The kit adds:

- a safe allow-list editor with backup, restore and `-WhatIf`
- an EWS-to-Graph code scanner for C#, Python, JS/TS, Java and PowerShell
- an Excel migration tracker
- a runbook with vendor and leadership email templates

You don't need it to use this script.

## License

MIT. Not affiliated with or endorsed by Microsoft.
