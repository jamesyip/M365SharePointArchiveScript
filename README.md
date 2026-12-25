# SharePoint file-level archiving with Microsoft 365 Archive

Archive and reactivate SharePoint files in bulk, or report on archive status and storage. This project intentionally uses Microsoft Graph REST directly so the core scripts can run without SharePoint PnP (PnP PowerShell) or the Microsoft Graph SDK. Keep all four `.ps1` files together. The core scripts support Windows PowerShell 5.1 and PowerShell 7+ and use the public Microsoft cloud endpoints.

## Prerequisites

- Enable Microsoft 365 Archive with pay-as-you-go billing. Check that manual file archiving is enabled for the target site. [Manage Microsoft 365 Archive](https://learn.microsoft.com/en-us/microsoft-365/archive/archive-manage)
- For delegated sign-in, use a work or school account with access to the library. Archiving requires edit access. See the permissions below for each script.

## Sign-in

Set `DefaultTenantId`, `DefaultClientId`, and the browser loopback port (`RedirectPort`, default `60000`) at the top of `M365Archive.Common.ps1` if needed. Command-line tenant and client IDs take precedence.

| Mode | Setup |
| --- | --- |
| Browser (default) | Uses the Microsoft Graph Command Line Tools app by default. To use your own Entra app, pass `-TenantId` and `-ClientId` and register `http://localhost` under **Mobile and desktop applications**. |
| `-DeviceCode` | Signs in through a browser on another device if needed. For your own app, enable **Allow public client flows**. Tenant policy may block this flow. |
| App-only | Supply your own tenant and application client ID. Pass a secure string with `-ClientSecret` or inject `M365_CLIENT_SECRET` into the process from your automation's secret store. A secret selects app-only sign-in unless you opt into device-code sign-in. `-DeviceCode` ignores the environment secret and cannot be combined with `-ClientSecret`. |

The report requests delegated `Sites.Read.All`. Both change scripts request delegated `Sites.ReadWrite.All`. Tenant consent policy determines who can approve delegated access. For app-only sign-in, grant Microsoft Graph **application** permissions with admin consent. Use `Sites.Read.All` for a reporting app and `Sites.ReadWrite.All` for an app that archives or reactivates files. App-only sign-in uses Graph's `.default` scope, so the token reflects the permissions granted to the app. [Microsoft Graph permissions reference](https://learn.microsoft.com/en-us/graph/permissions-reference)

To enter a client secret interactively without placing the value in the command or script:

```powershell
$auth = @{
    TenantId     = 'contoso.onmicrosoft.com'
    ClientId     = '<application-client-id>'
    ClientSecret = Read-Host 'Client secret' -AsSecureString
}
```

Add `@auth` to an invocation below to use those credentials.

## Usage

```powershell
$target = @{
    SiteUrl     = 'https://contoso.sharepoint.com/sites/Finance'
    LibraryName = 'Documents'
    FolderPath  = '2019/Invoices'
}

./Invoke-SPFileArchive.ps1 @target -OlderThanDays 365 -WhatIf
./Invoke-SPFileArchive.ps1 @target -OlderThanDays 365
./Get-SPArchiveReport.ps1 @target -IncludeVersions -ShowFiles
./Invoke-SPFileUnarchive.ps1 @target -WhatIf
./Invoke-SPFileUnarchive.ps1 @target -Wait
```

Use a library display name or its final URL segment, such as `Shared Documents`. `FolderPath` is relative to the library root. Omit it to scan the entire library. All three scripts scan subfolders recursively.

| Script | Options and output |
| --- | --- |
| `Invoke-SPFileArchive.ps1` | Archives active, eligible files after confirmation. `-OlderThanDays` filters by the last modified time in UTC. The default of `0` disables the age filter. `-WhatIf` signs in and scans the target, then writes the proposed actions and skipped files to CSV. |
| `Get-SPArchiveReport.ps1` | Prints counts and current-version sizes by state and writes a CSV when files are found. `-ShowFiles` also prints the per-file list. `-IncludeVersions` estimates storage including versions for archived and reactivating files. It uses current size when version history cannot be read. |
| `Invoke-SPFileUnarchive.ps1` | Requests reactivation of archived files after confirmation and writes the immediate results to CSV. `-WhatIf` previews the batch without sending requests or writing a CSV. `-Wait` polls queued and already reactivating files. The defaults are `-PollMinutes 15` and `-TimeoutHours 26`. Polling progress is displayed in the console. |

Both change scripts accept `-DelayMs` (default `100`) between requests. Use `-Confirm:$false` to suppress confirmation for unattended runs. All three accept `-LogPath` to set the CSV destination. By default, CSVs are written to the current directory as `archive-*`, `unarchive-*`, or `report-*` with a timestamp. CSVs can include SharePoint paths and service error details. Text that could be interpreted as a spreadsheet formula is prefixed with an apostrophe.

Files with an unrecognized archive status appear as `Unknown` in the report and are excluded from archive and reactivation actions. [Graph file status values](https://learn.microsoft.com/en-us/graph/api/resources/file?view=graph-rest-beta)

### Optional 120-day reactivation check

```powershell
Install-Module ExchangeOnlineManagement -Scope CurrentUser
./Get-SPArchiveReport.ps1 @target -CheckReactivation -ShowFiles
./Invoke-SPFileArchive.ps1 @target -CheckReactivation -WhatIf
```

The check opens a separate Exchange Online sign-in and searches for `FileUnarchived` audit events. It requires auditing, 120 days of audit retention, and the View-Only Audit Logs or Audit Logs role. Delayed events or search limits can leave gaps. If the lookup fails, the script warns and continues. The service enforces the cooldown, and the archive script labels HTTP 405 as a possible cooldown.

### Optional site-wide archived storage

```powershell
Install-Module Microsoft.Online.SharePoint.PowerShell -Scope CurrentUser
./Get-SPArchiveReport.ps1 @target -AdminUrl 'https://contoso-admin.sharepoint.com'
```

This uses the SharePoint Online Management Shell on Windows and signs in separately as a SharePoint Administrator. On PowerShell 7 it imports the module through Windows PowerShell compatibility. The console displays `ArchivedFileDiskUsed` for the whole site in addition to the library or folder estimates. [Microsoft 365 Archive storage reporting](https://learn.microsoft.com/en-us/microsoft-365/archive/archive-manage)

## Microsoft 365 Archive behavior

- Archived content must be reactivated before it can be opened or downloaded. Reactivation can take up to 24 hours, and a reactivated file cannot be archived again for 120 days. [Developer guidance](https://learn.microsoft.com/en-us/microsoft-365/archive/developer-guidance) · [Archive management](https://learn.microsoft.com/en-us/microsoft-365/archive/archive-manage)
- The archive script skips `.one`, `.onetoc2`, `.onepkg`, and `.aspx` files. Microsoft also documents other unsupported content, including SharePoint agents and the Site Assets library. [File-level archive limitations](https://learn.microsoft.com/en-us/microsoft-365/archive/archive-overview)
- The archive and unarchive endpoints use Microsoft Graph beta. Microsoft can change these APIs and does not support beta APIs for production use. [Archive API](https://learn.microsoft.com/en-us/graph/api/driveitem-archive?view=graph-rest-beta) · [Unarchive API](https://learn.microsoft.com/en-us/graph/api/driveitem-unarchive?view=graph-rest-beta)

## Automated code scan

GitHub Actions runs two scans on every push. [PSScriptAnalyzer](https://github.com/PowerShell/PSScriptAnalyzer) runs on Windows PowerShell 5.1 and fails on analysis or syntax errors. [Semgrep Community Edition](https://github.com/semgrep/semgrep) runs repository-local generic rules for disabled TLS certificate checks and literal values assigned to the Microsoft 365 client-secret environment variable. It fails on matches. Both jobs report findings in their logs.

## Author and license

James Yip <jamesyip@jamesyip.com>. Released under the [MIT License](LICENSE).
