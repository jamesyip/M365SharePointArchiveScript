<#
.SYNOPSIS
  Lists which files are archived and which are not, with counts and space used, in a SharePoint library or folder.
.PARAMETER ShowFiles
  Also print the per-file list on screen. The CSV always contains every file.
.PARAMETER IncludeVersions
  Also add up version history for archived and reactivating files.
.PARAMETER AdminUrl
  Optional, e.g. https://contoso-admin.sharepoint.com. Also reads the site-wide ArchivedFileDiskUsed value with
  Microsoft's SharePoint Online Management Shell (not PnP). Needs SharePoint Administrator.
.PARAMETER CheckReactivation
  Read the audit log and show which active files are locked because they were reactivated in the last 120 days.
.EXAMPLE
  .\Get-SPArchiveReport.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Finance -LibraryName Documents -IncludeVersions
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$SiteUrl,
    [Parameter(Mandatory = $true)][string]$LibraryName,
    [string]$FolderPath,
    [string]$TenantId,
    [string]$ClientId,
    [securestring]$ClientSecret,
    [switch]$DeviceCode,
    [switch]$IncludeVersions,
    [switch]$ShowFiles,
    [switch]$CheckReactivation,
    [string]$AdminUrl,
    [string]$LogPath = ".\report-$(Get-Date -Format yyyyMMdd-HHmmss).csv"
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'M365Archive.Common.ps1')

if ($AdminUrl) {
    $adminUri = [uri]$AdminUrl
    if (-not $adminUri.IsAbsoluteUri -or $adminUri.Scheme -ne 'https' -or $adminUri.Port -ne 443 -or
        $adminUri.Host -notmatch '\A[a-z0-9][a-z0-9-]*-admin\.sharepoint\.com\z' -or
        $adminUri.UserInfo -or $adminUri.AbsolutePath -ne '/' -or $adminUri.Query -or $adminUri.Fragment) {
        throw 'AdminUrl must be a SharePoint Online admin center URL, such as https://contoso-admin.sharepoint.com.'
    }
}

Connect-Graph -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret -DeviceCode:$DeviceCode `
    -Scope 'https://graph.microsoft.com/Sites.Read.All offline_access'
$target = Resolve-Target $SiteUrl $LibraryName $FolderPath
$files  = Get-TargetFiles $target

# "Reactivating" files are still counted as archived storage here
$archived = @($files | Where-Object { $_.State -in 'Archived', 'Reactivating' })
$history = @{}
if ($CheckReactivation) {
    try { $history = Get-ReactivationHistory $SiteUrl }
    catch { Write-Warning "Reactivation check failed, continuing without it: $_"; $CheckReactivation = $false }
}
$locked = 0
$rows = New-Object System.Collections.Generic.List[object]
$start = Get-Date; $i = 0; $versionBytes = 0.0; $versionErrors = 0
foreach ($f in ($files | Sort-Object State, Path)) {
    $all = $null
    if ($IncludeVersions -and $f.State -in 'Archived', 'Reactivating') {
        $i++
        Show-ItemProgress 'Reading version history' $i $archived.Count $f.Path $start
        try {
            $sum = 0.0; $next = "/drives/$($target.DriveId)/items/$($f.Id)/versions"
            while ($next) {
                $page = (Invoke-Graph $next).Body
                foreach ($v in $page.value) { $sum += [double]$v.size }
                $next = $page.'@odata.nextLink'
            }
            $all = [Math]::Max($sum, [double]$f.Size); $versionBytes += $all
        } catch { $versionErrors++; $versionBytes += $f.Size; Write-Warning "$($f.Path): $_" }
    }
    $reactivated = Get-ReactivatedOn $f $target $history
    $until = $null
    if ($reactivated -and $f.State -eq 'Active') { $until = $reactivated.AddDays(120).ToString('yyyy-MM-dd'); $locked++ }
    $rows.Add([pscustomobject]@{ Path = $f.Path; ReactivatedUtc = $reactivated; ArchiveBlockedUntil = $until; State = $f.State; LastModifiedUtc = $f.LastModifiedUtc; SizeBytes = $f.Size; SizeWithVersionsBytes = $all })
}
Write-Progress -Activity 'Reading version history' -Completed

$sumOf = { param($set) [double]($set | Measure-Object Size -Sum).Sum }
Write-Host "`nTarget: $($target.Label)"
$summary = foreach ($state in 'Active', 'Archived', 'Reactivating', 'Unknown') {
    $set = @($files | Where-Object { $_.State -eq $state })
    if ($state -eq 'Unknown' -and -not $set.Count) { continue }
    [pscustomobject]@{ State = $state; Files = $set.Count; CurrentVersionSize = Format-Size (& $sumOf $set) }
}
$summary | Format-Table | Out-String -Width 100 | Write-Host

Write-Host "Archived files (incl. reactivating): $($archived.Count) of $($files.Count)"
Write-Host "Space, current versions            : $(Format-Size (& $sumOf $archived))"
if ($CheckReactivation) { Write-Host "Active but locked (120-day rule)   : $locked" }
if ($IncludeVersions) {
    Write-Host "Space, including versions          : $(Format-Size $versionBytes)"
    if ($versionErrors) { Write-Warning "$versionErrors file(s) had unreadable version history; current size was used for them." }
}
if ($ShowFiles) {
    $rows | Format-Table State, ArchiveBlockedUntil, @{ n = 'Size'; e = { Format-Size $_.SizeBytes } }, Path -Wrap | Out-String -Width 160 | Write-Host
}
if ($rows.Count) { Export-Result $rows $LogPath }

if ($AdminUrl) {
    Write-Progress -Activity 'Querying SharePoint admin' -Status 'Reading ArchivedFileDiskUsed'
    try {
        $mod = 'Microsoft.Online.SharePoint.PowerShell'
        if ($PSVersionTable.PSEdition -eq 'Core') { Import-Module $mod -UseWindowsPowerShell -WarningAction SilentlyContinue }
        else { Import-Module $mod -WarningAction SilentlyContinue }
        Connect-SPOService -Url $AdminUrl
        $site = Get-SPOSite -Identity $SiteUrl.TrimEnd('/')
        Write-Host "Whole site, ArchivedFileDiskUsed   : $(Format-Size ([double]$site.ArchivedFileDiskUsed))"
    } catch {
        Write-Warning "Could not read ArchivedFileDiskUsed: $_"
        Write-Warning 'Install with: Install-Module Microsoft.Online.SharePoint.PowerShell -Scope CurrentUser'
    } finally { Write-Progress -Activity 'Querying SharePoint admin' -Completed }
}
