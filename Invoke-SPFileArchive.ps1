<#
.SYNOPSIS
  Archives every file in a SharePoint library (or folder, including subfolders) with Microsoft 365 Archive.
.PARAMETER OlderThanDays
  Only archive files last modified more than this many days ago. 0 (default) means no age filter.
.PARAMETER CheckReactivation
  Read the audit log first and skip files reactivated in the last 120 days, showing when each can be archived again.
.EXAMPLE
  .\Invoke-SPFileArchive.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Finance -LibraryName Documents -OlderThanDays 365 -WhatIf
.EXAMPLE
  .\Invoke-SPFileArchive.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Finance -LibraryName Documents -FolderPath "2019" -WhatIf
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory = $true)][string]$SiteUrl,
    [Parameter(Mandatory = $true)][string]$LibraryName,
    [string]$FolderPath,
    [ValidateRange(0, 36500)][int]$OlderThanDays = 0,
    [string]$TenantId,
    [string]$ClientId,
    [securestring]$ClientSecret,
    [switch]$DeviceCode,
    [switch]$CheckReactivation,
    [ValidateRange(0, 2147483647)][int]$DelayMs = 100,
    [string]$LogPath = ".\archive-$(Get-Date -Format yyyyMMdd-HHmmss).csv"
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'M365Archive.Common.ps1')

Connect-Graph -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret -DeviceCode:$DeviceCode
$target = Resolve-Target $SiteUrl $LibraryName $FolderPath
$files  = Get-TargetFiles $target

# OneNote and page files can't be archived
$unsupported = '\.(one|onetoc2|onepkg|aspx)$'
$cutoff = if ($OlderThanDays -gt 0) { [datetime]::UtcNow.AddDays(-$OlderThanDays) } else { $null }

$history = @{}
if ($CheckReactivation) {
    try { $history = Get-ReactivationHistory $SiteUrl }
    catch { Write-Warning "Reactivation check failed, continuing without it: $_" }
}

$todo    = New-Object System.Collections.Generic.List[object]
$skipped = New-Object System.Collections.Generic.List[object]
foreach ($f in $files) {
    $why = $null
    $reactivated = Get-ReactivatedOn $f $target $history
    if ($f.State -eq 'Unknown')          { $why = 'unrecognized archive status' }
    elseif ($f.State -ne 'Active')       { $why = "already $($f.State)" }
    elseif ($f.Name -match $unsupported) { $why = 'unsupported file type' }
    elseif ($reactivated) {
        $why = "120-day lock: reactivated $($reactivated.ToString('yyyy-MM-dd')), can archive from $($reactivated.AddDays(120).ToString('yyyy-MM-dd'))"
    }
    elseif ($cutoff -and -not $f.LastModifiedUtc)      { $why = 'no modified date' }
    elseif ($cutoff -and $f.LastModifiedUtc -ge $cutoff) { $why = "modified within $OlderThanDays days" }
    if ($why) { $skipped.Add(($f | Select-Object *, @{ n = 'Why'; e = { $why } })) } else { $todo.Add($f) }
}
$bytes   = [double]($todo | Measure-Object Size -Sum).Sum

Write-Host "Target : $($target.Label)"
if ($cutoff) { Write-Host "Filter : last modified before $($cutoff.ToString('yyyy-MM-dd HH:mm')) UTC ($OlderThanDays days)" }
Write-Host "Files  : $($files.Count) found, $($todo.Count) to archive ($(Format-Size $bytes), current versions), $($skipped.Count) skipped"
$locked = @($skipped | Where-Object { $_.Why -like '120-day lock*' })
if ($locked.Count) { Write-Host "Locked : $($locked.Count) file(s) reactivated in the last 120 days (see the CSV)" -ForegroundColor Yellow }

$results = New-Object System.Collections.Generic.List[object]
foreach ($s in $skipped) {
    $results.Add([pscustomobject]@{ Path = $s.Path; LastModifiedUtc = $s.LastModifiedUtc; SizeBytes = $s.Size; Result = 'Skipped'; Detail = $s.Why })
}

if ($todo.Count -eq 0) { Write-Host 'Nothing to archive.'; Export-Result $results $LogPath; return }

if (-not $PSCmdlet.ShouldProcess($target.Label, "Archive $($todo.Count) files (content cannot be opened until reactivated)")) {
    foreach ($f in $todo) { $results.Add([pscustomobject]@{ Path = $f.Path; LastModifiedUtc = $f.LastModifiedUtc; SizeBytes = $f.Size; Result = 'NotRun'; Detail = 'would archive' }) }
    Export-Result $results $LogPath
    return
}

$start = Get-Date; $i = 0; $ok = 0; $failed = 0; $okBytes = 0.0
try {
    foreach ($f in $todo) {
        $i++
        Show-ItemProgress 'Archiving files' $i $todo.Count $f.Path $start
        try {
            $null = Invoke-Graph "/drives/$($target.DriveId)/items/$($f.Id)/archive" -Method POST
            $ok++; $okBytes += $f.Size
            $results.Add([pscustomobject]@{ Path = $f.Path; LastModifiedUtc = $f.LastModifiedUtc; SizeBytes = $f.Size; Result = 'Archived'; Detail = '' })
        } catch {
            $failed++
            $detail = "$_"
            if ($detail -match '^HTTP 405') {
                $detail = "Likely reactivated within the last 120 days (Microsoft blocks re-archiving). $detail"
            }
            Write-Warning "$($f.Path): $detail"
            $results.Add([pscustomobject]@{ Path = $f.Path; LastModifiedUtc = $f.LastModifiedUtc; SizeBytes = $f.Size; Result = 'Failed'; Detail = $detail })
        }
        Start-Sleep -Milliseconds $DelayMs
    }
} finally {
    Write-Progress -Activity 'Archiving files' -Completed
    Write-Host "Done   : $ok archived ($(Format-Size $okBytes)), $failed failed, $($skipped.Count) skipped"
    Export-Result $results $LogPath
}
