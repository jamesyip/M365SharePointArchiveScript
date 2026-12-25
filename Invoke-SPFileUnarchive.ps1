<#
.SYNOPSIS
  Reactivates (unarchives) every archived file in a SharePoint library or folder, including subfolders.
.PARAMETER Wait
  Keep checking until all files are active. Full rehydration can take up to 24 hours.
.EXAMPLE
  .\Invoke-SPFileUnarchive.ps1 -SiteUrl https://contoso.sharepoint.com/sites/Finance -LibraryName Documents -FolderPath "2019" -Wait
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
param(
    [Parameter(Mandatory = $true)][string]$SiteUrl,
    [Parameter(Mandatory = $true)][string]$LibraryName,
    [string]$FolderPath,
    [string]$TenantId,
    [string]$ClientId,
    [securestring]$ClientSecret,
    [switch]$DeviceCode,
    [ValidateRange(0, 2147483647)][int]$DelayMs = 100,
    [switch]$Wait,
    [ValidateRange(1, 2147483647)][int]$PollMinutes = 15,
    [ValidateRange(1, 2147483647)][int]$TimeoutHours = 26,
    [string]$LogPath = ".\unarchive-$(Get-Date -Format yyyyMMdd-HHmmss).csv"
)
$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'M365Archive.Common.ps1')

Connect-Graph -TenantId $TenantId -ClientId $ClientId -ClientSecret $ClientSecret -DeviceCode:$DeviceCode
$target = Resolve-Target $SiteUrl $LibraryName $FolderPath
$files  = Get-TargetFiles $target

$todo    = @($files | Where-Object { $_.State -eq 'Archived' })
$pending = New-Object System.Collections.Generic.List[object]
foreach ($f in ($files | Where-Object { $_.State -eq 'Reactivating' })) { $pending.Add($f) }
$bytes = [double]($todo | Measure-Object Size -Sum).Sum

Write-Host "Target : $($target.Label)"
Write-Host "Files  : $($todo.Count) archived ($(Format-Size $bytes)), $($pending.Count) already reactivating"

$results = New-Object System.Collections.Generic.List[object]
if ($todo.Count -gt 0 -and $PSCmdlet.ShouldProcess($target.Label, "Reactivate $($todo.Count) files (they cannot be archived again for 120 days)")) {
    $start = Get-Date; $i = 0; $instant = 0; $queued = 0; $failed = 0
    try {
        foreach ($f in $todo) {
            $i++
            Show-ItemProgress 'Requesting reactivation' $i $todo.Count $f.Path $start
            try {
                $r = Invoke-Graph "/drives/$($target.DriveId)/items/$($f.Id)/unarchive" -Method POST
                if ((Get-ArchiveState $r.Body) -eq 'Active') { $instant++; $state = 'Active' }
                else { $queued++; $state = 'Reactivating'; $pending.Add($f) }
                $results.Add([pscustomobject]@{ Path = $f.Path; SizeBytes = $f.Size; Result = $state; Detail = '' })
            } catch {
                $failed++
                Write-Warning "$($f.Path): $_"
                $results.Add([pscustomobject]@{ Path = $f.Path; SizeBytes = $f.Size; Result = 'Failed'; Detail = "$_" })
            }
            Start-Sleep -Milliseconds $DelayMs
        }
    } finally {
        Write-Progress -Activity 'Requesting reactivation' -Completed
        Write-Host "Done   : $instant active now, $queued reactivating (up to 24 h), $failed failed"
        Export-Result $results $LogPath
    }
} elseif ($todo.Count -eq 0 -and $pending.Count -eq 0) {
    Write-Host 'Nothing to unarchive.'
}

if ($Wait -and -not $WhatIfPreference -and $pending.Count -gt 0) {
    $total = $pending.Count
    $deadline = (Get-Date).AddHours($TimeoutHours)
    while ($pending.Count -gt 0 -and (Get-Date) -lt $deadline) {
        $still = New-Object System.Collections.Generic.List[object]
        $i = 0
        foreach ($f in $pending) {
            $i++
            Write-Progress -Activity 'Waiting for reactivation' -Status "Checking $i of $($pending.Count): $($f.Path)" `
                -PercentComplete ([int](100 * ($total - $pending.Count) / $total))
            try {
                $item = (Invoke-Graph "/drives/$($target.DriveId)/items/$($f.Id)").Body
                if ((Get-ArchiveState $item) -ne 'Active') { $still.Add($f) }
            } catch { Write-Warning "$($f.Path): $_"; $still.Add($f) }
        }
        $pending = $still
        if ($pending.Count -gt 0) {
            Write-Host "$(Get-Date -Format HH:mm) : $($total - $pending.Count) of $total active; checking again in $PollMinutes min"
            for ($s = $PollMinutes * 60; $s -gt 0; $s -= 5) {
                Write-Progress -Activity 'Waiting for reactivation' -Status "$($total - $pending.Count) of $total active, next check in $s s" `
                    -PercentComplete ([int](100 * ($total - $pending.Count) / $total))
                Start-Sleep -Seconds ([Math]::Min(5, $s))
            }
        }
    }
    Write-Progress -Activity 'Waiting for reactivation' -Completed
    if ($pending.Count) { Write-Warning "$($pending.Count) file(s) still reactivating after $TimeoutHours h. Run again with -Wait to keep checking." }
    else { Write-Host "All $total files are active." }
}
