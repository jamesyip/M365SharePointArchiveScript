# Shared functions: sign-in, Microsoft Graph REST calls, URL resolution, file enumeration.
# No PnP and no Graph SDK. Works on Windows PowerShell 5.1 and PowerShell 7+.
# Keep this file in the same folder as the three scripts.

[Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12

# archive/unarchive are documented on the beta endpoint
$script:GraphBase = 'https://graph.microsoft.com/beta'
$script:Auth      = $null

# ===== Settings: edit once, used by all three scripts. Command-line parameters override them. =====
$script:DefaultTenantId = ''                     # Directory (tenant) ID
$script:DefaultClientId = ''                     # Application (client) ID of your app registration
$script:RedirectPort = 60000                      # loopback port for browser sign-in
# =================================================================================================

function ConvertTo-Base64Url([byte[]]$Bytes) {
    [Convert]::ToBase64String($Bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_')
}

function Set-TokenState($Response) {
    $script:Auth.AccessToken = $Response.access_token
    if ($Response.refresh_token) { $script:Auth.RefreshToken = $Response.refresh_token }
    $script:Auth.ExpiresOn = (Get-Date).AddSeconds([int]$Response.expires_in)
}

function Request-Token([hashtable]$Body) {
    $uri = "https://login.microsoftonline.com/$($script:Auth.TenantId)/oauth2/v2.0/token"
    Invoke-RestMethod -Method Post -Uri $uri -Body $Body -ContentType 'application/x-www-form-urlencoded' -MaximumRedirection 0
}

function Connect-Graph {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidUsingConvertToSecureStringWithPlainText', '',
        Justification = 'The optional client secret is injected at runtime through M365_CLIENT_SECRET. Environment variables are strings.')]
    param(
        [string]$TenantId,
        [string]$ClientId,
        [securestring]$ClientSecret,
        [switch]$DeviceCode,
        [string]$Scope = 'https://graph.microsoft.com/Sites.ReadWrite.All offline_access'
    )
    if (-not $TenantId) { $TenantId = $script:DefaultTenantId }
    if (-not $ClientId) { $ClientId = $script:DefaultClientId }
    if ($DeviceCode -and $ClientSecret) { throw 'Choose either -DeviceCode or -ClientSecret.' }
    if (-not $ClientSecret -and -not $DeviceCode -and $env:M365_CLIENT_SECRET) {
        $ClientSecret = ConvertTo-SecureString $env:M365_CLIENT_SECRET -AsPlainText -Force
    }
    if ($ClientSecret -and (-not $TenantId -or $TenantId -in 'organizations', 'common', 'consumers' -or -not $ClientId)) {
        throw 'App-only sign-in needs a specific tenant and your own application client ID.'
    }
    if (-not $TenantId) { $TenantId = 'organizations' }
    if (-not $ClientId) { $ClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e' }   # Microsoft Graph Command Line Tools
    if ($TenantId -notmatch '\A[a-z0-9](?:[a-z0-9.-]*[a-z0-9])?\z') { throw 'Invalid tenant ID or domain.' }
    if ($ClientId -notmatch '\A[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}\z') { throw 'ClientId must be an application ID (GUID).' }
    $script:Auth = @{ TenantId = $TenantId; ClientId = $ClientId; Secret = $ClientSecret; Scope = $Scope
                      AccessToken = $null; RefreshToken = $null; ExpiresOn = Get-Date }

    if ($ClientSecret) {
        Update-Token
        return
    }

    if ($DeviceCode) {
        $dc = Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/devicecode" -MaximumRedirection 0 `
                -Body @{ client_id = $ClientId; scope = $Scope }
        Write-Host $dc.message -ForegroundColor Yellow
        $interval = [int]$dc.interval
        $deadline = (Get-Date).AddSeconds([int]$dc.expires_in)
        while ((Get-Date) -lt $deadline) {
            Start-Sleep -Seconds $interval
            try {
                Set-TokenState (Request-Token @{ grant_type = 'urn:ietf:params:oauth:grant-type:device_code'
                                                 client_id = $ClientId; device_code = $dc.device_code })
                return
            } catch {
                $err = $null
                if ($_.ErrorDetails.Message) { $err = ($_.ErrorDetails.Message | ConvertFrom-Json).error }
                if ($err -eq 'slow_down') { $interval += 5 }
                elseif ($err -ne 'authorization_pending') { throw }
            }
        }
        throw 'Device code expired before sign-in completed.'
    }

    # Default: browser sign-in (authorization code + PKCE, loopback redirect)
    $rng = [Security.Cryptography.RandomNumberGenerator]::Create()
    $bytes = New-Object byte[] 32; $rng.GetBytes($bytes)
    $verifier = ConvertTo-Base64Url $bytes
    $sha = [Security.Cryptography.SHA256]::Create()
    $challenge = ConvertTo-Base64Url ($sha.ComputeHash([Text.Encoding]::ASCII.GetBytes($verifier)))
    $state = [guid]::NewGuid().ToString('N')

    $redirect = "http://localhost:$($script:RedirectPort)/"
    $listener = New-Object Net.HttpListener
    $listener.Prefixes.Add($redirect)
    try { $listener.Start() }
    catch { throw "Cannot listen on port $($script:RedirectPort) (in use or reserved). Change `$script:RedirectPort in M365Archive.Common.ps1. $_" }
    try {
        $url = "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/authorize?client_id=$ClientId&response_type=code" +
               "&redirect_uri=$([uri]::EscapeDataString($redirect))&scope=$([uri]::EscapeDataString($Scope))" +
               "&state=$state&code_challenge=$challenge&code_challenge_method=S256&prompt=select_account"
        Write-Host 'Opening browser for sign-in (use -DeviceCode on a machine without a browser)...' -ForegroundColor Yellow
        # Browser sign-in is needed for previews too. Start-Process in 5.1 has no -WhatIf or -Confirm.
        & {
            $WhatIfPreference = $false
            $ConfirmPreference = 'None'
            Start-Process $url
        }
        $task = $listener.GetContextAsync()
        if (-not $task.Wait(300000)) { throw 'Timed out waiting for browser sign-in.' }
        $ctx = $task.Result
        $query = @{}
        foreach ($pair in $ctx.Request.Url.Query.TrimStart('?').Split('&')) {
            $kv = $pair.Split('=', 2)
            if ($kv.Count -eq 2) { $query[$kv[0]] = [uri]::UnescapeDataString($kv[1].Replace('+', ' ')) }
        }
        $msg = [Text.Encoding]::UTF8.GetBytes('Sign-in finished. You can close this tab and return to PowerShell.')
        $ctx.Response.OutputStream.Write($msg, 0, $msg.Length)
        $ctx.Response.Close()
    } finally { $listener.Close() }

    if ($query.state -cne $state) { throw 'Sign-in failed: state mismatch.' }
    if ($query.error -or -not $query.code) { throw 'Browser sign-in did not return an authorization code.' }
    Set-TokenState (Request-Token @{ grant_type = 'authorization_code'; client_id = $ClientId; code = $query.code
                                     redirect_uri = $redirect; code_verifier = $verifier; scope = $Scope })
}

function Update-Token {
    if ($script:Auth.Secret) {
        $plain = (New-Object Net.NetworkCredential('', $script:Auth.Secret)).Password
        Set-TokenState (Request-Token @{ grant_type = 'client_credentials'; client_id = $script:Auth.ClientId
                                         client_secret = $plain; scope = 'https://graph.microsoft.com/.default' })
    } elseif ($script:Auth.RefreshToken) {
        Set-TokenState (Request-Token @{ grant_type = 'refresh_token'; client_id = $script:Auth.ClientId
                                         refresh_token = $script:Auth.RefreshToken; scope = $script:Auth.Scope })
    }
}

# Returns @{ Status = <int>; Body = <object or $null> }. Retries throttling and transient errors.
function Invoke-Graph {
    param([string]$Uri, [string]$Method = 'GET', [int]$MaxRetries = 8)
    $ProgressPreference = 'SilentlyContinue'   # local only: hides Invoke-WebRequest's own bar
    if ($Uri.StartsWith('/')) { $Uri = "$($script:GraphBase)$Uri" }
    $requestUri = [uri]$Uri
    if (-not $requestUri.IsAbsoluteUri -or $requestUri.Scheme -ne 'https' -or
        $requestUri.Host -ne 'graph.microsoft.com' -or $requestUri.Port -ne 443 -or $requestUri.UserInfo) {
        throw 'Graph requests must target https://graph.microsoft.com.'
    }
    $refreshed = $false
    for ($attempt = 0; ; $attempt++) {
        if ((Get-Date) -ge $script:Auth.ExpiresOn.AddMinutes(-5)) { Update-Token }
        try {
            $p = @{ Uri = $requestUri; Method = $Method; UseBasicParsing = $true; MaximumRedirection = 0
                    Headers = @{ Authorization = "Bearer $($script:Auth.AccessToken)" } }
            if ($Method -eq 'POST') { $p.Body = ''; $p.ContentType = 'application/json' }
            $r = Invoke-WebRequest @p
            $body = $null
            if ($r.RawContentStream -and $r.RawContentStream.Length -gt 0) {
                # decode as UTF-8 explicitly so non-English file names survive on PowerShell 5.1
                $body = [Text.Encoding]::UTF8.GetString($r.RawContentStream.ToArray()) | ConvertFrom-Json
            }
            return @{ Status = [int]$r.StatusCode; Body = $body }
        } catch {
            $resp = $_.Exception.Response
            $code = 0; if ($resp) { $code = [int]$resp.StatusCode }
            if ($code -eq 401 -and -not $refreshed) { $refreshed = $true; Update-Token; continue }
            if ((@(0, 429, 500, 502, 503, 504) -contains $code) -and $attempt -lt $MaxRetries) {
                $wait = 0
                try {
                    if ($resp.Headers.RetryAfter) { $wait = [int]$resp.Headers.RetryAfter.Delta.TotalSeconds }   # PS 7
                    else { $wait = [int]$resp.Headers['Retry-After'] }                                            # PS 5.1
                } catch { $wait = 0 }
                if ($wait -le 0) { $wait = [int][Math]::Min(120, [Math]::Pow(2, $attempt + 1)) }
                Write-Warning "HTTP $code - waiting $wait s before retry $($attempt + 1) of $MaxRetries"
                Start-Sleep -Seconds $wait
                continue
            }
            $detail = $_.Exception.Message
            if ($_.ErrorDetails.Message) {
                try { $e = ($_.ErrorDetails.Message | ConvertFrom-Json).error; $detail = "$($e.code): $($e.message)" }
                catch { $detail = $_.ErrorDetails.Message }
            }
            throw "HTTP $code $detail"
        }
    }
}

function ConvertTo-EncodedPath([string]$Path) {
    $segments = $Path.Replace('\', '/').Trim('/') -split '/'
    if ($segments -contains '.' -or $segments -contains '..') { throw 'Paths must not contain . or .. segments.' }
    ($segments | ForEach-Object { [uri]::EscapeDataString($_) }) -join '/'
}

# Resolves site URL + library name + optional folder to drive and folder IDs
function Resolve-Target {
    param([string]$SiteUrl, [string]$LibraryName, [string]$FolderPath)
    $u = [uri]$SiteUrl
    if (-not $u.IsAbsoluteUri -or $u.Scheme -ne 'https' -or $u.Port -ne 443 -or
        $u.UserInfo -or $u.Query -or $u.Fragment) {
        throw 'SiteUrl must be an HTTPS site URL, such as https://contoso.sharepoint.com/sites/Finance.'
    }
    $sitePath = [uri]::UnescapeDataString($u.AbsolutePath).Trim('/')
    if ($sitePath) { $site = (Invoke-Graph "/sites/$($u.Host):/$(ConvertTo-EncodedPath $sitePath)").Body }
    else           { $site = (Invoke-Graph "/sites/$($u.Host)").Body }

    $drives = @(); $next = "/sites/$($site.id)/drives"
    while ($next) { $page = (Invoke-Graph $next).Body; $drives += $page.value; $next = $page.'@odata.nextLink' }
    # match either the display name ("Documents") or the URL name ("Shared Documents")
    $libraryMatches = @($drives | Where-Object {
        $_.name -eq $LibraryName -or [uri]::UnescapeDataString(($_.webUrl -split '/')[-1]) -eq $LibraryName
    })
    if (-not $libraryMatches.Count) { throw "Library '$LibraryName' not found. Available: $(($drives | ForEach-Object name) -join ', ')" }
    if ($libraryMatches.Count -gt 1) { throw "Library '$LibraryName' matches multiple libraries. Use a unique library name or URL segment." }
    $drive = $libraryMatches[0]

    $folder = ([string]$FolderPath).Replace('\', '/').Trim('/')
    if ($FolderPath -and -not $folder) { throw 'Omit FolderPath to target the whole library.' }
    if ($folder) { $item = (Invoke-Graph "/drives/$($drive.id)/root:/$(ConvertTo-EncodedPath $folder)").Body }
    else         { $item = (Invoke-Graph "/drives/$($drive.id)/root").Body }
    if ($folder -and -not $item.folder) { throw "'$folder' is not a folder." }

    [pscustomobject]@{ DriveId = $drive.id; FolderId = $item.id; FolderPath = $folder
                       LibraryUrl = [uri]::UnescapeDataString([string]$drive.webUrl).TrimEnd('/')
                       Label = "$SiteUrl | $($drive.name)/$folder" }
}

function Get-ArchiveState($Item) {
    $s = [string]$Item.file.archiveStatus
    if (-not $s -or $s -eq 'notArchived') { 'Active' }
    elseif ($s -eq 'reactivating')        { 'Reactivating' }
    elseif ($s -eq 'fullyArchived')       { 'Archived' }
    else                                  { 'Unknown' }
}

# Graph dates arrive as DateTime (PowerShell 7) or ISO 8601 text (5.1); return UTC either way
function ConvertTo-Utc($Value) {
    if (-not $Value) { return $null }
    if ($Value -is [datetime]) {
        if ($Value.Kind -eq 'Unspecified') { return [datetime]::SpecifyKind($Value, 'Utc') }   # audit log times are UTC
        return $Value.ToUniversalTime()
    }
    [datetimeoffset]::Parse($Value, [Globalization.CultureInfo]::InvariantCulture,
        [Globalization.DateTimeStyles]::AssumeUniversal).UtcDateTime
}

# Reactivations in the last 120 days, read from the Microsoft 365 audit log (operation FileUnarchived).
# Needs the ExchangeOnlineManagement module and the View-Only Audit Logs (or Audit Logs) role.
function Get-ReactivationHistory {
    param([string]$SiteUrl)
    $site = [uri]::UnescapeDataString($SiteUrl.TrimEnd('/'))
    Import-Module ExchangeOnlineManagement
    Connect-ExchangeOnline -ShowBanner:$false
    $history = @{}
    $now = [datetime]::UtcNow
    for ($back = 0; $back -lt 120; $back += 10) {      # 10-day slices keep each query under the 50,000 cap
        $session = [guid]::NewGuid().ToString()
        $got = 0
        do {
            Write-Progress -Activity 'Reading audit log for reactivations' -Status "Days $back-$($back + 10) ago, $got records" `
                -PercentComplete ([int](100 * $back / 120))
            $page = @(Search-UnifiedAuditLog -StartDate $now.AddDays(-$back - 10) -EndDate $now.AddDays(-$back) `
                        -Operations FileUnarchived -SessionId $session -SessionCommand ReturnLargeSet -ResultSize 5000)
            foreach ($rec in $page) {
                $d = $rec.AuditData | ConvertFrom-Json
                if ($d.ObjectId -notlike "$([Management.Automation.WildcardPattern]::Escape($site))/*") { continue }
                $when = ConvertTo-Utc $d.CreationTime
                # index by item ID (survives rename/move) and by URL
                foreach ($key in @([string]$d.ListItemUniqueId, [string]$d.ObjectId)) {
                    if ($key -and (-not $history.ContainsKey($key) -or $history[$key] -lt $when)) { $history[$key] = $when }
                }
            }
            $got += $page.Count
        } while ($page.Count -gt 0 -and $got -lt 50000)
        if ($got -ge 50000) { Write-Warning "More than 50,000 audit records in one 10-day slice; some reactivations may be missed." }
    }
    Write-Progress -Activity 'Reading audit log for reactivations' -Completed
    $history
}

# Latest reactivation time of a file, or $null
function Get-ReactivatedOn($File, $Target, [hashtable]$History) {
    if ($File.UniqueId -and $History.ContainsKey($File.UniqueId)) { return $History[$File.UniqueId] }
    $url = "$($Target.LibraryUrl)/$($File.Path)"
    if ($History.ContainsKey($url)) { return $History[$url] }
    $null
}

# Lists every file under the target folder, including subfolders
function Get-TargetFiles {
    param($Target)
    $files = New-Object System.Collections.Generic.List[object]
    $queue = New-Object System.Collections.Generic.Queue[object]
    $queue.Enqueue(@{ Id = $Target.FolderId; Path = $Target.FolderPath })
    $folders = 0
    while ($queue.Count -gt 0) {
        $f = $queue.Dequeue(); $folders++
        $next = "/drives/$($Target.DriveId)/items/$($f.Id)/children?`$top=200"
        while ($next) {
            Write-Progress -Activity 'Scanning library' -Status "$($files.Count) files, $folders folders scanned, $($queue.Count) queued - /$($f.Path)"
            $page = (Invoke-Graph $next).Body
            foreach ($i in $page.value) {
                $path = if ($f.Path) { "$($f.Path)/$($i.name)" } else { $i.name }
                if ($i.folder)   { $queue.Enqueue(@{ Id = $i.id; Path = $path }) }
                elseif ($i.file) {
                    $files.Add([pscustomobject]@{ Id = $i.id; Name = $i.name; Path = $path
                                                  Size = [long]$i.size; State = Get-ArchiveState $i
                                                  LastModifiedUtc = ConvertTo-Utc $i.lastModifiedDateTime
                                                  UniqueId = if ($i.sharepointIds.listItemUniqueId) { [string]$i.sharepointIds.listItemUniqueId }
                                                             elseif ([string]$i.eTag -match '\{([0-9A-Fa-f-]{36})\}') { $Matches[1] }
                                                             else { '' } })
                }
            }
            $next = $page.'@odata.nextLink'
        }
    }
    Write-Progress -Activity 'Scanning library' -Completed
    , $files.ToArray()
}

function Format-Size([double]$Bytes) {
    foreach ($u in 'B', 'KB', 'MB', 'GB') {
        if ($Bytes -lt 1024) { return ('{0:N2} {1}' -f $Bytes, $u) }
        $Bytes /= 1024
    }
    '{0:N2} TB' -f $Bytes
}

function Show-ItemProgress([string]$Activity, [int]$Index, [int]$Total, [string]$Name, [datetime]$Start) {
    $remaining = -1
    if ($Index -gt 1) { $remaining = [int](((Get-Date) - $Start).TotalSeconds / ($Index - 1) * ($Total - $Index + 1)) }
    Write-Progress -Activity $Activity -Status "$Index of $Total : $Name" `
        -PercentComplete ([Math]::Min(100, [int](100 * ($Index - 1) / [Math]::Max(1, $Total)))) -SecondsRemaining $remaining
}

function Export-Result($Rows, [string]$Path) {
    $csvOptions = @{ Encoding = 'utf8BOM' }   # Excel-friendly
    if ($PSVersionTable.PSVersion.Major -lt 6) {
        $csvOptions.Encoding = 'UTF8'
        $csvOptions.NoTypeInformation = $true
    }
    $Rows | ForEach-Object {
        $safe = [ordered]@{}
        foreach ($property in $_.PSObject.Properties) {
            $value = $property.Value
            if ($value -is [string] -and $value -match '\A(?:\s*[=+@-]|[\t\r\n])') { $value = "'$value" }
            $safe[$property.Name] = $value
        }
        [pscustomobject]$safe
    } | Export-Csv @csvOptions -LiteralPath $Path -WhatIf:$false -Confirm:$false
    Write-Host "Log: $Path"
}
