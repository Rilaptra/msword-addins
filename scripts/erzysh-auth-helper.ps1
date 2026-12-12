# ==============================================================================
#  ERZYSH VBA TOOLS - OAUTH 2.1 PKCE LOOPBACK & DPAPI CREDENTIAL HELPER
#  Compatible with Windows PowerShell 5.1 (zero Administrator privileges needed)
#  Modes: login | read | refresh | logout
# ==============================================================================

param(
    [ValidateSet("login", "read", "refresh", "logout")]
    [string]$Mode = "login",
    [string]$BaseUrl = "https://erzysh.vercel.app",
    [string]$OutFile = "",
    [int]$TimeoutSeconds = 180
)

$ErrorActionPreference = "Stop"
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12

Add-Type -AssemblyName System.Security

$BaseUrl = $BaseUrl.TrimEnd("/")
$AppSlug = "msword-addins"
$Scopes = "sync:read notebook:write academic:read"
$DpapiEntropy = [System.Text.Encoding]::UTF8.GetBytes("ErzyshVBA::AppConnect::v1")

$DataDir = Join-Path $env:LOCALAPPDATA "ErzyshVBA"
$DpapiFile = Join-Path $DataDir "auth.dpapi"
$RegSyncPath = "HKCU:\Software\VB and VBA Program Settings\ErzyshVBA\ErzyshSync"

function Ensure-StoragePaths {
    if (-not (Test-Path -LiteralPath $DataDir)) {
        New-Item -ItemType Directory -Path $DataDir -Force | Out-Null
    }
    if (-not (Test-Path -LiteralPath $RegSyncPath)) {
        New-Item -Path $RegSyncPath -Force | Out-Null
    }
}

function ConvertTo-Base64Url {
    param([byte[]]$Bytes)
    $b64 = [System.Convert]::ToBase64String($Bytes)
    return $b64.TrimEnd("=").Replace("+", "-").Replace("/", "_")
}

function New-RandomBase64Url {
    param([int]$ByteCount = 32)
    $buf = New-Object byte[] $ByteCount
    $rng = [System.Security.Cryptography.RandomNumberGenerator]::Create()
    try {
        $rng.GetBytes($buf)
    } finally {
        $rng.Dispose()
    }
    return ConvertTo-Base64Url -Bytes $buf
}

function Get-Sha256Base64Url {
    param([string]$InputText)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $bytes = [System.Text.Encoding]::ASCII.GetBytes($InputText)
        $hash = $sha.ComputeHash($bytes)
        return ConvertTo-Base64Url -Bytes $hash
    } finally {
        $sha.Dispose()
    }
}

function Get-UnixSeconds {
    return [long][DateTimeOffset]::UtcNow.ToUnixTimeSeconds()
}

function Save-ProtectedSession {
    param([hashtable]$SessionObj)
    Ensure-StoragePaths
    $json = $SessionObj | ConvertTo-Json -Depth 6 -Compress
    $plainBytes = [System.Text.Encoding]::UTF8.GetBytes($json)
    $cipherBytes = [System.Security.Cryptography.ProtectedData]::Protect(
        $plainBytes,
        $DpapiEntropy,
        [System.Security.Cryptography.DataProtectionScope]::CurrentUser
    )
    [System.IO.File]::WriteAllBytes($DpapiFile, $cipherBytes)

    $uname = ""
    $uid = ""
    $email = ""
    $isAdmin = "0"
    if ($SessionObj.user) {
        if ($SessionObj.user.username) { $uname = [string]$SessionObj.user.username }
        if ($SessionObj.user.userID) { $uid = [string]$SessionObj.user.userID }
        if ($SessionObj.user.email) { $email = [string]$SessionObj.user.email }
        if ($SessionObj.user.isAdmin) { $isAdmin = "1" }
    }

    Set-ItemProperty -Path $RegSyncPath -Name "Username" -Value $uname
    Set-ItemProperty -Path $RegSyncPath -Name "UserId" -Value $uid
    Set-ItemProperty -Path $RegSyncPath -Name "Email" -Value $email
    Set-ItemProperty -Path $RegSyncPath -Name "IsAdmin" -Value $isAdmin
    Set-ItemProperty -Path $RegSyncPath -Name "BaseUrl" -Value $BaseUrl
    Set-ItemProperty -Path $RegSyncPath -Name "AuthMode" -Value "oauth"
    Set-ItemProperty -Path $RegSyncPath -Name "ConnectedAt" -Value ([DateTime]::Now.ToString("yyyy-MM-dd HH:mm:ss"))
}

function Read-ProtectedSession {
    if (-not (Test-Path -LiteralPath $DpapiFile)) {
        return $null
    }
    try {
        $cipherBytes = [System.IO.File]::ReadAllBytes($DpapiFile)
        $plainBytes = [System.Security.Cryptography.ProtectedData]::Unprotect(
            $cipherBytes,
            $DpapiEntropy,
            [System.Security.Cryptography.DataProtectionScope]::CurrentUser
        )
        $json = [System.Text.Encoding]::UTF8.GetString($plainBytes)
        return ($json | ConvertFrom-Json)
    } catch {
        return $null
    }
}

function Write-OutPayload {
    param([hashtable]$Data)
    if ([string]::IsNullOrWhiteSpace($OutFile)) { return }
    $lines = @()
    foreach ($k in $Data.Keys) {
        $val = [string]$Data[$k]
        $val = $val.Replace("`r", " ").Replace("`n", " ")
        $lines += "$k=$val"
    }
    $enc = New-Object System.Text.UTF8Encoding($false)
    [System.IO.File]::WriteAllText($OutFile, ($lines -join "`r`n"), $enc)
}

function Parse-QueryString {
    param([string]$Query)
    $map = @{}
    if ([string]::IsNullOrEmpty($Query)) { return $map }
    $clean = $Query.TrimStart("?")
    foreach ($pair in ($clean -split "&")) {
        if ([string]::IsNullOrEmpty($pair)) { continue }
        $idx = $pair.IndexOf("=")
        if ($idx -lt 0) {
            $k = [Uri]::UnescapeDataString($pair.Replace("+", " "))
            $map[$k] = ""
        } else {
            $k = [Uri]::UnescapeDataString($pair.Substring(0, $idx).Replace("+", " "))
            $v = [Uri]::UnescapeDataString($pair.Substring($idx + 1).Replace("+", " "))
            $map[$k] = $v
        }
    }
    return $map
}

function Send-HttpResponse {
    param(
        [System.Net.Sockets.NetworkStream]$Stream,
        [int]$StatusCode,
        [string]$StatusText,
        [string]$HtmlBody
    )
    $bodyBytes = [System.Text.Encoding]::UTF8.GetBytes($HtmlBody)
    $header = "HTTP/1.1 $StatusCode $StatusText`r`n" +
              "Content-Type: text/html; charset=utf-8`r`n" +
              "Content-Length: $($bodyBytes.Length)`r`n" +
              "Cache-Control: no-store`r`n" +
              "Connection: close`r`n`r`n"
    $headerBytes = [System.Text.Encoding]::ASCII.GetBytes($header)
    $Stream.Write($headerBytes, 0, $headerBytes.Length)
    $Stream.Write($bodyBytes, 0, $bodyBytes.Length)
    $Stream.Flush()
}

function Build-CallbackHtml {
    param(
        [bool]$Success,
        [string]$Title,
        [string]$Message
    )
    $accent = if ($Success) { "#14b8a6" } else { "#f43f5e" }
    $badge = if ($Success) { "CONNECTED TO WORD" } else { "AUTHORIZATION FAILED" }
    $autoCloseScript = if ($Success) {
        "<script>setTimeout(function(){ window.close(); }, 1400);</script>"
    } else { "" }

    return @"
<!doctype html>
<html lang="id">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width,initial-scale=1" />
  <title>$Title - Erzysh</title>
  <style>
    body { font-family: system-ui, -apple-system, Segoe UI, sans-serif; background: #09090b; color: #f4f4f5; display: grid; place-items: center; min-height: 100vh; margin: 0; padding: 20px; }
    .card { background: #111114; border: 1px solid #27272a; border-radius: 16px; padding: 28px; max-width: 420px; width: 100%; text-align: center; box-shadow: 0 24px 60px rgba(0,0,0,.55); }
    .badge { display: inline-block; font-size: 11px; font-weight: 700; letter-spacing: .08em; color: $accent; background: rgba(20,184,166,.12); border: 1px solid $accent; padding: 4px 10px; border-radius: 999px; margin-bottom: 14px; }
    h1 { font-size: 1.25rem; margin: 0 0 10px; }
    p { font-size: .9rem; color: #a1a1aa; line-height: 1.55; margin: 0 0 18px; }
    .hint { font-size: .78rem; color: #71717a; }
  </style>
</head>
<body>
  <div class="card">
    <span class="badge">$badge</span>
    <h1>$Title</h1>
    <p>$Message</p>
    <p class="hint">Anda dapat menutup tab ini. Jendela Microsoft Word sedang difokuskan kembali.</p>
  </div>
  $autoCloseScript
</body>
</html>
"@
}

function Focus-WordAndNotify {
    try {
        Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class ErzyshWin32Focus {
    [DllImport("user32.dll")]
    public static extern bool ShowWindowAsync(IntPtr hWnd, int nCmdShow);
    [DllImport("user32.dll")]
    public static extern bool SetForegroundWindow(IntPtr hWnd);
    [DllImport("user32.dll")]
    public static extern bool AllowSetForegroundWindow(int dwProcessId);
}
"@ -ErrorAction SilentlyContinue
    } catch {}

    try {
        $wordProcs = Get-Process -Name "WINWORD" -ErrorAction SilentlyContinue | Where-Object { $_.MainWindowHandle -ne [IntPtr]::Zero }
        foreach ($p in $wordProcs) {
            try {
                [ErzyshWin32Focus]::AllowSetForegroundWindow(-1) | Out-Null
                [ErzyshWin32Focus]::ShowWindowAsync($p.MainWindowHandle, 9) | Out-Null
                [ErzyshWin32Focus]::SetForegroundWindow($p.MainWindowHandle) | Out-Null
            } catch {}
        }
    } catch {}

    $word = $null
    try {
        $word = [Runtime.InteropServices.Marshal]::GetActiveObject("Word.Application")
        if ($word -ne $null) {
            try { $word.Activate() } catch {}
            try { $word.Run("modErzyshAuth.OnErzyshAuthCompleted") | Out-Null } catch {}
        }
    } catch {}
    finally {
        if ($word -ne $null) {
            [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
            $word = $null
        }
        [System.GC]::Collect()
        [System.GC]::WaitForPendingFinalizers()
    }
}

# ==============================================================================
# MODE: READ
# ==============================================================================
if ($Mode -eq "read") {
    $sess = Read-ProtectedSession
    if ($null -eq $sess) {
        Write-OutPayload @{ status = "empty" }
        exit 0
    }
    $uname = ""
    $uid = ""
    if ($sess.user) {
        if ($sess.user.username) { $uname = [string]$sess.user.username }
        if ($sess.user.userID) { $uid = [string]$sess.user.userID }
    }
    Write-OutPayload @{
        status        = "ok"
        access_token  = [string]$sess.access_token
        refresh_token = [string]$sess.refresh_token
        expires_at    = [string]$sess.expires_at
        username      = $uname
        user_id       = $uid
        base_url      = if ($sess.base_url) { [string]$sess.base_url } else { $BaseUrl }
    }
    exit 0
}

# ==============================================================================
# MODE: REFRESH
# ==============================================================================
if ($Mode -eq "refresh") {
    $sess = Read-ProtectedSession
    if ($null -eq $sess -or [string]::IsNullOrWhiteSpace([string]$sess.refresh_token)) {
        Write-OutPayload @{ status = "error"; error = "No refresh token available" }
        exit 1
    }

    $targetBase = if ($sess.base_url) { ([string]$sess.base_url).TrimEnd("/") } else { $BaseUrl }
    $bodyObj = @{
        grant_type    = "refresh_token"
        app           = $AppSlug
        refresh_token = [string]$sess.refresh_token
    } | ConvertTo-Json -Compress

    try {
        $tok = Invoke-RestMethod -Method Post -Uri "$targetBase/api/auth/app-connect/token" -ContentType "application/json" -Body $bodyObj -TimeoutSec 20
        $expiresIn = if ($tok.expires_in) { [long]$tok.expires_in } else { 3600 }
        $newExpiresAt = (Get-UnixSeconds) + $expiresIn

        $updatedUser = if ($tok.user) {
            @{
                userID   = [string]$tok.user.userID
                username = [string]$tok.user.username
                email    = [string]$tok.user.email
                isAdmin  = [bool]$tok.user.isAdmin
            }
        } elseif ($sess.user) {
            @{
                userID   = [string]$sess.user.userID
                username = [string]$sess.user.username
                email    = [string]$sess.user.email
                isAdmin  = [bool]$sess.user.isAdmin
            }
        } else {
            @{ userID = ""; username = ""; email = ""; isAdmin = $false }
        }

        $nextSession = @{
            access_token  = [string]$tok.access_token
            refresh_token = if ($tok.refresh_token) { [string]$tok.refresh_token } else { [string]$sess.refresh_token }
            expires_at    = $newExpiresAt
            scope         = if ($tok.scope) { [string]$tok.scope } else { $Scopes }
            user          = $updatedUser
            base_url      = $targetBase
        }
        Save-ProtectedSession -SessionObj $nextSession

        Write-OutPayload @{
            status       = "ok"
            access_token = $nextSession.access_token
            expires_at   = [string]$newExpiresAt
            username     = [string]$updatedUser.username
            user_id      = [string]$updatedUser.userID
        }
        exit 0
    } catch {
        Write-OutPayload @{ status = "error"; error = $_.Exception.Message }
        exit 1
    }
}

# ==============================================================================
# MODE: LOGOUT
# ==============================================================================
if ($Mode -eq "logout") {
    $sess = Read-ProtectedSession
    if ($null -ne $sess -and -not [string]::IsNullOrWhiteSpace([string]$sess.access_token)) {
        $targetBase = if ($sess.base_url) { ([string]$sess.base_url).TrimEnd("/") } else { $BaseUrl }
        try {
            $revokeBody = @{ token = [string]$sess.access_token } | ConvertTo-Json -Compress
            Invoke-RestMethod -Method Post -Uri "$targetBase/api/auth/app-connect/revoke" -ContentType "application/json" -Body $revokeBody -TimeoutSec 10 | Out-Null
        } catch {}
    }

    if (Test-Path -LiteralPath $DpapiFile) {
        Remove-Item -LiteralPath $DpapiFile -Force -ErrorAction SilentlyContinue
    }
    if (Test-Path -LiteralPath $RegSyncPath) {
        foreach ($prop in @("Username", "UserId", "Email", "IsAdmin", "AuthMode", "ConnectedAt", "ManualToken")) {
            Remove-ItemProperty -Path $RegSyncPath -Name $prop -ErrorAction SilentlyContinue
        }
    }
    Write-OutPayload @{ status = "ok" }
    exit 0
}

# ==============================================================================
# MODE: LOGIN (OAuth 2.1 PKCE + Ephemeral 127.0.0.1 TcpListener Loopback)
# ==============================================================================
$codeVerifier = New-RandomBase64Url -ByteCount 32
$codeChallenge = Get-Sha256Base64Url -InputText $codeVerifier
$state = New-RandomBase64Url -ByteCount 24

$listener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, 0)
$listener.Start()
$port = ([System.Net.IPEndPoint]$listener.LocalEndpoint).Port
$redirectUri = "http://127.0.0.1:$port/callback"

$authorizeUrl = "$BaseUrl/auth/app-connect?app=$([Uri]::EscapeDataString($AppSlug))" +
                "&redirect_uri=$([Uri]::EscapeDataString($redirectUri))" +
                "&state=$([Uri]::EscapeDataString($state))" +
                "&code_challenge=$([Uri]::EscapeDataString($codeChallenge))" +
                "&code_challenge_method=S256" +
                "&scope=$([Uri]::EscapeDataString($Scopes))"

Start-Process $authorizeUrl | Out-Null

$deadline = [DateTime]::UtcNow.AddSeconds($TimeoutSeconds)
$completed = $false
$exitCode = 1

try {
    while ([DateTime]::UtcNow -lt $deadline -and -not $completed) {
        if (-not $listener.Pending()) {
            Start-Sleep -Milliseconds 120
            continue
        }

        $client = $listener.AcceptTcpClient()
        try {
            $client.ReceiveTimeout = 5000
            $stream = $client.GetStream()
            $reader = New-Object System.IO.StreamReader($stream, [System.Text.Encoding]::ASCII, $false, 4096, $true)
            $requestLine = $reader.ReadLine()
            if ([string]::IsNullOrWhiteSpace($requestLine)) {
                continue
            }

            # Drain remaining request headers safely
            while ($true) {
                $hLine = $reader.ReadLine()
                if ([string]::IsNullOrEmpty($hLine)) { break }
            }

            $parts = $requestLine.Split(" ")
            $rawTarget = if ($parts.Length -ge 2) { $parts[1] } else { "/" }
            if ($rawTarget.StartsWith("/favicon.ico")) {
                Send-HttpResponse -Stream $stream -StatusCode 404 -StatusText "Not Found" -HtmlBody ""
                continue
            }

            if (-not $rawTarget.StartsWith("/callback")) {
                Send-HttpResponse -Stream $stream -StatusCode 404 -StatusText "Not Found" -HtmlBody "Not Found"
                continue
            }

            $qIdx = $rawTarget.IndexOf("?")
            $qStr = if ($qIdx -ge 0) { $rawTarget.Substring($qIdx + 1) } else { "" }
            $qParams = Parse-QueryString -Query $qStr

            $errParam = if ($qParams.ContainsKey("error")) { $qParams["error"] } else { "" }
            $returnedState = if ($qParams.ContainsKey("state")) { $qParams["state"] } else { "" }
            $code = if ($qParams.ContainsKey("code")) { $qParams["code"] } else { "" }

            if (-not [string]::IsNullOrEmpty($errParam)) {
                $errDesc = if ($qParams.ContainsKey("error_description")) { $qParams["error_description"] } else { $errParam }
                $html = Build-CallbackHtml -Success $false -Title "Koneksi Dibatalkan" -Message "Otorisasi ditolak: $errDesc"
                Send-HttpResponse -Stream $stream -StatusCode 400 -StatusText "Bad Request" -HtmlBody $html
                Write-OutPayload @{ status = "error"; error = $errDesc }
                $completed = $true
                break
            }

            if ($returnedState -ne $state -or [string]::IsNullOrWhiteSpace($code)) {
                $html = Build-CallbackHtml -Success $false -Title "Validasi State Gagal" -Message "Parameter state atau authorization code tidak valid. Silakan ulangi dari Word."
                Send-HttpResponse -Stream $stream -StatusCode 400 -StatusText "Bad Request" -HtmlBody $html
                Write-OutPayload @{ status = "error"; error = "Invalid OAuth state or missing code" }
                $completed = $true
                break
            }

            $tokenBody = @{
                grant_type    = "authorization_code"
                app           = $AppSlug
                code          = $code
                code_verifier = $codeVerifier
                redirect_uri  = $redirectUri
            } | ConvertTo-Json -Compress

            try {
                $tok = Invoke-RestMethod -Method Post -Uri "$BaseUrl/api/auth/app-connect/token" -ContentType "application/json" -Body $tokenBody -TimeoutSec 20
                $expiresIn = if ($tok.expires_in) { [long]$tok.expires_in } else { 3600 }
                $expiresAt = (Get-UnixSeconds) + $expiresIn

                $userObj = if ($tok.user) {
                    @{
                        userID   = [string]$tok.user.userID
                        username = [string]$tok.user.username
                        email    = [string]$tok.user.email
                        isAdmin  = [bool]$tok.user.isAdmin
                    }
                } else {
                    @{ userID = ""; username = "ErzyshUser"; email = ""; isAdmin = $false }
                }

                $sessionObj = @{
                    access_token  = [string]$tok.access_token
                    refresh_token = [string]$tok.refresh_token
                    expires_at    = $expiresAt
                    scope         = if ($tok.scope) { [string]$tok.scope } else { $Scopes }
                    user          = $userObj
                    base_url      = $BaseUrl
                }
                Save-ProtectedSession -SessionObj $sessionObj

                $unameDisplay = if ([string]::IsNullOrWhiteSpace($userObj.username)) { "Erzysh" } else { "@$($userObj.username)" }
                $html = Build-CallbackHtml -Success $true -Title "Terhubung sebagai $unameDisplay!" -Message "Microsoft Word berhasil terhubung ke Erzysh Cloud (token terenkripsi Windows DPAPI). Mengembalikan fokus ke Word..."
                Send-HttpResponse -Stream $stream -StatusCode 200 -StatusText "OK" -HtmlBody $html

                Write-OutPayload @{
                    status   = "ok"
                    username = [string]$userObj.username
                    user_id  = [string]$userObj.userID
                }
                $completed = $true
                $exitCode = 0
            } catch {
                $errMsg = $_.Exception.Message
                $html = Build-CallbackHtml -Success $false -Title "Gagal Menukar Token" -Message "Server Erzysh mengembalikan error: $errMsg"
                Send-HttpResponse -Stream $stream -StatusCode 502 -StatusText "Bad Gateway" -HtmlBody $html
                Write-OutPayload @{ status = "error"; error = $errMsg }
                $completed = $true
            }
        } finally {
            try { $client.Close() } catch {}
        }
    }
} finally {
    try { $listener.Stop() } catch {}
}

if ($exitCode -eq 0) {
    Start-Sleep -Milliseconds 180
    Focus-WordAndNotify
}

exit $exitCode
