<#
.SYNOPSIS
  Daily game-time helper for one child (name set in config.json: lock.childName).

  Tracks the combined play time of several games (VALORANT, Geometry Dash, Roblox, ...),
  logging every game separately, and:
   - shows a friendly greeting (different every day) when a game starts,
   - from 30 minutes before the limit, a reminder toast every 10 minutes (never takes focus)
     and a bottom-right overlay; a game started with 20 minutes or less left offers to ask
     dad for more time up front, so the child is not cut off mid-game,
   - past the limit a running game is never closed: reminders continue every 10 minutes;
     a game started after the limit is closed and a fixed, unclosable lock screen asks for dad's code,
   - the child can email dad a reason; the email carries a fresh one-time 6-digit code;
     entering it adds 1 hour (limit 3h -> popup at 2:40, lock at 3:00 with a different message),
   - emails dad when a limit is reached, and sends the child a daily "game diary" email.

  History: every 30 s check is appended to screen-time/checks-YYYY-MM-DD.csv (one row per running
  game plus a TOTAL row). Daily totals in screen-time/daily.json are always rebuilt from those
  files, so a power cut loses at most one check.

.EXAMPLE
  .\tracker.ps1                                  # run (what the scheduled task runs)
  .\tracker.ps1 -Status                          # recent days, per game
  .\tracker.ps1 -AddTime -Game VALORANT -Minutes 120   # record play time manually (negative to correct)
  .\tracker.ps1 -Setup                           # email setup screen (names, addresses, Gmail app password)
  .\tracker.ps1 -SetPassword                     # SMTP app password only (console)
  .\tracker.ps1 -TestEmail | -TestDadEmail | -TestReport
  .\tracker.ps1 -TestGreeting | -TestOverlay | -TestPrompt | -TestLock [-LockLevel 2]
  .\tracker.ps1 -SendStats [-Date 2026-12-06]     # email a day's statistics to dad (default: yesterday)
#>
[CmdletBinding()]
param(
    [switch]$Status,
    [switch]$Setup,
    [switch]$SendStats,
    [string]$Date,
    [switch]$SetPassword,
    [switch]$AddTime,
    [string]$Game,
    [double]$Minutes,
    [switch]$TestEmail,
    [switch]$TestDadEmail,
    [switch]$TestReport,
    [switch]$TestGreeting,
    [switch]$TestOverlay,
    [switch]$TestPrompt,
    [switch]$TestLock,
    [int]$LockLevel = 1
)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms, System.Drawing, System.Security

$Root           = $PSScriptRoot
$ConfigPath     = Join-Path $Root 'config.json'
$DataDir        = Join-Path $Root 'data'
$ScreenDir      = Join-Path $Root 'screen-time'
$UsagePath      = Join-Path $ScreenDir 'daily.json'
$ReasonsPath    = Join-Path $ScreenDir 'reasons.csv'
$SecretPath     = Join-Path $DataDir 'smtp-password.txt'
$UnlockCodePath = Join-Path $DataDir 'unlock-code.json'
$LogPath        = Join-Path $DataDir 'tracker.log'

foreach ($dir in $DataDir, $ScreenDir) {
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
}

# ---------------------------------------------------------------- defaults (all overridable in config.json)

$DefaultGamesJson = @'
[
  { "name": "VALORANT",      "processes": ["VALORANT-Win64-Shipping"], "blockProcesses": ["VALORANT-Win64-Shipping", "VALORANT"] },
  { "name": "Geometry Dash", "processes": ["GeometryDash"] },
  { "name": "Roblox",        "processes": ["RobloxPlayerBeta"],        "blockProcesses": ["RobloxPlayerBeta", "RobloxPlayerLauncher"] }
]
'@

$Msg = @{
    # 10-minute reminders (top toast, does not interrupt the game)
    warnTitle    = '{nameCall}, 오늘 게임 시간 {remaining}분 남았어!'
    warnMessage  = '지금까지 {playedKo}  ·  {limit}이 되면 게임이 잠겨요'
    warnHint     = '판이 끝나면 슬슬 마무리하자. 더 하고 싶으면 게임을 다시 켤 때 아빠한테 미리 시간을 받을 수 있어.'

    # Past the limit the game keeps running; reminders continue every 10 minutes.
    timeUpTitle   = '{nameCall}, 오늘 약속한 게임 시간이 다 됐어!'
    timeUpMessage = '오늘 {playedKo} 했어  ·  약속한 시간은 {limit}이야'
    timeUpHint    = '지금 하는 판이 끝나면 스스로 끄는 멋진 모습 보여 줘! 다시 켜려면 아빠 허락이 필요해.'
    overTitle     = '{nameCall}, 약속한 시간에서 {over}분 지났어'
    overMessage   = '오늘 {playedKo} 했어  ·  약속한 시간은 {limit}이야'
    overHint      = '이번 판까지만 하고 끄자. 스스로 멈추는 게 진짜 실력이야! 다시 켜려면 아빠 허락이 필요해.'

    # Shown when a game starts with little time left (1:40+ / 2:40+): ask dad for more time up front.
    preTitle     = '{nameCall}, 오늘 게임 시간이 {remaining}분 남았어'
    preMessage   = "지금까지 {playedKo} 했어. 오늘은 {limit}이 되면 게임이 잠겨.`r`n`r`n" +
                   '게임하다가 갑자기 끊기면 아쉬우니까, 더 하고 싶으면 지금 이유를 적어서 아빠한테 미리 시간을 받아 둬. 아빠가 보낸 번호를 넣으면 {extra}분이 늘어나.'
    preAsk       = '더 하고 싶은 이유를 적어 줘. 아빠가 읽고 결정하실 거야.'

    lock1Title   = '{nameCall}, 오늘 게임 시간 다 썼어!'
    lock1Message = "오늘 게임을 {playedKo} 했어. 재미있었지?`r`n`r`n" +
                   "그런데 오늘 약속한 {limit}이 다 됐어. 약속을 지키는 건 진짜 멋진 거야. 프로게이머들도 연습 시간이랑 쉬는 시간을 정해 놓고 꼭 지킨대.`r`n`r`n" +
                   "눈이랑 손목도 좀 쉬게 해 주고, 몸도 움직여 보자. 푹 쉬고 내일 하면 컨디션이 좋아서 훨씬 잘 될 거야!"
    lock1Ask     = '그래도 꼭 더 해야 하는 이유가 있다면 적어서 아빠한테 보내 봐. 아빠가 읽고 결정하실 거야.'

    lock2Title   = '{nameCall}, 오늘은 진짜 여기까지 하자'
    lock2Message = "벌써 {playedKo}나 게임했어. 아빠가 시간을 더 줬는데, 그것까지 다 썼네!`r`n`r`n" +
                   "더 하고 싶은 마음 충분히 알아. 그런데 {limit}이 넘어가면 눈도 손목도 지치고 머리도 피곤해져서 오히려 실력이 떨어져. 진짜 고수는 '오늘은 여기까지'를 스스로 할 줄 알아.`r`n`r`n" +
                   "지금 끄는 건 지는 게 아니라, 스스로 조절할 줄 아는 멋진 사람이라는 증거야. 오늘 재미는 충분히 즐겼으니까 나머지는 내일의 {nameCasual}한테 넘겨 주자.`r`n`r`n" +
                   "씻고, 물 한 잔 마시고, 푹 자자. 오늘도 수고 많았어!"
    lock2Ask     = '정말 꼭 필요한 이유가 있을 때만 아빠한테 보내 줘.'

    greetings    = @(
        '{nameCall}~~ 즐겁게 게임하고! 너무 많이 하지는 말고^^',
        '{nameCall}~ 오늘도 신나게! 대신 시간 약속은 꼭 지키기^^',
        '{nameCall}, 오늘 게임도 재밌게! 중간중간 눈도 쉬어 주기~',
        '{nameCall}~ 이기든 지든 즐겁게 하는 게 진짜 고수야! 화이팅^^',
        '{nameCall}~ 한 판 한 판 재밌게! 물도 한 잔 마시면서 하자~',
        '{nameCall}, 즐겜 모드 ON! 너무 오래는 말고^^',
        '{nameCall}~ 오늘의 목표: 재밌게 하고, 깔끔하게 끄기! 할 수 있지?^^',
        '{nameCall}~ 게임하다 화날 땐 심호흡 한 번! 즐겁게 하자~',
        '{nameCall}, 바른 자세로 앉아서 즐겁게! 너무 많이는 말고^^',
        '{nameCall}~ 오늘도 GG! 즐겁게 하고 적당히 하기 약속^^',
        '{nameCall}~ 멋진 플레이 기대할게! 시간 지키는 것도 실력이야^^',
        '{nameCall}, 재밌게 하고 와! 아빠는 시간 잘 지키는 {nameCasual} 믿어^^'
    )
}

# ---------------------------------------------------------------- helpers

function Write-Log([string]$Message) {
    $line = '{0}  {1}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Message
    try { Add-Content -Path $LogPath -Value $line -Encoding UTF8 } catch { }
    Write-Verbose $line
}

function Read-Config {
    if (-not (Test-Path $ConfigPath)) {
        throw "config.json not found. Copy config.example.json to config.json and fill it in."
    }
    Get-Content $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
}

# Reads a dotted path ("lock.childName") from the config, falling back to a default.
function Get-Setting($obj, [string]$path, $default) {
    $cur = $obj
    foreach ($part in $path.Split('.')) {
        if ($null -eq $cur -or -not ($cur.PSObject.Properties.Name -contains $part)) { return $default }
        $cur = $cur.$part
    }
    # Note: "$obj" is '' for any PSCustomObject in PowerShell 5.1, so only real strings count as empty.
    if ($null -eq $cur -or ($cur -is [string] -and $cur -eq '')) { $default } else { $cur }
}

function Get-Text([string]$key) { Get-Setting $script:cfg "messages.$key" $Msg[$key] }

function Format-Num([double]$v) { $v.ToString('0.#', [Globalization.CultureInfo]::InvariantCulture) }

function Format-Duration([double]$seconds) {
    $ts = [TimeSpan]::FromSeconds([math]::Floor([math]::Max(0, $seconds)))
    '{0}h {1:00}m' -f [math]::Floor($ts.TotalHours), $ts.Minutes
}

function Format-DurationKo([double]$seconds) {
    $total = [int][math]::Round([math]::Max(0, $seconds) / 60)
    $h = [math]::Floor($total / 60); $m = $total % 60
    if ($h -eq 0) { "${m}분" } elseif ($m -eq 0) { "${h}시간" } else { "${h}시간 ${m}분" }
}

function Format-Clock([double]$seconds) {
    $ts = [TimeSpan]::FromSeconds([math]::Floor([math]::Max(0, $seconds)))
    '{0}:{1:00}:{2:00}' -f [math]::Floor($ts.TotalHours), $ts.Minutes, $ts.Seconds
}

# Korean name forms: 민준 -> 민준아 / 민준이,   지우 -> 지우야 / 지우
function Test-HasBatchim([string]$name) {
    if (-not $name) { return $false }
    $c = [int][char]$name[$name.Length - 1]
    $c -ge 0xAC00 -and $c -le 0xD7A3 -and (($c - 0xAC00) % 28) -ne 0
}
function Get-NameCall([string]$name)   { if (Test-HasBatchim $name) { "${name}아" } else { "${name}야" } }
function Get-NameCasual([string]$name) { if (Test-HasBatchim $name) { "${name}이" } else { $name } }

function Expand-Template([string]$text, [double]$seconds, [double]$limitSec) {
    $remaining = [math]::Max(0, [math]::Ceiling(($limitSec - $seconds) / 60))
    $text.Replace('{date}', (Get-Date -Format 'yyyy-MM-dd')).
          Replace('{played}', (Format-Duration $seconds)).
          Replace('{playedKo}', (Format-DurationKo $seconds)).
          Replace('{limit}', (Format-DurationKo $limitSec)).
          Replace('{threshold}', (Format-DurationKo $limitSec)).
          Replace('{remaining}', "$remaining").
          Replace('{extra}', "$([int]($script:unlockSec / 60))").
          Replace('{over}', "$([math]::Max(0, [math]::Floor(($seconds - $limitSec) / 60)))").
          Replace('{nameCall}', (Get-NameCall $script:childName)).
          Replace('{nameCasual}', (Get-NameCasual $script:childName)).
          Replace('{name}', $script:childName)
}

# ---------------------------------------------------------------- daily totals

function New-DayEntry {
    @{ seconds = 0.0; games = @{}; warnedLimit = 0.0; lastReminder = 0.0; notifiedLimit = 0.0; extraSeconds = 0.0; unlocks = 0; reportSent = $false }
}

function Read-Usage {
    $usage = @{}
    if (Test-Path $UsagePath) {
        try { $obj = Get-Content $UsagePath -Raw -Encoding UTF8 | ConvertFrom-Json }
        catch { Write-Log "daily.json unreadable, rebuilding from checks: $($_.Exception.Message)"; return $usage }
        foreach ($p in $obj.PSObject.Properties) {
            $v = $p.Value
            $e = New-DayEntry
            $e.seconds       = [double]$v.seconds
            $e.warnedLimit   = [double]$v.warnedLimit
            $e.lastReminder  = [double]$v.lastReminder
            $e.notifiedLimit = [double]$v.notifiedLimit
            $e.extraSeconds  = [double]$v.extraSeconds
            $e.unlocks       = [int]$v.unlocks
            $e.reportSent    = [bool]$v.reportSent
            if ($v.games) { foreach ($gp in $v.games.PSObject.Properties) { $e.games[$gp.Name] = [double]$gp.Value } }
            $usage[$p.Name] = $e
        }
    }
    $usage
}

function Save-Usage($usage) {
    $tmp = "$UsagePath.tmp"
    ($usage | ConvertTo-Json -Depth 5) | Set-Content -Path $tmp -Encoding UTF8
    Move-Item -Path $tmp -Destination $UsagePath -Force
}

# ---------------------------------------------------------------- check history (source of truth)

function Get-ChecksPath([string]$date) { Join-Path $ScreenDir "checks-$date.csv" }

# One TOTAL row per check (wall-clock time with any game running, so two games at once count once)
# plus one row per running game.
function Add-CheckRows([datetime]$time, [string[]]$games, [double]$seconds, [string]$source = 'poll') {
    $path = Get-ChecksPath $time.ToString('yyyy-MM-dd')
    $rows = New-Object System.Collections.Generic.List[string]
    if (-not (Test-Path $path)) { $rows.Add('timestamp,game,credited_seconds,source') }
    $ts = $time.ToString('yyyy-MM-ddTHH:mm:ss')
    $total = if ($games.Count -gt 0) { $seconds } else { 0 }
    $rows.Add(('{0},TOTAL,{1},{2}' -f $ts, (Format-Num $total), $source))
    foreach ($g in $games) { $rows.Add(('{0},{1},{2},{3}' -f $ts, $g, (Format-Num $seconds), $source)) }
    Add-Content -Path $path -Value $rows -Encoding UTF8
}

function Read-ChecksFile([string]$path) {
    $t = @{ TOTAL = 0.0 }
    $lines = [IO.File]::ReadAllLines($path)
    if ($lines.Count -eq 0) { return $t }
    $old = $lines[0] -like '*timestamp,running,*'      # first version: VALORANT only
    for ($i = 1; $i -lt $lines.Count; $i++) {
        $c = $lines[$i].Split(',')
        if ($c.Count -lt 3) { continue }
        $v = 0.0
        if (-not [double]::TryParse($c[2], [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$v)) { continue }
        if ($old) {
            $t.TOTAL += $v
            if (-not $t.ContainsKey('VALORANT')) { $t['VALORANT'] = 0.0 }
            $t['VALORANT'] += $v
        } else {
            $k = $c[1]
            if (-not $t.ContainsKey($k)) { $t[$k] = 0.0 }
            $t[$k] += $v
        }
    }
    $t
}

# Rebuilds totals in daily.json from the check history (all days, or just one).
function Sync-DailyFromChecks([string]$onlyDate = '') {
    $usage = Read-Usage
    $files = if ($onlyDate) { @(Get-Item (Get-ChecksPath $onlyDate) -ErrorAction SilentlyContinue) }
             else { @(Get-ChildItem -Path $ScreenDir -Filter 'checks-*.csv') }
    foreach ($f in $files) {
        if (-not $f) { continue }
        $date = $f.BaseName.Substring(7)
        if (-not $usage.ContainsKey($date)) { $usage[$date] = New-DayEntry }
        $t = Read-ChecksFile $f.FullName
        $usage[$date].seconds = [double]$t.TOTAL
        $g = @{}
        foreach ($k in $t.Keys) { if ($k -ne 'TOTAL') { $g[$k] = [double]$t[$k] } }
        $usage[$date].games = $g
    }
    Save-Usage $usage
    $usage
}

function Get-BreakdownText([hashtable]$games) {
    $keys = @($games.Keys | Where-Object { $games[$_] -ge 30 } | Sort-Object { - $games[$_] })
    if ($keys.Count -eq 0) { return '  (기록 없음)' }
    ($keys | ForEach-Object { '  - {0}: {1}' -f $_, (Format-DurationKo $games[$_]) }) -join "`r`n"
}

# ---------------------------------------------------------------- games

function Initialize-Games($cfg) {
    $list = Get-Setting $cfg 'games' $null
    if (-not $list) { $list = $DefaultGamesJson | ConvertFrom-Json }
    $script:games = @(foreach ($g in $list) {
        $block = if ($g.PSObject.Properties.Name -contains 'blockProcesses' -and $g.blockProcesses) { @($g.blockProcesses) } else { @($g.processes) }
        [pscustomobject]@{ name = [string]$g.name; processes = @($g.processes); block = $block }
    })
}

function Get-RunningGames {
    $set = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($p in [Diagnostics.Process]::GetProcesses()) { [void]$set.Add($p.ProcessName); $p.Dispose() }
    $out = New-Object System.Collections.Generic.List[string]
    foreach ($g in $script:games) {
        foreach ($n in $g.processes) { if ($set.Contains($n)) { $out.Add($g.name); break } }
    }
    , $out.ToArray()
}

# Closes the given games (by name; all games when none given).
function Stop-Games([string[]]$names) {
    $killed = New-Object System.Collections.Generic.List[string]
    foreach ($g in $script:games) {
        if ($names -and $names -notcontains $g.name) { continue }
        foreach ($n in $g.block) {
            foreach ($p in @(Get-Process -Name $n -ErrorAction SilentlyContinue)) {
                try { $p.Kill(); $killed.Add($p.ProcessName) } catch { }
            }
        }
    }
    , $killed.ToArray()
}

# ---------------------------------------------------------------- email

# The SMTP password is encrypted with DPAPI (machine scope), so it works no matter which
# Windows account runs the tracker. Older files (user scope) are still read.
function Get-SmtpPassword {
    if ($script:smtpPasswordOverride) { return $script:smtpPasswordOverride }   # setup screen: test before saving
    if (-not (Test-Path $SecretPath)) { throw "SMTP password not set. Run: .\tracker.ps1 -Setup" }
    $raw = (Get-Content $SecretPath -Raw).Trim()
    if ($raw.StartsWith('LM:')) {
        $bytes = [Security.Cryptography.ProtectedData]::Unprotect([Convert]::FromBase64String($raw.Substring(3)), $null, 'LocalMachine')
        return [Text.Encoding]::UTF8.GetString($bytes)
    }
    $secure = $raw | ConvertTo-SecureString
    [Runtime.InteropServices.Marshal]::PtrToStringBSTR([Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure))
}

function Set-SmtpPassword {
    $secure = Read-Host 'SMTP password (Gmail: 16-char app password)' -AsSecureString
    $plain = [Runtime.InteropServices.Marshal]::PtrToStringBSTR([Runtime.InteropServices.Marshal]::SecureStringToBSTR($secure))
    $plain = $plain -replace '\s', ''      # Google shows app passwords as "abcd efgh ijkl mnop"
    $smtpHost = [string](Get-Setting (Read-Config) 'smtp.host' '')
    if ($smtpHost -like '*gmail*' -and $plain.Length -ne 16) {
        Write-Host "That is $($plain.Length) characters. Gmail needs the 16-letter APP password, not your normal password:" -ForegroundColor Red
        Write-Host '  https://myaccount.google.com/apppasswords  (2-Step Verification must be on)' -ForegroundColor Yellow
        return
    }
    Save-SmtpPassword $plain
    $plain = $null
    Write-Host "Saved -> $SecretPath"
}

function Save-SmtpPassword([string]$plain) {
    $enc = [Security.Cryptography.ProtectedData]::Protect([Text.Encoding]::UTF8.GetBytes($plain), $null, 'LocalMachine')
    Set-Content -Path $SecretPath -Value ('LM:' + [Convert]::ToBase64String($enc))
}

# Placeholder addresses shipped in config.example.json count as "not set".
$ExampleAddresses = @('you@gmail.com', 'dad@gmail.com')

function Test-RealAddress([string]$addr) {
    $addr -and $ExampleAddresses -notcontains $addr.Trim().ToLower() -and $addr -match '^[^@\s]+@[^@\s]+\.[^@\s]+$'
}

# True when config.json exists, has real sender/parent addresses, and an SMTP password is saved.
function Test-EmailConfigured {
    if (-not (Test-Path $ConfigPath) -or -not (Test-Path $SecretPath)) { return $false }
    try { $c = Read-Config } catch { return $false }
    (Test-RealAddress ([string](Get-Setting $c 'smtp.username' ''))) -and
        (Test-RealAddress ([string]@(Get-Setting $c 'lock.dadEmail' $c.email.to)[0]))
}

function Send-Notification($cfg, [string]$subject, [string]$body, $to = $null, $cc = $null) {
    $smtp = $cfg.smtp
    # Windows PowerShell 5.1 may default to old TLS versions, which Gmail rejects.
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $client = New-Object System.Net.Mail.SmtpClient($smtp.host, [int]$smtp.port)
    $client.EnableSsl = [bool]$smtp.useSsl
    $client.Credentials = New-Object System.Net.NetworkCredential($smtp.username, (Get-SmtpPassword))

    $msg = New-Object System.Net.Mail.MailMessage
    $msg.From = $cfg.email.from
    if (-not $to) { $to = $cfg.email.to }
    foreach ($addr in @($to)) { if ($addr) { $msg.To.Add($addr) } }
    foreach ($addr in @($cc)) { if ($addr) { $msg.CC.Add($addr) } }
    $msg.Subject = $subject
    $msg.Body = $body
    $msg.SubjectEncoding = [Text.Encoding]::UTF8
    $msg.BodyEncoding = [Text.Encoding]::UTF8
    try { $client.Send($msg) } finally { $msg.Dispose(); $client.Dispose() }
}

function Get-DadEmail { @(Get-Setting $script:cfg 'lock.dadEmail' $script:cfg.email.to) }

# Email to dad when a limit (2h, 3h, ...) is reached.
function Send-LimitNotice($entry) {
    $kid = Get-NameCasual $script:childName
    $subject = '[게임 시간] {0} 오늘 게임 {1} 도달' -f $kid, (Format-DurationKo (Get-Limit))
    $body = @"
${kid}의 오늘 게임 시간이 $(Format-DurationKo (Get-Limit))에 도달했어요.
하던 게임은 끄지 않고 10분마다 그만하자는 알림을 보내요. 게임을 끈 뒤 다시 켜려면 아빠 허락(번호)이 필요해요.

오늘 게임 기록 (합계 $(Format-DurationKo $entry.seconds))
$(Get-BreakdownText $entry.games)

${kid}가 연장을 요청하면 이유와 6자리 잠금 해제 번호가 메일로 옵니다.
"@
    Send-Notification $script:cfg $subject $body (Get-DadEmail)
}

# ---------------------------------------------------------------- one-time unlock code

function Get-CodeHash([string]$code, [byte[]]$salt) {
    $kdf = New-Object Security.Cryptography.Rfc2898DeriveBytes($code, $salt, 100000)
    try { [Convert]::ToBase64String($kdf.GetBytes(32)) } finally { $kdf.Dispose() }
}

# A fresh random 6-digit code per request; only a salted hash is stored on this PC.
# The code exists only in the email to dad. Valid today, single use.
function New-UnlockCode {
    $rng = [Security.Cryptography.RandomNumberGenerator]::Create()
    $buf = New-Object byte[] 4
    do { $rng.GetBytes($buf); $n = [BitConverter]::ToUInt32($buf, 0) } while ($n -ge 4294000000)  # avoid modulo bias
    $code = '{0:D6}' -f ($n % 1000000)
    $salt = New-Object byte[] 16
    $rng.GetBytes($salt)
    $rng.Dispose()
    @{ date = (Get-Date -Format 'yyyy-MM-dd'); salt = [Convert]::ToBase64String($salt); hash = Get-CodeHash $code $salt } |
        ConvertTo-Json | Set-Content -Path $UnlockCodePath -Encoding UTF8
    $code
}

function Test-UnlockCode([string]$code) {
    if ($code -notmatch '^\d{6}$' -or -not (Test-Path $UnlockCodePath)) { return $false }
    $stored = Get-Content $UnlockCodePath -Raw -Encoding UTF8 | ConvertFrom-Json
    if ($stored.date -ne (Get-Date -Format 'yyyy-MM-dd')) { return $false }
    if ((Get-CodeHash $code ([Convert]::FromBase64String($stored.salt))) -ne $stored.hash) { return $false }
    Remove-Item $UnlockCodePath -Force      # single use
    $true
}

function Test-UnlockCodeIssued {
    if (-not (Test-Path $UnlockCodePath)) { return $false }
    (Get-Content $UnlockCodePath -Raw -Encoding UTF8 | ConvertFrom-Json).date -eq (Get-Date -Format 'yyyy-MM-dd')
}

function Send-DadRequest([string]$text, [string]$code, [switch]$Test) {
    $kid = Get-NameCasual $script:childName
    $usage = Read-Usage
    $today = Get-Date -Format 'yyyy-MM-dd'
    $games = if ($usage.ContainsKey($today)) { $usage[$today].games } else { @{} }
    $prefix = if ($Test) { '[테스트] ' } else { '' }
    $subject = '{0}[게임 시간] {1}의 게임 연장 요청 - 잠금 해제 번호 {2}' -f $prefix, $kid, $code
    $body = @"
${kid}가 게임을 더 하고 싶다고 요청했어요.

오늘 게임 시간: $(Format-DurationKo (Get-LiveSeconds))   (오늘 한도 $(Format-DurationKo (Get-Limit)), 연장 $($script:unlocks)회)
$(Get-BreakdownText $games)

[${kid}의 메시지]
$text

----------------------------------------
잠금 해제 번호:  $code
----------------------------------------
허락하실 경우에만 이 번호를 ${kid}에게 알려 주세요.
번호를 게임 시간 화면(잠금 화면이나 연장 화면)에 입력하면 $([int]($script:unlockSec / 60))분 더 할 수 있어요 (새 한도 $(Format-DurationKo ((Get-Limit) + $script:unlockSec))).
번호는 오늘 한 번만 쓸 수 있고, ${kid}가 새로 요청하면 이전 번호는 무효가 됩니다.
"@
    Send-Notification $script:cfg $subject $body (Get-DadEmail)
}

function Submit-Reason([string]$text) {
    if (-not (Test-Path $ReasonsPath)) { Add-Content -Path $ReasonsPath -Value 'timestamp,played,reason' -Encoding UTF8 }
    $clean = $text.Replace('"', '""').Replace("`r", ' ').Replace("`n", ' ')
    Add-Content -Path $ReasonsPath -Value ('{0},{1},"{2}"' -f (Get-Date -Format 's'), (Format-Duration (Get-LiveSeconds)), $clean) -Encoding UTF8
    $code = New-UnlockCode
    try {
        Send-DadRequest $text $code
        Write-Log 'Reason submitted; unlock code emailed to dad.'
        return $true
    } catch {
        Remove-Item $UnlockCodePath -Force -ErrorAction SilentlyContinue   # nobody received it
        Write-Log "Reason email failed: $($_.Exception.Message)"
        return $false
    }
}

function Grant-Unlock {
    $usage = Read-Usage
    $today = (Get-Date).ToString('yyyy-MM-dd')
    if (-not $usage.ContainsKey($today)) { $usage[$today] = New-DayEntry }
    $usage[$today].extraSeconds += $script:unlockSec
    $usage[$today].unlocks += 1
    $script:extraSeconds = $usage[$today].extraSeconds
    $script:unlocks = $usage[$today].unlocks
    Save-Usage $usage
    Write-Log ("Unlocked with dad's code #{0}: +{1} min (limit now {2})." -f $script:unlocks, [int]($script:unlockSec / 60), (Format-Duration (Get-Limit)))
}

# ---------------------------------------------------------------- daily report (to the child)

function Get-WeekTotal($usage, [datetime]$day) {
    $monday = $day.Date.AddDays(-(([int]$day.DayOfWeek + 6) % 7))
    $sum = 0.0
    for ($d = $monday; $d -le $day.Date; $d = $d.AddDays(1)) {
        $k = $d.ToString('yyyy-MM-dd')
        if ($usage.ContainsKey($k)) { $sum += $usage[$k].seconds }
    }
    $sum
}

function Send-DailyReport([string]$date, $usage, [switch]$Test) {
    $e = $usage[$date]
    $day = [datetime]::ParseExact($date, 'yyyy-MM-dd', $null)
    $kid = Get-NameCasual $script:childName
    $call = Get-NameCall $script:childName
    $dayKo = '{0}월 {1}일' -f $day.Month, $day.Day
    $top = @($e.games.Keys | Sort-Object { - $e.games[$_] })[0]

    $comment = if ($e.seconds -le $script:baseSec + 60) {
        "오늘은 약속한 $(Format-DurationKo $script:baseSec) 안에서 즐겼네! 스스로 조절하는 모습, 진짜 멋지다 👍"
    } elseif ($e.unlocks -gt 0) {
        "오늘은 아빠한테 시간을 더 받아서 신나게 했네! 내일은 $(Format-DurationKo $script:baseSec) 안에서 즐겨 보자 💪"
    } else {
        "오늘은 조금 많이 했네! 내일은 $(Format-DurationKo $script:baseSec) 안에서 즐겨 보자 💪"
    }
    $topLine = if ($top) { "오늘 제일 많이 한 게임은 $top! 재미있었던 판이 있으면 저녁에 아빠한테도 얘기해 줘 😄" } else { '' }

    $prefix = if ($Test) { '[테스트] ' } else { '' }
    $subject = '{0}[{1}의 게임 일기] {2} - 오늘 {3} 즐겼어!' -f $prefix, $kid, $dayKo, (Format-DurationKo $e.seconds)
    $body = @"
${call}! 오늘의 게임 리포트가 도착했어 🎮

[$dayKo 게임 기록]
$(Get-BreakdownText $e.games)
  ----------------------
  합계: $(Format-DurationKo $e.seconds)

이번 주 합계(월요일부터): $(Format-DurationKo (Get-WeekTotal $usage $day))

$comment
$topLine

내일도 즐겁게, 약속은 멋지게!
- 아빠의 게임 시간 도우미
"@
    $child = [string](Get-Setting $script:cfg 'report.childEmail' '')
    $ccDad = [bool](Get-Setting $script:cfg 'report.ccDad' $true)
    if ($child) {
        $cc = if ($ccDad) { Get-DadEmail } else { $null }
        Send-Notification $script:cfg $subject $body @($child) $cc
    } else {
        Send-Notification $script:cfg ($subject + ' (아이 메일 미설정: 아빠에게 발송)') $body (Get-DadEmail)
    }
}

# Play sessions from the 30 s check rows: consecutive TOTAL rows (gap <= 2 polls) form one session.
function Get-PlaySessions([string]$date) {
    $path = Get-ChecksPath $date
    if (-not (Test-Path $path)) { return @() }
    $rows = @(Import-Csv $path -Encoding UTF8 | Where-Object { [double]$_.credited_seconds -gt 0 -and $_.source -eq 'poll' })
    $sessions = New-Object System.Collections.Generic.List[object]
    $cur = $null
    foreach ($r in $rows) {
        $t = [datetime]$r.timestamp
        if ($r.game -eq 'TOTAL') {
            if ($cur -and ($t - $cur.end).TotalSeconds -le 2 * $script:interval + 5) {
                $cur.end = $t; $cur.seconds += [double]$r.credited_seconds
            } else {
                $cur = @{ start = $t.AddSeconds(- [double]$r.credited_seconds); end = $t; seconds = [double]$r.credited_seconds; games = @{} }
                $sessions.Add($cur)
            }
        } elseif ($cur) { $cur.games[$r.game] = $true }
    }
    , $sessions.ToArray()
}

# Statistics for one day, written for the parent (play sessions, extensions, the child's reasons).
function Send-DadStats([string]$date) {
    $usage = Sync-DailyFromChecks $date
    if (-not $usage.ContainsKey($date)) { throw "No record for $date." }
    $e = $usage[$date]
    $day = [datetime]::ParseExact($date, 'yyyy-MM-dd', $null)
    $kid = Get-NameCasual $script:childName
    $dow = '일월화수목금토'[[int]$day.DayOfWeek]
    $dayKo = '{0}월 {1}일({2})' -f $day.Month, $day.Day, $dow
    $limit = $script:baseSec + $e.extraSeconds

    $sessionLines = foreach ($s in (Get-PlaySessions $date)) {
        '  {0:HH:mm} ~ {1:HH:mm}  {2,-8} {3}' -f $s.start, $s.end, (Format-DurationKo $s.seconds), (($s.games.Keys | Sort-Object) -join ', ')
    }
    if (-not $sessionLines) { $sessionLines = @('  (기록 없음)') }

    $reasonLines = @()
    if (Test-Path $ReasonsPath) {
        $reasonLines = @(Import-Csv $ReasonsPath -Encoding UTF8 | Where-Object { $_.timestamp -like "$date*" } |
            ForEach-Object { '  {0:HH:mm} (그때까지 {1})  "{2}"' -f ([datetime]$_.timestamp), $_.played, $_.reason })
    }
    if (-not $reasonLines) { $reasonLines = @('  (없음)') }

    $overlap = ($e.games.Values | Measure-Object -Sum).Sum - $e.seconds
    $overlapNote = if ($overlap -ge 300) { "`r`n  * 게임 두 개가 동시에 켜져 있던 시간 $(Format-DurationKo $overlap)은 합계에 한 번만 셌어요." } else { '' }

    $subject = '[게임 시간 통계] {0} {1} - 합계 {2}' -f $kid, $dayKo, (Format-DurationKo $e.seconds)
    $body = @"
$dayKo ${kid}의 게임 시간 통계입니다.

[요약]
  합계: $(Format-DurationKo $e.seconds)   (기본 한도 $(Format-DurationKo $script:baseSec), 연장 $($e.unlocks)회 → 최종 한도 $(Format-DurationKo $limit))
  이번 주 합계(월요일부터): $(Format-DurationKo (Get-WeekTotal $usage $day))

[게임별]
$(Get-BreakdownText $e.games)$overlapNote

[플레이 구간]
$($sessionLines -join "`r`n")

[연장 요청 (${kid}가 보낸 이유)]
$($reasonLines -join "`r`n")

- 게임 시간 도우미
"@
    Send-Notification $script:cfg $subject $body (Get-DadEmail)
    Write-Log "Parent stats sent for $date."
}

function Invoke-ReportCheck {
    if (-not $script:reportEnabled) { return }
    $now = Get-Date
    if ($script:reportRetryAt -and $now -lt $script:reportRetryAt) { return }
    $usage = Read-Usage
    foreach ($i in 3, 2, 1, 0) {
        $key = $now.Date.AddDays(-$i).ToString('yyyy-MM-dd')
        if (-not $usage.ContainsKey($key)) { continue }
        $e = $usage[$key]
        if ($e.reportSent -or $e.seconds -lt 60) { continue }
        if ($i -eq 0 -and $now.TimeOfDay -lt $script:reportTime) { continue }
        try {
            Send-DailyReport $key $usage
            $e.reportSent = $true
            Save-Usage $usage
            Write-Log "Daily report sent for $key."
        } catch {
            Write-Log "Daily report failed ($key): $($_.Exception.Message)"
            $script:reportRetryAt = $now.AddMinutes(15)
            return
        }
    }
}

# ---------------------------------------------------------------- GUI

$GuiCs = @'
using System;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;
using System.Windows.Forms;

public static class GtNative {
    [DllImport("user32.dll")] public static extern bool SetProcessDPIAware();
    [DllImport("user32.dll")] static extern bool SetWindowPos(IntPtr hWnd, IntPtr after, int x, int y, int cx, int cy, uint flags);
    [DllImport("user32.dll")] static extern bool ReleaseCapture();
    [DllImport("user32.dll")] static extern IntPtr SendMessage(IntPtr h, int msg, IntPtr w, IntPtr l);
    [DllImport("gdi32.dll")]  static extern IntPtr CreateRoundRectRgn(int l, int t, int r, int b, int w, int h);

    // Re-assert HWND_TOPMOST without moving, resizing or activating.
    public static void KeepOnTop(IntPtr hWnd) {
        SetWindowPos(hWnd, new IntPtr(-1), 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0010 | 0x0040);
    }
    public static void RoundCorners(Control c, int diameter) {
        c.Region = Region.FromHrgn(CreateRoundRectRgn(0, 0, c.Width + 1, c.Height + 1, diameter, diameter));
    }
    public static void BeginDrag(Form f) {
        ReleaseCapture();
        SendMessage(f.Handle, 0xA1 /*WM_NCLBUTTONDOWN*/, new IntPtr(2) /*HTCAPTION*/, IntPtr.Zero);
    }
    public static GraphicsPath RoundRect(float x, float y, float w, float h, float r) {
        GraphicsPath p = new GraphicsPath();
        float d = Math.Min(r * 2, Math.Min(w, h));
        p.AddArc(x, y, d, d, 180, 90);
        p.AddArc(x + w - d, y, d, d, 270, 90);
        p.AddArc(x + w - d, y + h - d, d, d, 0, 90);
        p.AddArc(x, y + h - d, d, d, 90, 90);
        p.CloseFigure();
        return p;
    }
}

// Borderless, always-on-top, click-through window that never takes focus and
// does not appear in Alt+Tab / taskbar.
public class GtOverlayForm : Form {
    public GtOverlayForm() {
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint, true);
    }
    protected override CreateParams CreateParams {
        get {
            CreateParams cp = base.CreateParams;
            cp.ExStyle |= 0x00000008 | 0x00000020 | 0x00000080 | 0x08000000;
            return cp;
        }
    }
    protected override bool ShowWithoutActivation { get { return true; } }
}

// Borderless top-most dialog with a drop shadow.
public class GtPopupForm : Form {
    public GtPopupForm() {
        SetStyle(ControlStyles.AllPaintingInWmPaint | ControlStyles.OptimizedDoubleBuffer | ControlStyles.UserPaint | ControlStyles.ResizeRedraw, true);
    }
    protected override CreateParams CreateParams {
        get {
            CreateParams cp = base.CreateParams;
            cp.ClassStyle |= 0x00020000;   // CS_DROPSHADOW
            cp.ExStyle    |= 0x00000008;   // WS_EX_TOPMOST
            return cp;
        }
    }
}
'@

# Palette
$C_Bg      = [Drawing.Color]::FromArgb(23, 23, 30)
$C_Track   = [Drawing.Color]::FromArgb(44, 44, 56)
$C_Text    = [Drawing.Color]::FromArgb(245, 245, 250)
$C_Muted   = [Drawing.Color]::FromArgb(150, 150, 168)
$C_Accent  = [Drawing.Color]::FromArgb(255, 70, 85)
$C_Accent2 = [Drawing.Color]::FromArgb(255, 150, 90)
$C_Warn    = [Drawing.Color]::FromArgb(255, 200, 80)
$C_Ok      = [Drawing.Color]::FromArgb(90, 210, 160)
$C_Blue    = [Drawing.Color]::FromArgb(90, 160, 255)

function Initialize-Gui {
    Add-Type -TypeDefinition $GuiCs -ReferencedAssemblies System.Windows.Forms, System.Drawing
    [GtNative]::SetProcessDPIAware() | Out-Null
    [System.Windows.Forms.Application]::EnableVisualStyles()
    $g = [Drawing.Graphics]::FromHwnd([IntPtr]::Zero)
    $script:k = $g.DpiX / 96.0
    $g.Dispose()
}

function S([double]$px) { [int][math]::Round($px * $script:k) }

function New-Font([string]$family, [single]$pt, [Drawing.FontStyle]$style = 'Regular') {
    New-Object Drawing.Font($family, $pt, $style)
}

function Draw-Text($g, [string]$text, $font, [Drawing.Color]$color, [double]$x, [double]$y) {
    $b = New-Object Drawing.SolidBrush($color)
    $g.DrawString($text, $font, $b, [single]$x, [single]$y)
    $b.Dispose()
}

function New-Label([string]$text, $font, [Drawing.Color]$color, [int]$x, [int]$y, [int]$w, [int]$h) {
    $l = New-Object Windows.Forms.Label
    $l.Text = $text; $l.Font = $font; $l.ForeColor = $color; $l.BackColor = [Drawing.Color]::Transparent
    $l.Location = New-Object Drawing.Point($x, $y); $l.Size = New-Object Drawing.Size($w, $h)
    $l
}

function Measure-TextHeight([string]$text, $font, [int]$width) {
    [Windows.Forms.TextRenderer]::MeasureText($text, $font, (New-Object Drawing.Size($width, 0)), [Windows.Forms.TextFormatFlags]::WordBreak).Height
}

function New-FlatButton([string]$text, [Drawing.Color]$bg, [Drawing.Color]$hover, [int]$x, [int]$y, [int]$w, [int]$h) {
    $b = New-Object Windows.Forms.Button
    $b.Text = $text
    $b.Font = New-Font 'Malgun Gothic' 11 'Bold'
    $b.ForeColor = [Drawing.Color]::White
    $b.BackColor = $bg
    $b.FlatStyle = 'Flat'
    $b.FlatAppearance.BorderSize = 0
    $b.FlatAppearance.BorderColor = $bg
    $b.FlatAppearance.MouseOverBackColor = $hover
    $b.Cursor = [Windows.Forms.Cursors]::Hand
    $b.TabStop = $false
    $b.Location = New-Object Drawing.Point($x, $y)
    $b.Size = New-Object Drawing.Size($w, $h)
    [GtNative]::RoundCorners($b, (S 14))
    $b
}

function New-DarkTextBox([int]$x, [int]$y, [int]$w, [int]$h, [bool]$multiline) {
    $panel = New-Object Windows.Forms.Panel
    $panel.BackColor = [Drawing.Color]::FromArgb(36, 36, 46)
    $panel.Location = New-Object Drawing.Point($x, $y)
    $panel.Size = New-Object Drawing.Size($w, $h)
    $panel.Padding = New-Object Windows.Forms.Padding((S 12), (S 8), (S 12), (S 8))
    [GtNative]::RoundCorners($panel, (S 14))
    $tb = New-Object Windows.Forms.TextBox
    $tb.BorderStyle = 'None'
    $tb.BackColor = $panel.BackColor
    $tb.ForeColor = $C_Text
    $tb.Font = New-Font 'Malgun Gothic' 11
    $tb.Multiline = $multiline
    $tb.Dock = 'Fill'
    if ($multiline) { $tb.MaxLength = 1000 }
    $panel.Controls.Add($tb)
    $panel.Tag = $tb
    $panel
}

# ---- overlay (bottom-right, click-through)

function New-Overlay {
    $f = New-Object GtOverlayForm
    $f.FormBorderStyle = 'None'
    $f.ShowInTaskbar   = $false
    $f.TopMost         = $true
    $f.StartPosition   = 'Manual'
    $f.BackColor       = $C_Bg
    $f.Opacity         = [double](Get-Setting $script:cfg 'overlay.opacity' 0.9)
    $f.ClientSize      = New-Object Drawing.Size((S 260), (S 84))
    [GtNative]::RoundCorners($f, (S 18))
    $script:overlayData = @{ caption = '오늘 게임 시간'; time = ''; sub = ''; color = $C_Text }
    $script:fontCaption = New-Font 'Malgun Gothic' 9
    $script:fontClock   = New-Font 'Segoe UI Semibold' 20
    $script:fontSub     = New-Font 'Malgun Gothic' 9 'Bold'
    $f.Add_Paint({
        param($sender, $e)
        $g = $e.Graphics
        $g.SmoothingMode = 'AntiAlias'
        $g.TextRenderingHint = 'AntiAliasGridFit'
        $d = $script:overlayData
        $bar = New-Object Drawing.SolidBrush($d.color)
        $g.FillRectangle($bar, 0, 0, (S 5), $sender.ClientSize.Height)
        $bar.Dispose()
        Draw-Text $g $d.caption $script:fontCaption $C_Muted (S 18) (S 9)
        Draw-Text $g $d.time $script:fontClock $d.color (S 15) (S 24)
        Draw-Text $g $d.sub $script:fontSub $C_Muted (S 18) (S 60)
    })
    $f
}

function Set-OverlayPosition {
    $f = $script:overlay
    $scr = [Windows.Forms.Screen]::PrimaryScreen
    $wa = $scr.WorkingArea
    $margin = S ([int](Get-Setting $script:cfg 'overlay.margin' 16))
    $bottom = $wa.Bottom
    if ($wa.Bottom -eq $scr.Bounds.Bottom) { $bottom -= (S 48) }   # auto-hide taskbar
    $f.Location = New-Object Drawing.Point(($wa.Right - $f.Width - $margin), ($bottom - $f.Height - $margin))
}

function Get-LiveSeconds {
    $live = $script:todaySeconds
    if ($script:running) {
        $live += [math]::Min(((Get-Date) - $script:lastPoll).TotalSeconds, [double]$script:interval)
    }
    $live
}

function Get-Limit  { $script:baseSec + $script:extraSeconds }
function Get-WarnAt { (Get-Limit) - $script:warnBeforeSec }

function Update-Overlay {
    $live = Get-LiveSeconds
    $limit = Get-Limit
    $visible = $script:running -and ($script:showAlways -or $live -ge (Get-WarnAt))
    if (-not $visible) {
        if ($script:overlay.Visible) { $script:overlay.Hide() }
        return
    }
    $d = $script:overlayData
    $d.caption = '오늘 게임 시간'
    if ($script:runningGames.Count -gt 0) { $d.caption += '  ·  ' + ($script:runningGames -join ', ') }
    $d.time = Format-Clock $live
    if ($live -lt (Get-WarnAt)) {
        $d.sub = '잠금까지 {0}분' -f [math]::Ceiling(($limit - $live) / 60); $d.color = $C_Ok
    } elseif ($live -lt $limit) {
        $d.sub = '{0}분 뒤 게임이 잠겨요' -f [math]::Ceiling(($limit - $live) / 60); $d.color = $C_Warn
    } else {
        $d.sub = '약속 시간 {0}분 지남' -f [math]::Floor(($live - $limit) / 60); $d.color = $C_Accent
    }
    Set-OverlayPosition
    $script:overlay.Invalidate()
    if (-not $script:overlay.Visible) { $script:overlay.Show() }
    [GtNative]::KeepOnTop($script:overlay.Handle)
    if ($script:popup -and -not $script:popup.IsDisposed) { [GtNative]::KeepOnTop($script:popup.Handle) }
}

# ---- toasts (top-center, click-through, never take focus, fade out)
# Used for the start greeting and the 10-minute reminders, so a running game is never interrupted.

function Show-Toast([string]$line1, [string]$line2, [string]$line3, [Drawing.Color]$color2, [Drawing.Color]$bar, [int]$seconds = 8) {
    if ($script:toast -and -not $script:toast.IsDisposed) { $script:toast.Close() }
    $f = New-Object GtOverlayForm
    $f.FormBorderStyle = 'None'; $f.ShowInTaskbar = $false; $f.TopMost = $true; $f.StartPosition = 'Manual'
    $f.BackColor = $C_Bg
    $font1 = New-Font 'Malgun Gothic' 14 'Bold'
    $font2 = New-Font 'Malgun Gothic' 12 'Bold'
    $font3 = New-Font 'Malgun Gothic' 10
    $w = [math]::Max((S 420), [math]::Max([math]::Max(
        [Windows.Forms.TextRenderer]::MeasureText($line1, $font1).Width,
        [Windows.Forms.TextRenderer]::MeasureText($line2, $font2).Width),
        [Windows.Forms.TextRenderer]::MeasureText($line3, $font3).Width) + (S 64))
    $f.ClientSize = New-Object Drawing.Size($w, (S 126))
    [GtNative]::RoundCorners($f, (S 22))
    $f.Tag = @{ l1 = $line1; l2 = $line2; l3 = $line3; f1 = $font1; f2 = $font2; f3 = $font3; c2 = $color2; bar = $bar }
    $f.Add_Paint({
        param($sender, $e)
        $g = $e.Graphics
        $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'
        $t = $sender.Tag
        $rect = New-Object Drawing.Rectangle(0, 0, (S 6), $sender.ClientSize.Height)
        $grad = New-Object Drawing.Drawing2D.LinearGradientBrush($rect, $t.bar, $C_Blue, [single]90)
        $g.FillRectangle($grad, $rect); $grad.Dispose()
        Draw-Text $g $t.l1 $t.f1 $C_Text (S 28) (S 18)
        Draw-Text $g $t.l2 $t.f2 $t.c2 (S 30) (S 54)
        Draw-Text $g $t.l3 $t.f3 $C_Muted (S 30) (S 88)
    })
    $wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $f.Location = New-Object Drawing.Point(($wa.Left + [int](($wa.Width - $w) / 2)), ($wa.Top + (S 40)))
    $f.Opacity = 0.95
    $script:toast = $f
    $f.Show()
    [GtNative]::KeepOnTop($f.Handle)

    $timer = New-Object Windows.Forms.Timer
    $timer.Interval = 50
    $timer.Tag = @{ form = $f; ticks = 0; visibleTicks = $seconds * 20 }
    $timer.Add_Tick({
        $s = $this.Tag; $s.ticks++
        $tf = $s.form
        if ($tf.IsDisposed) { $this.Stop(); $this.Dispose(); return }
        [GtNative]::KeepOnTop($tf.Handle)
        if ($s.ticks -gt $s.visibleTicks) {          # visible for $seconds, then fade out
            $tf.Opacity = [math]::Max([double]0, [double]($tf.Opacity - 0.06))
            if ($tf.Opacity -le 0.01) { $tf.Close(); $this.Stop(); $this.Dispose() }
        }
    })
    $timer.Start()
}

function Show-Greeting([string]$gameName) {
    $list = @(Get-Setting $script:cfg 'messages.greetings' $Msg.greetings)
    $played = Get-LiveSeconds
    $line1 = Expand-Template $list[(Get-Date).DayOfYear % $list.Count] $played (Get-Limit)
    $left = [math]::Max(0, [math]::Ceiling(((Get-Limit) - $played) / 60))
    $line2 = '오늘 게임한 시간 {0}   ·   남은 시간 {1}' -f (Format-DurationKo $played), (Format-DurationKo ($left * 60))
    $line3 = '{0} 시작!  (오늘 한도 {1})' -f $gameName, (Format-DurationKo (Get-Limit))
    $c2 = if ($played -ge (Get-WarnAt)) { $C_Warn } else { $C_Ok }
    Show-Toast $line1 $line2 $line3 $c2 $C_Ok 8
    Write-Log "Greeting shown ($gameName)."
}

# Every 10 minutes from 30 minutes before the limit (1:30, 1:40, 1:50), and on past it
# (2:00, 2:10, ...): the game is never closed mid-play, the child is asked to stop on their own.
function Show-Reminder([double]$seconds) {
    $limit = Get-Limit
    $kind = if ($seconds -lt $limit) { 'warn' } elseif ($seconds -lt $limit + 60) { 'timeUp' } else { 'over' }
    $line1 = Expand-Template (Get-Text "${kind}Title") $seconds $limit
    $line2 = Expand-Template (Get-Text "${kind}Message") $seconds $limit
    $line3 = Expand-Template (Get-Text "${kind}Hint") $seconds $limit
    $c2 = if ($limit - $seconds -le 10 * 60) { $C_Accent } else { $C_Warn }
    $bar = if ($kind -eq 'warn') { $C_Warn } else { $C_Accent }
    Show-Toast $line1 $line2 $line3 $c2 $bar 12
    Write-Log "Reminder at $(Format-Duration $seconds) (limit $(Format-Duration $limit))."
}

# ---- "ask dad for more time" controls, shared by the lock screen and the early-extension prompt.
# Adds: reason box + "send to dad" button, then code box + button. $OnGranted runs (with the form)
# after a correct code has been accepted and the time granted. Returns @{ y; dividerY }.

function Add-ExtendControls($f, [int]$X, [int]$y, [int]$CW, [int]$W, [string]$codeLabel, [string]$codeButton, [scriptblock]$OnGranted) {
    $extraMin = [int]($script:unlockSec / 60)

    # --- reason -> email to dad (with a fresh 6-digit code)
    $reasonPanel = New-DarkTextBox $X $y $CW (S 92) $true
    $f.Controls.Add($reasonPanel)
    $y += (S 92) + (S 12)
    $reasonStatus = New-Label '' (New-Font 'Malgun Gothic' 10) $C_Muted $X $y ($CW - (S 200)) (S 42)
    if (Test-UnlockCodeIssued) { $reasonStatus.Text = '오늘 아빠한테 이미 보낸 번호가 있으면 아래에 넣어도 돼.' }
    $f.Controls.Add($reasonStatus)
    $sendBtn = New-FlatButton '아빠한테 메일 보내기' ([Drawing.Color]::FromArgb(70, 110, 230)) ([Drawing.Color]::FromArgb(95, 135, 245)) ($W - $X - (S 190)) $y (S 190) (S 42)
    $sendBtn.Tag = @{ box = $reasonPanel.Tag; status = $reasonStatus }
    $sendBtn.Add_Click({
        $t = $this.Tag
        $text = $t.box.Text.Trim()
        if ($text.Length -lt 5) { $t.status.ForeColor = $C_Warn; $t.status.Text = '이유를 조금만 더 자세히 적어 줘.'; return }
        $this.Enabled = $false
        $t.status.ForeColor = $C_Muted; $t.status.Text = '보내는 중...'
        [Windows.Forms.Application]::DoEvents()
        $mailed = Submit-Reason $text
        $t.status.ForeColor = if ($mailed) { $C_Ok } else { $C_Warn }
        $t.status.Text = if ($mailed) { '아빠한테 보냈어! 아빠가 번호를 알려 주면 아래에 넣어 줘.' } else { '메일을 못 보냈어. 아빠한테 직접 말씀드려 줘.' }
        $t.box.ReadOnly = $true
    })
    $f.Controls.Add($sendBtn)
    $y += (S 42) + (S 18)
    $dividerY = $y
    $y += S 18

    # --- enter the code
    $f.Controls.Add((New-Label $codeLabel (New-Font 'Malgun Gothic' 10.5 'Bold') $C_Muted $X ($y + (S 8)) (S 120) (S 26)))
    $codePanel = New-DarkTextBox ($X + (S 120)) $y (S 200) (S 40) $false
    $codePanel.Tag.MaxLength = 6
    $codePanel.Tag.Font = New-Font 'Consolas' 14 'Bold'
    $f.Controls.Add($codePanel)
    $codeStatus = New-Label ('아빠한테 받은 6자리 번호를 넣으면 {0}분 더 할 수 있어.' -f $extraMin) (New-Font 'Malgun Gothic' 9.5) ([Drawing.Color]::FromArgb(110, 110, 125)) ($X + (S 452)) $y ($CW - (S 452)) (S 44)
    $f.Controls.Add($codeStatus)
    $unlockBtn = New-FlatButton $codeButton ([Drawing.Color]::FromArgb(60, 60, 76)) ([Drawing.Color]::FromArgb(80, 80, 98)) ($X + (S 330)) ($y - 1) (S 110) (S 42)
    $unlockBtn.Tag = @{ box = $codePanel.Tag; status = $codeStatus; form = $f; fails = 0; granted = $OnGranted }
    $unlockBtn.Add_Click({
        $t = $this.Tag
        if (Test-UnlockCode $t.box.Text.Trim()) {
            Grant-Unlock
            & $t.granted $t.form
            return
        }
        $t.box.Text = ''
        $t.fails += 1
        $t.status.ForeColor = $C_Accent
        if ($t.fails -ge 5) {
            $this.Enabled = $false
            $t.status.Text = '번호가 여러 번 틀렸어. 1분 뒤에 다시 해 줘.'
            $tm = New-Object Windows.Forms.Timer; $tm.Interval = 60000; $tm.Tag = $this
            $tm.Add_Tick({ $this.Tag.Enabled = $true; $this.Tag.Tag.fails = 0; $this.Stop(); $this.Dispose() })
            $tm.Start()
        } else {
            $t.status.Text = if (Test-UnlockCodeIssued) { '번호가 맞지 않아. 다시 확인해 줘.' } else { '먼저 아빠한테 메일을 보내 줘.' }
        }
    })
    $codePanel.Tag.Tag = $unlockBtn
    $codePanel.Tag.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Enter') { $e.SuppressKeyPress = $true; $s.Tag.PerformClick() } })
    $f.Controls.Add($unlockBtn)
    $y += (S 44) + (S 20)
    @{ y = $y; dividerY = $dividerY }
}

# ---- early-extension prompt: a game starts with little time left (1:40+, or 2:40+ after an extension).
# Unlike the lock screen it can be closed, and the game keeps running.

function Show-ExtendPrompt([string]$gameName) {
    if ($script:popup -and -not $script:popup.IsDisposed) { $script:popup.Activate(); return }
    $W = S 720; $X = S 32; $CW = $W - 2 * $X
    $played = Get-LiveSeconds
    $limit = Get-Limit
    $title   = Expand-Template (Get-Text 'preTitle') $played $limit
    $message = Expand-Template (Get-Text 'preMessage') $played $limit
    $ask     = Expand-Template (Get-Text 'preAsk') $played $limit

    $f = New-Object GtPopupForm
    $f.Text = 'Gaming Time'; $f.FormBorderStyle = 'None'; $f.StartPosition = 'Manual'
    $f.BackColor = $C_Bg; $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.KeyPreview = $true

    $fontTitle = New-Font 'Malgun Gothic' 20 'Bold'
    $fontMsg   = New-Font 'Malgun Gothic' 11.5
    $fontAsk   = New-Font 'Malgun Gothic' 10 'Bold'
    $y = S 64
    $f.Controls.Add((New-Label $title $fontTitle $C_Text ($X - (S 3)) $y $CW (S 46)))
    $y += S 52
    $h = (Measure-TextHeight $message $fontMsg $CW) + (S 6)
    $f.Controls.Add((New-Label $message $fontMsg ([Drawing.Color]::FromArgb(210, 210, 222)) $X $y $CW $h))
    $y += $h + (S 16)
    $h = (Measure-TextHeight $ask $fontAsk $CW) + (S 4)
    $f.Controls.Add((New-Label $ask $fontAsk $C_Warn $X $y $CW $h))
    $y += $h + (S 8)

    $r = Add-ExtendControls $f $X $y $CW $W '연장 번호' '시간 받기' {
        param($form)
        Write-Log "Early extension granted at game start (limit now $(Format-Duration (Get-Limit)))."
        $form.Close()
        Show-Toast ('{0}분 받았어! 오늘은 {1}까지 할 수 있어.' -f [int]($script:unlockSec / 60), (Format-DurationKo (Get-Limit))) `
            ('지금까지 {0}   ·   남은 시간 {1}' -f (Format-DurationKo (Get-LiveSeconds)), (Format-DurationKo ((Get-Limit) - (Get-LiveSeconds)))) `
            '아빠한테 고맙다고 말씀드리자! 시간 약속도 꼭 지키기^^' $C_Ok $C_Ok 8
    }
    $y = $r.y

    $okBtn = New-FlatButton '괜찮아, 남은 시간만 할게' ([Drawing.Color]::FromArgb(40, 160, 120)) ([Drawing.Color]::FromArgb(55, 185, 140)) $X $y $CW (S 48)
    $okBtn.Font = New-Font 'Malgun Gothic' 12.5 'Bold'
    $okBtn.Add_Click({ Write-Log 'Child declined the early extension.'; $this.FindForm().Close() })
    $f.Controls.Add($okBtn)
    $y += (S 48) + (S 28)

    $f.ClientSize = New-Object Drawing.Size($W, $y)
    [GtNative]::RoundCorners($f, (S 28))
    $f.Tag = @{ dividerY = $r.dividerY; game = $gameName }
    $f.Add_Paint({
        param($sender, $e)
        $g = $e.Graphics
        $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'
        $w = $sender.ClientSize.Width
        $rect = New-Object Drawing.Rectangle(0, 0, $w, (S 6))
        $grad = New-Object Drawing.Drawing2D.LinearGradientBrush($rect, $C_Warn, $C_Blue, [single]0)
        $g.FillRectangle($grad, $rect); $grad.Dispose()
        $badge = New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(40, $C_Warn.R, $C_Warn.G, $C_Warn.B))
        $g.FillEllipse($badge, (S 32), (S 26), (S 30), (S 30)); $badge.Dispose()
        $dot = New-Object Drawing.SolidBrush($C_Warn)
        $g.FillEllipse($dot, (S 41), (S 35), (S 12), (S 12)); $dot.Dispose()
        Draw-Text $g ('GAMING TIME  ·  {0} 시작' -f $sender.Tag.game) (New-Font 'Malgun Gothic' 9 'Bold') $C_Muted (S 72) (S 31)
        $pen = New-Object Drawing.Pen([Drawing.Color]::FromArgb(48, 48, 60), 1)
        $g.DrawLine($pen, (S 32), $sender.Tag.dividerY, $w - (S 32), $sender.Tag.dividerY); $pen.Dispose()
    })
    $f.Add_MouseDown({ param($s, $e) if ($e.Button -eq 'Left') { [GtNative]::BeginDrag($s) } })
    $f.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Escape') { $s.Close() } })
    $f.Add_FormClosed({ param($s, $e) if ($script:popup -eq $s) { $script:popup = $null } })

    $wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $f.Location = New-Object Drawing.Point(($wa.Left + [int](($wa.Width - $W) / 2)), ($wa.Top + [int](($wa.Height - $y) / 2)))
    $script:popup = $f
    $f.Show()
    $f.Activate()
    [GtNative]::KeepOnTop($f.Handle)
    Write-Log "Early-extension prompt shown ($gameName, today $(Format-Duration $played), limit $(Format-Duration $limit))."
}

# ---- lock screen (fixed in the center, cannot be moved or closed)

function Show-LockScreen {
    $W = S 720; $X = S 32; $CW = $W - 2 * $X
    $played = Get-LiveSeconds
    $limit = Get-Limit
    $level = if ($script:unlocks -ge 1) { 2 } else { 1 }
    $title   = Expand-Template (Get-Text "lock${level}Title") $played $limit
    $message = Expand-Template (Get-Text "lock${level}Message") $played $limit
    $ask     = Expand-Template (Get-Text "lock${level}Ask") $played $limit

    $f = New-Object GtPopupForm
    $f.Text            = 'Gaming Time'
    $f.FormBorderStyle = 'None'
    $f.StartPosition   = 'Manual'
    $f.BackColor       = $C_Bg
    $f.TopMost         = $true
    $f.ShowInTaskbar   = $true
    $f.KeyPreview      = $true
    $f.MinimizeBox     = $false
    $f.MaximizeBox     = $false

    $fontTitle = New-Font 'Malgun Gothic' 21 'Bold'
    $fontMsg   = New-Font 'Malgun Gothic' 11.5
    $fontAsk   = New-Font 'Malgun Gothic' 10 'Bold'

    $y = S 64
    $f.Controls.Add((New-Label $title $fontTitle $C_Text ($X - (S 3)) $y $CW (S 48)))
    $y += S 54
    $h = (Measure-TextHeight $message $fontMsg $CW) + (S 6)
    $f.Controls.Add((New-Label $message $fontMsg ([Drawing.Color]::FromArgb(210, 210, 222)) $X $y $CW $h))
    $y += $h + (S 18)
    $h = (Measure-TextHeight $ask $fontAsk $CW) + (S 4)
    $f.Controls.Add((New-Label $ask $fontAsk $C_Warn $X $y $CW $h))
    $y += $h + (S 8)

    $r = Add-ExtendControls $f $X $y $CW $W '잠금 해제 번호' '잠금 해제' {
        param($form)
        $script:lockAllowClose = $true
        $form.Close()
    }
    $y = $r.y
    $dividerY = $r.dividerY
    # --- primary action
    $okBtn = New-FlatButton '알겠어, 오늘은 그만할게!' ([Drawing.Color]::FromArgb(40, 160, 120)) ([Drawing.Color]::FromArgb(55, 185, 140)) $X $y $CW (S 48)
    $okBtn.Font = New-Font 'Malgun Gothic' 12.5 'Bold'
    $okBtn.Add_Click({ Write-Log 'Child accepted the lock.'; $script:lockAllowClose = $true; $this.FindForm().Close() })
    $f.Controls.Add($okBtn)
    $y += (S 48) + (S 28)

    $f.ClientSize = New-Object Drawing.Size($W, $y)
    [GtNative]::RoundCorners($f, (S 28))
    $f.Tag = @{ dividerY = $dividerY; level = $level }

    $f.Add_Paint({
        param($sender, $e)
        $g = $e.Graphics
        $g.SmoothingMode = 'AntiAlias'
        $g.TextRenderingHint = 'AntiAliasGridFit'
        $w = $sender.ClientSize.Width
        $c1 = if ($sender.Tag.level -ge 2) { $C_Accent } else { $C_Ok }
        $rect = New-Object Drawing.Rectangle(0, 0, $w, (S 6))
        $grad = New-Object Drawing.Drawing2D.LinearGradientBrush($rect, $c1, $C_Blue, [single]0)
        $g.FillRectangle($grad, $rect); $grad.Dispose()
        $badge = New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(40, $c1.R, $c1.G, $c1.B))
        $g.FillEllipse($badge, (S 32), (S 26), (S 30), (S 30)); $badge.Dispose()
        $dot = New-Object Drawing.SolidBrush($c1)
        $g.FillEllipse($dot, (S 41), (S 35), (S 12), (S 12)); $dot.Dispose()
        Draw-Text $g 'GAMING TIME  ·  오늘의 게임 끝' (New-Font 'Malgun Gothic' 9 'Bold') $C_Muted (S 72) (S 31)
        $pen = New-Object Drawing.Pen([Drawing.Color]::FromArgb(48, 48, 60), 1)
        $g.DrawLine($pen, (S 32), $sender.Tag.dividerY, $w - (S 32), $sender.Tag.dividerY); $pen.Dispose()
    })

    # Only the buttons may close it. Alt+F4 / Esc / taskbar / Task Manager "close" are refused,
    # and if the window disappears any other way it comes right back.
    $script:lockAllowClose = $false
    $f.Add_FormClosing({
        param($s, $e)
        if ($script:lockAllowClose) { return }
        if ($e.CloseReason -in 'WindowsShutDown', 'ApplicationExitCall') { return }
        $e.Cancel = $true
    })
    $f.Add_FormClosed({
        param($s, $e)
        $script:lockForm = $null
        if (-not $script:lockAllowClose -and $e.CloseReason -notin 'WindowsShutDown', 'ApplicationExitCall') {
            Write-Log 'Lock screen closed unexpectedly; reopening.'
            $re = New-Object Windows.Forms.Timer; $re.Interval = 300
            $re.Add_Tick({ $this.Stop(); $this.Dispose(); Show-LockScreen })
            $re.Start()
        }
    })

    # Guard: keep it restored, top-most and exactly centered (no dragging, undoes Win+arrow etc.).
    $guard = New-Object Windows.Forms.Timer
    $guard.Interval = 300
    $guard.Tag = $f
    $guard.Add_Tick({
        $lf = $this.Tag
        if ($lf.IsDisposed) { $this.Stop(); $this.Dispose(); return }
        if ($lf.WindowState -ne 'Normal') { $lf.WindowState = 'Normal' }
        $wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
        $want = New-Object Drawing.Point(($wa.Left + [int](($wa.Width - $lf.Width) / 2)), ($wa.Top + [int](($wa.Height - $lf.Height) / 2)))
        if ($lf.Location -ne $want) { $lf.Location = $want }
        [GtNative]::KeepOnTop($lf.Handle)
    })

    $wa = [Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $f.Location = New-Object Drawing.Point(($wa.Left + [int](($wa.Width - $W) / 2)), ($wa.Top + [int](($wa.Height - $y) / 2)))
    $script:lockForm = $f
    $f.Show()
    $f.Activate()
    [GtNative]::KeepOnTop($f.Handle)
    $guard.Start()
}

# ---------------------------------------------------------------- tracking

# ---- email setup screen (first run, or .\tracker.ps1 -Setup)

function Set-Prop($obj, [string]$name, $value) {
    if ($obj.PSObject.Properties.Name -contains $name) { $obj.$name = $value }
    else { $obj | Add-Member -NotePropertyName $name -NotePropertyValue $value }
}

# config.json if present, else config.example.json, else built-in defaults.
function Read-BaseConfig {
    foreach ($p in $ConfigPath, (Join-Path $Root 'config.example.json')) {
        if (Test-Path $p) { try { return Get-Content $p -Raw -Encoding UTF8 | ConvertFrom-Json } catch { } }
    }
    [pscustomobject]@{
        lock  = [pscustomobject]@{ enabled = $true; childName = ''; dadEmail = '' }
        smtp  = [pscustomobject]@{ host = 'smtp.gmail.com'; port = 587; useSsl = $true; username = '' }
        email = [pscustomobject]@{ from = ''; to = @() }
    }
}

# Builds the config from the form values (does not save).
function New-ConfigFromSetup($base, $v) {
    $c = $base | ConvertTo-Json -Depth 10 | ConvertFrom-Json        # deep copy
    foreach ($sec in 'lock', 'smtp', 'email', 'report') {
        if (-not ($c.PSObject.Properties.Name -contains $sec)) { Set-Prop $c $sec ([pscustomobject]@{}) }
    }
    Set-Prop $c.lock 'childName' $v.child
    Set-Prop $c.lock 'dadEmail' $v.parent
    Set-Prop $c.smtp 'host' $v.host
    Set-Prop $c.smtp 'port' ([int]$v.port)
    if (-not ($c.smtp.PSObject.Properties.Name -contains 'useSsl')) { Set-Prop $c.smtp 'useSsl' $true }
    Set-Prop $c.smtp 'username' $v.sender
    Set-Prop $c.email 'from' $v.sender
    Set-Prop $c.email 'to' @($v.parent)
    Set-Prop $c.report 'childEmail' $v.childEmail
    $c
}

# Shows the setup dialog; returns $true when the user saved.
function Show-SetupDialog {
    $base = Read-BaseConfig
    $hasPassword = Test-Path $SecretPath
    $real = { param($a) if (Test-RealAddress ([string]$a)) { [string]$a } else { '' } }

    $W = S 560; $H = S 750; $x0 = S 32; $fw = $W - 2 * $x0
    $f = New-Object GtPopupForm
    $f.Text = 'Gaming Time 설정'; $f.FormBorderStyle = 'None'; $f.StartPosition = 'CenterScreen'
    $f.ClientSize = New-Object Drawing.Size($W, $H); $f.BackColor = $C_Bg
    $f.TopMost = $true; $f.ShowInTaskbar = $true; $f.KeyPreview = $true
    [GtNative]::RoundCorners($f, (S 24))
    $f.Add_Paint({
        param($sender, $e)
        $g = $e.Graphics; $g.SmoothingMode = 'AntiAlias'; $g.TextRenderingHint = 'AntiAliasGridFit'
        $rect = New-Object Drawing.Rectangle(0, 0, $sender.ClientSize.Width, (S 6))
        $grad = New-Object Drawing.Drawing2D.LinearGradientBrush($rect, $C_Blue, $C_Ok, [single]0)
        $g.FillRectangle($grad, $rect); $grad.Dispose()
        $badge = New-Object Drawing.SolidBrush([Drawing.Color]::FromArgb(40, 90, 160, 255))
        $g.FillEllipse($badge, (S 32), (S 30), (S 30), (S 30)); $badge.Dispose()
        $dot = New-Object Drawing.SolidBrush($C_Blue)
        $g.FillEllipse($dot, (S 41), (S 39), (S 12), (S 12)); $dot.Dispose()
        Draw-Text $g 'GAMING TIME  ·  설정' (New-Font 'Malgun Gothic' 9 'Bold') $C_Muted (S 72) (S 35)
        Draw-Text $g '이메일 설정' (New-Font 'Malgun Gothic' 22 'Bold') $C_Text (S 28) (S 64)
    })
    $f.Add_MouseDown({ param($s, $e) if ($e.Button -eq 'Left') { [GtNative]::BeginDrag($s) } })

    $f.Controls.Add((New-Label ('잠금 해제 요청, 시간 도달 알림, 매일 게임 일기를 메일로 보내요. ' +
        'Gmail 계정의 앱 비밀번호가 필요해요.') (New-Font 'Malgun Gothic' 10) $C_Muted $x0 (S 110) $fw (S 44)))

    $labelFont = New-Font 'Malgun Gothic' 9.5 'Bold'
    $y = S 160
    $fields = @{}
    $add = {
        param($key, $label, $value, $width, $x, [bool]$password)
        $f.Controls.Add((New-Label $label $labelFont $C_Muted $x $y $width (S 22)))
        $box = New-DarkTextBox $x ($y + (S 24)) $width (S 40) $false
        $box.Tag.Text = $value
        if ($password) { $box.Tag.UseSystemPasswordChar = $true }
        $f.Controls.Add($box)
        $fields[$key] = $box.Tag
    }
    $childDefault = if (Test-Path $ConfigPath) { [string](Get-Setting $base 'lock.childName' '') } else { '' }
    & $add 'child'  '아이 이름'                               $childDefault $fw $x0 $false; $y += S 72
    & $add 'parent' '부모님 이메일  (연장 요청과 알림을 받아요)' (& $real @(Get-Setting $base 'lock.dadEmail' $base.email.to)[0]) $fw $x0 $false; $y += S 72
    & $add 'childEmail' '아이 이메일  (게임 일기, 비우면 부모님께 보내요)' (& $real (Get-Setting $base 'report.childEmail' '')) $fw $x0 $false; $y += S 72
    & $add 'sender' '보내는 Gmail 주소'                       (& $real (Get-Setting $base 'smtp.username' '')) $fw $x0 $false; $y += S 72
    $pwLabel = if ($hasPassword) { 'Gmail 앱 비밀번호  (저장되어 있어요. 바꿀 때만 입력)' } else { 'Gmail 앱 비밀번호  (16자리)' }
    & $add 'password' $pwLabel '' $fw $x0 $true
    $link = New-Object Windows.Forms.LinkLabel
    $link.Text = '앱 비밀번호 만들기 ↗'; $link.Font = New-Font 'Malgun Gothic' 9
    $link.LinkColor = $C_Blue; $link.ActiveLinkColor = $C_Ok; $link.BackColor = [Drawing.Color]::Transparent
    $link.TextAlign = 'MiddleRight'
    $link.Location = New-Object Drawing.Point(($x0 + $fw - (S 200)), $y); $link.Size = New-Object Drawing.Size((S 200), (S 22))
    $link.Add_LinkClicked({ Start-Process 'https://myaccount.google.com/apppasswords' })
    $f.Controls.Add($link)
    $link.BringToFront()
    $y += S 72
    $hostW = $fw - (S 130)
    & $add 'host' 'SMTP 서버' ([string](Get-Setting $base 'smtp.host' 'smtp.gmail.com')) $hostW $x0 $false
    & $add 'port' '포트' ([string](Get-Setting $base 'smtp.port' 587)) (S 118) ($x0 + $hostW + (S 12)) $false
    $y += S 76

    $status = New-Label '' (New-Font 'Malgun Gothic' 9.5) $C_Muted $x0 $y $fw (S 60)
    $f.Controls.Add($status)
    $setStatus = { param($text, $color) $status.Text = $text; $status.ForeColor = $color; $status.Refresh() }

    # Reads and checks the form; returns $null (with a message) when something is missing.
    $collect = {
        $v = @{}
        foreach ($k in $fields.Keys) { $v[$k] = $fields[$k].Text.Trim() }
        $v.password = $v.password -replace '\s', ''
        if (-not $v.child) { & $setStatus '아이 이름을 적어 주세요.' $C_Accent; return $null }
        if (-not (Test-RealAddress $v.parent)) { & $setStatus '부모님 이메일 주소를 확인해 주세요.' $C_Accent; return $null }
        if ($v.childEmail -and -not (Test-RealAddress $v.childEmail)) { & $setStatus '아이 이메일 주소를 확인해 주세요. (없으면 비워 두세요)' $C_Accent; return $null }
        if (-not (Test-RealAddress $v.sender)) { & $setStatus '보내는 Gmail 주소를 확인해 주세요.' $C_Accent; return $null }
        if (-not $v.host -or $v.port -notmatch '^\d+$') { & $setStatus 'SMTP 서버와 포트를 확인해 주세요.' $C_Accent; return $null }
        if (-not $v.password -and -not $hasPassword) { & $setStatus 'Gmail 앱 비밀번호를 넣어 주세요.' $C_Accent; return $null }
        if ($v.password -and $v.host -like '*gmail*' -and $v.password.Length -ne 16) {
            & $setStatus ("앱 비밀번호는 16자리예요. (지금 {0}자리) 평소 Gmail 비밀번호가 아니라 '앱 비밀번호 만들기'에서 받은 번호를 넣어 주세요." -f $v.password.Length) $C_Accent
            return $null
        }
        $v
    }

    $bh = S 44; $by = $H - (S 32) - $bh
    $btnTest = New-FlatButton '테스트 메일 보내기' $C_Track ([Drawing.Color]::FromArgb(60, 60, 76)) $x0 $by (S 180) $bh
    $btnCancel = New-FlatButton '취소' $C_Track ([Drawing.Color]::FromArgb(60, 60, 76)) ($W - $x0 - (S 236)) $by (S 100) $bh
    $btnSave = New-FlatButton '저장' $C_Blue ([Drawing.Color]::FromArgb(120, 180, 255)) ($W - $x0 - (S 124)) $by (S 124) $bh
    $f.Controls.AddRange(@($btnTest, $btnCancel, $btnSave))
    $f.Tag = @{ saved = $false }

    $btnTest.Add_Click({
        $v = & $collect; if (-not $v) { return }
        & $setStatus "$($v.parent) 로 테스트 메일을 보내는 중..." $C_Muted
        $f.Cursor = [Windows.Forms.Cursors]::WaitCursor
        try {
            $script:smtpPasswordOverride = $v.password
            $cfg = New-ConfigFromSetup $base $v
            Send-Notification $cfg '[gaming-time] 테스트 메일' ("gaming-time 설정이 잘 되었어요.`r`n`r`n아이 이름: {0}`r`n보내는 주소: {1}`r`n컴퓨터: {2}" -f $v.child, $v.sender, $env:COMPUTERNAME) @($v.parent)
            & $setStatus "보냈어요! $($v.parent) 메일함을 확인해 주세요. 잘 왔으면 '저장'을 눌러 주세요." $C_Ok
        } catch {
            $msg = $_.Exception.Message; if ($_.Exception.InnerException) { $msg += ' ' + $_.Exception.InnerException.Message }
            & $setStatus "보내지 못했어요: $msg  (주소와 앱 비밀번호를 확인해 주세요)" $C_Accent
        } finally {
            $script:smtpPasswordOverride = $null
            $f.Cursor = [Windows.Forms.Cursors]::Default
        }
    })

    $btnSave.Add_Click({
        $v = & $collect; if (-not $v) { return }
        try {
            $cfg = New-ConfigFromSetup $base $v
            [IO.File]::WriteAllText($ConfigPath, ($cfg | ConvertTo-Json -Depth 10), (New-Object Text.UTF8Encoding $false))
            if ($v.password) { Save-SmtpPassword $v.password }
            Write-Log "Setup saved (sender $($v.sender), parent $($v.parent))."
            $f.Tag.saved = $true
            $f.Close()
        } catch {
            & $setStatus "저장하지 못했어요: $($_.Exception.Message)" $C_Accent
        }
    })

    $btnCancel.Add_Click({ $f.Close() })
    $f.Add_KeyDown({ param($s, $e) if ($e.KeyCode -eq 'Escape') { $s.Close() } })

    [void]$f.ShowDialog()
    $saved = $f.Tag.saved
    $f.Dispose()
    $saved
}

function Set-RunningGames([string[]]$games) {
    $prev = @($script:runningGames)
    foreach ($g in $games) { if ($prev -notcontains $g) { Write-Log "Started: $g" } }
    foreach ($g in $prev)  { if ($games -notcontains $g) { Write-Log "Stopped: $g" } }
    $script:runningGames = @($games)
    $script:running = $games.Count -gt 0
}

# Every 30 s: record history, rebuild today's totals, warn, notify, report.
function Invoke-Poll {
    $now = Get-Date
    $elapsed = [math]::Min(($now - $script:lastPoll).TotalSeconds, [double]($script:interval * 2))  # sleep gaps don't count
    $script:lastPoll = $now
    $games = Get-RunningGames
    Set-RunningGames $games
    Add-CheckRows $now $games $elapsed       # history first: survives a crash right after

    $today = $now.ToString('yyyy-MM-dd')
    $usage = Sync-DailyFromChecks $today
    $e = $usage[$today]
    if ($today -ne $script:todayKey) { $script:promptedAt = -1 }   # new day
    $script:todayKey     = $today
    $script:todaySeconds = $e.seconds
    $script:extraSeconds = $e.extraSeconds
    $script:unlocks      = $e.unlocks

    $limit = Get-Limit
    $dirty = $false
    # Reminder toasts every 10 min from 30 min before the limit (1:30, 1:40, 1:50, 2:00, 2:10, ...),
    # continuing past the limit while a game keeps running.
    if ($e.seconds -ge (Get-WarnAt)) {
        $slot = (Get-WarnAt) + [math]::Floor(($e.seconds - (Get-WarnAt)) / $script:remindEverySec) * $script:remindEverySec
        if ($slot -gt $e.lastReminder) {
            $e.lastReminder = $slot; $dirty = $true
            # Skip it while the early-extension prompt (shown at game start) is up or just covered this slot.
            $prompted = ($script:popup -and -not $script:popup.IsDisposed) -or $script:promptedAt -ge $slot
            if ($games.Count -gt 0 -and -not $prompted) { Show-Reminder $e.seconds }
        }
    }
    if ($e.seconds -ge $limit -and $e.notifiedLimit -lt $limit -and -not ($script:noticeRetryAt -and $now -lt $script:noticeRetryAt)) {
        try {
            Send-LimitNotice $e
            $e.notifiedLimit = $limit; $dirty = $true
            Write-Log "Limit notice sent to dad ($(Format-Duration $limit))."
        } catch {
            Write-Log "Limit notice failed: $($_.Exception.Message)"
            $script:noticeRetryAt = $now.AddMinutes(15)
        }
    }
    if ($dirty) { Save-Usage $usage }
    Invoke-ReportCheck
}

# Every 2 s: greet newly started games. A game that keeps running past the limit is never closed
# (reminders only); a game *started* after the limit is closed and needs dad's code to start again.
function Invoke-FastCheck {
    $now = Get-Date
    $games = Get-RunningGames
    # New = not running at the last check and not seen in the last minute (a game process that
    # briefly restarts, e.g. Roblox changing servers, still counts as the same session).
    $new = @($games | Where-Object {
        $script:runningGames -notcontains $_ -and -not ($script:lastSeen[$_] -and ($now - $script:lastSeen[$_]).TotalSeconds -lt 60) })
    foreach ($g in $games) { $script:lastSeen[$g] = $now }

    if ($script:lockEnabled -and $new.Count -gt 0 -and (Get-LiveSeconds) -ge (Get-Limit)) {
        $killed = Stop-Games $new
        foreach ($g in $new) { $script:lastSeen.Remove($g) }          # a relaunch is new again
        Write-Log ("Blocked start: closed {0} (today {1}, limit {2})." -f ($killed -join ','), (Format-Duration (Get-LiveSeconds)), (Format-Duration (Get-Limit)))
        Set-RunningGames @($games | Where-Object { $new -notcontains $_ })
        if (-not $script:lockForm -or $script:lockForm.IsDisposed) { Show-LockScreen } else { $script:lockForm.Activate() }
        return
    }
    Set-RunningGames $games
    foreach ($g in $new) {
        $last = $script:lastGreet[$g]
        if (-not $last -or ($now - $last).TotalMinutes -ge 1) {
            $script:lastGreet[$g] = $now
            $live = Get-LiveSeconds
            # Little time left (1:40+ / 2:40+): offer to get more time now instead of being cut off mid-game.
            if ($script:lockEnabled -and $live -ge (Get-Limit) - $script:preExtendSec) {
                $script:promptedAt = $live
                Show-ExtendPrompt $g
            } else {
                Show-Greeting $g
            }
        }
    }
}

function Initialize-State($cfg) {
    $script:cfg            = $cfg
    Initialize-Games $cfg
    $script:childName      = [string](Get-Setting $cfg 'lock.childName' '아이')
    $script:interval       = [int](Get-Setting $cfg 'pollSeconds' 30)
    $script:baseSec        = 3600 * [double](Get-Setting $cfg 'limits.baseHours' 2)
    $script:unlockSec      = 60 * [double](Get-Setting $cfg 'limits.extraMinutesPerUnlock' 60)
    $script:warnBeforeSec  = 60 * [double](Get-Setting $cfg 'limits.reminderStartMinutesBefore' 30)
    $script:remindEverySec = 60 * [double](Get-Setting $cfg 'limits.reminderEveryMinutes' 10)
    $script:preExtendSec   = 60 * [double](Get-Setting $cfg 'limits.earlyExtendMinutesBefore' 20)
    $script:promptedAt     = -1
    $script:lockEnabled    = [bool](Get-Setting $cfg 'lock.enabled' $true)
    $script:showAlways     = [bool](Get-Setting $cfg 'overlay.showAlways' $false)
    $script:reportEnabled  = [bool](Get-Setting $cfg 'report.enabled' $true)
    $script:reportTime     = [TimeSpan]::Parse([string](Get-Setting $cfg 'report.time' '21:30'))
    $script:lastPoll       = Get-Date
    $script:todayKey       = $script:lastPoll.ToString('yyyy-MM-dd')
    $script:popup          = $null
    $script:lockForm       = $null
    $script:toast          = $null
    $script:runningGames   = @()
    $script:running        = $false
    $script:lastGreet      = @{}
    $script:lastSeen       = @{}
    $usage = Sync-DailyFromChecks          # recover totals from check history (e.g. after a power loss)
    $e = if ($usage.ContainsKey($script:todayKey)) { $usage[$script:todayKey] } else { New-DayEntry }
    $script:todaySeconds   = $e.seconds
    $script:extraSeconds   = $e.extraSeconds
    $script:unlocks        = $e.unlocks
}

# ---------------------------------------------------------------- one-shot commands

if ($SetPassword) { Set-SmtpPassword; return }

if ($Setup) {
    Initialize-Gui
    if (Show-SetupDialog) { Write-Host "Saved -> $ConfigPath" } else { Write-Host 'Setup cancelled; nothing changed.' }
    return
}

if ($Status) {
    Initialize-State (Read-Config)
    $usage = Read-Usage
    $today = Get-Date -Format 'yyyy-MM-dd'
    Write-Host ("Games: {0}   Limit today: {1}   Running now: {2}" -f (($script:games | ForEach-Object name) -join ', '), (Format-Duration (Get-Limit)), ((Get-RunningGames) -join ', '))
    $usage.Keys | Sort-Object -Descending | Select-Object -First 14 | ForEach-Object {
        $e = $usage[$_]
        $per = ($e.games.Keys | Sort-Object | ForEach-Object { '{0} {1}' -f $_, (Format-Duration $e.games[$_]) }) -join ', '
        $flags = @()
        if ($e.unlocks) { $flags += "unlocks=$($e.unlocks)" }
        if ($e.reportSent) { $flags += 'report sent' }
        $mark = if ($_ -eq $today) { '<- today' } else { '' }
        Write-Host ("{0}  total {1,8}   {2}  {3} {4}" -f $_, (Format-Duration $e.seconds), $per, ($flags -join ' '), $mark)
    }
    return
}

if ($AddTime) {
    Initialize-State (Read-Config)
    $g = $script:games | Where-Object { $_.name -ieq $Game } | Select-Object -First 1
    if (-not $g) { throw "Unknown game '$Game'. Known: $(($script:games | ForEach-Object name) -join ', ')" }
    if ($Minutes -eq 0) { throw 'Give -Minutes (negative to subtract).' }
    Add-CheckRows (Get-Date) @($g.name) ($Minutes * 60) 'manual'
    Write-Log "Manual time: $($g.name) $Minutes min."
    $usage = Sync-DailyFromChecks (Get-Date -Format 'yyyy-MM-dd')
    $e = $usage[(Get-Date -Format 'yyyy-MM-dd')]
    Write-Host ("Recorded {0} min for {1}. Today: total {2}  ({3})" -f $Minutes, $g.name, (Format-Duration $e.seconds), (($e.games.Keys | ForEach-Object { "$_ $(Format-Duration $e.games[$_])" }) -join ', '))
    return
}

if ($SendStats) {
    Initialize-State (Read-Config)
    $d = if ($Date) { $Date } else { (Get-Date).AddDays(-1).ToString('yyyy-MM-dd') }
    Send-DadStats $d
    Write-Host "Stats for $d sent to: $((Get-DadEmail) -join ', ')"
    return
}

if ($TestEmail) {
    $cfg = Read-Config
    Send-Notification $cfg '[gaming-time] test email' "This is a test from gaming-time tracker on $env:COMPUTERNAME."
    Write-Host 'Test email sent.'
    return
}

if ($TestDadEmail) {
    Initialize-State (Read-Config)
    Send-DadRequest '(테스트) 친구랑 약속한 마지막 한 판만 하고 싶어요!' '123456' -Test
    Write-Host "Test unlock-request email sent to: $((Get-DadEmail) -join ', ')"
    return
}

if ($TestReport) {
    Initialize-State (Read-Config)
    $usage = Read-Usage
    $today = Get-Date -Format 'yyyy-MM-dd'
    if (-not $usage.ContainsKey($today)) { $usage[$today] = New-DayEntry }
    Send-DailyReport $today $usage -Test
    $to = [string](Get-Setting $script:cfg 'report.childEmail' '')
    Write-Host "Test daily report sent to: $(if ($to) { $to } else { (Get-DadEmail) -join ', ' })"
    return
}

if ($TestGreeting) {
    Initialize-State (Read-Config)
    Initialize-Gui
    Show-Greeting $(if ($Game) { $Game } else { $script:games[0].name })
    $stop = New-Object Windows.Forms.Timer; $stop.Interval = 10000
    $stop.Add_Tick({ [Windows.Forms.Application]::Exit() }); $stop.Start()
    [Windows.Forms.Application]::Run()
    return
}

if ($TestOverlay) {
    Initialize-State (Read-Config)
    Initialize-Gui
    $script:overlay = New-Overlay
    $script:running = $true
    $script:runningGames = @($script:games[0].name)
    $script:todaySeconds = if ($Minutes) { $Minutes * 60 + 5 } else { (Get-Limit) - 20 * 60 + 5 }   # default: 1:40 reminder
    Show-Reminder $script:todaySeconds
    $ui = New-Object Windows.Forms.Timer; $ui.Interval = 1000
    $ui.Add_Tick({ Update-Overlay }); $ui.Start()
    Update-Overlay
    $stop = New-Object Windows.Forms.Timer; $stop.Interval = 20000
    $stop.Add_Tick({ [Windows.Forms.Application]::Exit() }); $stop.Start()
    [Windows.Forms.Application]::Run()
    return
}

if ($TestPrompt) {
    Initialize-State (Read-Config)
    Initialize-Gui
    $script:unlocks = 0; $script:extraSeconds = 0
    $script:todaySeconds = (Get-Limit) - $script:preExtendSec + 120      # 1:42 at game start
    # Preview: the email to dad is sent for real, but a correct code grants nothing.
    function Grant-Unlock { Write-Log 'TestPrompt: code accepted (preview, nothing granted).' }
    Show-ExtendPrompt $(if ($Game) { $Game } else { $script:games[0].name })
    $script:popup.Add_FormClosed({ $t = New-Object Windows.Forms.Timer; $t.Interval = 9000; $t.Add_Tick({ [Windows.Forms.Application]::Exit() }); $t.Start() })
    [Windows.Forms.Application]::Run()
    return
}

if ($TestLock) {
    Initialize-State (Read-Config)
    Initialize-Gui
    if ($LockLevel -ge 2) { $script:unlocks = 1; $script:extraSeconds = $script:unlockSec }
    else { $script:unlocks = 0; $script:extraSeconds = 0 }
    $script:todaySeconds = (Get-Limit) + 60
    # Preview: the email to dad (with a real one-time code) is sent for real,
    # but unlocking only shows a message and grants nothing.
    function Grant-Unlock {
        Write-Log 'TestLock: unlock code accepted (preview, nothing granted).'
        [Windows.Forms.MessageBox]::Show('번호가 맞았어! (미리보기라 실제 시간은 늘어나지 않아)', 'Gaming Time') | Out-Null
    }
    Show-LockScreen
    $script:lockForm.Add_FormClosed({ if ($script:lockAllowClose) { [Windows.Forms.Application]::Exit() } })
    [Windows.Forms.Application]::Run()
    return
}

# ---------------------------------------------------------------- tracker (GUI message loop)

# Single instance guard (scheduled task + manual run must not double-count).
$mutex = New-Object System.Threading.Mutex($false, 'Global\gaming-time-tracker')
if (-not $mutex.WaitOne(0)) { Write-Log 'Another tracker instance is running; exiting.'; return }

try {
    # Ignore Ctrl+C / Ctrl+Break sent to the hidden console, which otherwise kills the
    # tracker silently (exit 0xC000013A). The scheduled task also restarts it every 5 min.
    try {
        Add-Type -Namespace GtCon -Name Native -MemberDefinition '[DllImport("kernel32.dll")] public static extern bool SetConsoleCtrlHandler(IntPtr h, bool add);'
        [void][GtCon.Native]::SetConsoleCtrlHandler([IntPtr]::Zero, $true)
    } catch { }
    Initialize-Gui
    # First run (or email never set up): ask once per start. Tracking works without email,
    # so a cancelled setup still runs, with config.example.json as the base settings.
    if (-not (Test-EmailConfigured)) {
        Write-Log 'Email not configured; showing setup screen.'
        if (-not (Show-SetupDialog)) { Write-Log 'Setup cancelled; running without email.' }
    }
    if (-not (Test-Path $ConfigPath)) { Copy-Item (Join-Path $Root 'config.example.json') $ConfigPath }
    Initialize-State (Read-Config)
    $script:overlay = New-Overlay
    Set-RunningGames (Get-RunningGames)
    Write-Log ("Tracker started. games={0} limit={1} remindFrom={2}m before, every {4}m, earlyExtend={5}m before poll={3}s" -f `
        (($script:games | ForEach-Object name) -join ','), (Format-Duration (Get-Limit)), ($script:warnBeforeSec / 60), $script:interval, ($script:remindEverySec / 60), ($script:preExtendSec / 60))

    $poll = New-Object Windows.Forms.Timer
    $poll.Interval = $script:interval * 1000
    $poll.Add_Tick({ try { Invoke-Poll } catch { Write-Log "Poll error: $($_.Exception.Message)" } })
    $poll.Start()

    $fast = New-Object Windows.Forms.Timer
    $fast.Interval = 1000 * [int](Get-Setting $script:cfg 'lock.checkSeconds' 2)
    $fast.Add_Tick({ try { Invoke-FastCheck } catch { Write-Log "Check error: $($_.Exception.Message)" } })
    $fast.Start()

    $ui = New-Object Windows.Forms.Timer
    $ui.Interval = 1000
    $ui.Add_Tick({ try { Update-Overlay } catch { Write-Log "Overlay error: $($_.Exception.Message)" } })
    $ui.Start()

    # Clean shutdown / logoff: record the partial interval since the last poll.
    [Microsoft.Win32.SystemEvents]::add_SessionEnding({
        try { Invoke-Poll; Write-Log 'Session ending; flushed.' } catch { }
    })

    Invoke-FastCheck            # lock immediately if a game is already running over the limit
    Invoke-ReportCheck          # send any report missed while the PC was off
    [Windows.Forms.Application]::Run()
} catch {
    Write-Log "Fatal: $($_.Exception.Message)"
    throw
} finally {
    $mutex.ReleaseMutex() | Out-Null
}
