<#
  Registers a Task Scheduler task that starts tracker.ps1 hidden at every logon
  (and starts it right away). Run:  .\install.ps1        Remove:  .\install.ps1 -Uninstall
#>
param([switch]$Uninstall)

$ErrorActionPreference = 'Stop'
$TaskName = 'GamingTime-ValorantTracker'

if ($Uninstall) {
    Stop-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
    Write-Host "Removed scheduled task '$TaskName'."
    return
}

$script = Join-Path $PSScriptRoot 'tracker.ps1'
if (-not (Test-Path (Join-Path $PSScriptRoot 'config.json')) -or
    -not (Test-Path (Join-Path $PSScriptRoot 'data\smtp-password.txt'))) {
    # First install: open the email setup screen (names, addresses, Gmail app password).
    Write-Host 'Opening the email setup screen...'
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $script -Setup
    if (-not (Test-Path (Join-Path $PSScriptRoot 'config.json'))) {
        Copy-Item (Join-Path $PSScriptRoot 'config.example.json') (Join-Path $PSScriptRoot 'config.json')
        Write-Warning 'Email is not set up. Time limits still work; run .\tracker.ps1 -Setup later for email.'
    }
}

# Re-install: stop the running copy so the new script version is loaded.
Stop-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
# Wait for the old tracker to be gone; otherwise the new one sees its mutex and exits.
$old = @(Get-CimInstance Win32_Process -Filter "Name='powershell.exe'" |
    Where-Object { $_.CommandLine -like "*$script*" -and $_.CommandLine -notlike '*-Test*' -and $_.ProcessId -ne $PID })
foreach ($p in $old) { Stop-Process -Id $p.ProcessId -Force -ErrorAction SilentlyContinue }
foreach ($p in $old) { Wait-Process -Id $p.ProcessId -Timeout 10 -ErrorAction SilentlyContinue }

$action = New-ScheduledTaskAction -Execute 'powershell.exe' `
    -Argument "-NoProfile -NonInteractive -WindowStyle Hidden -ExecutionPolicy Bypass -File `"$script`""
$trigger = New-ScheduledTaskTrigger -AtLogOn -User $env:USERNAME
# Watchdog: every 5 minutes start it again if it is not running (IgnoreNew skips it when it is;
# the tracker's own mutex also prevents a second copy).
$watchdog = New-ScheduledTaskTrigger -Once -At (Get-Date).Date -RepetitionInterval (New-TimeSpan -Minutes 5)
$trigger = @($trigger, $watchdog)
$settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries `
    -ExecutionTimeLimit ([TimeSpan]::Zero) -RestartCount 3 -RestartInterval (New-TimeSpan -Minutes 1) `
    -MultipleInstances IgnoreNew

Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Settings $settings `
    -Description 'Tracks daily VALORANT play time and emails when it reaches the threshold.' -Force | Out-Null
Start-ScheduledTask -TaskName $TaskName
Write-Host "Installed and started '$TaskName'. Check with: .\tracker.ps1 -Status"
