# Started by the scheduled task "Office_Check_Server" at log-on, in the desktop session.
# Runs the office-vm-check server and appends its output to C:\office-check\logs\server.log.
$ErrorActionPreference = 'Continue'
$root = 'C:\office-check'
$log = Join-Path $root 'logs\server.log'
New-Item -ItemType Directory -Force -Path (Join-Path $root 'logs') | Out-Null
# Keep the log small: start a new one when it passes 5 MB.
if ((Test-Path $log) -and ((Get-Item $log).Length -gt 5MB)) { Move-Item $log "$log.old" -Force }
$env:PYTHONIOENCODING = 'utf-8'
$env:PYTHONUNBUFFERED = '1'
& (Join-Path $root 'venv\Scripts\python.exe') (Join-Path $root 'app\office_check_server.py') `
    --host 0.0.0.0 --port 8766 `
    --token-file (Join-Path $root 'token.txt') `
    --jobs (Join-Path $root 'jobs') *>> $log
