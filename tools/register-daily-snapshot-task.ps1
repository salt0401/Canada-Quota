# register-daily-snapshot-task.ps1
#
# Arms the DAILY snapshot of the official TRQ files (tools\daily_snapshot.py),
# which feeds the run-out estimate prototype (runout.py).
#
# It is separate from the Monday publish on purpose:
#   - it never touches the workbook, never commits and never pushes;
#   - it writes only OUTSIDE this repository, to
#     C:\DataScienceProject\_data\canadaquota\snapshots\YYYY-MM-DD\, so the
#     Monday task's clean-working-tree guard cannot be tripped by it;
#   - its console output goes to logs\daily-snapshot.log, and logs/ is
#     git-ignored for the same reason.
#
#   powershell -ExecutionPolicy Bypass -File C:\DataScienceProject\CanadaQuota\tools\register-daily-snapshot-task.ps1
#
# ROLLBACK (stops new snapshots; saved files stay where they are):
#   Unregister-ScheduledTask -TaskName "MEPS Canada TRQ Daily Snapshot" -Confirm:$false
#
# WHY 18:30 LOCAL. The government files were seen updated at 10:21 and 15:00
# GMT on different days (2026-11). 18:30 catches a same-day update either way,
# and is clear of every other job on this box (as listed 2026-11-27, UTC):
# SteelNews 03:00, EU Quota 05:40, SteelNews send 06:00 local, health check
# 07:00, Alloy Surcharge 10:00 and 13:00 local, Canada weekly Mondays 12:00,
# MEPSR Backup 23:30 local. Each snapshot is dated by the file's own HTTP
# Last-Modified, so a late run does not mis-date the data.
#
# WHY NO UTC OFFSET IN THE TRIGGER. New-ScheduledTaskTrigger stamps the current
# offset into StartBoundary, so a trigger made in winter (+00:00) would run an
# hour late all summer. StartBoundary is rewritten without an offset, which
# Task Scheduler reads as local time in every season.
#
# Pure ASCII by design.

param(
    [string]$ProjectRoot = "C:\DataScienceProject\CanadaQuota",
    [string]$TaskName    = "MEPS Canada TRQ Daily Snapshot",
    [string]$At          = "18:30",
    [switch]$Force
)

$ErrorActionPreference = "Stop"

$python = Join-Path $ProjectRoot "venv\Scripts\python.exe"
$script = Join-Path $ProjectRoot "tools\daily_snapshot.py"
$logDir = Join-Path $ProjectRoot "logs"
$log    = Join-Path $logDir "daily-snapshot.log"

"== preflight =="
if ($ProjectRoot -match '\s') { throw "ProjectRoot contains a space; the cmd.exe action below assumes it does not." }
if (-not (Test-Path $script)) { throw "snapshot script not found: $script (pull the commit that adds it first)" }
if (-not (Test-Path $python)) { throw "venv interpreter missing: $python" }
if (-not (Test-Path $logDir)) { New-Item -ItemType Directory -Path $logDir | Out-Null }

$existing = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
if ($existing -and -not $Force) {
    throw "A task named '$TaskName' already exists. Inspect it, or re-run with -Force to replace it."
}

"  script     : $script"
"  log        : $log"
"  server loc : $((Get-Date).ToString('yyyy-MM-dd HH:mm:ss'))"

"== registering =="
# cmd.exe only to append stdout/stderr to the log; its exit code is python's.
# -B: no .pyc files written into the production folder.
$action = New-ScheduledTaskAction `
    -Execute "cmd.exe" `
    -Argument ("/c {0} -B {1} >> {2} 2>&1" -f $python, $script, $log) `
    -WorkingDirectory $ProjectRoot

$trigger = New-ScheduledTaskTrigger -Daily -At $At
$trigger.StartBoundary = (Get-Date $At).ToString("yyyy-MM-ddTHH:mm:ss")

# Same principal as the weekly task: SYSTEM, ServiceAccount logon, no stored password.
$principal = New-ScheduledTaskPrincipal -UserId "SYSTEM" -LogonType ServiceAccount -RunLevel Highest

# StartWhenAvailable: if the box was off or busy, run when it can, not skip the day.
# IgnoreNew: never two at once. A run takes a few seconds; 30 minutes is a ceiling.
# Restarts: a failed download (exit 1) is retried twice, 15 minutes apart.
$settings = New-ScheduledTaskSettingsSet `
    -StartWhenAvailable `
    -MultipleInstances IgnoreNew `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 30) `
    -RestartCount 2 `
    -RestartInterval (New-TimeSpan -Minutes 15)

if ($existing) { Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false }

Register-ScheduledTask `
    -TaskName $TaskName `
    -Action $action `
    -Trigger $trigger `
    -Principal $principal `
    -Settings $settings `
    -Description "Daily raw snapshot of the official Canada TRQ files for the run-out estimates. Never publishes. See C:\DataScienceProject\CanadaQuota\docs\SERVER_DEPLOYMENT.md" | Out-Null

"== registered =="
$t = Get-ScheduledTask -TaskName $TaskName
"  name    : $($t.TaskName)"
"  state   : $($t.State)"
"  runs as : $($t.Principal.UserId) ($($t.Principal.LogonType))"
"  trigger : $($t.Triggers[0].StartBoundary)  (no offset = local time)"
"  action  : $($t.Actions[0].Execute) $($t.Actions[0].Arguments)"
"Check the next run with: schtasks /query /tn `"$TaskName`" /v /fo list"
