# Ask Desk setup (safe to re-run). Reads config\desk.config.json, then creates:
#   (1) a scheduled task "<desk_name> index" that refreshes data\mirror every 15 minutes and at log-on (while you're logged on),
#   (2) a desktop shortcut "<shortcut_name>" that starts the desk and opens the chat page.
# Turn the refresh off:  Unregister-ScheduledTask -TaskName '<desk_name> index' -Confirm:$false
$base = Split-Path $PSScriptRoot -Parent
$cfg = Get-Content (Join-Path $base 'config\desk.config.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$name = if ($cfg.desk_name) { $cfg.desk_name } else { 'Ask Desk' }
$short = if ($cfg.shortcut_name) { $cfg.shortcut_name } else { $name }
$port = if ($cfg.port) { $cfg.port } else { 8765 }
$py = if ($cfg.python) { $cfg.python } else { (Get-Command python).Source }
$pyw = Join-Path (Split-Path $py -Parent) 'pythonw.exe'

$vbs = Join-Path $PSScriptRoot 'run-hidden.vbs'
$action = New-ScheduledTaskAction -Execute 'wscript.exe' -Argument "`"$vbs`"" -WorkingDirectory $base
$trigger = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 15)
$logon = New-ScheduledTaskTrigger -AtLogOn -User "$env:USERDOMAIN\$env:USERNAME"
$settings = New-ScheduledTaskSettingsSet -StartWhenAvailable -DontStopIfGoingOnBatteries -AllowStartIfOnBatteries -ExecutionTimeLimit (New-TimeSpan -Minutes 30) -MultipleInstances IgnoreNew
$principal = New-ScheduledTaskPrincipal -UserId "$env:USERDOMAIN\$env:USERNAME" -LogonType Interactive -RunLevel Limited
Register-ScheduledTask -TaskName "$name index" -Action $action -Trigger @($trigger, $logon) -Settings $settings -Principal $principal -Description "Keeps the $name text copy of the source folder up to date (read-only, no uploads)." -Force | Out-Null

$lnkPath = Join-Path ([Environment]::GetFolderPath('Desktop')) "$short.lnk"
$lnk = (New-Object -ComObject WScript.Shell).CreateShortcut($lnkPath)
$lnk.TargetPath = 'wscript.exe'
$lnk.Arguments = '"' + (Join-Path $PSScriptRoot 'start-desk.vbs') + "`" $port `"$pyw`""
$lnk.WorkingDirectory = $PSScriptRoot
$lnk.IconLocation = "$env:SystemRoot\System32\imageres.dll,76"
$lnk.Description = "Ask questions about the team's files (chat page; Claude or local model; read-only)"
$lnk.Save()
Get-ScheduledTask -TaskName "$name index" | Select-Object TaskName, State, @{n = 'NextRun'; e = { ($_ | Get-ScheduledTaskInfo).NextRunTime } }
"Shortcut: $lnkPath"
