param($Bundle)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = [Text.Encoding]::UTF8

$install = Join-Path $env:LOCALAPPDATA 'PptxBenchEngineHost'
[void][IO.Directory]::CreateDirectory($install)
$identity = [Security.Principal.WindowsIdentity]::GetCurrent()
$user = $identity.Name
$urlAcl = "D:(A;;GX;;;$($identity.User.Value))"
$engines = @(
    @{ Name = 'powerpoint'; Task = 'PptxBench-EngineHost-PowerPoint'; Architecture = 'System32'; Port = [int]$Bundle.powerpointPort },
    @{ Name = 'wps'; Task = 'PptxBench-EngineHost-WPS'; Architecture = 'SysWOW64'; Port = [int]$Bundle.wpsPort }
)
if ($engines[0].Port -eq $engines[1].Port) { throw 'Engine ports must be distinct.' }

foreach ($engine in $engines) {
    $engine.Stop = Join-Path $install ($engine.Name + '.stop')
    $task = Get-ScheduledTask -TaskName $engine.Task -ErrorAction SilentlyContinue
    if ($null -ne $task -and $task.State -eq 'Running') {
        [IO.File]::WriteAllText($engine.Stop, '')
        $deadline = [DateTime]::UtcNow.AddSeconds(45)
        do {
            Start-Sleep -Milliseconds 250
            $task = Get-ScheduledTask -TaskName $engine.Task
        } while ($task.State -eq 'Running' -and [DateTime]::UtcNow -lt $deadline)
        if ($task.State -eq 'Running') {
            throw "The previous $($engine.Name) daemon did not exit. Check the current desktop session before redeploying."
        }
    }
    Remove-Item -LiteralPath $engine.Stop -Force -ErrorAction SilentlyContinue
}

foreach ($engine in $engines) {
    # An interactive task uses the user's limited token even when deploying over an administrative SSH session.
    $prefix = "http://127.0.0.1:$($engine.Port)/"
    $existing = (& netsh.exe http show urlacl "url=$prefix" | Out-String)
    if (-not $existing.Contains($urlAcl)) {
        $result = (& netsh.exe http add urlacl "url=$prefix" "sddl=$urlAcl" | Out-String)
        if ($LASTEXITCODE -ne 0) { throw "Could not reserve the $($engine.Name) loopback URL. $result" }
    }
}

foreach ($asset in $Bundle.assets.PSObject.Properties) {
    $file = Join-Path $install $asset.Name
    [IO.File]::WriteAllBytes($file, [Convert]::FromBase64String($asset.Value))
}
$daemon = Join-Path $install 'daemon.ps1'
$principal = New-ScheduledTaskPrincipal -UserId $user -LogonType Interactive
$trigger = New-ScheduledTaskTrigger -AtLogOn -User $user
$settings = New-ScheduledTaskSettingsSet -MultipleInstances IgnoreNew -ExecutionTimeLimit ([TimeSpan]::Zero) -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries
foreach ($engine in $engines) {
    $command = Join-Path $env:WINDIR ($engine.Architecture + '\WindowsPowerShell\v1.0\powershell.exe')
    $argument = '-NoLogo -NoProfile -NonInteractive -WindowStyle Hidden -STA -ExecutionPolicy Bypass -File "{0}" -Engine {1} -Port {2} -StopFile "{3}"' -f $daemon, $engine.Name, $engine.Port, $engine.Stop
    $action = New-ScheduledTaskAction -Execute $command -Argument $argument -WorkingDirectory $install
    $null = Register-ScheduledTask -TaskName $engine.Task -Action $action -Principal $principal -Trigger $trigger -Settings $settings -Force
    Start-ScheduledTask -TaskName $engine.Task
}
foreach ($engine in $engines) {
    $ready = $false
    $clock = [Diagnostics.Stopwatch]::StartNew()
    do {
        try {
            $result = Invoke-RestMethod -UseBasicParsing -Uri "http://127.0.0.1:$($engine.Port)/health" -TimeoutSec 2
            $architecture = if ($engine.Name -eq 'powerpoint') { 'x64' } else { 'x86' }
            $ready = $result.engine -ceq $engine.Name -and $result.architecture -ceq $architecture -and $result.sessionId -gt 0
        } catch { Start-Sleep -Milliseconds 250 }
    } while (-not $ready -and $clock.Elapsed.TotalSeconds -lt 20)
    if (-not $ready) {
        $taskInfo = Get-ScheduledTaskInfo -TaskName $engine.Task
        $log = Join-Path ([IO.Path]::GetTempPath()) ("pptxbench-engine-host-" + $engine.Name + ".log")
        $startupError = if (Test-Path -LiteralPath $log) { [IO.File]::ReadAllText($log) }
        throw "The $($engine.Name) daemon did not start in the interactive session. Task exit code: $($taskInfo.LastTaskResult). $startupError"
    }
}
[Console]::WriteLine((@{ engines = @('powerpoint', 'wps') } | ConvertTo-Json -Compress))
