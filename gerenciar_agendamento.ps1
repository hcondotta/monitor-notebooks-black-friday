param(
    [ValidateSet("status", "iniciar", "parar")]
    [string]$Acao = "status"
)

$TaskName = "MonitorBlackFridayNotebooks"
$ScriptDir = $PSScriptRoot
$PyExe = (Get-Command pythonw -ErrorAction SilentlyContinue).Source
if (-not $PyExe) { $PyExe = (Get-Command python).Source }
$ScriptPath = Join-Path $ScriptDir "monitor_precos.py"

switch ($Acao) {
    "status" {
        $t = Get-ScheduledTask -TaskName $TaskName -ErrorAction SilentlyContinue
        if (-not $t) {
            Write-Host "Tarefa '$TaskName' NAO esta agendada." -ForegroundColor Yellow
        } else {
            $info = Get-ScheduledTaskInfo -TaskName $TaskName
            Write-Host "Tarefa: $TaskName | Estado: $($t.State)" -ForegroundColor Green
            Write-Host "Ultima execucao: $($info.LastRunTime) (Resultado: $($info.LastTaskResult))"
            Write-Host "Proxima execucao: $($info.NextRunTime)"
        }
    }
    "iniciar" {
        $action = New-ScheduledTaskAction -Execute $PyExe -Argument "`"$ScriptPath`"" -WorkingDirectory $ScriptDir
        $now = Get-Date
        $nextHalf = $now.AddMinutes(30 - ($now.Minute % 30)).AddSeconds(-$now.Second)
        $trigger = New-ScheduledTaskTrigger -Once -At $nextHalf -RepetitionInterval (New-TimeSpan -Minutes 30) -RepetitionDuration (New-TimeSpan -Days 3)
        $settings = New-ScheduledTaskSettingsSet -AllowStartIfOnBatteries -DontStopIfGoingOnBatteries -StartWhenAvailable -ExecutionTimeLimit (New-TimeSpan -Minutes 10) -MultipleInstances IgnoreNew
        Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Settings $settings -Description "Atualiza precos de notebooks 8GB VRAM (QNC, Avell, BenchPromos) a cada 30 min para Black Friday." -Force | Out-Null
        Write-Host "Agendamento criado com sucesso! Proxima execucao: $nextHalf (a cada 30 min por 3 dias)." -ForegroundColor Green
    }
    "parar" {
        Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
        Write-Host "Tarefa '$TaskName' removida." -ForegroundColor Yellow
    }
}
