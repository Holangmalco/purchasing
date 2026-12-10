param(
    [string]$Time = "09:15",
    [switch]$WeekdaysOnly,
    [switch]$Unregister
)

$TaskName = "Purchasing_Notion_Daily_Sync"

if ($Unregister) {
    Unregister-ScheduledTask -TaskName $TaskName -Confirm:$false -ErrorAction SilentlyContinue
    Write-Output "작업 스케줄러에서 '$TaskName' 제거 완료"
    exit 0
}

$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
$ScriptPath = Join-Path $PSScriptRoot "notion_sync.py"
$Pythonw = (Get-Command pythonw.exe -ErrorAction SilentlyContinue).Source
if (-not $Pythonw) {
    $PythonExe = (Get-Command python.exe -ErrorAction Stop).Source
    $Pythonw = Join-Path (Split-Path $PythonExe -Parent) "pythonw.exe"
    if (-not (Test-Path $Pythonw)) { $Pythonw = $PythonExe }
}

$Action = New-ScheduledTaskAction -Execute $Pythonw -Argument "`"$ScriptPath`"" -WorkingDirectory $RepoRoot

if ($WeekdaysOnly) {
    $Trigger = New-ScheduledTaskTrigger -Weekly -DaysOfWeek Monday,Tuesday,Wednesday,Thursday,Friday -At $Time
    $ScheduleDesc = "매주 평일(월~금) $Time (KST)"
} else {
    $Trigger = New-ScheduledTaskTrigger -Daily -At $Time
    $ScheduleDesc = "매일 $Time (KST)"
}

$Settings = New-ScheduledTaskSettingsSet `
    -StartWhenAvailable `
    -AllowStartIfOnBatteries `
    -DontStopIfGoingOnBatteries `
    -ExecutionTimeLimit (New-TimeSpan -Minutes 20)

Register-ScheduledTask `
    -TaskName $TaskName `
    -Action $Action `
    -Trigger $Trigger `
    -Settings $Settings `
    -Description "노션 구매 검수 총괄 DB(CSV+MD 비고)를 백그라운드로 구글 시트 DB에 동기화 ($ScheduleDesc)" `
    -Force | Out-Null

Write-Output "✅ 윈도우 작업 스케줄러 등록 완료: $TaskName ($ScheduleDesc / PC 꺼져있었으면 부팅 직후 자동 보충 실행)"
Write-Output "   실행기: $Pythonw"
Write-Output "   스크립트: $ScriptPath"
