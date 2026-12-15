<#
  Theo doi ket qua backup Veeam Agent -> Prometheus (qua windows_exporter textfile collector)

  Cai dat (PowerShell quyen Administrator, chay 1 lan tren moi may co Veeam Agent):
      irm <URL toi file nay> | iex
  hoac:
      powershell -ExecutionPolicy Bypass -File .\veeam-monitor.ps1

  Script se:
    1. Bat collector "textfile" trong windows_exporter (sao luu config.yaml truoc, loi thi tu khoi phuc)
    2. Chep phan thu thap vao C:\ProgramData\veeam-monitor\collect.ps1
    3. Tao Scheduled Task "Veeam Monitor" chay bang SYSTEM moi 15 phut
    4. Chay thu 1 lan va in ra ket qua

  Go bo:  Unregister-ScheduledTask "Veeam Monitor" -Confirm:$false;
          Remove-Item C:\ProgramData\veeam-monitor -Recurse;
          Remove-Item "C:\Program Files\windows_exporter\textfile_inputs\veeam.prom"
#>

$ErrorActionPreference = "Stop"
$ExporterDir = "C:\Program Files\windows_exporter"
$TextfileDir = Join-Path $ExporterDir "textfile_inputs"
$InstallDir  = "C:\ProgramData\veeam-monitor"
$TaskName    = "Veeam Monitor"

# ------------------------------------------------------------------------------------------
# Phan thu thap: doc Event Log "Veeam Agent" -> ghi veeam.prom
#   110 = job bat dau, 190 = job ket thuc (Success / Warning / Failed), 191 = loi, se chay lai
# ------------------------------------------------------------------------------------------
$Collector = @'
$ErrorActionPreference = "Stop"
$TextfileDir = "C:\Program Files\windows_exporter\textfile_inputs"
$Out = Join-Path $TextfileDir "veeam.prom"

function Esc([string]$s) {
    if (-not $s) { return "" }
    $s = ($s -replace '[\r\n\t]+', ' ').Trim()
    if ($s.Length -gt 180) { $s = $s.Substring(0, 180) + "..." }
    return ($s -replace '\\', '\\' -replace '"', '\"')
}
function Unix([datetime]$t) { return ([DateTimeOffset]$t).ToUnixTimeSeconds() }

# Moi loai chi so (family) phai nam lien nhau trong file -> gom theo ten roi moi ghi
$help = [ordered]@{
    "veeam_agent_job_last_result"                    = "Ket qua lan chay xong gan nhat: 0=Success 1=Warning 2=Failed"
    "veeam_agent_job_last_end_timestamp_seconds"     = "Thoi diem lan chay gan nhat ket thuc"
    "veeam_agent_job_last_success_timestamp_seconds" = "Thoi diem gan nhat backup thanh cong (Success hoac Warning)"
    "veeam_agent_job_last_info"                      = "Ket qua va chi tiet loi lan chay gan nhat"
    "veeam_agent_job_running"                        = "1 neu job dang chay"
    "veeam_agent_job_retries_24h"                    = "So lan loi phai chay lai trong 24 gio qua"
    "veeam_agent_collector_success"                  = "1 neu doc Event Log thanh cong"
    "veeam_agent_collector_last_run_timestamp_seconds" = "Lan cuoi script thu thap chay"
}
$samples = @{}
foreach ($k in $help.Keys) { $samples[$k] = New-Object System.Collections.Generic.List[string] }
function Add-Sample($name, $labels, $value) {
    $s = if ($labels) { "$name{$labels} $value" } else { "$name $value" }
    $samples[$name].Add($s)
}

$ok = 1
try {
    $events = Get-WinEvent -FilterHashtable @{ LogName = "Veeam Agent"; Id = 110, 190, 191; StartTime = (Get-Date).AddDays(-45) } -ErrorAction SilentlyContinue
    $jobs = @{}
    foreach ($e in ($events | Sort-Object TimeCreated)) {
        if ($e.Message -notmatch "'([^']+)'") { continue }
        $job = $Matches[1]
        if (-not $jobs.ContainsKey($job)) {
            $jobs[$job] = @{ Started = $null; End = $null; Result = $null; Success = $null; Detail = ""; Retries = 0 }
        }
        $j = $jobs[$job]
        switch ($e.Id) {
            110 { $j.Started = $e.TimeCreated }
            191 { if ($e.TimeCreated -gt (Get-Date).AddDays(-1)) { $j.Retries++ } }
            190 {
                $j.End = $e.TimeCreated
                $j.Result = if ($e.Message -match "finished with (\w+)") { $Matches[1] } else { "Unknown" }
                $j.Detail = if ($e.Message -match "(?s)Job details:\s*(.+)") { $Matches[1] } else { "" }
                if ($j.Result -in "Success", "Warning") { $j.Success = $e.TimeCreated }
            }
        }
    }
    $map = @{ "Success" = 0; "Warning" = 1; "Failed" = 2 }
    foreach ($job in $jobs.Keys) {
        $j = $jobs[$job]; $l = 'veeam_job="' + (Esc $job) + '"'   # khong dung nhan "job" (trung nhan cua Prometheus)
        if ($j.End) {
            $code = if ($map.ContainsKey($j.Result)) { $map[$j.Result] } else { 2 }
            Add-Sample "veeam_agent_job_last_result" $l $code
            Add-Sample "veeam_agent_job_last_end_timestamp_seconds" $l (Unix $j.End)
            Add-Sample "veeam_agent_job_last_info" "$l,result=`"$(Esc $j.Result)`",detail=`"$(Esc $j.Detail)`"" 1
        }
        if ($j.Success) { Add-Sample "veeam_agent_job_last_success_timestamp_seconds" $l (Unix $j.Success) }
        $running = [int]([bool]($j.Started -and (-not $j.End -or $j.Started -gt $j.End)))
        Add-Sample "veeam_agent_job_running" $l $running
        Add-Sample "veeam_agent_job_retries_24h" $l $j.Retries
    }
} catch { $ok = 0 }
Add-Sample "veeam_agent_collector_success" $null $ok
Add-Sample "veeam_agent_collector_last_run_timestamp_seconds" $null (Unix (Get-Date))

$lines = New-Object System.Collections.Generic.List[string]
foreach ($name in $help.Keys) {
    if ($samples[$name].Count -eq 0) { continue }
    $lines.Add("# HELP $name $($help[$name])")
    $lines.Add("# TYPE $name gauge")
    $lines.AddRange($samples[$name])
}

# Ghi file tam roi doi ten (windows_exporter khong doc phai file dang ghi do), UTF-8 khong BOM
$tmp = "$Out.tmp"
[IO.File]::WriteAllText($tmp, (($lines -join "`n") + "`n"), (New-Object Text.UTF8Encoding($false)))
Move-Item -Force $tmp $Out
'@

Write-Host "== Veeam Monitor: cai dat" -ForegroundColor Cyan

# 1. Bat textfile collector trong windows_exporter ------------------------------------------
$cfg = Join-Path $ExporterDir "config.yaml"
if (-not (Test-Path $cfg)) { throw "Khong thay $cfg - windows_exporter chua duoc cai bang MSI?" }
New-Item -ItemType Directory -Force $TextfileDir | Out-Null
# file co the RONG (MSI mac dinh); Get-Content -Raw tra ve $null (ke ca khi ep [string]) -> doi thanh ""
$orig = Get-Content $cfg -Raw
if ($null -eq $orig) { $orig = "" }
function Get-ExporterMetrics {
    try { return (Invoke-WebRequest -UseBasicParsing http://localhost:9182/metrics -TimeoutSec 15).Content } catch { return "" }
}
$metricsNow = Get-ExporterMetrics
if ($metricsNow -match 'collector="textfile"') {
    Write-Host "textfile collector: da bat san" -ForegroundColor Green
} else {
    Copy-Item $cfg "$cfg.bak-veeam" -Force
    $rx = [regex]'(?m)^(\s*enabled:\s*"?)([^"\r\n]+)'
    if ($rx.IsMatch($orig)) {
        # da co dong "enabled: cpu,logical_disk,..." -> them textfile vao cuoi
        $new = $rx.Replace($orig, [System.Text.RegularExpressions.MatchEvaluator]{ param($m) $m.Groups[1].Value + $m.Groups[2].Value.TrimEnd() + ",textfile" }, 1)
    } else {
        # file rong / khong co "enabled:" -> giu nguyen cac collector dang chay + them textfile
        $current = [regex]::Matches($metricsNow, 'windows_exporter_collector_success\{collector="([^"]+)"\}') | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique
        if (-not $current) { $current = "cpu", "logical_disk", "memory", "net", "os", "physical_disk", "service", "system" }
        # thu muc textfile mac dinh = <thu muc exe>\textfile_inputs (dung $TextfileDir) -> khong can khai bao
        $block = "collectors:`n  enabled: " + ((@($current) + "textfile") -join ",") + "`n"
        $new = $orig.TrimEnd() + $(if ($orig.Trim()) { "`n" } else { "" }) + $block
    }
    [IO.File]::WriteAllText($cfg, $new, (New-Object Text.UTF8Encoding($false)))
    Restart-Service windows_exporter
    Start-Sleep -Seconds 5
    $okSvc = (Get-Service windows_exporter).Status -eq "Running"
    $okTxt = (Get-ExporterMetrics) -match 'collector="textfile"'
    if (-not ($okSvc -and $okTxt)) {
        Copy-Item "$cfg.bak-veeam" $cfg -Force; Restart-Service windows_exporter
        throw "Bat textfile collector that bai - da khoi phuc config.yaml cu."
    }
    Write-Host "textfile collector: da bat (ban sao luu: config.yaml.bak-veeam)" -ForegroundColor Green
}

# 2. Chep script thu thap --------------------------------------------------------------------
New-Item -ItemType Directory -Force $InstallDir | Out-Null
$collectPath = Join-Path $InstallDir "collect.ps1"
[IO.File]::WriteAllText($collectPath, $Collector, (New-Object Text.UTF8Encoding($true)))

# 3. Scheduled Task chay bang SYSTEM moi 15 phut ---------------------------------------------
$action    = New-ScheduledTaskAction -Execute "powershell.exe" -Argument "-NoProfile -NonInteractive -ExecutionPolicy Bypass -File `"$collectPath`""
$trigger   = New-ScheduledTaskTrigger -Once -At (Get-Date).AddMinutes(1) -RepetitionInterval (New-TimeSpan -Minutes 15)
$principal = New-ScheduledTaskPrincipal -UserId "SYSTEM" -LogonType ServiceAccount -RunLevel Highest
$settings  = New-ScheduledTaskSettingsSet -ExecutionTimeLimit (New-TimeSpan -Minutes 5) -StartWhenAvailable -MultipleInstances IgnoreNew
Register-ScheduledTask -TaskName $TaskName -Action $action -Trigger $trigger -Principal $principal -Settings $settings -Force | Out-Null
Write-Host "Scheduled Task '$TaskName': chay moi 15 phut" -ForegroundColor Green

# 4. Chay thu --------------------------------------------------------------------------------
& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $collectPath
Write-Host ""
Write-Host "== Ket qua doc duoc:" -ForegroundColor Cyan
Get-Content (Join-Path $TextfileDir "veeam.prom") | Where-Object { $_ -notmatch "^#" }
Write-Host ""
Write-Host "Hoan tat." -ForegroundColor Green
