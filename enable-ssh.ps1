<#
  enable-ssh.ps1 - Bat OpenSSH Server tren Windows Server de may admin SSH vao bang key.
  - Chi cho dang nhap bang key (tat mat khau)
  - Chi mo cong 22 cho IP may admin ($AllowFrom)
  - Chay lai nhieu lan khong sao (idempotent)

  Cach chay (PowerShell quyen Administrator):
    irm https://script-vn.github.io/cmd/enable-ssh.ps1 | iex
  Go bo:
    & ([scriptblock]::Create((irm https://script-vn.github.io/cmd/enable-ssh.ps1))) -Uninstall
  Doi IP duoc phep:
    & ([scriptblock]::Create((irm https://script-vn.github.io/cmd/enable-ssh.ps1))) -AllowFrom 10.101.1.2,10.101.1.3
#>
param(
    [string[]]$AllowFrom = @('10.101.1.2'),
    [switch]$Uninstall
)

$ErrorActionPreference = 'Stop'
$PubKey   = 'ssh-ed25519 AAAAC3NzaC1lZDI1NTE5AAAAIGmSElwEIz088llggcpCWfY7crmsUum1wWa1qG4Ueu10 it-admin'
$KeyBody  = ($PubKey -split '\s+')[1]
function Test-OurKey($line) { (($line.Trim() -split '\s+') -contains $KeyBody) }
$RuleName = 'OpenSSH-Claude'
$SshDir   = Join-Path $env:ProgramData 'ssh'
$KeyFile  = Join-Path $SshDir 'administrators_authorized_keys'
$Config   = Join-Path $SshDir 'sshd_config'

function Write-Step($m) { Write-Host "[*] $m" -ForegroundColor Cyan }
function Write-Ok($m)   { Write-Host "[OK] $m" -ForegroundColor Green }

$isAdmin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
if (-not $isAdmin) { throw 'Hay chay PowerShell bang quyen Administrator.' }

# ---------------- Go bo ----------------
if ($Uninstall) {
    Write-Step 'Tat va vo hieu hoa sshd'
    if (Get-Service sshd -ErrorAction SilentlyContinue) {
        Stop-Service sshd -ErrorAction SilentlyContinue
        Set-Service sshd -StartupType Disabled
    }
    Write-Step 'Xoa firewall rule'
    Get-NetFirewallRule -Name $RuleName -ErrorAction SilentlyContinue | Remove-NetFirewallRule
    Write-Step 'Xoa key khoi administrators_authorized_keys'
    if (Test-Path $KeyFile) {
        $keep = @(Get-Content $KeyFile | Where-Object { $_.Trim() -and -not (Test-OurKey $_) })
        Set-Content -Path $KeyFile -Value $keep -Encoding ascii
    }
    Write-Ok 'Da go SSH. (OpenSSH van con cai nhung da tat.)'
    return
}

# ---------------- 1. Cai OpenSSH Server ----------------
Write-Step 'Kiem tra OpenSSH Server'
if (-not (Get-Service sshd -ErrorAction SilentlyContinue)) {
    $installed = $false
    try {
        Add-WindowsCapability -Online -Name 'OpenSSH.Server~~~~0.0.1.0' | Out-Null
        $installed = [bool](Get-Service sshd -ErrorAction SilentlyContinue)
    } catch { Write-Host "    Add-WindowsCapability loi: $($_.Exception.Message)" -ForegroundColor Yellow }

    if (-not $installed) {
        # Windows Server 2016 hoac may khong co Windows Update: cai ban Win32-OpenSSH tu GitHub
        Write-Step 'Cai Win32-OpenSSH tu GitHub (du phong)'
        [Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
        $rel = Invoke-RestMethod 'https://api.github.com/repos/PowerShell/Win32-OpenSSH/releases/latest' -UseBasicParsing
        $url = ($rel.assets | Where-Object { $_.name -eq 'OpenSSH-Win64.zip' }).browser_download_url
        if (-not $url) { throw 'Khong tim thay OpenSSH-Win64.zip' }
        $zip = Join-Path $env:TEMP 'OpenSSH-Win64.zip'
        Invoke-WebRequest $url -OutFile $zip -UseBasicParsing
        $dest = Join-Path $env:ProgramFiles 'OpenSSH'
        Expand-Archive $zip -DestinationPath $env:ProgramFiles -Force
        if (Test-Path (Join-Path $env:ProgramFiles 'OpenSSH-Win64')) {
            if (Test-Path $dest) { Remove-Item $dest -Recurse -Force }
            Rename-Item (Join-Path $env:ProgramFiles 'OpenSSH-Win64') 'OpenSSH'
        }
        & powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $dest 'install-sshd.ps1') | Out-Null
        Remove-Item $zip -Force -ErrorAction SilentlyContinue
        if (-not (Get-Service sshd -ErrorAction SilentlyContinue)) { throw 'Cai OpenSSH that bai.' }
    }
}
Set-Service sshd -StartupType Automatic
Start-Service sshd   # lan dau chay se tao sshd_config va host key
Write-Ok 'OpenSSH Server da cai va dang chay'

# ---------------- 2. Key cho Administrators ----------------
Write-Step 'Them key vao administrators_authorized_keys'
if (-not (Test-Path $KeyFile)) { New-Item -ItemType File -Path $KeyFile -Force | Out-Null }
$lines = @(Get-Content $KeyFile -ErrorAction SilentlyContinue | Where-Object { $_.Trim() })
if (-not ($lines | Where-Object { Test-OurKey $_ })) { $lines += $PubKey }
Set-Content -Path $KeyFile -Value $lines -Encoding ascii
& icacls $KeyFile /inheritance:r /grant '*S-1-5-32-544:F' /grant 'SYSTEM:F' | Out-Null
Write-Ok 'Key da co trong file, quyen file da dung (Administrators + SYSTEM)'

# ---------------- 3. sshd_config: chi dung key ----------------
Write-Step 'Tat dang nhap bang mat khau'
$cfg = @(Get-Content $Config)
# ChallengeResponseAuthentication = keyboard-interactive (tren Windows van hoi mat khau).
# Dung ten cu nay vi OpenSSH 8.1 cua Windows Server 2022 khong hieu KbdInteractiveAuthentication.
$set = [ordered]@{ 'PasswordAuthentication' = 'no'; 'PubkeyAuthentication' = 'yes'; 'ChallengeResponseAuthentication' = 'no' }
foreach ($k in $set.Keys) {
    $found = $false
    for ($i = 0; $i -lt $cfg.Count; $i++) {
        if ($cfg[$i] -match "^\s*#?\s*$k\s") { $cfg[$i] = "$k $($set[$k])"; $found = $true; break }
    }
    if (-not $found) {
        # chen truoc khoi Match dau tien (lenh sau Match chi ap dung cho Match do)
        $m = 0..($cfg.Count - 1) | Where-Object { $cfg[$_] -match '^\s*Match\s' } | Select-Object -First 1
        if ($null -ne $m -and $m -gt 0) { $cfg = $cfg[0..($m - 1)] + "$k $($set[$k])" + $cfg[$m..($cfg.Count - 1)] }
        else { $cfg += "$k $($set[$k])" }
    }
}
if (-not ($cfg -match '^\s*Match Group administrators')) {
    $cfg += 'Match Group administrators'
    $cfg += '       AuthorizedKeysFile __PROGRAMDATA__/ssh/administrators_authorized_keys'
}
Set-Content -Path $Config -Value $cfg -Encoding ascii
Restart-Service sshd
if ((Get-Service sshd).Status -ne 'Running') { throw 'sshd khong khoi dong lai duoc sau khi sua sshd_config - kiem tra Event Log OpenSSH.' }
Write-Ok 'sshd_config: chi cho dang nhap bang key (tat password + keyboard-interactive)'

# ---------------- 4. Firewall ----------------
Write-Step "Mo cong 22 chi cho: $($AllowFrom -join ', ')"
foreach ($n in 'OpenSSH-Server-In-TCP', 'sshd') {
    Get-NetFirewallRule -Name $n -ErrorAction SilentlyContinue | Remove-NetFirewallRule
}
Get-NetFirewallRule -Name $RuleName -ErrorAction SilentlyContinue | Remove-NetFirewallRule
New-NetFirewallRule -Name $RuleName -DisplayName 'OpenSSH (chi may admin)' -Direction Inbound -Protocol TCP `
    -LocalPort 22 -RemoteAddress $AllowFrom -Action Allow -Profile Any | Out-Null
Write-Ok 'Firewall rule OpenSSH-Claude da tao'

# ---------------- Ket qua ----------------
$ips = (Get-NetIPAddress -AddressFamily IPv4 | Where-Object { $_.IPAddress -notlike '127.*' -and $_.IPAddress -notlike '169.254.*' }).IPAddress -join ', '
$listen = [bool](Get-NetTCPConnection -LocalPort 22 -State Listen -ErrorAction SilentlyContinue)
Write-Host ''
Write-Host '================ HOAN TAT ================' -ForegroundColor Green
Write-Host "May      : $env:COMPUTERNAME"
Write-Host "IP       : $ips"
Write-Host "sshd     : $((Get-Service sshd).Status), dang nghe cong 22: $listen"
Write-Host "Cho phep : $($AllowFrom -join ', ')"
Write-Host "Dang nhap: ssh Administrator@<IP may nay>  (chi bang key)"
