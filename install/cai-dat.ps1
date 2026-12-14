# Cai add-in "TPM Tender MEP" cho Excel tren Windows (khong can Node/Python).
# Chay:  irm https://phuon140100.github.io/tpm-tender-mep/install/cai-dat.ps1 | iex
#
# Cach cai: "Shared Folder catalog" -> chi can bam Add 1 lan, sau do nut "Khung & Gia" LUON nam san tren tab Home
# moi lan mo Excel (khac "Developer Add-ins" phai chon lai moi lan mo).
# Buoc tao thu muc chia se can quyen Administrator 1 lan (hop UAC). Thu muc chia se CHI tai khoan Windows cua ban doc duoc.
# Neu khong cap quyen Administrator: van cai kieu Developer Add-ins (phai chon lai moi lan mo Excel).
# Go luon ban cu (localhost) cung luc:  $env:TPM_GO_BAN_CU=1; irm .../cai-dat.ps1 | iex
$GoBanCu = ($env:TPM_GO_BAN_CU -eq '1')
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$base  = 'https://phuon140100.github.io/tpm-tender-mep'
$dir   = Join-Path $env:LOCALAPPDATA 'TPM-Tender-MEP'
$cat   = Join-Path $dir 'catalog'                       # thu muc chia se: CHI chua manifest.xml
$man   = Join-Path $cat 'manifest.xml'
$share = 'TPMAddin'
$catId = '{3f6a2c1e-9b4d-4e7a-8c21-5d0f7b9e4a63}'
$wef   = 'HKCU:\Software\Microsoft\Office\16.0\WEF'
$user  = "$env:USERDOMAIN\$env:USERNAME"

New-Item -ItemType Directory -Force -Path $cat | Out-Null
Write-Host '[1/4] Tai manifest add-in tu GitHub...'
Invoke-WebRequest -Uri "$base/addin/manifest.xml" -OutFile $man -UseBasicParsing
[xml]$x = Get-Content -Path $man -Encoding UTF8
$id = $x.OfficeApp.Id
if (-not $id) { throw 'Manifest khong hop le' }
Remove-Item (Join-Path $dir 'manifest.xml') -ErrorAction SilentlyContinue      # vi tri cu (ban 1.0.x)

Write-Host "[2/4] Tao thu muc chia se \\$env:COMPUTERNAME\$share (chi $user doc duoc) - bam YES o hop UAC..."
$cmd = "if (Get-SmbShare -Name '$share' -ErrorAction SilentlyContinue) { Remove-SmbShare -Name '$share' -Force }; " +
       "New-SmbShare -Name '$share' -Path '$cat' -ReadAccess '$user' | Out-Null"
$pinned = $false
try {
  $p = Start-Process powershell -Verb RunAs -Wait -PassThru -WindowStyle Hidden -ArgumentList @('-NoProfile', '-Command', $cmd)
  $pinned = ($p.ExitCode -eq 0) -and (Test-Path "\\$env:COMPUTERNAME\$share\manifest.xml")
} catch { $pinned = $false }

$dev = "$wef\Developer"
if (-not (Test-Path $dev)) { New-Item -Path $dev -Force | Out-Null }
if ($pinned) {
  Write-Host '[3/4] Dang ky danh muc tin cay (Shared Folder) cho Excel...'
  $k = "$wef\TrustedCatalogs\$catId"
  New-Item -Path $k -Force | Out-Null
  New-ItemProperty -Path $k -Name Id    -Value $catId -PropertyType String -Force | Out-Null
  New-ItemProperty -Path $k -Name Url   -Value "\\$env:COMPUTERNAME\$share" -PropertyType String -Force | Out-Null
  New-ItemProperty -Path $k -Name Flags -Value 1 -PropertyType DWord -Force | Out-Null
  Remove-ItemProperty -Path $dev -Name $id -ErrorAction SilentlyContinue      # tranh hien 2 lan (Developer + Shared Folder)
} else {
  Write-Host '[3/4] Khong tao duoc thu muc chia se (chua cap quyen Administrator) -> cai kieu Developer Add-ins.' -ForegroundColor Yellow
  New-ItemProperty -Path $dev -Name $id -Value $man -PropertyType String -Force | Out-Null
}
if ($GoBanCu) {
  $old = '7c1d2b0e-4a6f-4e55-9a1b-3f2c8d9e6a11'   # ban cu chay localhost:3000
  Remove-ItemProperty -Path $dev -Name $old -ErrorAction SilentlyContinue
}

Write-Host '[4/4] XONG.'
Write-Host ''
if ($pinned) {
  Write-Host 'LAM 1 LAN DUY NHAT:' -ForegroundColor Green
  Write-Host '  1. DONG HET Excel roi mo lai.'
  Write-Host '  2. Home -> Add-ins (hoac Insert -> My Add-ins) -> More Add-ins -> tab "SHARED FOLDER"'
  Write-Host '     -> chon "TPM Tender MEP" -> Add.'
  Write-Host '  3. Tu lan sau nut "Khung & Gia" (nhom TPM Tender) LUON nam san tren tab Home.'
} else {
  Write-Host 'Mo Excel -> Insert -> My Add-ins -> Developer Add-ins -> TPM Tender MEP.'
  Write-Host '(Kieu nay phai chon lai moi lan mo Excel. Chay lai lenh cai va bam YES o hop UAC de nut luon hien.)'
}
Write-Host 'Add-in tu cap nhat moi khi ban moi duoc day len GitHub - khong can cai lai.'
