# Cai add-in "TPM Tender MEP" cho Excel tren Windows (khong can quyen admin, khong can Node/Python).
# Chay:  irm https://phuon140100.github.io/tpm-tender-mep/install/cai-dat.ps1 | iex
# Go luon ban cu (localhost) cung luc:  $env:TPM_GO_BAN_CU=1; irm https://phuon140100.github.io/tpm-tender-mep/install/cai-dat.ps1 | iex
$GoBanCu = ($env:TPM_GO_BAN_CU -eq '1')
$ErrorActionPreference = 'Stop'
[Net.ServicePointManager]::SecurityProtocol = [Net.SecurityProtocolType]::Tls12
$base = 'https://phuon140100.github.io/tpm-tender-mep'
$dir  = Join-Path $env:LOCALAPPDATA 'TPM-Tender-MEP'
$man  = Join-Path $dir 'manifest.xml'
New-Item -ItemType Directory -Force -Path $dir | Out-Null
Write-Host '[1/3] Tai manifest add-in tu GitHub...'
Invoke-WebRequest -Uri "$base/addin/manifest.xml" -OutFile $man -UseBasicParsing
[xml]$x = Get-Content -Path $man -Encoding UTF8
$id = $x.OfficeApp.Id
if (-not $id) { throw 'Manifest khong hop le' }
Write-Host '[2/3] Dang ky add-in voi Excel (Developer Add-ins)...'
$key = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
if (-not (Test-Path $key)) { New-Item -Path $key -Force | Out-Null }
New-ItemProperty -Path $key -Name $id -Value $man -PropertyType String -Force | Out-Null
if ($GoBanCu) {
  $old = '7c1d2b0e-4a6f-4e55-9a1b-3f2c8d9e6a11'   # ban cu chay localhost:3000
  if (Get-ItemProperty -Path $key -Name $old -ErrorAction SilentlyContinue) {
    Remove-ItemProperty -Path $key -Name $old
    Write-Host '      Da go dang ky add-in ban cu (localhost).'
  }
}
Write-Host '[3/3] XONG.'
Write-Host ''
Write-Host 'Mo (hoac dong roi mo lai) Excel -> tab Home -> nut "Khung & Gia" (nhom TPM Tender).'
Write-Host 'Neu chua thay nut: Insert -> My Add-ins (Add-ins cua toi) -> Developer Add-ins -> TPM Tender MEP.'
Write-Host 'Add-in tu cap nhat moi khi ban moi duoc day len GitHub - khong can cai lai.'
