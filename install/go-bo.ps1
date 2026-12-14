# Go add-in "TPM Tender MEP" khoi Excel.  Chay: irm https://phuon140100.github.io/tpm-tender-mep/install/go-bo.ps1 | iex
$wef   = 'HKCU:\Software\Microsoft\Office\16.0\WEF'
$dir   = Join-Path $env:LOCALAPPDATA 'TPM-Tender-MEP'
$id    = 'b8e47848-fb92-4ee0-b99b-f85ec1728078'
$catId = '{3f6a2c1e-9b4d-4e7a-8c21-5d0f7b9e4a63}'
Remove-ItemProperty -Path "$wef\Developer" -Name $id -ErrorAction SilentlyContinue
Remove-Item -Path "$wef\TrustedCatalogs\$catId" -Recurse -ErrorAction SilentlyContinue
if (Get-SmbShare -Name 'TPMAddin' -ErrorAction SilentlyContinue) {
  Write-Host 'Go thu muc chia se TPMAddin - bam YES o hop UAC...'
  try { Start-Process powershell -Verb RunAs -Wait -WindowStyle Hidden -ArgumentList @('-NoProfile', '-Command', "Remove-SmbShare -Name 'TPMAddin' -Force") } catch {}
}
Remove-Item -Recurse -Force $dir -ErrorAction SilentlyContinue
Write-Host 'Da go TPM Tender MEP. Dong va mo lai Excel.'
