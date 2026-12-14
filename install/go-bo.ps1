# Go add-in "TPM Tender MEP" khoi Excel.  Chay: irm https://phuon140100.github.io/tpm-tender-mep/install/go-bo.ps1 | iex
$key = 'HKCU:\Software\Microsoft\Office\16.0\WEF\Developer'
$dir = Join-Path $env:LOCALAPPDATA 'TPM-Tender-MEP'
$man = Join-Path $dir 'manifest.xml'
if (Test-Path $man) {
  [xml]$x = Get-Content -Path $man -Encoding UTF8
  Remove-ItemProperty -Path $key -Name $x.OfficeApp.Id -ErrorAction SilentlyContinue
  Remove-Item -Recurse -Force $dir
}
Write-Host 'Da go TPM Tender MEP. Dong va mo lai Excel.'
