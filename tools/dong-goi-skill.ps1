# Dong goi 2 skill thanh file zip de tai len claude.ai (Settings -> Capabilities -> Skills -> Upload).
# Chay tu goc repo:  powershell -ExecutionPolicy Bypass -File tools\dong-goi-skill.ps1
$root = Split-Path -Parent $PSScriptRoot
$dist = Join-Path $root 'dist'
New-Item -ItemType Directory -Force -Path $dist | Out-Null
foreach ($s in 'khung-boq','dien-gia') {
  $src = Join-Path $root "plugins\$s\skills\$s"
  $zip = Join-Path $dist "$s.zip"
  if (Test-Path $zip) { Remove-Item $zip -Force }
  Compress-Archive -Path $src -DestinationPath $zip
  Write-Host "Da tao $zip"
}
