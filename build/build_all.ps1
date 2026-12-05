# build_all.ps1 - one-shot rebuild: wireframes -> PNG -> PPTX -> PDF -> verify
# Usage (from the repository root):
#   pwsh build/build_all.ps1
#   pwsh build/build_all.ps1 -SkipPdf     # PPTX only (no Office/LibreOffice needed)
param([switch]$SkipPdf)

$ErrorActionPreference = "Stop"
$build = $PSScriptRoot
$root  = Split-Path -Parent $build
Push-Location $root
try {
  Write-Host "== 1/5 wireframes (SVG source)" -ForegroundColor Cyan
  python build\render_wireframes.py

  Write-Host "== 2/5 rasterise wireframes to deck/assets" -ForegroundColor Cyan
  python build\render_png.py

  Write-Host "== 3/5 build PPTX (python-pptx, notes on every slide)" -ForegroundColor Cyan
  python build\build_deck.py

  if (-not $SkipPdf) {
    Write-Host "== 4/5 export PDF" -ForegroundColor Cyan
    & (Join-Path $build "export_pdf.ps1")
  } else {
    Write-Host "== 4/5 skipped (-SkipPdf)" -ForegroundColor Yellow
  }

  Write-Host "== 5/5 verify acceptance criteria" -ForegroundColor Cyan
  python build\verify_deck.py
  if ($LASTEXITCODE -ne 0) { throw "verify_deck.py failed with exit code $LASTEXITCODE" }
  Write-Host "ALL CHECKS PASSED" -ForegroundColor Green
}
finally {
  Pop-Location
}
