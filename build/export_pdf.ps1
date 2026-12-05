# export_pdf.ps1 - PPTX -> PDF, LibreOffice first, PowerPoint/WPS COM as fallback.
$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$src  = Join-Path $root "deck\opportunity-manager-training.pptx"
$pdf  = Join-Path $root "deck\opportunity-manager-training.pdf"
if (-not (Test-Path $src)) { throw "missing $src - run build\build_deck.py first" }
if (Test-Path $pdf) { Remove-Item $pdf -Force }

$soffice = (Get-Command soffice -ErrorAction SilentlyContinue)
if (-not $soffice) {
  foreach ($p in @("C:\Program Files\LibreOffice\program\soffice.exe",
                   "C:\Program Files (x86)\LibreOffice\program\soffice.exe",
                   "/usr/bin/soffice", "/Applications/LibreOffice.app/Contents/MacOS/soffice")) {
    if (Test-Path $p) { $soffice = @{ Source = $p }; break }
  }
}

if ($soffice) {
  & $soffice.Source --headless --norestore --convert-to pdf --outdir (Join-Path $root "deck") $src
} else {
  # Fallback: PowerPoint-compatible COM automation (Microsoft Office or WPS Office).
  $app = New-Object -ComObject PowerPoint.Application
  $pres = $app.Presentations.Open($src, $true, $false, $false)
  try {
    $pres.SaveAs($pdf, 32)   # ppSaveAsPDF
  } finally {
    $pres.Close()
    $app.Quit()
  }
  Start-Sleep -Seconds 1
}
if (-not (Test-Path $pdf)) { throw "PDF export failed" }
python -c "import pypdf,sys; r=pypdf.PdfReader(sys.argv[1]); print('pdf pages:', len(r.pages)); print('page size pt:', r.pages[0].mediabox)" $pdf
