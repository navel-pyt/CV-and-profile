# Export CV en PDF, DOCX + rappel URL publique
param(
    [switch]$OpenExports
)

$ErrorActionPreference = "Stop"
$env:Path = [System.Environment]::GetEnvironmentVariable("Path", "Machine") + ";" + [System.Environment]::GetEnvironmentVariable("Path", "User")

$RepoRoot = $PSScriptRoot
$ExportsDir = Join-Path $RepoRoot "exports"
$HtmlFile = Join-Path $RepoRoot "index.html"
$BaseName = "Laurent-Nave-CV"
$PdfFile = Join-Path $ExportsDir "$BaseName.pdf"
$DocxFile = Join-Path $ExportsDir "$BaseName.docx"
$PublicUrl = "https://navel-pyt.github.io/CV-and-profile/"
$HtmlUri = "file:///" + ($HtmlFile -replace "\\", "/")

New-Item -ItemType Directory -Force -Path $ExportsDir | Out-Null

if (-not (Test-Path $HtmlFile)) {
    throw "index.html introuvable dans $RepoRoot"
}

# PDF via Edge headless
$Edge = @(
    "${env:ProgramFiles}\Microsoft\Edge\Application\msedge.exe",
    "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe"
) | Where-Object { Test-Path $_ } | Select-Object -First 1

if (-not $Edge) {
    throw "Microsoft Edge introuvable (requis pour l''export PDF)."
}

Write-Host "Export PDF..." -ForegroundColor Cyan
if (Test-Path $PdfFile) { Remove-Item $PdfFile -Force }
& $Edge --headless --disable-gpu --no-pdf-header-footer --print-to-pdf="$PdfFile" $HtmlUri
Start-Sleep -Seconds 2
if (-not (Test-Path $PdfFile)) {
    throw "Echec export PDF."
}
Write-Host "  OK  $PdfFile" -ForegroundColor Green

# DOCX via pandoc
if (-not (Get-Command pandoc -ErrorAction SilentlyContinue)) {
    Write-Warning "pandoc absent - DOCX non genere. Installer: winget install JohnMacFarlane.Pandoc"
} else {
    Write-Host "Export DOCX..." -ForegroundColor Cyan
    pandoc $HtmlFile -o $DocxFile --standalone
    Write-Host "  OK  $DocxFile" -ForegroundColor Green
}

Write-Host ""
Write-Host "Partage :" -ForegroundColor Yellow
Write-Host "  URL web  : $PublicUrl"
Write-Host "  PDF local: $PdfFile"
if (Test-Path $DocxFile) { Write-Host "  DOCX     : $DocxFile" }
Write-Host ""
Write-Host "Pour partager PDF/DOCX en ligne, commit exports/ puis utilise :" -ForegroundColor DarkGray
Write-Host "  https://github.com/navel-pyt/CV-and-profile/raw/main/exports/$BaseName.pdf"

if ($OpenExports) { explorer $ExportsDir }
