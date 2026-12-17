param(
    [string]$PyInstaller = "pyinstaller",
    [string]$OutDir = "dist"
)

$ErrorActionPreference = "Stop"
$Root = $PSScriptRoot
$Src = Join-Path $Root "src\html2pdf_pptx"

& $PyInstaller `
  --onefile --windowed --clean --noconfirm `
  --name Html2Pdf `
  --icon (Join-Path $Src "app.ico") `
  --version-file (Join-Path $Src "version_info.txt") `
  --add-data "$(Join-Path $Src 'app.ico');." `
  --add-data "$(Join-Path $Src 'logo_48.png');." `
  --paths $Src `
  --distpath (Join-Path $Root $OutDir) `
  --workpath (Join-Path $Root "build\pyi_work") `
  --specpath (Join-Path $Root "build") `
  --exclude-module numpy --exclude-module scipy --exclude-module pandas --exclude-module matplotlib `
  --exclude-module PIL --exclude-module fitz --exclude-module pymupdf --exclude-module playwright `
  --exclude-module PyQt5 --exclude-module PyQt6 --exclude-module PySide2 --exclude-module PySide6 `
  --exclude-module cv2 --exclude-module torch --exclude-module unittest --exclude-module pydoc `
  --exclude-module doctest --exclude-module test --exclude-module xmlrpc --exclude-module ftplib `
  --exclude-module imaplib --exclude-module smtplib --exclude-module poplib `
  --exclude-module cryptography --exclude-module lxml --exclude-module kivy --exclude-module kivymd `
  --exclude-module setuptools --exclude-module pkg_resources --exclude-module rapidfuzz --exclude-module pptx `
  (Join-Path $Src "app.py")

Write-Host "Built: $(Join-Path (Join-Path $Root $OutDir) 'Html2Pdf.exe')"
