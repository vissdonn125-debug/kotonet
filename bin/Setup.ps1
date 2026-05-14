<#
.SYNOPSIS
  scan-router の依存セットアップ
.DESCRIPTION
  PdfPig DLL の取得、qpdf の有無確認、設定ファイルの存在確認を行う。
  実行前に PowerShell 7 で動作確認。
.EXAMPLE
  pwsh -File bin\Setup.ps1
#>
[CmdletBinding()]
param()

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$libPath = Join-Path $PSScriptRoot "Lib"

Write-Host "=== scan-router Setup ===" -ForegroundColor Cyan
Write-Host "Root: $root"

# --- PdfPig DLL の取得 ---
$pdfPigDll = Join-Path $libPath "UglyToad.PdfPig.dll"
if (Test-Path $pdfPigDll) {
    Write-Host "[OK] PdfPig already installed: $pdfPigDll" -ForegroundColor Green
} else {
    Write-Host "[INFO] Downloading PdfPig from nuget.org..." -ForegroundColor Yellow
    $tmp = Join-Path $env:TEMP "scan-router-setup"
    New-Item -ItemType Directory -Path $tmp -Force | Out-Null
    $nupkg = Join-Path $tmp "PdfPig.nupkg"
    try {
        Invoke-WebRequest -Uri "https://www.nuget.org/api/v2/package/PdfPig" -OutFile $nupkg -UseBasicParsing
        $extract = Join-Path $tmp "PdfPig_extracted"
        if (Test-Path $extract) { Remove-Item $extract -Recurse -Force }
        # PS 5.1 の Expand-Archive は .nupkg を拒否するので .zip にリネーム
        $nupkgZip = "$nupkg.zip"
        Move-Item -Path $nupkg -Destination $nupkgZip -Force
        Expand-Archive -Path $nupkgZip -DestinationPath $extract -Force
        $dllSource = Get-ChildItem -Path "$extract\lib" -Recurse -Filter "UglyToad.PdfPig.dll" |
            Where-Object { $_.FullName -match 'netstandard2\.0|net6\.0|net8\.0' } |
            Select-Object -First 1
        if (-not $dllSource) {
            $dllSource = Get-ChildItem -Path "$extract\lib" -Recurse -Filter "UglyToad.PdfPig.dll" | Select-Object -First 1
        }
        if (-not $dllSource) { throw "PdfPig.dll not found in nupkg" }
        Copy-Item $dllSource.FullName -Destination $libPath -Force
        Write-Host "[OK] PdfPig installed: $pdfPigDll" -ForegroundColor Green
    } catch {
        Write-Warning "[FAIL] PdfPig download failed: $_"
        Write-Host "  Manual install:"
        Write-Host "    1) https://www.nuget.org/packages/PdfPig から .nupkg を取得"
        Write-Host "    2) Expand-Archive で展開"
        Write-Host "    3) lib\netstandard2.0\UglyToad.PdfPig.dll を $libPath にコピー"
    } finally {
        Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue
    }
}

# --- qpdf 確認 ---
$qpdfCmd = Get-Command qpdf -ErrorAction SilentlyContinue
if ($qpdfCmd) {
    Write-Host "[OK] qpdf found: $($qpdfCmd.Source)" -ForegroundColor Green
    $ver = & qpdf --version 2>$null | Select-Object -First 1
    if ($ver) { Write-Host "    $ver" }
} else {
    Write-Warning "[MISSING] qpdf not found in PATH"
    Write-Host "  Install: winget install --id qpdf.qpdf"
    Write-Host "  Or: https://github.com/qpdf/qpdf/releases"
}

# --- Tesseract 確認 (Phase 1.5+ 用) ---
$tessCmd = Get-Command tesseract -ErrorAction SilentlyContinue
if ($tessCmd) {
    Write-Host "[OK] Tesseract found: $($tessCmd.Source) (Phase 1.5+ 用)" -ForegroundColor Green
} else {
    Write-Host "[INFO] Tesseract not found (Phase 1 では不要)"
    Write-Host "  Install (Phase 1.5+ 用): winget install --id UB-Mannheim.TesseractOCR"
}

# --- Ghostscript 確認 (Phase 2 AI Vision 用: PDF→PNG 変換) ---
$gsCmd = $null
foreach ($n in @("gswin64c", "gswin32c", "gs")) {
    $c = Get-Command $n -ErrorAction SilentlyContinue
    if ($c) { $gsCmd = $c; break }
}
if ($gsCmd) {
    Write-Host "[OK] Ghostscript found: $($gsCmd.Source) (Phase 2 AI Vision 用)" -ForegroundColor Green
    $gsVer = & $gsCmd.Source --version 2>$null
    if ($gsVer) { Write-Host "    version: $gsVer" }
} else {
    Write-Host "[INFO] Ghostscript not found (Phase 2 で AI 利用時に必須、ai.provider=mock なら不要)"
    Write-Host "  Install: winget install --id ArtifexSoftware.GhostScript"
}

# --- AI API キー確認 (Phase 2 用) ---
$apiKeyEnv = "ANTHROPIC_API_KEY"
$apiKey = [Environment]::GetEnvironmentVariable($apiKeyEnv)
if ($apiKey) {
    $masked = if ($apiKey.Length -gt 10) { $apiKey.Substring(0, 7) + "..." } else { "***" }
    Write-Host "[OK] $apiKeyEnv set ($masked) (Phase 2 AI 用)" -ForegroundColor Green
} else {
    Write-Host "[INFO] $apiKeyEnv not set (ai.provider=anthropic 利用時に必要、mock なら不要)"
    Write-Host "  Set: [Environment]::SetEnvironmentVariable('$apiKeyEnv', 'sk-ant-...', 'User')"
    Write-Host "  または config\secrets.env を作成（テンプレート: config\secrets.env.example）"
}

# --- 設定ファイル確認 ---
$configFiles = @("routing.json", "appsettings.json", "keywords.json")
foreach ($f in $configFiles) {
    $p = Join-Path $root "config\$f"
    if (Test-Path $p) {
        Write-Host "[OK] config\$f" -ForegroundColor Green
    } else {
        Write-Warning "[MISSING] config\$f"
    }
}

# --- ScanRoot ディレクトリ確認 ---
$scanRoot = Join-Path $root "ScanRoot"
$subdirs = @("00_Incoming", "10_Processing", "20_Output", "30_Sent", "90_NeedCheck", "99_Error")
foreach ($d in $subdirs) {
    $p = Join-Path $scanRoot $d
    if (Test-Path $p) {
        Write-Host "[OK] ScanRoot\$d" -ForegroundColor Green
    } else {
        Write-Warning "[MISSING] ScanRoot\$d"
    }
}

Write-Host ""
Write-Host "=== Setup complete ===" -ForegroundColor Cyan
Write-Host "Next steps:"
Write-Host "  1. config\routing.json に実際の送信先メアドを設定"
Write-Host "  2. config\appsettings.json の mail.method と mail.from を環境に合わせて編集"
Write-Host "     - outlook_com: 既定。Outlook が起動していること"
Write-Host "     - smtp: smtp セクションを編集"
Write-Host "     - graph_api: Phase 4 で実装"
Write-Host "  3. test_pdfs\ にテスト PDF を置いて DryRun 実行:"
Write-Host "       pwsh -File bin\Watch-ScanFolder.ps1 -InboxPath test_pdfs -DryRun"
Write-Host "  4. ログ確認: logs\router-YYYY-MM.csv"
