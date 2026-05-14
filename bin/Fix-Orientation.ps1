<#
.SYNOPSIS
  PDF の向き補正（qpdf を使った 90 度回転）
.DESCRIPTION
  Watch-ScanFolder.ps1 からドットソースで読み込まれる。
  Phase 1 は 90 度のみ。180 度の上下逆さまは Phase 1.5 で Tesseract OSD と組み合わせる。
#>

function Invoke-PdfRotation {
    param(
        [Parameter(Mandatory)][string]$InputPath,
        [Parameter(Mandatory)][string]$OutputPath,
        [Parameter(Mandatory)][ValidateSet(90, 180, 270, -90)][int]$AngleDegrees
    )
    $qpdfCmd = Get-Command qpdf -ErrorAction SilentlyContinue
    if (-not $qpdfCmd) {
        throw "qpdf not found in PATH. Run bin\Setup.ps1 and install qpdf."
    }
    $sign = if ($AngleDegrees -ge 0) { "+" } else { "" }
    $rotateArg = "--rotate=$sign${AngleDegrees}:1-z"
    & qpdf $rotateArg $InputPath $OutputPath
    if ($LASTEXITCODE -ne 0 -and $LASTEXITCODE -ne 3) {
        # 3 = warnings (still produced output)
        throw "qpdf rotation failed (exit $LASTEXITCODE)"
    }
}

function Repair-PdfOrientation {
    param(
        [Parameter(Mandatory)][string]$PdfPath,
        [Parameter(Mandatory)][ValidateSet("portrait", "landscape")][string]$ExpectedOrientation,
        [Parameter(Mandatory)][ValidateSet("portrait", "landscape")][string]$CurrentOrientation
    )
    if ($CurrentOrientation -eq $ExpectedOrientation) {
        return $false
    }
    $tmp = "$PdfPath.rotated.pdf"
    if (Test-Path $tmp) { Remove-Item $tmp -Force }
    Invoke-PdfRotation -InputPath $PdfPath -OutputPath $tmp -AngleDegrees 90
    Remove-Item $PdfPath -Force
    Move-Item $tmp $PdfPath -Force
    return $true
}
