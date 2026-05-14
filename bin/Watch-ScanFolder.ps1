<#
.SYNOPSIS
  scan-router エントリーポイント
.DESCRIPTION
  ScanRoot\00_Incoming を 1 回スキャンし、見つかった PDF を
  分類 → 向き補正 → ファイル名統一 → メール送信 → 30_Sent\ へ移動する。
  タスクスケジューラから 1 分間隔で呼び出される想定。
.PARAMETER RootPath
  scan-router のルートディレクトリ（既定: スクリプトの親）
.PARAMETER InboxPath
  監視対象フォルダ（既定: $RootPath\ScanRoot\00_Incoming）
.PARAMETER DryRun
  指定すると分類・整形まで実行してメール送信をスキップ。
  失敗時は 99_Error\ へ移動、判定不能は 90_NeedCheck\ へ移動する点は同じ。
.EXAMPLE
  pwsh -File bin\Watch-ScanFolder.ps1
.EXAMPLE
  pwsh -File bin\Watch-ScanFolder.ps1 -InboxPath test_pdfs -DryRun
#>
[CmdletBinding()]
param(
    [string]$RootPath = (Split-Path -Parent $PSScriptRoot),
    [string]$InboxPath = "",
    [switch]$DryRun
)

$ErrorActionPreference = "Stop"

. (Join-Path $PSScriptRoot "Classify-Pdf.ps1")
. (Join-Path $PSScriptRoot "Fix-Orientation.ps1")
. (Join-Path $PSScriptRoot "Send-Mail.ps1")

$appsettingsPath = Join-Path $RootPath "config\appsettings.json"
$routingPath     = Join-Path $RootPath "config\routing.json"
$appsettings = Get-Content $appsettingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
$routing     = Get-Content $routingPath     -Raw -Encoding UTF8 | ConvertFrom-Json

$scanRoot = Join-Path $RootPath "ScanRoot"
if ([string]::IsNullOrWhiteSpace($InboxPath)) {
    $InboxPath = Join-Path $scanRoot "00_Incoming"
} else {
    if (-not [System.IO.Path]::IsPathRooted($InboxPath)) {
        $InboxPath = Join-Path $RootPath $InboxPath
    }
}
$processing = Join-Path $scanRoot "10_Processing"
$output     = Join-Path $scanRoot "20_Output"
$sent       = Join-Path $scanRoot "30_Sent"
$needCheck  = Join-Path $scanRoot "90_NeedCheck"
$errorDir   = Join-Path $scanRoot "99_Error"
$logDir     = Join-Path $RootPath "logs"
$logFile    = Join-Path $logDir "router-$(Get-Date -Format 'yyyy-MM').csv"

if (-not (Test-Path $logDir)) { New-Item -ItemType Directory -Path $logDir -Force | Out-Null }
if (-not (Test-Path $logFile)) {
    "Timestamp,OriginalFile,Class,PaperSize,Orientation,Method,Confidence,Result,Destination,Notes" |
        Out-File -FilePath $logFile -Encoding UTF8
}

$expectedOrientation = @{
    drawing  = "landscape"
    estimate = "portrait"
    order    = "portrait"
    other    = "portrait"
}

function Get-ExpectedSize {
    param([string]$Class)
    if ($Class -eq "drawing") { return "A3" }
    if ($Class -in @("estimate", "order", "other")) { return "A4" }
    return $null
}

function Write-LogRow {
    param(
        [string]$Original,
        $Cls,
        [string]$Result,
        [string]$Dest = "",
        [string]$Notes = ""
    )
    $row = @(
        (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'),
        ($Original -replace ',', '_'),
        $Cls.Class,
        $Cls.PaperSize,
        $Cls.Orientation,
        $Cls.Method,
        $Cls.Confidence,
        $Result,
        ($Dest -replace ',', ';'),
        ($Notes -replace ',', '_' -replace '[\r\n]', ' ')
    ) -join ','
    Add-Content -Path $logFile -Value $row -Encoding UTF8
}

$minAge = [int]$appsettings.watcher.min_file_age_seconds
$nowTs  = Get-Date

$pdfs = Get-ChildItem -Path $InboxPath -Filter "*.pdf" -Recurse -File -ErrorAction SilentlyContinue |
    Where-Object { ($nowTs - $_.LastWriteTime).TotalSeconds -ge $minAge }

if (-not $pdfs -or $pdfs.Count -eq 0) {
    Write-Verbose "No PDFs to process in $InboxPath"
    exit 0
}

Write-Host "Found $($pdfs.Count) PDF(s) in $InboxPath"

foreach ($pdf in $pdfs) {
    $original = $pdf.Name
    $originalFullPath = $pdf.FullName
    $processingPath = Join-Path $processing $original

    $subfolderHint = Get-ClassFromSubfolder -PdfPath $originalFullPath -IncomingRoot $InboxPath

    $cls = $null
    try {
        if (Test-Path $processingPath) {
            $stamp = Get-Date -Format 'yyyyMMddHHmmssfff'
            $processingPath = Join-Path $processing "${stamp}_$original"
        }
        Move-Item -Path $originalFullPath -Destination $processingPath -ErrorAction Stop

        $cls = Get-PdfClass -PdfPath $processingPath -SubfolderHint $subfolderHint -Filename $original -Config $appsettings.classification

        Write-Host ("  {0} -> {1} [{2} {3}] conf={4} method={5}" -f `
            $original, $cls.Class, $cls.PaperSize, $cls.Orientation, $cls.Confidence, $cls.Method)

        if ($cls.Mixed) {
            $dest = Join-Path $needCheck $original
            Move-Item $processingPath $dest -Force
            Write-LogRow -Original $original -Cls $cls -Result "NeedCheck" -Notes "ページサイズ混在"
            continue
        }

        if ($cls.Class -eq "unknown") {
            $dest = Join-Path $needCheck $original
            Move-Item $processingPath $dest -Force
            Write-LogRow -Original $original -Cls $cls -Result "NeedCheck" -Notes "分類不能"
            continue
        }

        $expectedSize = Get-ExpectedSize -Class $cls.Class
        if ($cls.PaperSize -eq "unknown") {
            $dest = Join-Path $needCheck $original
            Move-Item $processingPath $dest -Force
            Write-LogRow -Original $original -Cls $cls -Result "NeedCheck" -Notes "想定外サイズ($([math]::Round($cls.WidthPts,0))x$([math]::Round($cls.HeightPts,0))pts)"
            continue
        }
        if ($expectedSize -and $cls.PaperSize -ne $expectedSize) {
            $dest = Join-Path $needCheck $original
            Move-Item $processingPath $dest -Force
            Write-LogRow -Original $original -Cls $cls -Result "NeedCheck" -Notes "サイズ不一致(実際=$($cls.PaperSize) 期待=$expectedSize)"
            continue
        }

        $expOri = $expectedOrientation[$cls.Class]
        if ($cls.Orientation -ne $expOri) {
            Repair-PdfOrientation -PdfPath $processingPath -ExpectedOrientation $expOri -CurrentOrientation $cls.Orientation | Out-Null
            Write-Host "    rotated to $expOri"
            $cls.Orientation = $expOri
        }

        $timestamp = Get-Date -Format 'yyyyMMdd_HHmmss'
        $baseName = [System.IO.Path]::GetFileNameWithoutExtension($pdf.Name)
        $sanitized = ($baseName -replace '[^a-zA-Z0-9_\-\.ぁ-んァ-ヶー一-龯]', '_')
        $newName = "$($cls.Class)_${timestamp}_${sanitized}.pdf"
        $outputDir = Join-Path $output $cls.Class
        if (-not (Test-Path $outputDir)) { New-Item -ItemType Directory -Path $outputDir -Force | Out-Null }
        $outputPath = Join-Path $outputDir $newName
        Move-Item $processingPath $outputPath -Force

        $sizeMb = (Get-Item $outputPath).Length / 1MB
        $maxMb = [double]$appsettings.mail.max_attachment_mb
        if ($sizeMb -gt $maxMb) {
            $dest = Join-Path $needCheck $newName
            Move-Item $outputPath $dest -Force
            Write-LogRow -Original $original -Cls $cls -Result "NeedCheck" -Notes "容量超過 $([math]::Round($sizeMb,1))MB"
            continue
        }

        $routingEntry = $routing.$($cls.Class)
        if (-not $routingEntry) {
            $dest = Join-Path $needCheck $newName
            Move-Item $outputPath $dest -Force
            Write-LogRow -Original $original -Cls $cls -Result "NeedCheck" -Notes "routing.json に $($cls.Class) なし"
            continue
        }

        if ($DryRun) {
            $sentPath = Join-Path $sent $newName
            Move-Item $outputPath $sentPath -Force
            Write-LogRow -Original $original -Cls $cls -Result "DryRun" -Dest ($routingEntry.to -join ';') -Notes "送信スキップ"
            continue
        }

        Send-DocumentMail -RoutingEntry $routingEntry -AttachmentPath $outputPath -AppSettings $appsettings -TemplateVars @{
            filename  = $newName
            timestamp = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
        }

        $sentPath = Join-Path $sent $newName
        Move-Item $outputPath $sentPath -Force
        Write-LogRow -Original $original -Cls $cls -Result "OK" -Dest ($routingEntry.to -join ';')

    } catch {
        Write-Warning "  Error processing ${original}: $_"
        $clsForLog = if ($cls) { $cls } else { @{ Class="error"; PaperSize=""; Orientation=""; Method=""; Confidence=0 } }
        $errPath = $null
        if (Test-Path $processingPath) { $errPath = $processingPath }
        elseif (Test-Path $originalFullPath) { $errPath = $originalFullPath }
        if ($errPath) {
            $errDest = Join-Path $errorDir $original
            if (Test-Path $errDest) {
                $stamp = Get-Date -Format 'yyyyMMddHHmmssfff'
                $errDest = Join-Path $errorDir "${stamp}_$original"
            }
            try { Move-Item $errPath $errDest -Force } catch { Write-Warning "  Could not move to errors: $_" }
        }
        Write-LogRow -Original $original -Cls $clsForLog -Result "Error" -Notes $_.Exception.Message

        if ($appsettings.mail.notify_on_error -and -not $DryRun) {
            try {
                Send-ErrorNotification `
                    -To $appsettings.mail.notify_on_error `
                    -Subject "[scan-router] エラー: $original" `
                    -Body "ファイル: $original`n`nエラー: $($_.Exception.Message)`n`n詳細はログを確認: $logFile" `
                    -AppSettings $appsettings
            } catch {
                Write-Warning "  Could not send error notification: $_"
            }
        }
    }
}

Write-Host "Done."
