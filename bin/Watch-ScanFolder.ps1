<#
.SYNOPSIS
  scan-router エントリーポイント
.DESCRIPTION
  ScanRoot\00_Incoming を 1 回スキャンし、見つかった PDF を分類 → 向き補正 →
  ファイル名統一 → メール送信 → 30_Sent\ へ移動する。
  タスクスケジューラから 1 分間隔で呼び出される想定。

  動作モード:
    - dry_run=true (config) or -DryRun (CLI): ファイル移動・回転・送信を行わず
      実行予定だけ CSV ログ + コンソールに出す（読み取り専用）
    - test_mode=true (config): routing.json の宛先を無視して test_recipient のみに送信

  run.lock により二重起動を防止。古い lock は lock_stale_after_minutes 経過で破棄。
  ファイル安定性チェック: 最終更新 10s 以上前 + サイズ 2 回取得して同一であること。

.PARAMETER RootPath
  scan-router のルートディレクトリ（既定: スクリプトの親）
.PARAMETER InboxPath
  監視対象フォルダ（既定: $RootPath\ScanRoot\00_Incoming）
.PARAMETER DryRun
  CLI 強制 dry_run。指定すると config の dry_run 設定によらず読み取り専用動作。
.EXAMPLE
  powershell -File bin\Watch-ScanFolder.ps1
.EXAMPLE
  powershell -File bin\Watch-ScanFolder.ps1 -InboxPath test_pdfs -DryRun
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
. (Join-Path $PSScriptRoot "Invoke-AiClassify.ps1")

$appsettingsPath = Join-Path $RootPath "config\appsettings.json"
$routingPath     = Join-Path $RootPath "config\routing.json"
$appsettings = Get-Content $appsettingsPath -Raw -Encoding UTF8 | ConvertFrom-Json
$routing     = Get-Content $routingPath     -Raw -Encoding UTF8 | ConvertFrom-Json

# 実効モードを決定: CLI -DryRun は強制 true、それ以外は config を見る
$effectiveDryRun = $DryRun.IsPresent -or [bool]$appsettings.mail.dry_run
$testMode        = [bool]$appsettings.mail.test_mode

$scanRoot = Join-Path $RootPath "ScanRoot"
if ([string]::IsNullOrWhiteSpace($InboxPath)) {
    $InboxPath = Join-Path $scanRoot "00_Incoming"
} elseif (-not [System.IO.Path]::IsPathRooted($InboxPath)) {
    $InboxPath = Join-Path $RootPath $InboxPath
}
$processing = Join-Path $scanRoot "10_Processing"
$output     = Join-Path $scanRoot "20_Output"
$sent       = Join-Path $scanRoot "30_Sent"
$needCheck  = Join-Path $scanRoot "90_NeedCheck"
$errorDir   = Join-Path $scanRoot "99_Error"
$logDir     = Join-Path $RootPath "logs"
$logFile    = Join-Path $logDir "router-$(Get-Date -Format 'yyyy-MM').csv"
$lockFile   = Join-Path $RootPath "run.lock"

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

function Test-FileStable {
    param(
        [Parameter(Mandatory)][string]$Path,
        [int]$MinAgeSeconds = 10,
        [int]$SizeCheckIntervalMs = 500
    )
    if (-not (Test-Path $Path)) { return $false }
    $info1 = Get-Item $Path -ErrorAction SilentlyContinue
    if (-not $info1) { return $false }
    $age = (Get-Date) - $info1.LastWriteTime
    if ($age.TotalSeconds -lt $MinAgeSeconds) { return $false }
    $size1 = $info1.Length
    Start-Sleep -Milliseconds $SizeCheckIntervalMs
    $info2 = Get-Item $Path -ErrorAction SilentlyContinue
    if (-not $info2) { return $false }
    return ($size1 -eq $info2.Length)
}

function Get-EffectiveRoutingEntry {
    param($RoutingEntry, $AppSettings)
    if (-not $AppSettings.mail.test_mode) { return $RoutingEntry }

    $origTo = if ($RoutingEntry.to) { (@($RoutingEntry.to)) -join ', ' } else { '(none)' }
    $origCc = if ($RoutingEntry.cc) { (@($RoutingEntry.cc)) -join ', ' } else { '' }
    $origDesc = $origTo
    if ($origCc) { $origDesc += " / cc: $origCc" }

    return [pscustomobject]@{
        to      = @([string]$AppSettings.mail.test_recipient)
        cc      = @()
        subject = "[TEST] " + [string]$RoutingEntry.subject
        body    = "※ test_mode=true で送信されています。本来の宛先: $origDesc`n`n" + [string]$RoutingEntry.body
    }
}

# --- run.lock 取得 ---
$staleAfter = [int]$appsettings.watcher.lock_stale_after_minutes
if (Test-Path $lockFile) {
    $existingLock = Get-Item $lockFile -ErrorAction SilentlyContinue
    if ($existingLock) {
        $lockAge = (Get-Date) - $existingLock.LastWriteTime
        if ($lockAge.TotalMinutes -gt $staleAfter) {
            Write-Warning "Stale lock detected ($([math]::Round($lockAge.TotalMinutes,1)) min), removing"
            Remove-Item $lockFile -Force -ErrorAction SilentlyContinue
        } else {
            Write-Host "Another instance is running (lock age: $([math]::Round($lockAge.TotalSeconds,0))s). Exiting."
            exit 0
        }
    }
}
"$PID|$($env:COMPUTERNAME)|$(Get-Date -Format 'o')" | Out-File -FilePath $lockFile -Encoding UTF8 -Force

try {
    $minAge       = [int]$appsettings.watcher.min_file_age_seconds
    $sizeCheckMs  = [int]$appsettings.watcher.size_check_interval_ms

    $candidates = @(Get-ChildItem -Path $InboxPath -Filter "*.pdf" -Recurse -File -ErrorAction SilentlyContinue)
    if ($candidates.Count -eq 0) {
        Write-Verbose "No PDFs found in $InboxPath"
        exit 0
    }

    $pdfs = @()
    foreach ($c in $candidates) {
        if (Test-FileStable -Path $c.FullName -MinAgeSeconds $minAge -SizeCheckIntervalMs $sizeCheckMs) {
            $pdfs += $c
        } else {
            Write-Verbose "Skipping (unstable): $($c.Name)"
        }
    }

    if ($pdfs.Count -eq 0) {
        Write-Verbose "No stable PDFs to process."
        exit 0
    }

    $mode = if ($effectiveDryRun) { "DRY-RUN (no file moves, no send)" }
            elseif ($testMode)    { "LIVE (test_mode: -> test_recipient)" }
            else                  { "LIVE" }
    Write-Host "Found $($pdfs.Count) stable PDF(s) in $InboxPath  [mode: $mode]"

    foreach ($pdf in $pdfs) {
        $original         = $pdf.Name
        $originalFullPath = $pdf.FullName
        $cls              = $null
        $processingPath   = $null
        $outputPath       = $null

        try {
            $subfolderHint = Get-ClassFromSubfolder -PdfPath $originalFullPath -IncomingRoot $InboxPath
            $cls = Get-PdfClass -PdfPath $originalFullPath -SubfolderHint $subfolderHint -Filename $original -Config $appsettings.classification

            # 一次判定: rule-based の暫定値で AI 発火条件を判断
            $expSize = Get-ExpectedSize -Class $cls.Class
            $sizeMismatch = ($expSize -and $cls.PaperSize -ne $expSize -and $cls.PaperSize -ne "unknown")

            # 二次判定: Phase 2 AI Vision フォールバック
            $aiResult = $null
            if ($appsettings.ai.enabled) {
                $shouldTryAi = ($appsettings.ai.trigger_on_unknown -and $cls.Class -eq "unknown") `
                            -or ($appsettings.ai.trigger_on_size_mismatch -and $sizeMismatch)
                if ($shouldTryAi) {
                    $trigger = if ($cls.Class -eq 'unknown') { 'unknown' } else { 'size_mismatch' }
                    Write-Host "    -> AI fallback (trigger: $trigger, provider=$($appsettings.ai.provider))"
                    $aiResult = Invoke-AiClassify -PdfPath $originalFullPath -AppSettings $appsettings
                    if ($aiResult.Success -and -not $appsettings.ai.shadow_mode `
                            -and [double]$aiResult.confidence -ge [double]$appsettings.ai.confidence_threshold) {
                        Write-Host ("    -> AI override: {0} -> {1} (conf={2})" -f $cls.Class, $aiResult.document_type, [math]::Round([double]$aiResult.confidence,2))
                        $cls.Class = [string]$aiResult.document_type
                        $cls.Confidence = [double]$aiResult.confidence
                        $cls.Method = "ai_$($aiResult.provider)"
                        # PaperSize / Orientation は PDF メタデータが信頼できるので AI 値で上書きしない
                        $expSize = Get-ExpectedSize -Class $cls.Class
                    }
                }
            }
            $aiNotesSuffix = if ($aiResult) { " " + (Format-AiNotesForLog -AiResult $aiResult -AppSettings $appsettings) } else { "" }

            # 最終判定: AI 上書き反映後の $cls で expected を確定
            $expOri = $expectedOrientation[$cls.Class]
            $needsRotation = ($cls.Class -and $expOri -and $cls.Orientation -ne $expOri -and $cls.Orientation -ne "unknown")

            $sizeMb = (Get-Item $originalFullPath).Length / 1MB
            $maxMb  = [double]$appsettings.mail.max_attachment_mb

            $reasonNeedCheck = $null
            if ($cls.Mixed) { $reasonNeedCheck = "ページサイズ混在" }
            elseif ($cls.Class -eq "unknown") { $reasonNeedCheck = "分類不能" }
            elseif ($cls.PaperSize -eq "unknown") { $reasonNeedCheck = "想定外サイズ($([math]::Round($cls.WidthPts,0))x$([math]::Round($cls.HeightPts,0))pts)" }
            elseif ($expSize -and $cls.PaperSize -ne $expSize) { $reasonNeedCheck = "サイズ不一致(実=$($cls.PaperSize) 期待=$expSize)" }
            elseif ($sizeMb -gt $maxMb) { $reasonNeedCheck = "容量超過 $([math]::Round($sizeMb,1))MB" }

            $routingEntry    = if ($cls.Class -and -not $reasonNeedCheck) { $routing.$($cls.Class) } else { $null }
            $effectiveRouting = if ($routingEntry) { Get-EffectiveRoutingEntry -RoutingEntry $routingEntry -AppSettings $appsettings } else { $null }
            $plannedDest      = if ($effectiveRouting) { (@($effectiveRouting.to)) -join ';' } else { '(none)' }

            $timestamp  = Get-Date -Format 'yyyyMMdd_HHmmss'
            $baseName   = [System.IO.Path]::GetFileNameWithoutExtension($pdf.Name)
            $sanitized  = ($baseName -replace '[^a-zA-Z0-9_\-\.ぁ-んァ-ヶー一-龯]', '_')
            $plannedNewName = if ($cls.Class -and -not $reasonNeedCheck) { "$($cls.Class)_${timestamp}_${sanitized}.pdf" } else { $original }

            $rotLabel = if ($needsRotation) { '90deg' } else { 'none' }
            Write-Host ("  {0} -> {1} [{2} {3}] conf={4} method={5} rot={6} -> {7}" -f `
                $original, $cls.Class, $cls.PaperSize, $cls.Orientation, $cls.Confidence, $cls.Method, $rotLabel, $plannedDest)

            # ---- DryRun: 何も動かさず計画のみログ ----
            if ($effectiveDryRun) {
                $dryNotes = if ($reasonNeedCheck) {
                    "[DryRun] NeedCheck 予定: $reasonNeedCheck"
                } else {
                    "[DryRun] rotate=$rotLabel 新名=$plannedNewName"
                }
                if ($testMode -and $effectiveRouting) { $dryNotes += " (test_mode 宛先上書き)" }
                $result = if ($reasonNeedCheck) { "DryRun-NeedCheck" } else { "DryRun-OK" }
                Write-LogRow -Original $original -Cls $cls -Result $result -Dest $plannedDest -Notes "$dryNotes$aiNotesSuffix"
                continue
            }

            # ---- 実行モード: 10_Processing へロック取得目的の move ----
            $processingPath = Join-Path $processing $original
            if (Test-Path $processingPath) {
                $stamp = Get-Date -Format 'yyyyMMddHHmmssfff'
                $processingPath = Join-Path $processing "${stamp}_$original"
            }
            Move-Item -Path $originalFullPath -Destination $processingPath -ErrorAction Stop

            # NeedCheck 行きならここで分岐
            if ($reasonNeedCheck) {
                $dest = Join-Path $needCheck $original
                if (Test-Path $dest) { $dest = Join-Path $needCheck "$(Get-Date -Format 'yyyyMMddHHmmssfff')_$original" }
                Move-Item $processingPath $dest -Force
                Write-LogRow -Original $original -Cls $cls -Result "NeedCheck" -Notes "$reasonNeedCheck$aiNotesSuffix"
                continue
            }

            # 向き補正
            if ($needsRotation) {
                Repair-PdfOrientation -PdfPath $processingPath -ExpectedOrientation $expOri -CurrentOrientation $cls.Orientation | Out-Null
                Write-Host "    rotated to $expOri"
                $cls.Orientation = $expOri
            }

            # ファイル名統一して 20_Output へ
            $newName = $plannedNewName
            $outputDir = Join-Path $output $cls.Class
            if (-not (Test-Path $outputDir)) { New-Item -ItemType Directory -Path $outputDir -Force | Out-Null }
            $outputPath = Join-Path $outputDir $newName
            if (Test-Path $outputPath) { $outputPath = Join-Path $outputDir "$(Get-Date -Format 'yyyyMMddHHmmssfff')_$newName" }
            Move-Item $processingPath $outputPath -Force

            if (-not $effectiveRouting) {
                $dest = Join-Path $needCheck (Split-Path $outputPath -Leaf)
                Move-Item $outputPath $dest -Force
                Write-LogRow -Original $original -Cls $cls -Result "NeedCheck" -Notes "routing.json に $($cls.Class) なし$aiNotesSuffix"
                continue
            }

            # メール送信（成功で結果オブジェクトを返す。失敗は throw）
            $sendResult = Send-DocumentMail -RoutingEntry $effectiveRouting -AttachmentPath $outputPath -AppSettings $appsettings -TemplateVars @{
                filename  = Split-Path $outputPath -Leaf
                timestamp = (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')
            }

            if (-not ($sendResult -and $sendResult.Success)) {
                throw "Send-DocumentMail returned non-success result"
            }

            # 送信成功確認後のみ 30_Sent へ
            $sentPath = Join-Path $sent (Split-Path $outputPath -Leaf)
            if (Test-Path $sentPath) { $sentPath = Join-Path $sent "$(Get-Date -Format 'yyyyMMddHHmmssfff')_$(Split-Path $outputPath -Leaf)" }
            Move-Item $outputPath $sentPath -Force

            $notes = $sendResult.Notes
            if ($testMode) { $notes = "[test_mode] $notes" }
            Write-LogRow -Original $original -Cls $cls -Result "OK" -Dest ((@($effectiveRouting.to)) -join ';') -Notes "$notes$aiNotesSuffix"

        } catch {
            Write-Warning "  Error processing ${original}: $_"
            $clsForLog = if ($cls) { $cls } else { @{ Class="error"; PaperSize=""; Orientation=""; Method=""; Confidence=0 } }

            if (-not $effectiveDryRun) {
                $errSource = $null
                foreach ($p in @($processingPath, $outputPath, $originalFullPath)) {
                    if ($p -and (Test-Path $p)) { $errSource = $p; break }
                }
                if ($errSource) {
                    $errDest = Join-Path $errorDir $original
                    if (Test-Path $errDest) { $errDest = Join-Path $errorDir "$(Get-Date -Format 'yyyyMMddHHmmssfff')_$original" }
                    try { Move-Item $errSource $errDest -Force } catch { Write-Warning "  Could not move to errors: $_" }
                }

                if ($appsettings.mail.notify_on_error) {
                    try {
                        Send-ErrorNotification -To $appsettings.mail.notify_on_error `
                            -Subject "[scan-router] エラー: $original" `
                            -Body "ファイル: $original`n`nエラー: $($_.Exception.Message)`n`n詳細: $logFile" `
                            -AppSettings $appsettings
                    } catch {
                        Write-Warning "  Could not send error notification: $_"
                    }
                }
            }
            $errNotes = $_.Exception.Message
            if ($aiNotesSuffix) { $errNotes += $aiNotesSuffix }
            Write-LogRow -Original $original -Cls $clsForLog -Result "Error" -Notes $errNotes
        }
    }

    Write-Host "Done."
} finally {
    if (Test-Path $lockFile) {
        Remove-Item $lockFile -Force -ErrorAction SilentlyContinue
    }
}
