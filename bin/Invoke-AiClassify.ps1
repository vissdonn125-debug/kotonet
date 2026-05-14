<#
.SYNOPSIS
  Phase 2: AI Vision API による文書分類フォールバック
.DESCRIPTION
  Watch-ScanFolder.ps1 からドットソースで読み込まれる。
  ルール判定で unknown / サイズ不一致になった PDF を AI に投げて分類する。

  プロバイダ:
    - anthropic: Claude Vision (Anthropic API)
    - mock: テスト用固定応答 (estimate / A4 / portrait / conf=0.95)
    - openai / azure_openai: 未実装 (将来用スタブ)

  注意:
    - PDF 1 ページ目を Ghostscript で PNG 化して送信
    - 機密性確認: 業務図面・見積書を外部 API に送るリスクを社内ルールで判断
    - API キーは環境変数（appsettings.ai.api_key_env）から読む
    - shadow_mode=true なら AI 結果を記録するが分類には使わない
    - 1 日のコール数を logs/ai-quota-YYYY-MM-DD.json で記録
#>

function Get-ClassificationPrompt {
    return @'
あなたは日本の中小企業向けの文書分類アシスタントです。
添付した画像はスキャン PDF の 1 ページ目です。以下のいずれかに分類してください。

カテゴリ:
- drawing: 図面 (技術図面・部品図・組立図・寸法線・縮尺・図面番号が見える)
- estimate: 見積書 (御見積・見積金額・税込合計・見積番号が見える)
- order: 注文書 (発注書・注文書・注文番号が見える)
- other: 上記いずれでもない (請求書・契約書・名刺・写真など)

下記スキーマの JSON のみを出力してください。前後の説明文は一切出力しないでください。

{
  "document_type": "drawing | estimate | order | other",
  "paper_size": "A3 | A4 | unknown",
  "orientation": "portrait | landscape",
  "confidence": 0.00,
  "reason": "判断理由を日本語 60 文字以内で"
}
'@
}

function Resolve-GhostscriptExe {
    param($AppSettings)
    $cfg = $AppSettings.ai.ghostscript_exe
    if ($cfg -and $cfg -ne "auto") {
        if (Test-Path $cfg) { return $cfg }
        throw "Ghostscript not found at configured path: $cfg"
    }
    foreach ($name in @("gswin64c", "gswin32c", "gs")) {
        $cmd = Get-Command $name -ErrorAction SilentlyContinue
        if ($cmd) { return $cmd.Source }
    }
    throw "Ghostscript not found in PATH (gswin64c / gswin32c / gs)"
}

function Convert-PdfFirstPageToPng {
    param(
        [Parameter(Mandatory)][string]$PdfPath,
        [Parameter(Mandatory)][string]$OutputPath,
        [int]$Dpi = 200,
        [int]$MaxDimPx = 2000,
        $AppSettings
    )
    $gs = Resolve-GhostscriptExe -AppSettings $AppSettings
    $args = @(
        "-dNOPAUSE", "-dBATCH", "-dQUIET", "-dSAFER",
        "-sDEVICE=png16m",
        "-r$Dpi",
        "-dFirstPage=1", "-dLastPage=1",
        "-dDownScaleFactor=1",
        "-sOutputFile=$OutputPath",
        $PdfPath
    )
    & $gs @args
    if ($LASTEXITCODE -ne 0) {
        throw "Ghostscript failed (exit $LASTEXITCODE)"
    }
    if (-not (Test-Path $OutputPath)) {
        throw "Output PNG not created: $OutputPath"
    }
}

function Get-AiQuotaPath {
    $logsDir = Join-Path (Split-Path -Parent $PSScriptRoot) "logs"
    if (-not (Test-Path $logsDir)) { New-Item -ItemType Directory -Path $logsDir -Force | Out-Null }
    return Join-Path $logsDir "ai-quota-$(Get-Date -Format 'yyyy-MM-dd').json"
}

function Get-AiQuotaUsedToday {
    $path = Get-AiQuotaPath
    if (Test-Path $path) {
        try {
            $data = Get-Content $path -Raw -Encoding UTF8 | ConvertFrom-Json
            return [int]$data.count
        } catch { return 0 }
    }
    return 0
}

function Add-AiQuotaCount {
    $path = Get-AiQuotaPath
    $newCount = (Get-AiQuotaUsedToday) + 1
    $obj = [pscustomobject]@{ date = (Get-Date -Format 'yyyy-MM-dd'); count = $newCount }
    $json = $obj | ConvertTo-Json -Compress
    [System.IO.File]::WriteAllText($path, $json, [System.Text.UTF8Encoding]::new($false))
}

function Invoke-AnthropicClassify {
    param(
        [Parameter(Mandatory)][string]$PngPath,
        [Parameter(Mandatory)]$AppSettings
    )
    $apiKey = [Environment]::GetEnvironmentVariable($AppSettings.ai.api_key_env)
    if (-not $apiKey) { throw "API key not in env var: $($AppSettings.ai.api_key_env)" }

    $imageBytes = [System.IO.File]::ReadAllBytes($PngPath)
    $imageBase64 = [Convert]::ToBase64String($imageBytes)
    $prompt = Get-ClassificationPrompt

    $body = @{
        model = $AppSettings.ai.model
        max_tokens = 300
        messages = @(
            @{
                role = "user"
                content = @(
                    @{
                        type = "image"
                        source = @{ type = "base64"; media_type = "image/png"; data = $imageBase64 }
                    },
                    @{ type = "text"; text = $prompt }
                )
            }
        )
    } | ConvertTo-Json -Depth 10

    $headers = @{
        "x-api-key" = $apiKey
        "anthropic-version" = $AppSettings.ai.anthropic_version
        "content-type" = "application/json"
    }

    $response = Invoke-RestMethod -Uri $AppSettings.ai.api_endpoint -Method Post `
        -Headers $headers -Body $body -TimeoutSec ([int]$AppSettings.ai.request_timeout_sec)

    $textOutput = [string]$response.content[0].text
    $jsonMatch = [regex]::Match($textOutput, '\{[\s\S]*\}')
    if (-not $jsonMatch.Success) {
        throw "AI response did not contain JSON: $($textOutput.Substring(0, [Math]::Min(200, $textOutput.Length)))"
    }
    $parsed = $jsonMatch.Value | ConvertFrom-Json

    return @{
        Success       = $true
        document_type = [string]$parsed.document_type
        paper_size    = [string]$parsed.paper_size
        orientation   = [string]$parsed.orientation
        confidence    = [double]$parsed.confidence
        reason        = [string]$parsed.reason
        provider      = "anthropic"
        model         = $AppSettings.ai.model
    }
}

function Invoke-MockClassify {
    param([Parameter(Mandatory)]$AppSettings)
    return @{
        Success       = $true
        document_type = "estimate"
        paper_size    = "A4"
        orientation   = "portrait"
        confidence    = 0.95
        reason        = "[mock] テスト固定応答"
        provider      = "mock"
        model         = "mock-v1"
    }
}

function Invoke-AiClassify {
    <#
    .SYNOPSIS
      AI Vision API で PDF を分類する。
    .DESCRIPTION
      クォータチェック → PDF→PNG 変換 → API 呼び出し → JSON 解析。
      失敗時は @{ Success=$false; ... } を返す（throw しない）。
    #>
    param(
        [Parameter(Mandatory)][string]$PdfPath,
        [Parameter(Mandatory)]$AppSettings
    )

    if (-not $AppSettings.ai.enabled) {
        return @{ Success = $false; Skipped = $true; SkipReason = "ai.enabled=false" }
    }

    $usedToday = Get-AiQuotaUsedToday
    $maxPerDay = [int]$AppSettings.ai.max_calls_per_day
    if ($usedToday -ge $maxPerDay) {
        return @{ Success = $false; Skipped = $true; SkipReason = "Daily quota exceeded ($usedToday/$maxPerDay)" }
    }

    $provider = $AppSettings.ai.provider
    try {
        switch ($provider) {
            "mock" {
                # mock は PNG 変換も Ghostscript も不要
                Add-AiQuotaCount
                return Invoke-MockClassify -AppSettings $AppSettings
            }
            "anthropic" {
                $tmpDir = Join-Path $env:TEMP "scan-router-ai"
                if (-not (Test-Path $tmpDir)) { New-Item -ItemType Directory -Path $tmpDir -Force | Out-Null }
                $tmpPng = Join-Path $tmpDir ("ai-{0}.png" -f ([System.IO.Path]::GetFileNameWithoutExtension($PdfPath)))
                if (Test-Path $tmpPng) { Remove-Item $tmpPng -Force }
                try {
                    Convert-PdfFirstPageToPng -PdfPath $PdfPath -OutputPath $tmpPng `
                        -Dpi ([int]$AppSettings.ai.image_dpi) `
                        -MaxDimPx ([int]$AppSettings.ai.image_max_dim_px) `
                        -AppSettings $AppSettings
                    $result = Invoke-AnthropicClassify -PngPath $tmpPng -AppSettings $AppSettings
                    Add-AiQuotaCount
                    return $result
                } finally {
                    Remove-Item $tmpPng -Force -ErrorAction SilentlyContinue
                }
            }
            "openai"       { throw "openai provider not implemented yet" }
            "azure_openai" { throw "azure_openai provider not implemented yet" }
            default        { throw "Unknown AI provider: $provider" }
        }
    } catch {
        return @{
            Success = $false
            Failed  = $true
            Error   = [string]$_.Exception.Message
            provider = $provider
        }
    }
}

function Format-AiNotesForLog {
    <#
    .SYNOPSIS
      AI 結果をログ Notes 列に書く 1 行サマリーに整形する。
    #>
    param(
        $AiResult,
        $AppSettings
    )
    if (-not $AiResult) { return "" }
    if ($AiResult.Skipped) { return "[AI skipped: $($AiResult.SkipReason)]" }
    if ($AiResult.Failed)  { return "[AI failed: $($AiResult.Error -replace '[\r\n,]', ' ')]" }
    if (-not $AiResult.Success) { return "[AI: 不明な結果]" }

    $confRound = [math]::Round([double]$AiResult.confidence, 2)
    $base = "AI=$($AiResult.document_type) conf=$confRound provider=$($AiResult.provider)"
    if (-not $AppSettings.ai.log_response_summary_only) {
        $reason = ($AiResult.reason -replace '[\r\n,]', ' ')
        if ($reason.Length -gt 60) { $reason = $reason.Substring(0, 60) }
        $base += " reason=$reason"
    }
    if ($AppSettings.ai.shadow_mode) { return "[shadow] $base" }
    return "[$base]"
}
