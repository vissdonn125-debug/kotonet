<#
.SYNOPSIS
  PDF をルールベースで分類する関数群
.DESCRIPTION
  Watch-ScanFolder.ps1 からドットソースで読み込まれる。
  保存元サブフォルダ・ファイル名・PDF MediaBox の順に判定する。

  PDF メタデータ取得バックエンド:
    - PdfPig が読み込めれば優先（PS 7 / .NET 6+ 推奨）
    - 失敗時は regex ベースのフォールバック（PS 5.1 でも動作するが、
      圧縮 xref や暗号化 PDF は読めない可能性あり）
#>

$script:PdfBackend = $null
$script:PdfBackendInitialized = $false

function Initialize-PdfBackend {
    if ($script:PdfBackendInitialized) { return }
    $script:PdfBackendInitialized = $true
    $script:PdfBackend = "regex"

    $libPath = Join-Path $PSScriptRoot "Lib"
    $dll = Join-Path $libPath "UglyToad.PdfPig.dll"
    if (Test-Path $dll) {
        try {
            Add-Type -Path $dll -ErrorAction Stop
            # 型解決確認
            $null = [UglyToad.PdfPig.PdfDocument]
            $script:PdfBackend = "pdfpig"
            Write-Verbose "PDF backend: PdfPig"
        } catch {
            Write-Verbose "PdfPig load failed, using regex fallback ($($_.Exception.Message -split "`n" | Select-Object -First 1))"
        }
    } else {
        Write-Verbose "PdfPig DLL not found, using regex fallback"
    }
}

function Get-PdfPageSizePdfPig {
    param([Parameter(Mandatory)][string]$PdfPath)
    $doc = [UglyToad.PdfPig.PdfDocument]::Open($PdfPath)
    try {
        $allPages = @()
        for ($i = 1; $i -le $doc.NumberOfPages; $i++) {
            $p = $doc.GetPage($i)
            $pw = [double]$p.Width
            $ph = [double]$p.Height
            $pr = 0
            try { $pr = [int]$p.Rotation.Value } catch { $pr = 0 }
            if ($pr -eq 90 -or $pr -eq 270) {
                $tmp = $pw; $pw = $ph; $ph = $tmp
            }
            $allPages += @{ Width = $pw; Height = $ph }
        }
        return @{
            Width     = $allPages[0].Width
            Height    = $allPages[0].Height
            Rotation  = 0
            PageCount = $doc.NumberOfPages
            AllPages  = $allPages
        }
    } finally {
        $doc.Dispose()
    }
}

function Get-PdfPageSizeRegex {
    param([Parameter(Mandatory)][string]$PdfPath)
    $bytes = [System.IO.File]::ReadAllBytes($PdfPath)
    # PDF object dictionary はバイナリストリーム部分以外は ASCII。Latin-1 として読めば 1byte=1char。
    $text = [System.Text.Encoding]::GetEncoding('iso-8859-1').GetString($bytes)

    $mediaBoxRegex = [regex]::new('/MediaBox\s*\[\s*(-?\d+(?:\.\d+)?)\s+(-?\d+(?:\.\d+)?)\s+(-?\d+(?:\.\d+)?)\s+(-?\d+(?:\.\d+)?)\s*\]')
    $mediaBoxMatches = $mediaBoxRegex.Matches($text)
    if ($mediaBoxMatches.Count -eq 0) {
        throw "MediaBox not found in $PdfPath (圧縮 xref の可能性あり。PS 7 + PdfPig 利用を検討)"
    }

    $rotateRegex = [regex]::new('/Rotate\s+(\d+)')
    $rotateMatches = $rotateRegex.Matches($text)
    $rotation = if ($rotateMatches.Count -gt 0) { [int]$rotateMatches[0].Groups[1].Value } else { 0 }

    $countRegex = [regex]::new('/Type\s*/Pages\b[\s\S]{0,500}?/Count\s+(\d+)')
    $countMatch = $countRegex.Match($text)
    if (-not $countMatch.Success) {
        $countMatch = ([regex]::new('/Count\s+(\d+)[\s\S]{0,500}?/Type\s*/Pages\b')).Match($text)
    }
    $pageCount = if ($countMatch.Success) { [int]$countMatch.Groups[1].Value } else { $mediaBoxMatches.Count }

    $allPages = @()
    foreach ($m in $mediaBoxMatches) {
        $pw = [double]$m.Groups[3].Value - [double]$m.Groups[1].Value
        $ph = [double]$m.Groups[4].Value - [double]$m.Groups[2].Value
        if ($rotation -eq 90 -or $rotation -eq 270) {
            $tmp = $pw; $pw = $ph; $ph = $tmp
        }
        $allPages += @{ Width = $pw; Height = $ph }
    }

    return @{
        Width     = $allPages[0].Width
        Height    = $allPages[0].Height
        Rotation  = $rotation
        PageCount = $pageCount
        AllPages  = $allPages
    }
}

function Get-PdfPageSize {
    param([Parameter(Mandatory)][string]$PdfPath)
    Initialize-PdfBackend
    if ($script:PdfBackend -eq "pdfpig") {
        return Get-PdfPageSizePdfPig -PdfPath $PdfPath
    }
    return Get-PdfPageSizeRegex -PdfPath $PdfPath
}

function Test-PaperSize {
    param(
        [double]$Width,
        [double]$Height,
        [double]$TargetW,
        [double]$TargetH,
        [double]$TolerancePercent = 5
    )
    $tol = $TolerancePercent / 100
    $matchPortrait = ([math]::Abs($Width - $TargetW) / $TargetW -le $tol) -and `
                     ([math]::Abs($Height - $TargetH) / $TargetH -le $tol)
    $matchLandscape = ([math]::Abs($Width - $TargetH) / $TargetH -le $tol) -and `
                      ([math]::Abs($Height - $TargetW) / $TargetW -le $tol)
    return ($matchPortrait -or $matchLandscape)
}

function Get-PaperSizeName {
    param([double]$Width, [double]$Height, $Config)
    if (Test-PaperSize -Width $Width -Height $Height `
            -TargetW $Config.size_a3_points_width -TargetH $Config.size_a3_points_height `
            -TolerancePercent $Config.tolerance_percent) {
        return "A3"
    }
    if (Test-PaperSize -Width $Width -Height $Height `
            -TargetW $Config.size_a4_points_width -TargetH $Config.size_a4_points_height `
            -TolerancePercent $Config.tolerance_percent) {
        return "A4"
    }
    return "unknown"
}

function Get-Orientation {
    param([double]$Width, [double]$Height)
    if ($Width -gt $Height) { return "landscape" } else { return "portrait" }
}

function Get-ClassFromSubfolder {
    param([string]$PdfPath, [string]$IncomingRoot)
    $normPdf = [System.IO.Path]::GetFullPath($PdfPath).TrimEnd('\','/')
    $normRoot = [System.IO.Path]::GetFullPath($IncomingRoot).TrimEnd('\','/')
    if (-not $normPdf.StartsWith($normRoot, [System.StringComparison]::OrdinalIgnoreCase)) {
        return $null
    }
    $rel = $normPdf.Substring($normRoot.Length).TrimStart('\','/')
    $parts = $rel -split '[\\/]'
    if ($parts.Length -ge 2) {
        $sub = $parts[0].ToLower()
        switch ($sub) {
            "drawing"  { return "drawing" }
            "estimate" { return "estimate" }
            "order"    { return "order" }
            "other"    { return "other" }
            default    { return $null }
        }
    }
    return $null
}

function Get-ClassFromFilename {
    param([string]$Filename)
    if ($Filename -match '(?i)(drawing|^drw[_\-]|図面|zumen)') { return "drawing" }
    if ($Filename -match '(?i)(estimate|quote|^est[_\-]|見積|mitsumori)') { return "estimate" }
    if ($Filename -match '(?i)(order|^po[_\-]|^ord[_\-]|注文|chumon)') { return "order" }
    return $null
}

function Test-PageSizeMixed {
    param([array]$AllPages, $Config)
    if ($AllPages.Count -le 1) { return $false }
    $firstSize = Get-PaperSizeName -Width $AllPages[0].Width -Height $AllPages[0].Height -Config $Config
    foreach ($p in $AllPages[1..($AllPages.Count - 1)]) {
        $sz = Get-PaperSizeName -Width $p.Width -Height $p.Height -Config $Config
        if ($sz -ne $firstSize) { return $true }
    }
    return $false
}

function Get-PdfClass {
    param(
        [Parameter(Mandatory)][string]$PdfPath,
        [string]$SubfolderHint,
        [Parameter(Mandatory)][string]$Filename,
        [Parameter(Mandatory)]$Config
    )

    $size = Get-PdfPageSize -PdfPath $PdfPath
    $paperSize = Get-PaperSizeName -Width $size.Width -Height $size.Height -Config $Config
    $orientation = Get-Orientation -Width $size.Width -Height $size.Height
    $mixed = Test-PageSizeMixed -AllPages $size.AllPages -Config $Config

    $result = @{
        Class       = "unknown"
        PaperSize   = $paperSize
        Orientation = $orientation
        Confidence  = 0.0
        Method      = "none"
        WidthPts    = [math]::Round($size.Width, 1)
        HeightPts   = [math]::Round($size.Height, 1)
        PageCount   = $size.PageCount
        Mixed       = $mixed
    }

    if ($mixed) {
        $result.Method = "size_mixed"
        return $result
    }

    if ($SubfolderHint) {
        $result.Class = $SubfolderHint
        $result.Confidence = 1.0
        $result.Method = "subfolder"
        return $result
    }

    $cls = Get-ClassFromFilename -Filename $Filename
    if ($cls) {
        $result.Class = $cls
        $result.Confidence = 0.9
        $result.Method = "filename"
        return $result
    }

    if ($paperSize -eq "A3") {
        $result.Class = "drawing"
        $result.Confidence = 0.6
        $result.Method = "size"
        return $result
    }
    if ($paperSize -eq "A4") {
        $result.Class = "estimate"
        $result.Confidence = 0.5
        $result.Method = "size"
        return $result
    }

    return $result
}
