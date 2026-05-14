<#
.SYNOPSIS
  PDF をルールベースで分類する関数群
.DESCRIPTION
  Watch-ScanFolder.ps1 からドットソースで読み込まれる。
  保存元サブフォルダ・ファイル名・PDF MediaBox の順に判定する。
#>

$script:PdfPigLoaded = $false

function Initialize-PdfPig {
    if ($script:PdfPigLoaded) { return }
    $libPath = Join-Path $PSScriptRoot "Lib"
    $dll = Join-Path $libPath "UglyToad.PdfPig.dll"
    if (-not (Test-Path $dll)) {
        throw "PdfPig DLL not found at $dll. Run bin\Setup.ps1 first."
    }
    Add-Type -Path $dll
    $script:PdfPigLoaded = $true
}

function Get-PdfPageSize {
    param([Parameter(Mandatory)][string]$PdfPath)
    Initialize-PdfPig
    $doc = [UglyToad.PdfPig.PdfDocument]::Open($PdfPath)
    try {
        $page = $doc.GetPage(1)
        $w = [double]$page.Width
        $h = [double]$page.Height
        $rot = 0
        try { $rot = [int]$page.Rotation.Value } catch { $rot = 0 }
        if ($rot -eq 90 -or $rot -eq 270) {
            $tmp = $w; $w = $h; $h = $tmp
        }
        $pageSizes = @()
        for ($i = 1; $i -le $doc.NumberOfPages; $i++) {
            $p = $doc.GetPage($i)
            $pw = [double]$p.Width
            $ph = [double]$p.Height
            $pr = 0
            try { $pr = [int]$p.Rotation.Value } catch { $pr = 0 }
            if ($pr -eq 90 -or $pr -eq 270) {
                $tmp = $pw; $pw = $ph; $ph = $tmp
            }
            $pageSizes += @{ Width = $pw; Height = $ph }
        }
        return @{
            Width = $w
            Height = $h
            Rotation = $rot
            PageCount = $doc.NumberOfPages
            AllPages = $pageSizes
        }
    } finally {
        $doc.Dispose()
    }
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
