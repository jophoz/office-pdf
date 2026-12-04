# Helpers for the fixture generators: drive Excel and PowerPoint through COM,
# save the input file and export the reference PDF with Office's own exporter.
# Windows PowerShell 5.1; dot-source from a case's generate.ps1:
#
#     . "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version 2

# Set a COM property under the en-US locale. A plain assignment passes the
# thread's locale, so under pt-BR Excel reads NumberFormat '#,##0.00' as a
# local code and stores '#.##000'; setting CurrentCulture does not help,
# PowerShell 5.1 restores it after each pipeline.
function Set-ComInvariant($Object, [string]$Property, $Value) {
    [void]$Object.GetType().InvokeMember($Property, [Reflection.BindingFlags]::SetProperty,
        $null, $Object, @($Value), [Globalization.CultureInfo]'en-US')
}

function Release-Com($obj) {
    if ($null -ne $obj) {
        [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($obj)
    }
}

# Run $Body with an invisible Excel; Excel quits even when $Body throws.
function Use-Excel([scriptblock]$Body) {
    $xl = New-Object -ComObject Excel.Application
    try {
        $xl.Visible = $false
        $xl.DisplayAlerts = $false
        $xl.ScreenUpdating = $false
        & $Body $xl
    } finally {
        $xl.Quit()
        Release-Com $xl
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

# Run $Body with PowerPoint (it cannot run hidden; presentations open without
# a window).
function Use-PowerPoint([scriptblock]$Body) {
    $pp = New-Object -ComObject PowerPoint.Application
    try {
        & $Body $pp
    } finally {
        $pp.Quit()
        Release-Com $pp
        [GC]::Collect()
        [GC]::WaitForPendingFinalizers()
    }
}

# Save as input.xlsx and export reference.pdf (Standard quality, document
# properties included, print areas honoured), then close.
function Save-Workbook($Workbook, [string]$Dir) {
    $xlsx = Join-Path $Dir 'input.xlsx'
    $pdf = Join-Path $Dir 'reference.pdf'
    Remove-Item $xlsx, $pdf -ErrorAction SilentlyContinue
    $Workbook.SaveAs($xlsx, 51)  # xlOpenXMLWorkbook
    # xlTypePDF, xlQualityStandard, IncludeDocProperties, IgnorePrintAreas
    $Workbook.ExportAsFixedFormat(0, $pdf, 0, $true, $false)
    $Workbook.Close($false)
    Release-Com $Workbook
    Write-Host "  $xlsx"
    Write-Host "  $pdf"
}

# Save as input.pptx and reference.pdf, then close.
function Save-Presentation($Presentation, [string]$Dir) {
    $pptx = Join-Path $Dir 'input.pptx'
    $pdf = Join-Path $Dir 'reference.pdf'
    Remove-Item $pptx, $pdf -ErrorAction SilentlyContinue
    $Presentation.SaveAs($pptx, 24)  # ppSaveAsOpenXMLPresentation
    $Presentation.SaveAs($pdf, 32)   # ppSaveAsPDF
    $Presentation.Close()
    Release-Com $Presentation
    Write-Host "  $pptx"
    Write-Host "  $pdf"
}

# Rewrite parts of a saved package, for what the Office object model cannot
# set: $Edits maps a part name (ppt/slides/slide1.xml) to a scriptblock that
# takes its XML and returns the new one. An edit that changes nothing is an
# error (the pattern no longer matches what Office writes).
function Edit-PackageParts([string]$Path, [hashtable]$Edits) {
    Add-Type -AssemblyName System.IO.Compression
    Add-Type -AssemblyName System.IO.Compression.FileSystem
    $zip = [System.IO.Compression.ZipFile]::Open($Path, 'Update')
    try {
        foreach ($name in $Edits.Keys) {
            $entry = $zip.GetEntry($name)
            if (-not $entry) { throw "no part $name in $Path" }
            $reader = New-Object IO.StreamReader($entry.Open(), [Text.Encoding]::UTF8)
            $xml = $reader.ReadToEnd()
            $reader.Close()
            $new = & $Edits[$name] $xml
            if ($new -ceq $xml) { throw "the edit of $name changed nothing" }
            $entry.Delete()
            $writer = New-Object IO.StreamWriter(
                $zip.CreateEntry($name).Open(), (New-Object Text.UTF8Encoding($false)))
            $writer.Write($new)
            $writer.Close()
        }
    } finally {
        $zip.Dispose()
    }
}

# Replace the first match of $Pattern (a regex) in $Text; throws without a
# match.
function Set-First([string]$Text, [string]$Pattern, [string]$Replacement) {
    $re = New-Object Text.RegularExpressions.Regex($Pattern, 'Singleline')
    if (-not $re.IsMatch($Text)) { throw "no match for $Pattern" }
    $re.Replace($Text, $Replacement, 1)
}

# Export reference.pdf from a saved (and maybe rewritten) input.pptx.
function Export-PresentationPdf($PowerPoint, [string]$Dir) {
    $pptx = Join-Path $Dir 'input.pptx'
    $pdf = Join-Path $Dir 'reference.pdf'
    Remove-Item $pdf -ErrorAction SilentlyContinue
    # ReadOnly, not Untitled, without a window
    $pres = $PowerPoint.Presentations.Open($pptx, -1, 0, 0)
    $pres.SaveAs($pdf, 32)  # ppSaveAsPDF
    $pres.Close()
    Release-Com $pres
    Write-Host "  $pdf"
}

# A scratch directory for source pictures, removed by the caller.
function New-ScratchDir {
    $d = Join-Path ([IO.Path]::GetTempPath()) ("office-pdf-" + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory $d | Out-Null
    $d
}

# A photo-like picture (gradient plus many soft blobs, seeded): JPEG and PNG
# pick different filters on it than on flat colour.
function New-PhotoBitmap([int]$Width, [int]$Height, [int]$Seed = 7) {
    Add-Type -AssemblyName System.Drawing
    $bmp = New-Object Drawing.Bitmap $Width, $Height
    $g = [Drawing.Graphics]::FromImage($bmp)
    $g.SmoothingMode = 'AntiAlias'
    $rect = New-Object Drawing.Rectangle 0, 0, $Width, $Height
    $grad = New-Object Drawing.Drawing2D.LinearGradientBrush $rect, ([Drawing.Color]::FromArgb(30, 60, 140)), ([Drawing.Color]::FromArgb(240, 170, 60)), 35.0
    $g.FillRectangle($grad, $rect)
    $rng = New-Object Random $Seed
    for ($i = 0; $i -lt 4000; $i++) {
        $c = [Drawing.Color]::FromArgb(60, $rng.Next(256), $rng.Next(256), $rng.Next(256))
        $b = New-Object Drawing.SolidBrush $c
        $s = $rng.Next(4, [Math]::Max(8, [int]($Width / 25)))
        $g.FillEllipse($b, $rng.Next($Width), $rng.Next($Height), $s, $s)
        $b.Dispose()
    }
    $g.Dispose()
    $bmp
}

function Save-Jpeg($Bitmap, [string]$Path, [int]$Quality) {
    $codec = [Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' }
    $params = New-Object Drawing.Imaging.EncoderParameters 1
    $params.Param[0] = New-Object Drawing.Imaging.EncoderParameter ([Drawing.Imaging.Encoder]::Quality), ([long]$Quality)
    $Bitmap.Save($Path, $codec, $params)
}
