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

# Vector pictures for the metafile probes, written into $Dir: probe.emf and
# probe.wmf drawn through GDI itself (gdi32: rectangle, ellipse, polygon,
# polyline, a Bezier path, bold Arial text), 4 x 3 inches; probe.svg by
# hand, 400 x 300.
function New-ProbeMetafiles([string]$Dir) {
    if (-not ('ProbeGdi' -as [type])) {
        Add-Type -TypeDefinition @'
using System;
using System.IO;
using System.Runtime.InteropServices;
public static class ProbeGdi {
    [StructLayout(LayoutKind.Sequential)] public struct RECT { public int Left, Top, Right, Bottom; }
    [StructLayout(LayoutKind.Sequential)] public struct POINT { public int X, Y; public POINT(int x, int y) { X = x; Y = y; } }
    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)] static extern IntPtr CreateEnhMetaFileW(IntPtr hdc, string file, ref RECT frame, string desc);
    [DllImport("gdi32.dll")] static extern IntPtr CloseEnhMetaFile(IntPtr hdc);
    [DllImport("gdi32.dll")] static extern bool DeleteEnhMetaFile(IntPtr h);
    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)] static extern IntPtr CreateMetaFileW(string file);
    [DllImport("gdi32.dll")] static extern IntPtr CloseMetaFile(IntPtr hdc);
    [DllImport("gdi32.dll")] static extern bool DeleteMetaFile(IntPtr h);
    [DllImport("gdi32.dll")] static extern int SetMapMode(IntPtr hdc, int mode);
    [DllImport("gdi32.dll")] static extern bool SetWindowExtEx(IntPtr hdc, int x, int y, IntPtr old);
    [DllImport("gdi32.dll")] static extern bool SetWindowOrgEx(IntPtr hdc, int x, int y, IntPtr old);
    [DllImport("gdi32.dll")] static extern bool SetViewportExtEx(IntPtr hdc, int x, int y, IntPtr old);
    [DllImport("gdi32.dll")] static extern IntPtr CreatePen(int style, int width, uint color);
    [DllImport("gdi32.dll")] static extern IntPtr CreateSolidBrush(uint color);
    [DllImport("gdi32.dll")] static extern IntPtr GetStockObject(int i);
    [DllImport("gdi32.dll")] static extern IntPtr SelectObject(IntPtr hdc, IntPtr obj);
    [DllImport("gdi32.dll")] static extern bool DeleteObject(IntPtr obj);
    [DllImport("gdi32.dll")] static extern bool Rectangle(IntPtr hdc, int l, int t, int r, int b);
    [DllImport("gdi32.dll")] static extern bool Ellipse(IntPtr hdc, int l, int t, int r, int b);
    [DllImport("gdi32.dll")] static extern bool Polygon(IntPtr hdc, POINT[] pts, int n);
    [DllImport("gdi32.dll")] static extern bool Polyline(IntPtr hdc, POINT[] pts, int n);
    [DllImport("gdi32.dll")] static extern bool MoveToEx(IntPtr hdc, int x, int y, IntPtr old);
    [DllImport("gdi32.dll")] static extern bool PolyBezierTo(IntPtr hdc, POINT[] pts, int n);
    [DllImport("gdi32.dll")] static extern bool BeginPath(IntPtr hdc);
    [DllImport("gdi32.dll")] static extern bool EndPath(IntPtr hdc);
    [DllImport("gdi32.dll")] static extern bool StrokeAndFillPath(IntPtr hdc);
    [DllImport("gdi32.dll")] static extern bool CloseFigure(IntPtr hdc);
    [DllImport("gdi32.dll")] static extern int SetBkMode(IntPtr hdc, int mode);
    [DllImport("gdi32.dll")] static extern uint SetTextColor(IntPtr hdc, uint color);
    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)] static extern IntPtr CreateFontW(int h, int w, int esc, int orient, int weight, uint italic, uint underline, uint strike, uint charset, uint outPrec, uint clipPrec, uint quality, uint pitch, string face);
    [DllImport("gdi32.dll", CharSet = CharSet.Unicode)] static extern bool TextOutW(IntPtr hdc, int x, int y, string s, int n);

    static uint Rgb(int r, int g, int b) { return (uint)(r | (g << 8) | (b << 16)); }

    // The drawing, in logical units of a 4000 x 3000 window.
    static void Draw(IntPtr dc) {
        SetBkMode(dc, 1);  // TRANSPARENT
        IntPtr pen = CreatePen(0, 40, Rgb(31, 56, 100));
        IntPtr old = SelectObject(dc, pen);
        IntPtr blue = CreateSolidBrush(Rgb(68, 114, 196));
        SelectObject(dc, blue);
        Rectangle(dc, 200, 200, 1800, 1300);
        IntPtr orange = CreateSolidBrush(Rgb(237, 125, 49));
        SelectObject(dc, orange);
        Ellipse(dc, 2200, 200, 3800, 1300);
        IntPtr green = CreateSolidBrush(Rgb(112, 173, 71));
        SelectObject(dc, green);
        Polygon(dc, new[] { new POINT(200, 2800), new POINT(1000, 1500), new POINT(1800, 2800) }, 3);
        IntPtr thick = CreatePen(0, 80, Rgb(192, 0, 0));
        SelectObject(dc, thick);
        Polyline(dc, new[] { new POINT(2200, 2800), new POINT(2600, 1600), new POINT(3000, 2400), new POINT(3400, 1600), new POINT(3800, 2800) }, 5);
        SelectObject(dc, pen);
        IntPtr gold = CreateSolidBrush(Rgb(255, 192, 0));
        SelectObject(dc, gold);
        BeginPath(dc);
        MoveToEx(dc, 800, 900, IntPtr.Zero);
        PolyBezierTo(dc, new[] { new POINT(1000, 400), new POINT(1600, 400), new POINT(1400, 900), new POINT(1300, 1150), new POINT(900, 1150), new POINT(800, 900) }, 6);
        CloseFigure(dc);
        EndPath(dc);
        StrokeAndFillPath(dc);
        IntPtr font = CreateFontW(-300, 0, 0, 0, 700, 0, 0, 0, 1, 0, 0, 0, 0, "Arial");
        SelectObject(dc, font);
        SetTextColor(dc, Rgb(0, 0, 0));
        TextOutW(dc, 2350, 600, "EMF 12", 6);
        SelectObject(dc, old);
        DeleteObject(pen); DeleteObject(thick); DeleteObject(blue); DeleteObject(orange);
        DeleteObject(green); DeleteObject(gold); DeleteObject(font);
    }

    // 4 x 3 inches: the frame in 0.01 mm, the window in 1/1000 inch.
    public static void WriteEmf(string path) {
        RECT frame = new RECT { Left = 0, Top = 0, Right = 10160, Bottom = 7620 };
        IntPtr dc = CreateEnhMetaFileW(IntPtr.Zero, path, ref frame, "office-pdf probe");
        SetMapMode(dc, 8);  // MM_ANISOTROPIC
        SetWindowExtEx(dc, 4000, 3000, IntPtr.Zero);
        SetViewportExtEx(dc, 384, 288, IntPtr.Zero);
        Draw(dc);
        DeleteEnhMetaFile(CloseEnhMetaFile(dc));
    }

    // A placeable WMF of 4 x 3 inches (1000 units per inch).
    public static void WriteWmf(string path) {
        string tmp = path + ".raw";
        IntPtr dc = CreateMetaFileW(tmp);
        SetMapMode(dc, 8);
        SetWindowOrgEx(dc, 0, 0, IntPtr.Zero);
        SetWindowExtEx(dc, 4000, 3000, IntPtr.Zero);
        Draw(dc);
        DeleteMetaFile(CloseMetaFile(dc));
        byte[] raw = File.ReadAllBytes(tmp);
        File.Delete(tmp);
        ushort[] head = { 0xCDD7, 0x9AC6, 0, 0, 0, 4000, 3000, 1000, 0, 0 };
        ushort sum = 0;
        foreach (ushort w in head) sum ^= w;
        using (var f = new BinaryWriter(File.Create(path))) {
            foreach (ushort w in head) f.Write(w);
            f.Write(sum);
            f.Write(raw);
        }
    }
}
'@
    }
    [ProbeGdi]::WriteEmf((Join-Path $Dir 'probe.emf'))
    [ProbeGdi]::WriteWmf((Join-Path $Dir 'probe.wmf'))
    $svg = @'
<svg xmlns="http://www.w3.org/2000/svg" width="400" height="300" viewBox="0 0 400 300">
  <rect x="20" y="20" width="160" height="110" fill="#4472C4" stroke="#1F3864" stroke-width="4"/>
  <circle cx="300" cy="75" r="55" fill="#ED7D31"/>
  <g transform="translate(20 150)">
    <path d="M0 130 L80 0 L160 130 Z" fill="#70AD47" stroke="#385723" stroke-width="3" stroke-linejoin="round"/>
  </g>
  <path d="M220 280 C260 140 300 140 340 280" fill="none" stroke="#C00000" stroke-width="8" stroke-linecap="round"/>
  <polyline points="220,170 260,200 300,170 340,200 380,170" fill="none" stroke="#7030A0" stroke-width="4" stroke-dasharray="10 6"/>
  <ellipse cx="100" cy="75" rx="40" ry="20" fill="#FFC000" opacity="1"/>
</svg>
'@
    [IO.File]::WriteAllText((Join-Path $Dir 'probe.svg'), $svg, (New-Object Text.UTF8Encoding $false))
}
