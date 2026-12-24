# probe-embedded-fonts: fonts the presentation carries (p:embeddedFontLst,
# ppt/fonts/*.fntdata: Embedded OpenType compressed with MicroType Express).
# Two OFL fonts from google/fonts are installed for the current user only
# while PowerPoint builds and exports the deck, then removed, so the
# converter finds them only in the file:
# - Fauna One (it has a regular face only): slide 1
# - Poppins, its Bold face alone: slide 2, bold text and regular text (with
#   only the bold face, PowerPoint draws the regular text with it)
# Calibri, a system font, is not embedded (PowerPoint leaves it out).
#
# Measures (docs/MEASUREMENTS.md, "Fontes embutidas"): which embedded face
# each run is drawn with (the PDF's font names); the first baselines, for
# the line split of faces with USE_TYPO_METRICS (both set it); the decoder
# reads both fntdata parts (pptx-pdf tests).

. "$PSScriptRoot\..\..\..\..\tools\office-export\common.ps1"

$fonts = [ordered]@{
    'Fauna One Regular (TrueType)' = 'https://github.com/google/fonts/raw/main/ofl/faunaone/FaunaOne-Regular.ttf'
    'Poppins Bold (TrueType)'      = 'https://github.com/google/fonts/raw/main/ofl/poppins/Poppins-Bold.ttf'
}
$userFonts = Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\Fonts'
$registry = 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Fonts'

Add-Type -Namespace OfficePdf -Name Gdi -MemberDefinition @'
[DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
public static extern int AddFontResourceEx(string name, uint fl, System.IntPtr res);
[DllImport("gdi32.dll", CharSet = CharSet.Unicode)]
public static extern bool RemoveFontResourceEx(string name, uint fl, System.IntPtr res);
'@

foreach ($name in $fonts.Keys) {
    $file = Split-Path $fonts[$name] -Leaf
    if (Test-Path (Join-Path $env:WINDIR "Fonts\$file")) {
        throw "$file is installed for every user: the deck would not test the embedded copy"
    }
}

$installed = @()
try {
    New-Item -ItemType Directory -Force $userFonts | Out-Null
    foreach ($name in $fonts.Keys) {
        $path = Join-Path $userFonts (Split-Path $fonts[$name] -Leaf)
        Invoke-WebRequest -UseBasicParsing $fonts[$name] -OutFile $path
        New-ItemProperty -Path $registry -Name $name -Value $path -PropertyType String -Force | Out-Null
        if ([OfficePdf.Gdi]::AddFontResourceEx($path, 0, [IntPtr]::Zero) -eq 0) { throw "AddFontResourceEx $path" }
        $installed += , @($name, $path)
    }

    Use-PowerPoint {
        param($pp)
        $pres = $pp.Presentations.Add(0)  # without a window

        function Add-Box($Slide, [double]$Top, [string]$Text, [string]$Font, [double]$Size, [bool]$Bold) {
            $tb = $Slide.Shapes.AddTextbox(1, 40, $Top, 880, 60)
            $tr = $tb.TextFrame2.TextRange
            $tr.Text = $Text
            $tr.Font.Name = $Font
            $tr.Font.Size = $Size
            $tr.Font.Bold = [int]$Bold * -1
        }

        $s1 = $pres.Slides.Add(1, 12)  # ppLayoutBlank
        Add-Box $s1 30 'Fauna One, embutida no arquivo' 'Fauna One' 40 $false
        Add-Box $s1 110 ('Ação, coração e açúcar: a fonte vem do próprio PPTX, comprimida em ' +
            'MicroType Express, e o texto quebra em mais de uma linha dentro da caixa.') 'Fauna One' 22 $false
        Add-Box $s1 300 'Calibri, do sistema' 'Calibri' 28 $false

        $s2 = $pres.Slides.Add(2, 12)
        Add-Box $s2 30 'Poppins em negrito' 'Poppins' 40 $true
        Add-Box $s2 120 'Poppins pedida regular: só o negrito foi embutido' 'Poppins' 28 $false
        Add-Box $s2 220 'Mistura: Calibri e Poppins' 'Calibri' 28 $false
        $mix = $s2.Shapes.Item($s2.Shapes.Count).TextFrame2.TextRange.Characters(20, 7)
        $mix.Font.Name = 'Poppins'
        $mix.Font.Bold = -1

        $pptx = Join-Path $PSScriptRoot 'input.pptx'
        $pdf = Join-Path $PSScriptRoot 'reference.pdf'
        Remove-Item $pptx, $pdf -ErrorAction SilentlyContinue
        $pres.SaveAs($pptx, 24, -1)  # ppSaveAsOpenXMLPresentation, EmbedTrueTypeFonts
        $pres.SaveAs($pdf, 32)       # ppSaveAsPDF
        $pres.Close()
        Release-Com $pres
        Write-Host "  $pptx"
        Write-Host "  $pdf"
    }
} finally {
    foreach ($font in $installed) {
        [OfficePdf.Gdi]::RemoveFontResourceEx($font[1], 0, [IntPtr]::Zero) | Out-Null
        Remove-ItemProperty -Path $registry -Name $font[0] -ErrorAction SilentlyContinue
        Remove-Item $font[1] -ErrorAction SilentlyContinue
    }
}

Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [System.IO.Compression.ZipFile]::OpenRead((Join-Path $PSScriptRoot 'input.pptx'))
$parts = @($zip.Entries | Where-Object { $_.FullName -like 'ppt/fonts/*' }).Count
$zip.Dispose()
if ($parts -lt 2) { throw "only $parts embedded font parts: PowerPoint did not embed the fonts" }
