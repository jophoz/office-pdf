# Prints tests/fixtures/ENVIRONMENT.md: the Office build and the settings that
# change how references export (picture compression, locale).

$ErrorActionPreference = 'Stop'
$cfg = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration' -ErrorAction SilentlyContinue

function Show-Options([string]$App) {
    $k = "HKCU:\Software\Microsoft\Office\16.0\$App\Options"
    if (-not (Test-Path $k)) { return "- $App`: sem chave Options (padrões do Office)" }
    $p = (Get-ItemProperty $k).PSObject.Properties |
        Where-Object { $_.Name -match 'compress|dpi|resol|pict|image' }
    if (-not $p) { return "- $App`: nenhuma opção de imagem alterada (padrões do Office)" }
    ($p | ForEach-Object { "- $App`: $($_.Name) = $($_.Value)" }) -join "`n"
}

@"
# Ambiente das referências

Gerado por ``tools/office-export/environment.ps1`` junto com as fixtures.

- Office: $($cfg.ProductReleaseIds) $($cfg.VersionToReport) ($($cfg.Platform))
- Windows: $([Environment]::OSVersion.VersionString)
- Localidade: $((Get-Culture).Name), interface $((Get-UICulture).Name)
- Exportação: ``Workbook.ExportAsFixedFormat`` qualidade Standard; ``Presentation.SaveAs`` ``ppSaveAsPDF``

Opções de imagem (Arquivo > Opções > Avançado > Tamanho e qualidade da imagem):

$(Show-Options 'Excel')
$(Show-Options 'PowerPoint')
"@
