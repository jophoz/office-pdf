# Regenerate the fixtures: runs every tests/fixtures/<format>/<case>/generate.ps1
# (or only -Case <name>), then records the Office environment.
#
#     powershell -NoProfile -ExecutionPolicy Bypass -File tools\office-export\generate-all.ps1 [-Case probe-wrap]
#
# Close Excel and PowerPoint first: COM may otherwise attach to the open
# instance.

param([string]$Case)

$ErrorActionPreference = 'Stop'
$root = Resolve-Path "$PSScriptRoot\..\.."
$running = Get-Process EXCEL, POWERPNT -ErrorAction SilentlyContinue
if ($running) {
    throw "Close Excel/PowerPoint first (running: $($running.Name -join ', '))"
}

$scripts = Get-ChildItem "$root\tests\fixtures\*\*\generate.ps1" |
    Where-Object { -not $Case -or $_.Directory.Name -eq $Case }
if (-not $scripts) { throw "no generate.ps1 found for '$Case'" }

$failed = @()
foreach ($s in $scripts) {
    Write-Host "$($s.Directory.Parent.Name)/$($s.Directory.Name)"
    & powershell -NoProfile -ExecutionPolicy Bypass -File $s.FullName
    if ($LASTEXITCODE -ne 0) { $failed += $s.Directory.Name }
}

$environment = (& "$PSScriptRoot\environment.ps1" | Out-String).TrimEnd() + "`n"
# UTF-8 without BOM (Set-Content -Encoding UTF8 writes one in PowerShell 5.1).
[IO.File]::WriteAllText("$root\tests\fixtures\ENVIRONMENT.md", $environment, (New-Object Text.UTF8Encoding $false))

# Office shuts down asynchronously after Quit(): give it a moment.
for ($i = 0; $i -lt 30; $i++) {
    $left = Get-Process EXCEL, POWERPNT -ErrorAction SilentlyContinue
    if (-not $left) { break }
    Start-Sleep -Milliseconds 500
}
if ($left) { Write-Warning "Office processes still running: $($left.Id -join ', ')" }
if ($failed) { throw "failed: $($failed -join ', ')" }
