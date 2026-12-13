# Installation de l'Imprimante reMarkable (Windows 11, Word 365/2016+). Word doit être FERMÉ. Dans ce dossier :
#   powershell -ExecutionPolicy Bypass -File .\installer.ps1
# 1. environnement Python (.venv)   2. config.json   3. macro dans Normal.dotm + raccourci Ctrl+Alt+Maj+R   4. jumelage   5. tests
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot
Set-Location $root

if (Get-Process WINWORD -ErrorAction SilentlyContinue) { throw "Fermez Word (toutes les fenêtres) puis relancez l'installation." }

Write-Host "1/5 Environnement Python..." -ForegroundColor Cyan
$py = $null
foreach ($v in @("3.12", "3.13", "3.11")) { try { & py "-$v" --version *> $null; if ($LASTEXITCODE -eq 0) { $py = $v; break } } catch {} }
if (-not $py) { throw "Python 3.11+ introuvable. Installez-le : winget install Python.Python.3.12" }
if (-not (Test-Path ".venv\Scripts\python.exe")) { & py "-$py" -m venv .venv }
& .venv\Scripts\python.exe -m pip install --upgrade pip --quiet
& .venv\Scripts\python.exe -m pip install -r requirements.txt --quiet
if ($LASTEXITCODE -ne 0) { throw "Installation des dépendances impossible" }

Write-Host "2/5 config.json..." -ForegroundColor Cyan
if (-not (Test-Path "config.json")) { Copy-Item "config\config.example.json" "config.json" } else { Write-Host "   config.json existe déjà : inchangé." }

Write-Host "3/5 Macro Word..." -ForegroundColor Cyan
$bas = Join-Path $env:TEMP "ImprimanteRemarkable.bas"
# VBA lit les modules en ANSI : on convertit depuis l'UTF-8 du dépôt
$src = (Get-Content "word\ImprimanteRemarkable.bas" -Raw -Encoding UTF8).Replace("__RACINE__", $root)
[IO.File]::WriteAllText($bas, $src, [Text.Encoding]::GetEncoding(1252))
$key = "HKCU:\Software\Microsoft\Office\16.0\Word\Security"
if (-not (Test-Path $key)) { New-Item $key -Force | Out-Null }
$old = (Get-ItemProperty $key -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
Set-ItemProperty $key -Name AccessVBOM -Value 1 -Type DWord   # le temps d'importer le module, puis rétabli
$word = New-Object -ComObject Word.Application
try {
  $nt = $word.NormalTemplate
  $proj = $nt.VBProject
  foreach ($c in @($proj.VBComponents)) { if ($c.Name -eq "ImprimanteRemarkable") { $proj.VBComponents.Remove($c) } }
  $null = $proj.VBComponents.Import($bas)
  $word.CustomizationContext = $nt
  # Ctrl+Alt+Maj+R  (wdKeyControl 512, wdKeyAlt 1024, wdKeyShift 256, R = 82) ; catégorie macro = 2
  $code = $word.BuildKeyCode(512, 1024, 256, 82)
  $null = $word.KeyBindings.Add(2, "ImprimerVersRemarkable", $code)
  $nt.Save()
  Write-Host "   Macro « ImprimerVersRemarkable » installée dans Normal.dotm, raccourci Ctrl+Alt+Maj+R." -ForegroundColor Green
} finally {
  $word.Quit([ref]0)
  [void][Runtime.InteropServices.Marshal]::ReleaseComObject($word)
  if ($null -eq $old) { Remove-ItemProperty $key -Name AccessVBOM -ErrorAction SilentlyContinue } else { Set-ItemProperty $key -Name AccessVBOM -Value $old -Type DWord }
  Remove-Item $bas -ErrorAction SilentlyContinue
}

Write-Host "4/5 Tablette..." -ForegroundColor Cyan
$cfg = Get-Content "config.json" -Raw -Encoding UTF8 | ConvertFrom-Json
if ($cfg.jeton_remarkable -and (Test-Path $cfg.jeton_remarkable)) { Write-Host "   Jumelage existant utilisé : $($cfg.jeton_remarkable)" -ForegroundColor Green }
elseif (Test-Path "data\remarkable.json") { Write-Host "   Déjà jumelée." }
else {
  # l'agent de tâches est peut-être déjà jumelé : on réutilise son jeton plutôt que de jumeler à nouveau
  $agent = Read-Host "   Dossier de l'agent de tâches (ex. C:\ToDo\Personal-projects\agent-taches), ou Entrée pour jumeler la tablette"
  $jeton = if ($agent) { Join-Path $agent.Trim('"') "data\remarkable.json" } else { "" }
  if ($jeton -and (Test-Path $jeton)) {
    $cfg.jeton_remarkable = (Resolve-Path $jeton).Path
    [IO.File]::WriteAllText((Join-Path $root "config.json"), ($cfg | ConvertTo-Json), (New-Object Text.UTF8Encoding $false))
    Write-Host "   Jumelage de l'agent de tâches réutilisé." -ForegroundColor Green
  } else {
    if ($agent) { Write-Host "   Pas de jumelage trouvé là : nouveau jumelage." -ForegroundColor Yellow }
    & .venv\Scripts\python.exe -m app.jumeler
  }
}

Write-Host "5/5 Tests..." -ForegroundColor Cyan
& .venv\Scripts\python.exe -m pytest -q tests

Write-Host ""
Write-Host "Terminé. Dans Word : Ctrl+Alt+Maj+R, ou ajoutez le bouton (voir README, « Bouton dans Word »)." -ForegroundColor Green
