# build.ps1 - Genera el .exe para las tiendas (ejecutar UNA vez, en una PC con Python 3.10+ instalado)
#
# Uso (PowerShell, desde la carpeta del proyecto):
#     .\build.ps1
# Si PowerShell bloquea el script:  Set-ExecutionPolicy -Scope Process Bypass   y vuelve a ejecutarlo.

$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

if (-not (Test-Path ".venv")) { py -m venv .venv }
$py = ".\.venv\Scripts\python.exe"

& $py -m pip install --upgrade pip
& $py -m pip install -r requirements.txt pyinstaller

Write-Host "`n== Pruebas de equivalencia con los bots originales ==" -ForegroundColor Cyan
& $py -m unittest discover -s tests
if ($LASTEXITCODE -ne 0) { throw "Las pruebas fallaron: no se genera el .exe." }

Write-Host "`n== Generando DonBelisarioInventario.exe ==" -ForegroundColor Cyan
& .\.venv\Scripts\pyinstaller.exe --noconsole --onefile --name DonBelisarioInventario app.py

# Paquete listo para copiar a cada tienda
$dest = "dist\DonBelisarioTienda"
New-Item -ItemType Directory -Force $dest | Out-Null
Copy-Item "dist\DonBelisarioInventario.exe" $dest -Force
Copy-Item "config.ini.example" $dest -Force
Copy-Item "datos_demo" "$dest\datos_demo" -Recurse -Force
Compress-Archive -Path "$dest\*" -DestinationPath "dist\DonBelisarioTienda.zip" -Force

Write-Host "`nListo: dist\DonBelisarioTienda.zip  (el .exe no necesita Python ni OpenRPA ni Excel)" -ForegroundColor Green
