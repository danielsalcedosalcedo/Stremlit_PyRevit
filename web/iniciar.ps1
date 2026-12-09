# Compila la interfaz (si falta) y levanta el tablero en http://127.0.0.1:8000
$ErrorActionPreference = "Stop"
$web = $PSScriptRoot

if (-not (Test-Path "$web\frontend\dist\index.html")) {
    Push-Location "$web\frontend"
    npm install
    npm run build
    Pop-Location
}

Set-Location (Split-Path $web)
Start-Process "http://127.0.0.1:8000"
py -m uvicorn web.api:server --port 8000
