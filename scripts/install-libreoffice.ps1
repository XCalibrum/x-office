# SPDX-License-Identifier: Apache-2.0
# LibreOffice dla X-Office na serwerze XBPM (Windows). Uruchom: powershell -ExecutionPolicy Bypass -File install-libreoffice.ps1
$ErrorActionPreference = 'Stop'

function Test-Office {
    (Get-Command soffice -ErrorAction SilentlyContinue) -or
    (Test-Path "$env:ProgramFiles\LibreOffice\program\soffice.exe") -or
    (Test-Path "${env:ProgramFiles(x86)}\LibreOffice\program\soffice.exe")
}

if (Test-Office) { Write-Host 'LibreOffice jest już zainstalowany. Nic nie robię.'; exit 0 }

if (-not (Get-Command winget -ErrorAction SilentlyContinue)) {
    Write-Host 'Brak winget. Pobierz instalator z https://www.libreoffice.org/download/ i uruchom go.'
    exit 1
}
Write-Host 'Zostanie wykonane: winget install TheDocumentFoundation.LibreOffice (dla wszystkich użytkowników)'
if ((Read-Host 'Kontynuować? [t/N]') -notmatch '^[tTyY]') { Write-Host 'Przerwano.'; exit 1 }
winget install --id TheDocumentFoundation.LibreOffice -e --scope machine --accept-package-agreements --accept-source-agreements

if (Test-Office) { Write-Host 'Gotowe. X-Office zobaczy LibreOffice od razu.' }
else { Write-Host 'Instalacja się nie powiodła.'; exit 1 }
