#!/bin/sh
# SPDX-License-Identifier: Apache-2.0
# LibreOffice dla X-Office na serwerze XBPM (Linux, macOS). Uruchom: sh install-libreoffice.sh
set -eu

found() { command -v soffice >/dev/null 2>&1 || command -v libreoffice >/dev/null 2>&1 \
  || [ -x /Applications/LibreOffice.app/Contents/MacOS/soffice ]; }

if found; then
  echo "LibreOffice jest już zainstalowany. Nic nie robię."
  exit 0
fi

SUDO=""
[ "$(id -u)" -eq 0 ] || SUDO="sudo"

if [ "$(uname)" = "Darwin" ]; then
  command -v brew >/dev/null 2>&1 || { echo "Zainstaluj LibreOffice ze strony https://www.libreoffice.org/download/"; exit 1; }
  CMD="brew install --cask libreoffice"
elif command -v apt-get >/dev/null 2>&1; then
  CMD="$SUDO apt-get install -y libreoffice-writer-nogui libreoffice-calc-nogui fonts-dejavu fonts-liberation"
elif command -v dnf >/dev/null 2>&1; then
  CMD="$SUDO dnf install -y libreoffice-writer libreoffice-calc dejavu-sans-fonts liberation-fonts"
elif command -v apk >/dev/null 2>&1; then
  CMD="$SUDO apk add libreoffice-writer libreoffice-calc font-dejavu font-liberation"
elif command -v zypper >/dev/null 2>&1; then
  CMD="$SUDO zypper install -y libreoffice-writer libreoffice-calc dejavu-fonts liberation-fonts"
else
  echo "Nie znam menedżera pakietów. Zainstaluj LibreOffice ze strony https://www.libreoffice.org/download/"
  exit 1
fi

echo "Zostanie wykonane: $CMD"
printf "Kontynuować? [t/N] "
read -r answer
case "$answer" in [tTyY]*) ;; *) echo "Przerwano."; exit 1 ;; esac
$CMD

found && echo "Gotowe. X-Office zobaczy LibreOffice od razu." || { echo "Instalacja się nie powiodła."; exit 1; }
