#!/usr/bin/env bash
# Sideload: legt manifest.xml in den Add-in-Ordner von Excel für Mac.
# Danach Excel komplett beenden (Cmd+Q) und neu starten.
set -euo pipefail
cd "$(dirname "$0")"
WEF="$HOME/Library/Containers/com.microsoft.Excel/Data/Documents/wef"
mkdir -p "$WEF"
cp manifest.xml "$WEF/refjump.manifest.xml"
echo "Installiert nach: $WEF/refjump.manifest.xml"
echo "Excel neu starten -> Start/Home-Tab -> Add-ins -> Meine Add-ins -> RefJump."
