#!/usr/bin/env bash
# Hostet die Add-in-Dateien lokal unter https://localhost:3000.
# Muss laufen, solange du das Add-in in Excel nutzt (sonst: GitHub Pages, siehe README).
set -euo pipefail
cd "$(dirname "$0")"
CERTS="$HOME/.office-addin-dev-certs"
if [ ! -f "$CERTS/localhost.crt" ]; then
  echo "Installiere vertrauenswürdiges Dev-Zertifikat für localhost (fragt nach Passwort) …"
  npx --yes office-addin-dev-certs install
fi
npx --yes http-server . -p 3000 -S -C "$CERTS/localhost.crt" -K "$CERTS/localhost.key" -c-1 --cors
