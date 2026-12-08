#!/usr/bin/env bash
# Setzt die Basis-URL, unter der die Add-in-Dateien gehostet werden, im Manifest.
#   ./configure.sh https://<dein-user>.github.io/refjump
#   ./configure.sh https://localhost:3000            (Standard / lokal)
set -euo pipefail
cd "$(dirname "$0")"
NEW="${1:?Bitte Basis-URL angeben, z. B. https://<user>.github.io/refjump}"
NEW="${NEW%/}"
case "$NEW" in https://*) ;; *) echo "Office-Add-ins brauchen HTTPS." >&2; exit 1 ;; esac
OLD=$(grep -o 'https://[^"]*/taskpane.html' manifest.xml | head -1 | sed 's#/taskpane.html##')
sed -i.bak "s#${OLD}#${NEW}#g" manifest.xml && rm -f manifest.xml.bak
echo "Manifest zeigt jetzt auf: ${NEW}"
