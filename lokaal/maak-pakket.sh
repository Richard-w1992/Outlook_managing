#!/bin/sh
# Maakt mijn-opvolging-lokaal.zip met alle bestanden die de lokale server nodig heeft.
# Gebruik: sh lokaal/maak-pakket.sh [uitvoermap]
set -e
cd "$(dirname "$0")/.."
OUT="${1:-.}"
python3 - "$OUT" <<'PY'
import sys, zipfile, os
out = os.path.join(sys.argv[1], 'mijn-opvolging-lokaal.zip')
files = ['app.html', 'app.js', 'app.css', 'commands.html', 'index.html', 'version.json']
files += ['assets/' + f for f in sorted(os.listdir('assets'))]
files += ['lokaal/serve.ps1', 'lokaal/start.cmd', 'lokaal/autostart.cmd', 'lokaal/manifest-lokaal.xml', 'lokaal/LEESMIJ-LOKAAL.txt']
with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as z:
    for f in files:
        arc = f[len('lokaal/'):] if f.startswith('lokaal/') else f
        z.write(f, arc)
print(out, len(files), 'bestanden')
PY
