#!/usr/bin/env bash
# Builds the add-in and assembles the installable zip: release/WorkbookTabs-<version>.zip
#   WorkbookTabs/Install.cmd, Uninstall.cmd, README.txt
#   WorkbookTabs/files/WorkbookTabs64.dll, WorkbookTabs32.dll, Install.ps1, Uninstall.ps1
set -euo pipefail
cd "$(dirname "$0")"
VERSION=1.0.0

./build.sh

STAGE=build/package/WorkbookTabs
rm -rf build/package
mkdir -p "$STAGE/files" release
crlf() { sed 's/\r*$/\r/' "$1" > "$2"; }   # Windows line endings for the text files
crlf installer/Install.cmd "$STAGE/Install.cmd"
crlf installer/Uninstall.cmd "$STAGE/Uninstall.cmd"
crlf installer/README.txt "$STAGE/README.txt"
crlf installer/Install.ps1 "$STAGE/files/Install.ps1"
crlf installer/Uninstall.ps1 "$STAGE/files/Uninstall.ps1"
cp build/x64/WorkbookTabs64.dll build/x86/WorkbookTabs32.dll "$STAGE/files/"

OUT="release/WorkbookTabs-$VERSION.zip"
rm -f "$OUT"
python3 - "$OUT" <<'EOF'
import os, sys, zipfile
out = sys.argv[1]
with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
    for root, dirs, files in os.walk("build/package"):
        dirs.sort()
        for name in sorted(files):
            full = os.path.join(root, name)
            z.write(full, os.path.relpath(full, "build/package"))
EOF
echo "created $OUT"
