#!/usr/bin/env bash
# Runs the fake-Excel test harness (test/fakeexcel.cpp) against the 64-bit and the 32-bit add-in
# under Wine, in normal and in "pessimistic" mode.
# Requirements (Ubuntu 24.04): mingw-w64 wine64 wine32:i386 xvfb
set -euo pipefail
ROOT=$(cd "$(dirname "$0")/.." && pwd)
WORK=${WORK:-$ROOT/build/winetest}
mkdir -p "$WORK"

cd "$ROOT" && ./build.sh
FLAGS=(-std=c++17 -O1 -Wall -Wno-unused-parameter -Wno-missing-field-initializers -Wno-cast-function-type
       -DUNICODE -D_UNICODE)
LIBS=(-static -lole32 -loleaut32 -luuid -lgdi32 -luser32 -ladvapi32)
x86_64-w64-mingw32-g++ "${FLAGS[@]}" test/fakeexcel.cpp -o "$WORK/fakeexcel64.exe" "${LIBS[@]}"
i686-w64-mingw32-g++ "${FLAGS[@]}" test/fakeexcel.cpp -o "$WORK/fakeexcel32.exe" "${LIBS[@]}"

export DISPLAY=${DISPLAY:-:99} WINEDEBUG=-all WINEDLLOVERRIDES="mscoree=d;mshtml=d"
if ! pgrep -f "Xvfb $DISPLAY" >/dev/null; then
    Xvfb "$DISPLAY" -screen 0 1700x1100x24 -nolisten tcp >/dev/null 2>&1 &
    sleep 1
fi
# Ubuntu's wineserver 9.0 crashes ("free(): invalid pointer") when /run/user/<uid> is missing,
# and also when WINEPREFIX is set - so the prefixes are selected through HOME below.
mkdir -p "/run/user/$(id -u)" 2>/dev/null || true
unset WINEPREFIX

winpath() { echo "Z:$1" | tr / '\\'; }
status=0
for bits in 64 32; do
    export HOME="$WORK/home$bits"
    if [ "$bits" = 64 ]; then
        export WINEARCH=win64 WINELOADER=/usr/lib/wine/wine64; WINE=/usr/lib/wine/wine64; DLL="$ROOT/build/x64/WorkbookTabs64.dll"
    else
        export WINEARCH=win32; unset WINELOADER; WINE=wine; DLL="$ROOT/build/x86/WorkbookTabs32.dll"
    fi
    if [ ! -d "$HOME/.wine" ]; then
        mkdir -p "$HOME"
        "$WINE" wineboot -i >/dev/null 2>&1 || true
        # A virtual desktop makes window placement and maximising deterministic.
        "$WINE" reg add 'HKCU\Software\Wine\Explorer' /v Desktop /d Default /f >/dev/null
        "$WINE" reg add 'HKCU\Software\Wine\Explorer\Desktops' /v Default /d 1600x1000 /f >/dev/null
        wineserver -k || true
        sleep 2
    fi
    "$WINE" regsvr32 /s "$(winpath "$DLL")"
    # Windows merges HKCU\Software\Classes into the class registry; Wine does not, so mirror it.
    KEY='HKLM\Software\Classes\CLSID\{CC654D52-4670-4117-97E4-ED048A962179}\InprocServer32'
    "$WINE" reg add "$KEY" /ve /d "$(winpath "$DLL")" /f >/dev/null
    "$WINE" reg add "$KEY" /v ThreadingModel /d Apartment /f >/dev/null
    # The first run starts without what an earlier run learned (Excel draws its own title bars);
    # the second one starts with it.
    "$WINE" reg delete 'HKCU\Software\WorkbookTabs' /v OfficeTitleBarSeen /f >/dev/null 2>&1 || true
    for mode in normal pessimistic; do
        args=(); [ "$mode" = pessimistic ] && args=(--pessimistic --raise-desk)
        out="$WORK/result-$bits-$mode.txt"
        (cd "$WORK" && "$WINE" "$(winpath "$WORK/fakeexcel$bits.exe")" "${args[@]}") >"$out" 2>&1 || status=1
        echo "$bits-bit, $mode: $(grep RESULT "$out" || echo 'no result (see '"$out"')')"
        grep '^FAIL' "$out" || true
    done
    wineserver -k || true
done
exit $status
