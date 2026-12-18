#!/usr/bin/env bash
# Cross-compiles the add-in for 64-bit and 32-bit Excel with mingw-w64 (Linux or MSYS2).
# Output: build/x64/WorkbookTabs64.dll and build/x86/WorkbookTabs32.dll (no runtime dependencies).
set -euo pipefail
cd "$(dirname "$0")"

SRCS=(src/addin.cpp src/disp.cpp src/host.cpp src/log.cpp src/manager.cpp src/settings.cpp src/strip.cpp)
CXXFLAGS=(-std=c++17 -O2 -Wall -Wextra -Wno-unused-parameter -Wno-missing-field-initializers
          -Wno-cast-function-type -fno-strict-aliasing -DUNICODE -D_UNICODE)
LDFLAGS=(-shared -static -static-libgcc -static-libstdc++ -s -Wl,--enable-stdcall-fixup -Wl,--subsystem,windows)
LIBS=(-lole32 -loleaut32 -luuid -lcomctl32 -lgdi32 -luser32 -lshell32 -ladvapi32)

build() {
    local arch=$1 prefix=$2 name=$3; shift 3
    mkdir -p "build/$arch"
    "${prefix}-windres" src/version.rc -O coff -o "build/$arch/version.o"
    "${prefix}-g++" "${CXXFLAGS[@]}" "${SRCS[@]}" "build/$arch/version.o" src/WorkbookTabs.def \
        -o "build/$arch/$name" "${LDFLAGS[@]}" "$@" "${LIBS[@]}"
    echo "built build/$arch/$name"
}

build x64 x86_64-w64-mingw32 WorkbookTabs64.dll
build x86 i686-w64-mingw32 WorkbookTabs32.dll -Wl,--kill-at
