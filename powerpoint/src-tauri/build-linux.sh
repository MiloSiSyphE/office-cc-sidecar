#!/usr/bin/env bash
# Optional cross-build. Requires rustup target x86_64-pc-windows-gnu and MinGW-w64.
set -euo pipefail
cd "$(dirname "$0")"
if test -r "$HOME/.cargo/env"; then . "$HOME/.cargo/env"; fi
if test -d "$HOME/.local/share/pplive/mingw/usr/bin"; then
    export PATH="$HOME/.local/share/pplive/mingw/usr/bin:$PATH"
fi
cargo build --release --target x86_64-pc-windows-gnu "$@"
out="${CARGO_TARGET_DIR:-target}/x86_64-pc-windows-gnu/release"
# The Windows GNU target uses the dynamically linked x64 WebView2 loader.
if ! test -s "$out/WebView2Loader.dll"; then
    loader=$(find "$out/build" -type f -path '*/out/x64/WebView2Loader.dll' -print -quit)
    test -n "$loader" && cp "$loader" "$out/"
fi
test -s "$out/WebView2Loader.dll" && test -s "$out/PowerPointLive.exe"
