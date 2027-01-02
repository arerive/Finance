#!/bin/sh
# Finance Database System - 1-click launcher (Mac/Linux)
# Starts the localhost server in the background (hidden), then opens your browser.
#
# NO administrator/sudo password is needed, in this order:
#   1. python3 already on this PC            -> use it.
#   2. Portable Python from an earlier run   -> .python-embed/python/bin/python3
#   3. Neither: download a portable CPython build (python-build-standalone)
#      from GitHub and unpack it into .python-embed in THIS folder only -
#      nothing installed system-wide, no sudo. One time only; later runs
#      reuse the folder and work offline.
# Only if that download also fails does it fall back to printing the OS
# installer command (xcode-select / sudo apt-get) and stopping.
cd "$(dirname "$0")" || exit 1

PORTABLE_DIR=".python-embed"

find_python() {
    if [ -x "$PORTABLE_DIR/python/bin/python3" ]; then
        printf '%s\n' "$PORTABLE_DIR/python/bin/python3"
    elif [ -x "$PORTABLE_DIR/python/bin/python3.12" ]; then
        printf '%s\n' "$PORTABLE_DIR/python/bin/python3.12"
    elif command -v python3 >/dev/null 2>&1; then
        printf '%s\n' "python3"
    elif command -v python >/dev/null 2>&1; then
        printf '%s\n' "python"
    fi
}

download_portable() {
    url="$1"
    mkdir -p "$PORTABLE_DIR"
    if command -v curl >/dev/null 2>&1; then
        curl -L --fail -o "$PORTABLE_DIR/python.tar.gz" "$url"
    elif command -v wget >/dev/null 2>&1; then
        wget -O "$PORTABLE_DIR/python.tar.gz" "$url"
    else
        return 1
    fi
}

PY="$(find_python)"

if [ -z "$PY" ]; then
    case "$(uname -s)/$(uname -m)" in
        Darwin/arm64)          TARGET="aarch64-apple-darwin" ;;
        Darwin/x86_64)         TARGET="x86_64-apple-darwin" ;;
        Linux/x86_64)          TARGET="x86_64-unknown-linux-gnu" ;;
        Linux/aarch64|Linux/arm64) TARGET="aarch64-unknown-linux-gnu" ;;
        *)                     TARGET="" ;;
    esac
    if [ -n "$TARGET" ]; then
        URL="https://github.com/astral-sh/python-build-standalone/releases/download/20241016/cpython-3.12.7%2B20241016-${TARGET}-install_only.tar.gz"
        echo "Python 3 not found on this PC - downloading portable Python into .python-embed (no admin rights needed, one time only)..."
        if download_portable "$URL" && tar -xzf "$PORTABLE_DIR/python.tar.gz" -C "$PORTABLE_DIR"; then
            PY="$(find_python)"
        fi
        rm -f "$PORTABLE_DIR/python.tar.gz"
        if [ -z "$PY" ]; then
            echo "Portable Python download failed (no internet, or github.com blocked?)."
        fi
    fi
fi

if [ -z "$PY" ]; then
    echo "Python 3 not found on this PC, and the portable download did not work."
    if [ "$(uname)" = "Darwin" ]; then
        echo "You can install Apple's version with: xcode-select --install"
    else
        echo "Install it with: sudo apt-get install python3   (or your distro's equivalent)"
    fi
    echo "Then run ./AdibaFinance.sh again."
    echo "Tip: you can also just open index.html in this folder in your browser - browser-only import/edit/export works without any server."
    exit 1
fi

# Restart fresh: stop any older server so the latest code runs (a stale
# server would keep serving old data on port 8000).
pkill -f "server\.py" 2>/dev/null
sleep 1
nohup "$PY" server.py >/dev/null 2>&1 &
sleep 1

if command -v open >/dev/null 2>&1; then
    open http://localhost:8000/
elif command -v xdg-open >/dev/null 2>&1; then
    xdg-open http://localhost:8000/
else
    echo "Open http://localhost:8000/ in your browser"
fi
