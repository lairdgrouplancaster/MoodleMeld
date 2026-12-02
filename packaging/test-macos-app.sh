#!/bin/bash
# Exercise the extracted app outside the source tree, with only the macOS system PATH.
set -euo pipefail
app=$1
arch=$2
executable="$app/Contents/MacOS/MoodleMeld"
test "$(uname -m)" = "$arch"
lipo "$executable" -verify_arch "$arch"
codesign --verify --deep --strict "$app"
resources="$app/Contents/Resources"
test -s "$resources/LICENSE"
test -s "$resources/THIRD-PARTY-NOTICES.txt"
test -s "$resources/licences/PyMuPDF/COPYING"
cd "$(dirname "$app")"
env -i HOME="$HOME" PATH=/usr/bin:/bin:/usr/sbin:/sbin TMPDIR="$TMPDIR" "$executable" &
pid=$!
trap 'kill "$pid" 2>/dev/null || true' EXIT

# Loading the packaged TkDND library happens inside the real app when the Tk
# window is created. Its presence here catches both missing and wrong-arch dylibs.
for attempt in {1..30}; do
    kill -0 "$pid"
    libraries=$(/usr/sbin/lsof -Fn -p "$pid" || true)
    if grep -E 'MoodleMeld\.app/Contents/.*/libtkdnd[^/]*\.dylib$' <<< "$libraries" >/dev/null; then
        sleep 2
        kill -0 "$pid"
        echo "Launched the standalone $arch app with its bundled drag-and-drop library."
        exit 0
    fi
    sleep 1
done
echo "MoodleMeld did not load its drag-and-drop library." >&2
printf '%s\n' "$libraries" >&2
exit 1
