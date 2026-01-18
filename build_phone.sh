#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"

if [ -x ".venv/bin/buildozer" ]; then
  BOZ=".venv/bin/buildozer"
elif [ -x "venv/bin/buildozer" ]; then
  BOZ="venv/bin/buildozer"
else
  BOZ="buildozer"
fi

OUTDIR="/mnt/e/ubunta/apks"
mkdir -p "$OUTDIR"

cp -f buildozer_phone.spec buildozer.spec

rm -rf .buildozer bin

$BOZ -v android debug

APK="$(ls -t bin/*.apk | head -n 1)"
cp -f "$APK" "$OUTDIR/phone.apk"

echo
echo "OK: $OUTDIR/phone.apk"
ls -lah "$APK"
ls -lah "$OUTDIR/phone.apk"
