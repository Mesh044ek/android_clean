#!/usr/bin/env bash
set -euo pipefail
cd "$(dirname "$0")"

# buildozer из venv/.venv если есть
if [ -x ".venv/bin/buildozer" ]; then
  BOZ=".venv/bin/buildozer"
elif [ -x "venv/bin/buildozer" ]; then
  BOZ="venv/bin/buildozer"
else
  BOZ="buildozer"
fi

OUTDIR="/mnt/e/ubunta/apks"
mkdir -p "$OUTDIR"

# IMPORTANT: buildozer читает только buildozer.spec
cp -f buildozer_emu.spec buildozer.spec

# чистим руками
rm -rf .buildozer bin

# сборка под эмулятор x86_64
$BOZ -v android debug

APK="$(ls -t bin/*.apk | head -n 1)"
cp -f "$APK" "$OUTDIR/emu.apk"

echo
echo "OK: $OUTDIR/emu.apk"
ls -lah "$APK"
ls -lah "$OUTDIR/emu.apk"
