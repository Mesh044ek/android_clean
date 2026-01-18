#!/bin/bash
set -euo pipefail

PROJECT_ROOT="/home/mihan/android_clean"
APK_PATH="${PROJECT_ROOT}/bin/cardamage-0.2-arm64-v8a-debug.apk"
ADB="/mnt/c/Users/mihan/AppData/Local/Android/Sdk/platform-tools/adb.exe"
DEVICE_ID="RFCX9138JJF"
LOG_DIR="${PROJECT_ROOT}/logs"
mkdir -p "${LOG_DIR}"

timestamp=$(date +"%Y%m%d_%H%M%S")
LOG_FILE="${LOG_DIR}/phone_run_${timestamp}.log"

echo "[INFO] Using APK: ${APK_PATH}"
if [[ ! -f "${APK_PATH}" ]]; then
    echo "[ERROR] APK not found at ${APK_PATH}"
    exit 1
fi

echo "[INFO] Restarting adb server..."
"${ADB}" kill-server >/dev/null 2>&1 || true
"${ADB}" start-server

echo "[INFO] Installing APK on device ${DEVICE_ID}..."
"${ADB}" -s "${DEVICE_ID}" install -r "${APK_PATH}"

echo "[INFO] Launching app via monkey..."
"${ADB}" -s "${DEVICE_ID}" shell monkey -p org.school.cardamage -c android.intent.category.LAUNCHER 1

echo "[INFO] Capturing logcat (filtered) into ${LOG_FILE}"
echo "[INFO] Press Ctrl+C when you collected enough logs."
"${ADB}" -s "${DEVICE_ID}" logcat -c
"${ADB}" -s "${DEVICE_ID}" logcat -v time | tee "${LOG_FILE}"
