#!/usr/bin/env bash
set -euo pipefail

cd "$(dirname "$0")"

echo "== ПАТЧ: Python2 long -> Python3 int (Kivy + pyjnius) =="
echo "[*] Папка проекта: $(pwd)"

python3 - <<'PY'
from pathlib import Path
import re

root = Path(".")

# Файлы Kivy (иногда всплывает long в cython-частях)
kivy_targets = list(root.glob(".buildozer/**/kivy/**/weakproxy.pyx"))

# Файлы pyjnius (важно: pxi/pyx + conversion/utils и др.)
pyjnius_targets = []
pyjnius_targets += list(root.glob(".buildozer/**/pyjnius*/**/pyjnius/jnius/*.pxi"))
pyjnius_targets += list(root.glob(".buildozer/**/pyjnius*/**/pyjnius/jnius/*.pyx"))
pyjnius_targets += list(root.glob(".buildozer/**/pyjnius*/**/pyjnius/jnius/*.py"))

targets = list(dict.fromkeys(kivy_targets + pyjnius_targets))  # unique preserve order

if not targets:
    print("❌ Не нашёл файлов в .buildozer для патча.")
    print("   Сначала запусти: buildozer -v android debug (чтобы создалась .buildozer),")
    print("   потом снова: ./fix_all_long_errors.sh")
    raise SystemExit(1)

# Патчи: максимально безопасно — только места где long используется как python-тип
replacements = [
    # isinstance(x, long)  -> isinstance(x, int)
    (re.compile(r"\bisinstance\(\s*([^,()]+?)\s*,\s*long\s*\)"), r"isinstance(\1, int)"),

    # isinstance(x, (int, long)) / (long, int) -> isinstance(x, int)
    (re.compile(r"\bisinstance\(\s*([^,()]+?)\s*,\s*\(\s*int\s*,\s*long\s*\)\s*\)"), r"isinstance(\1, int)"),
    (re.compile(r"\bisinstance\(\s*([^,()]+?)\s*,\s*\(\s*long\s*,\s*int\s*\)\s*\)"), r"isinstance(\1, int)"),

    # На всякий случай: (int, long, ...) в кортеже типов -> убрать long
    (re.compile(r"\(\s*int\s*,\s*long\s*,\s*"), "(int, "),
    (re.compile(r"\(\s*long\s*,\s*int\s*,\s*"), "(int, "),
    (re.compile(r",\s*long\s*\)"), ")"),  # (int, long) -> (int)
]

def backup(p: Path):
    b = p.with_suffix(p.suffix + ".bak")
    if not b.exists():
        b.write_text(p.read_text(encoding="utf-8", errors="ignore"), encoding="utf-8")

patched_files = 0
patched_total = 0

for p in targets:
    txt = p.read_text(encoding="utf-8", errors="ignore")
    orig = txt

    for rx, rep in replacements:
        txt, n = rx.subn(rep, txt)
        patched_total += n

    if txt != orig:
        backup(p)
        p.write_text(txt, encoding="utf-8")
        patched_files += 1
        print(f"✅ patched: {p}")
    else:
        # полезно видеть, что файл проверен
        pass

print(f"\nГотово. Изменено файлов: {patched_files}, замен сделано: {patched_total}")
print("Если сделаешь 'buildozer android clean' — .buildozer пересоздастся, патч надо запускать снова.")
PY

echo
echo "== Дальше запускай сборку =="
echo "buildozer -v android debug"
