Cardamage minimal bundle (Kivy + Buildozer)

Contains:
- main.py
- assets/car.png (placeholder image)

How to use:
1) Extract into your project root (same folder where buildozer.spec lives)
   so you get:
     ./main.py
     ./assets/car.png

2) In buildozer.spec ensure:
     source.include_exts = py,kv,png,jpg,jpeg,ttf

3) Rebuild:
     source venv/bin/activate
     buildozer -v android debug

4) Install:
     adb install -r bin/cardamage-*-debug.apk
