[app]
title = Car Damage
package.name = cardamage
package.domain = org.school

version = 0.2
version.code = 2

source.dir = .
source.include_exts = py,kv,png,jpg,jpeg,ttf,json,xlsx
source.include_patterns = assets/*,data/*,ui/*.py
source.exclude_dirs = venv,.venv,__pycache__,.buildozer,bin

requirements = python3,kivy,openpyxl,et_xmlfile,pyjnius,android,cython==0.29.36

android.permissions =
orientation = portrait
fullscreen = 1

android.api = 34
android.minapi = 23

# ТЕЛЕФОН
android.archs = arm64-v8a

android.package_format = apk
android.log_level = 2
