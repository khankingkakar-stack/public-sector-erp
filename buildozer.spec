[app]
title = Public Sector ERP
package.name = publicsectorerp
package.domain = org.waleedkhanbazai
source.dir = .
source.include_exts = py,png,jpg,kv,atlas,json,db
version = 16.0.0

requirements = python3==3.11.6,hostpython3==3.11.6,kivy==2.3.0,charset_normalizer==3.4.1,plyer,pillow,openpyxl,et_xmlfile

icon.filename = %(source.dir)s/assets/logo.png
presplash.filename = %(source.dir)s/assets/logo.png

orientation = portrait
fullscreen = 0

android.permissions = INTERNET,ACCESS_NETWORK_STATE,ACCESS_FINE_LOCATION,ACCESS_COARSE_LOCATION

android.api = 34
android.minapi = 24
android.ndk = 25b
android.accept_sdk_license = True
android.archs = arm64-v8a

[buildozer]
log_level = 2
warn_on_root = 1
