[app]
title = Marz SMS
package.name = marzsms
package.domain = ir.marzbani
source.dir = .
source.include_exts = py,kv,txt,md,png,jpg,atlas
source.exclude_dirs = tests,.github,__pycache__,.buildozer,bin
version = 1.1.0
requirements = python3,kivy,pyjnius,arabic-reshaper,python-bidi
orientation = portrait
fullscreen = 0

# The app does not request SEND_SMS. It opens the device SMS composer
# for one selected contact, and the user must press Send manually.
android.api = 36
android.minapi = 24
android.ndk = 28c
android.archs = arm64-v8a
android.accept_sdk_license = True

# Use the stable python-for-android branch for this Buildozer release.
p4a.branch = master

[buildozer]
log_level = 2
warn_on_root = 1
