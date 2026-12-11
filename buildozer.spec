[app]
title = ScrapCalc Pro
package.name = scrapcalcpro
package.domain = com.scrapcalc
source.dir = .
source.include_exts = py,kv,png,jpg,jpeg,atlas,json,txt,csv,pdf
version = 2.0.0
requirements = python3,kivy
orientation = portrait
fullscreen = 0

# Android build settings
android.api = 35
android.minapi = 23
android.archs = arm64-v8a, armeabi-v7a
android.accept_sdk_license = True
android.allow_backup = True

# Keep the app's data in its private application storage.
android.private_storage = True

[buildozer]
log_level = 2
warn_on_root = 1
