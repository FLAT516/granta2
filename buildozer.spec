[app]
title = Гранта
package.name = granta
package.domain = org.granta
source.dir = .
source.include_exts = py,png,jpg,kv,atlas,json
version = 1.0
requirements = python3,pyjnius,android,kivy[git+https://github.com/kivy/kivy.git#egg=kivy]
orientation = portrait
fullscreen = 0
p4a.branch = develop

android.sdk_build_tools = 34.0.0
android.api = 34
android.minapi = 24
android.ndk_api = 24
android.archs = arm64-v8a, armeabi-v7a
android.allow_backup = True
android.release_artifact = apk
android.permissions = WRITE_EXTERNAL_STORAGE,READ_EXTERNAL_STORAGE
android.accept_sdk_license = True

[buildozer]
log_level = 2
warn_on_root = 1
