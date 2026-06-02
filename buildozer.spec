[app]
title = Express Consumo OC
package.name = expressconsumooc
package.domain = org.bymaicon
source.dir = .
source.include_exts = py,png,jpg,jpeg,webp,kv,ttf,txt,pdf,xlsx,ini
source.exclude_dirs = tests,bin,build,.git,__pycache__,.github
version = 1.0.0
orientation = portrait
fullscreen = 0
icon.filename = %(source.dir)s/assets/icon.png

# Bibliotecas do app - todas compatíveis com APK (sem pandas/numpy/reportlab/pdfplumber)
requirements = python3,kivy==2.3.0,pyjnius,android,plyer,pypdf==4.3.1,openpyxl==3.1.5,fpdf==1.7.2

presplash.filename = %(source.dir)s/assets/presplash.png
android.presplash_color = #020818
android.permissions = READ_EXTERNAL_STORAGE,WRITE_EXTERNAL_STORAGE
android.api = 33
android.minapi = 26
android.ndk_api = 26
android.ndk = 25b
android.archs = arm64-v8a
android.accept_sdk_license = True
android.private_storage = True

# Permite abrir documentos pelo seletor nativo e salvar em pasta escolhida via SAF.
android.add_src =
android.add_jars =
android.gradle_dependencies =

[buildozer]
log_level = 2
warn_on_root = 0
