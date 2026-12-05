# -*- mode: python ; coding: utf-8 -*-
from PyInstaller.utils.hooks import collect_all

datas = [('podarca.ico', '.'), ('podarca.png', '.')]
binaries, hiddenimports = [], []
# Paquetes con librerías nativas o archivos de datos propios
for paquete in ('curl_cffi', 'playwright', 'customtkinter'):
    d, b, h = collect_all(paquete)
    datas += d
    binaries += b
    hiddenimports += h

a = Analysis(['podarca.py'], pathex=[], binaries=binaries, datas=datas,
             hiddenimports=hiddenimports, excludes=[])
pyz = PYZ(a.pure)
exe = EXE(pyz, a.scripts, a.binaries, a.datas, [], name='PodArca',
          icon='podarca.ico', console=False, upx=False)
