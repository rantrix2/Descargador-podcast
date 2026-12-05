@echo off
cd /d "%~dp0"
python -m pip install -r requirements.txt pyinstaller || goto error
python -m PyInstaller --noconfirm podarca.spec || goto error
echo.
echo Listo: dist\PodArca.exe
pause
exit /b 0
:error
echo.
echo No se pudo generar el ejecutable.
pause
exit /b 1
