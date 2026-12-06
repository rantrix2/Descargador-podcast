@echo off
setlocal
cd /d "%~dp0"
title Crear PodArca.exe

if not exist podarca.py ( echo No encuentro podarca.py en esta carpeta: %CD% & goto error )
if not exist podarca.spec ( echo No encuentro podarca.spec en esta carpeta: %CD% & goto error )
if not exist requirements.txt ( echo No encuentro requirements.txt en esta carpeta: %CD% & goto error )

rem --- Buscar un Python 3.10 o superior que funcione de verdad ---
set "PY="
for %%C in ("py -3" "python" "python3") do (
    if not defined PY (
        %%~C -c "import sys; sys.exit(0 if sys.version_info >= (3, 10) else 1)" >nul 2>&1 && set "PY=%%~C"
    )
)
if not defined PY (
    echo.
    echo No se ha encontrado un Python 3.10 o superior que funcione.
    echo.
    echo Esto es lo que ve el sistema:
    where py 2>nul
    where python 2>nul
    py -0p 2>nul
    echo.
    echo Instala Python desde https://www.python.org/downloads/ y marca "Add python.exe to PATH".
    echo Si usas Anaconda o Miniforge, ejecuta este archivo desde "Anaconda Prompt".
    goto error
)
echo Usando:
%PY% --version
%PY% -c "import sys; print(sys.executable)"

rem --- Dependencias ---
echo.
echo [1/3] Instalando dependencias...
%PY% -m pip install -r requirements.txt pyinstaller
if errorlevel 1 (
    echo.
    echo Ha fallado la instalacion de dependencias. Mira el mensaje de arriba.
    goto error
)

rem --- Compilar ---
echo.
echo [2/3] Creando el ejecutable (tarda unos minutos)...
if exist dist\PodArca.exe del /q dist\PodArca.exe
%PY% -m PyInstaller --noconfirm --clean podarca.spec
if errorlevel 1 (
    echo.
    echo Ha fallado la compilacion. Mira el mensaje de arriba.
    goto error
)
if not exist dist\PodArca.exe ( echo No se ha generado dist\PodArca.exe & goto error )

rem --- Resultado ---
echo.
echo [3/3] Comprobando el resultado...
for %%F in (dist\PodArca.exe) do echo Tamano: %%~zF bytes
certutil -hashfile dist\PodArca.exe SHA256

echo.
echo ================================================
echo  Listo: dist\PodArca.exe
echo  Pruebalo antes de publicarlo y subelo a una
echo  Release de GitHub (no con git add).
echo ================================================
pause
exit /b 0

:error
echo.
echo No se pudo generar el ejecutable.
echo Si necesitas ayuda, copia aqui todo el texto de esta ventana.
pause
exit /b 1
