@echo off
setlocal
set "DIR=%~dp0"
set "VENV=%DIR%venv"

echo.
echo ============================================================
echo   Bot Esculapio Soft - Certificaciones SOAT v2.1
echo   Generacion masiva de certificados medicos
echo ============================================================
echo.

python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] Python no encontrado. Instala Python 3.10 o superior.
    pause & exit /b 1
)
for /f "tokens=*" %%v in ('python --version') do echo [OK] %%v

if not exist "%VENV%\Scripts\python.exe" (
    echo Creando entorno virtual...
    python -m venv "%VENV%"
    if errorlevel 1 (
        echo [ERROR] No se pudo crear el entorno virtual.
        pause & exit /b 1
    )
    echo [OK] Entorno virtual creado.
)

echo Actualizando pip...
"%VENV%\Scripts\python.exe" -m pip install --upgrade pip --quiet

echo Instalando dependencias...
"%VENV%\Scripts\python.exe" -m pip install -r "%DIR%requirements.txt" --quiet
if errorlevel 1 (
    echo [ERROR] No se pudieron instalar las dependencias. Revisa el internet.
    pause & exit /b 1
)

if not exist "%DIR%downloads" mkdir "%DIR%downloads"
if not exist "%DIR%templates" mkdir "%DIR%templates"
if not exist "%DIR%static" mkdir "%DIR%static"

echo.
echo [OK] Todo listo.
echo.
echo Iniciando servidor en: http://localhost:5050
echo Abriendo navegador...
echo.
echo Presiona Ctrl+C para detener el servidor.
echo.

"%VENV%\Scripts\python.exe" "%DIR%app.py"

pause
