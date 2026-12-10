@echo off
title Reparar SUA - THREED32.OCX
color 0A
echo ============================================
echo   REPARANDO SUA - THREED32.OCX
echo ============================================
echo.

net session >nul 2>&1
if %errorLevel% neq 0 (
    echo ERROR: Ejecuta como ADMINISTRADOR.
    pause & exit /b 1
)

:: --- PASO 1: Verificar MSVBVM60.DLL (dependencia clave) ---
echo [1/4] Verificando MSVBVM60.DLL...
if exist "C:\Windows\SysWOW64\MSVBVM60.DLL" (
    echo     OK - MSVBVM60.DLL encontrado en SysWOW64
) else if exist "C:\Windows\System32\MSVBVM60.DLL" (
    echo     OK - MSVBVM60.DLL encontrado en System32
    copy /Y "C:\Windows\System32\MSVBVM60.DLL" "C:\Windows\SysWOW64\MSVBVM60.DLL" >nul
) else (
    echo     FALTA MSVBVM60.DLL - buscando en disco...
    set "MVBDLL="
    for /r "C:\" %%F in (MSVBVM60.DLL) do (
        if not defined MVBDLL set "MVBDLL=%%F"
    )
    if defined MVBDLL (
        echo     Encontrado: %MVBDLL%
        copy /Y "%MVBDLL%" "C:\Windows\SysWOW64\MSVBVM60.DLL" >nul
    ) else (
        echo     *** MSVBVM60.DLL NO ENCONTRADO - necesitas instalarlo ***
        echo     Descarga: https://download.microsoft.com/download/5/a/d/5ad868a0-8ecd-4bb0-a882-fe53eb7ef348/VB60SP6-KB2882748-x86-ENU.exe
    )
)

:: --- PASO 2: Copiar THREED32.OCX ---
echo.
echo [2/4] Copiando THREED32.OCX a SysWOW64...
copy /Y "C:\THREED32.OCX" "C:\Windows\SysWOW64\THREED32.OCX" >nul
copy /Y "C:\THREED32.OCX" "C:\Windows\System32\THREED32.OCX" >nul
echo     Hecho.

:: --- PASO 3: Registrar con regsvr32 de 32 bits ---
echo.
echo [3/4] Registrando con regsvr32 32-bit...
C:\Windows\SysWOW64\regsvr32.exe /s "C:\Windows\SysWOW64\THREED32.OCX"
if %errorLevel% equ 0 (
    echo     EXITO - THREED32.OCX registrado correctamente!
    goto :abrirSUA
) else (
    echo     Fallo con SysWOW64, intentando desde System32...
    C:\Windows\SysWOW64\regsvr32.exe /s "C:\Windows\System32\THREED32.OCX"
    if %errorLevel% equ 0 (
        echo     EXITO desde System32!
        goto :abrirSUA
    )
    echo     Intentando registrar directamente desde C:\...
    C:\Windows\SysWOW64\regsvr32.exe "C:\THREED32.OCX"
)

:abrirSUA
:: --- PASO 4: Buscar y abrir SUA ---
echo.
echo [4/4] Buscando SUA para abrirlo...
set "SUA_EXE="
for %%P in (
    "C:\SUA\SUA.EXE"
    "C:\SUA\sua.exe"
    "C:\Program Files (x86)\IMSS\SUA\SUA.EXE"
    "C:\IMSS\SUA\SUA.EXE"
) do (
    if exist "%%~P" (
        set "SUA_EXE=%%~P"
        echo     SUA encontrado: %%~P
    )
)

echo.
echo ============================================
echo   Proceso terminado.
if defined SUA_EXE (
    echo   Abre SUA manualmente desde: %SUA_EXE%
) else (
    echo   Ahora intenta abrir SUA desde donde lo tienes instalado.
)
echo ============================================
echo.
pause
