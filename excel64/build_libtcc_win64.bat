@echo off
REM ============================================================
REM Build script for libtcc.dll (Windows 64-bit)
REM
REM Requirements:
REM   - MinGW-w64 (gcc) OR
REM   - TCC itself for bootstrapping
REM
REM Usage:
REM   build_libtcc_win64.bat [gcc|tcc]
REM ============================================================

setlocal enabledelayedexpansion

set COMPILER=%1
if "%COMPILER%"=="" set COMPILER=gcc

set TCCDIR=..\tcc
set OUTDIR=bin

if not exist %OUTDIR% mkdir %OUTDIR%

echo.
echo ============================================================
echo Building libtcc.dll for Windows 64-bit
echo Compiler: %COMPILER%
echo ============================================================
echo.

REM Create config.h
echo Creating config.h...
set /p VERSION=<%TCCDIR%\VERSION
echo #define TCC_VERSION "%VERSION%" > %TCCDIR%\config.h

if "%COMPILER%"=="gcc" goto :build_gcc
if "%COMPILER%"=="tcc" goto :build_tcc
goto :build_gcc

:build_gcc
echo Building with MinGW-w64 GCC...
gcc -O2 -shared -o %OUTDIR%\libtcc.dll ^
    %TCCDIR%\libtcc.c ^
    -DTCC_TARGET_PE ^
    -DTCC_TARGET_X86_64 ^
    -DLIBTCC_AS_DLL ^
    -DONE_SOURCE=1 ^
    -I%TCCDIR% ^
    -s
if errorlevel 1 goto :error
goto :success

:build_tcc
echo Building with TCC (bootstrap)...
tcc -shared -o %OUTDIR%\libtcc.dll ^
    %TCCDIR%\libtcc.c ^
    -DTCC_TARGET_PE ^
    -DTCC_TARGET_X86_64 ^
    -DLIBTCC_AS_DLL ^
    -DONE_SOURCE=1 ^
    -I%TCCDIR%
if errorlevel 1 goto :error
goto :success

:success
echo.
echo ============================================================
echo SUCCESS: libtcc.dll created in %OUTDIR%\
echo ============================================================
echo.
echo Copy the following files to your Excel folder:
echo   - %OUTDIR%\libtcc.dll
echo.
goto :end

:error
echo.
echo ============================================================
echo ERROR: Build failed!
echo ============================================================
echo.
exit /b 1

:end
endlocal
