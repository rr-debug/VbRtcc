@echo off
REM ============================================================
REM Build script for libtcc.dll (Windows 32-bit and 64-bit)
REM
REM Requirements:
REM   For 32-bit: MinGW (32-bit) or TCC
REM   For 64-bit: MinGW-w64 (64-bit) or TCC
REM
REM Usage:
REM   build_libtcc.bat [32|64] [gcc|tcc]
REM
REM Examples:
REM   build_libtcc.bat 32 gcc    - Build 32-bit DLL with GCC
REM   build_libtcc.bat 64 gcc    - Build 64-bit DLL with GCC
REM   build_libtcc.bat 32 tcc    - Build 32-bit DLL with TCC
REM   build_libtcc.bat 64 tcc    - Build 64-bit DLL with TCC
REM   build_libtcc.bat all gcc   - Build both 32 and 64-bit with GCC
REM
REM ============================================================

setlocal enabledelayedexpansion

set ARCH=%1
set COMPILER=%2

if "%ARCH%"=="" set ARCH=64
if "%COMPILER%"=="" set COMPILER=gcc

set TCCDIR=tcc_src
set OUTDIR=bin

if not exist %OUTDIR% mkdir %OUTDIR%

if "%ARCH%"=="all" (
    call :build_arch 32 %COMPILER%
    call :build_arch 64 %COMPILER%
    goto :end
)

call :build_arch %ARCH% %COMPILER%
goto :end

:build_arch
set BUILD_ARCH=%1
set BUILD_CC=%2

echo.
echo ============================================================
echo Building libtcc%BUILD_ARCH%.dll
echo Architecture: %BUILD_ARCH%-bit
echo Compiler: %BUILD_CC%
echo ============================================================
echo.

REM Create config.h
echo Creating config.h...
set /p VERSION=<%TCCDIR%\VERSION
echo #define TCC_VERSION "%VERSION%" > %TCCDIR%\config.h

if "%BUILD_CC%"=="gcc" goto :build_gcc_%BUILD_ARCH%
if "%BUILD_CC%"=="tcc" goto :build_tcc_%BUILD_ARCH%
goto :build_gcc_%BUILD_ARCH%

:build_gcc_32
echo Building 32-bit DLL with MinGW GCC...
gcc -m32 -O2 -shared -o %OUTDIR%\libtcc32.dll ^
    %TCCDIR%\libtcc.c ^
    -DTCC_TARGET_PE ^
    -DTCC_TARGET_I386 ^
    -DLIBTCC_AS_DLL ^
    -DONE_SOURCE=1 ^
    -I%TCCDIR% ^
    -s
if errorlevel 1 goto :build_error
goto :build_success

:build_gcc_64
echo Building 64-bit DLL with MinGW-w64 GCC...
gcc -m64 -O2 -shared -o %OUTDIR%\libtcc64.dll ^
    %TCCDIR%\libtcc.c ^
    -DTCC_TARGET_PE ^
    -DTCC_TARGET_X86_64 ^
    -DLIBTCC_AS_DLL ^
    -DONE_SOURCE=1 ^
    -I%TCCDIR% ^
    -s
if errorlevel 1 goto :build_error
goto :build_success

:build_tcc_32
echo Building 32-bit DLL with TCC...
tcc -shared -o %OUTDIR%\libtcc32.dll ^
    %TCCDIR%\libtcc.c ^
    -DTCC_TARGET_PE ^
    -DTCC_TARGET_I386 ^
    -DLIBTCC_AS_DLL ^
    -DONE_SOURCE=1 ^
    -I%TCCDIR%
if errorlevel 1 goto :build_error
goto :build_success

:build_tcc_64
echo Building 64-bit DLL with TCC (64-bit)...
tcc -shared -o %OUTDIR%\libtcc64.dll ^
    %TCCDIR%\libtcc.c ^
    -DTCC_TARGET_PE ^
    -DTCC_TARGET_X86_64 ^
    -DLIBTCC_AS_DLL ^
    -DONE_SOURCE=1 ^
    -I%TCCDIR%
if errorlevel 1 goto :build_error
goto :build_success

:build_success
echo.
echo SUCCESS: libtcc%BUILD_ARCH%.dll created in %OUTDIR%\
echo.
exit /b 0

:build_error
echo.
echo ERROR: Build failed for %BUILD_ARCH%-bit!
echo.
exit /b 1

:end
echo.
echo ============================================================
echo Build complete!
echo.
echo Files created:
if exist %OUTDIR%\libtcc32.dll echo   - %OUTDIR%\libtcc32.dll (32-bit)
if exist %OUTDIR%\libtcc64.dll echo   - %OUTDIR%\libtcc64.dll (64-bit)
echo.
echo Copy the appropriate DLL to your Excel workbook folder:
echo   - For Excel 32-bit: libtcc32.dll
echo   - For Excel 64-bit: libtcc64.dll
echo ============================================================
endlocal
