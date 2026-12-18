@echo off
rem Build 终端流程查询.exe with Nuitka (standalone folder).
rem Output: dist\main.dist\终端流程查询.exe
rem Keep this file GBK + CRLF and NO Chinese literals: the Nuitka command line
rem (product name / copyright are Chinese) lives in build_exe.py because cmd
rem decodes a bat with the console codepage (CP437 on the en-US CI runner).
cd /d "%~dp0"

if defined NUITKA_NO_CCACHE set NUITKA_CACHE_FLAG=--disable-cache=ccache
if not defined CCACHE_DIR set CCACHE_DIR=%LOCALAPPDATA%\ccache-nuitka

python build_exe.py
if errorlevel 1 goto fail

echo.
echo Build OK: dist\main.dist\
dir /b "dist\main.dist\*.exe"
exit /b 0
:fail
echo Build FAILED
exit /b 1
