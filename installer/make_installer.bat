@echo off
rem ============================================================
rem  Build the Inno Setup installer for qingling-tool
rem  Requires: dist\main.dist\qingling-tool.exe (run build.bat first)
rem  Output:   installer\output\qingling-tool-setup-<version>.exe
rem ============================================================
setlocal
cd /d "%~dp0"

rem 主程序名是中文（自动推送.exe），bat 里直接写中文会被 cmd 按本地代码页
rem 读成乱码，所以用 python 反转义来判断
python -c "import os,sys;p=os.path.join('..','dist','main.dist','\u81ea\u52a8\u63a8\u9001.exe');sys.exit(0 if os.path.exists(p) else 1)"
if errorlevel 1 (
  python -c "import os,sys;p=os.path.join('..','dist','main.dist','qingling-tool.exe');sys.exit(0 if os.path.exists(p) else 1)"
  if errorlevel 1 (
    echo [ERROR] main exe not found in ..\dist\main.dist\
    echo         Run build.bat first to compile it.
    exit /b 1
  )
  echo [WARN] only qingling-tool.exe found; installer expects the renamed exe.
)

set "ISCC="
if exist "%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe" set "ISCC=%LOCALAPPDATA%\Programs\Inno Setup 6\ISCC.exe"
if not defined ISCC if exist "%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles(x86)%\Inno Setup 6\ISCC.exe"
if not defined ISCC if exist "%ProgramFiles%\Inno Setup 6\ISCC.exe" set "ISCC=%ProgramFiles%\Inno Setup 6\ISCC.exe"
if not defined ISCC (
  echo [ERROR] ISCC.exe not found. Install Inno Setup 6 from https://jrsoftware.org/isdl.php
  exit /b 1
)

echo Using: %ISCC%
"%ISCC%" "qingling-tool.iss"
if errorlevel 1 goto fail

echo.
echo Build OK: installer\output\
dir /b "output\*.exe"
exit /b 0

:fail
echo Build FAILED
exit /b 1
