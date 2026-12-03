@echo off
rem ============================================================
rem  Double click = open QingLing tool (GUI task picker, no CMD menu)
rem ============================================================
cd /d "%~dp0"

rem 1) packaged exe first (no Python needed on the target PC)
rem    exe 名是中文（自动推送.exe），bat 里不写死中文，直接取目录里的 exe
rem    （跳过卸载程序 unins000.exe / 安装包 setup*.exe）
for %%F in ("%~dp0*.exe") do (
    echo %%~nxF | findstr /i /b /c:"unins" /c:"setup" >nul
    if errorlevel 1 (
        start "" "%%~fF" --pick
        exit /b
    )
)

rem 2) fall back to Python (pythonw = no black console window)
set "PYW=pythonw.exe"
where pythonw >nul 2>nul
if errorlevel 1 set "PYW=python.exe"

start "" "%PYW%" "%~dp0main.py" --pick
exit /b
