@echo off
rem ============================================================
rem  Build qingling-tool.exe with Nuitka (standalone folder)
rem  Output: dist\main.dist\qingling-tool.exe
rem
rem  Notes:
rem   - assets\qingling.ico  -> exe file icon (Explorer / taskbar)
rem   - assets\qingling-icon.png -> window & tray icon at runtime,
rem     copied next to the exe by --include-data-files
rem   - SPEED: the real cache is ccache, NOT dist\main.build -- see the ccache
rem     note below. Nuitka wipes dist\main.build on every launch, so its .o
rem     files are never reused between runs (we used to believe otherwise).
rem     If a previous build was killed, kill leftover ccache/gcc.exe first,
rem     otherwise a stale .txt lock in dist\main.build blocks the build.
rem   - --jobs=4 WITH ccache (re-enabled 2026-12-03). Why it went away and
rem     why it is back:
rem       history  10-27 build took 16m55s with 77.5% hits (scons 125
rem                modules/min vs 8/min bare); 12-02 builds 38-52 min
rem                (1140 hits / 1 miss).
rem       problem  on 12-03 ccache 4.12.3 deadlocked under Nuitka: 4 jobs
rem                stalled at the 28th object, 2 jobs at the 48th, 1 job at
rem                the 65th -- every cc1/gcc vanished and the scons python
rem                sat at 0% CPU. So --disable-cache=ccache was hard-coded
rem                and every build became a 55 min direct-gcc run.
rem       cause    ccache 4.12 keeps its statistics counters in a locked
rem                mmap file, and dozens of concurrent ccache processes
rem                fight over it on Windows.
rem       fix      stats = false in %CCACHE_DIR%\ccache.conf (CCACHE_DIR is
rem                set by build_run.bat -> AppData\Local\ccache-nuitka).
rem                Verified 2026-12-03: one compile 1.3s, 8 files in 4-way
rem                parallel 15s -- ccache itself was never broken.
rem     If a build hangs at 0% CPU anyway: check whether ccache.exe is still
rem     alive, drop to --jobs=1, and only then fall back to
rem     --disable-cache=ccache (costs ~25 extra minutes -- not by reflex).
rem   - EVERY build is a FULL rebuild: Nuitka deletes dist\main.build at the
rem     start (verified 2026-12-03: all 1139 .o were gone seconds after
rem     launch), so .o files cannot be reused across runs, and
rem     --keep-backend-objects does not exist in 4.4.1 either (upstream PR
rem     #3984 is still open). ccache is what keeps a repeat build near
rem     25-30 min; budget ~55 min whenever the cache is cold.
rem   - xlwings is a pure-python package used only for the Excel COM
rem     screenshot engine. It is NOT compiled into the exe (that would
rem     add ~20-40 min of C compilation); instead its site-packages
rem     folder is copied next to the exe after the build, which Nuitka's
rem     standalone layout imports just fine. Upgrading xlwings later
rem     only needs re-copying that folder, no rebuild.
rem ============================================================
cd /d "%~dp0"

rem Keep the compiler cache outside the project, so clearing dist\ keeps it.
rem On a fresh CI runner there is no warm cache, so ccache only adds a process
rem chain -- .github/workflows/build.yml sets NUITKA_NO_CCACHE=1 for that.
if defined NUITKA_NO_CCACHE set NUITKA_CACHE_FLAG=--disable-cache=ccache
if not defined CCACHE_DIR set CCACHE_DIR=%LOCALAPPDATA%\ccache-nuitka

python -m nuitka --standalone --enable-plugin=pyqt6 --mingw64 --assume-yes-for-downloads --windows-console-mode=attach --windows-icon-from-ico=assets\qingling.ico --include-data-files=assets\qingling-icon.png=assets\qingling-icon.png --windows-company-name="ZongDiao" --windows-copyright="by春风予Lu" --windows-product-name="自动推送 by春风予Lu" --windows-file-description="自动推送 by春风予Lu - 定时生成通报表并推送企微/明道云" --windows-file-version=1.0.13.0 --windows-product-version=1.0.13.0 --jobs=4 %NUITKA_CACHE_FLAG% --output-dir=dist --output-filename=qingling-tool.exe --include-package=win32com --include-package=python_calamine main.py
if errorlevel 1 goto fail

echo.
echo Copying xlwings (Excel COM screenshot engine) next to the exe...
python -c "import os,shutil,sysconfig;src=os.path.join(sysconfig.get_paths()['purelib'],'xlwings');dst=os.path.join('dist','main.dist','xlwings');shutil.rmtree(dst,ignore_errors=True);shutil.copytree(src,dst) if os.path.isdir(src) else print('  [skip] xlwings not installed in this Python');print('  xlwings ->',dst)"
if errorlevel 1 echo   [warn] xlwings copy failed, screenshot engine will be unavailable

echo.
rem Nuitka gets an ASCII-only name (avoids codepage trouble in cmd),
rem then we rename it to the Chinese product name users see everywhere.
echo Renaming exe to the Chinese product name...
python -c "import os;d=os.path.join('dist','main.dist');src=os.path.join(d,'qingling-tool.exe');dst=os.path.join(d,'\u81ea\u52a8\u63a8\u9001.exe');os.replace(src,dst) if os.path.exists(src) else print('  [skip] source exe not found');print('  exe ->',dst)"
if errorlevel 1 echo   [warn] rename failed, keep qingling-tool.exe

echo.
echo Build OK: dist\main.dist\
dir /b "dist\main.dist\*.exe"
exit /b 0
:fail
echo Build FAILED
exit /b 1
