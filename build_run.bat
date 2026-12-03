@echo off
rem ============================================================
rem  Launcher for build.bat.
rem  CURRENT STATE (2026-12-03): ccache is DISABLED in build.bat
rem  (--disable-cache=ccache) because it deadlocks under Nuitka. This
rem  script therefore only fixes PATH, kills leftovers and calls
rem  build.bat -- the CCACHE_* settings below are kept so that turning
rem  the cache back on later needs no changes here.
rem
rem  History (do not undo these decisions):
rem   * A full build = 1086 C files = about 1h35m on this machine.
rem   * dist\main.build keeps the .o files, so SCons only recompiles
rem     modules whose generated C really changed. NEVER delete it.
rem   * ccache is the second safety net: if something forces a full
rem     rebuild (Nuitka upgrade, cleared .o, changed constants), the
rem     modules whose C is unchanged come back from ccache in a
rem     fraction of the time.
rem   * We used to set CCACHE_DISABLE=1 because several ccache
rem     processes writing ONE shared log file (Nuitka names it
rem     ccache-<main pid>.txt) died with:
rem        ccache: error: Failed to write to ...: Permission denied
rem     That was ccache 4.x behaviour. Tested 2026-10-30 with the
rem     bundled ccache 4.12.3: 20 concurrent compiles sharing a single
rem     CCACHE_LOGFILE all returned 0. So the kill switch is gone.
rem     If a build ever dies with "Permission denied" again, the
rem     cause is a leftover ccache/gcc process holding the file --
rem     the taskkill lines below handle that.
rem ============================================================
setlocal

rem Python312 is the one that has Nuitka installed.
set PATH=C:/Program Files\Python312;C:/Program Files\Python312\Scripts;%PATH%

rem --- compiler cache -------------------------------------------------
rem Keep the cache OUTSIDE the project so clearing dist\ never loses it.
set CCACHE_DIR=C:/Users/Administrator/AppData/Local/ccache-nuitka
set CCACHE_MAXSIZE=10G
set CCACHE_COMPRESS=1
rem Do NOT define CCACHE_DISABLE here (see history above).

rem --- concurrency -----------------------------------------------------
rem The job count is hard-coded in build.bat as --jobs=4 (do not try to
rem steer it from here: Nuitka copies --jobs into its own scons launcher,
rem and the environment variable was ignored -- it still expanded to 4,
rem which is exactly the "why is it still running 4 jobs" confusion of
rem 2026-11-01). Parallelism is safe again because build.bat also passes
rem --disable-cache=ccache, so no two gcc processes fight over a cache
rem lock file. See the history block in build.bat before changing either.


rem --- leftovers from a killed build hold the log file ----------------
taskkill /f /im ccache.exe >nul 2>nul
taskkill /f /im gcc.exe >nul 2>nul
if exist "%~dp0dist\main.build" del /f /q "%~dp0dist\main.build\ccache-*.txt" >nul 2>nul

call "%~dp0build.bat"
set BUILD_RC=%ERRORLEVEL%

echo.
if "%BUILD_RC%"=="0" (echo [build_run] finished OK) else (echo [build_run] FAILED rc=%BUILD_RC%)
endlocal & exit /b %BUILD_RC%
