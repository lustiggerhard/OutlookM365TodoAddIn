@echo off
:: @file       post-publish.bat
:: @brief      Git Push nach dem Publish
:: @author     Gerhard Lustig <gerhard@lustig.at>
:: @version    1.1.0
:: @date       2026-11-30
:: @history
::   1.1.0 (2026-11-30) - Header ergaenzt; Aufruf jetzt am Ende von build.cmd statt als
::                        PostBuildEvent der .csproj (pushte bei jedem Build, auch Debug/F5)
::   1.0.0              - Initial release
::
:: Aufruf: call "post-publish.bat" "<Projektverzeichnis>"

setlocal

set PROJDIR=%~1
if "%PROJDIR%"=="" set PROJDIR=%~dp0

cd /d "%PROJDIR%\.."

git rev-parse --git-dir >nul 2>&1
if errorlevel 1 (
    echo [post-publish] Kein Git-Repository gefunden.
    exit /b 0
)

git push
if errorlevel 1 (
    echo [post-publish] FEHLER beim Push!
    exit /b 1
)

echo [post-publish] Push erfolgreich.
exit /b 0