@echo off
setlocal

if not exist arial.ttf (
  echo arial.ttf not found in project folder.
  if exist "%WINDIR%\Fonts\arial.ttf" (
    echo Copying from %WINDIR%\Fonts\arial.ttf
    copy /Y "%WINDIR%\Fonts\arial.ttf" "arial.ttf" >nul
  ) else (
    echo Place arial.ttf next to app.py and re-run build.bat
    pause
    exit /b 1
  )
)

pip install -r requirements.txt || goto :fail

if exist build rmdir /S /Q build
if exist dist  rmdir /S /Q dist
if exist app.spec del app.spec

pyinstaller ^
  --onefile ^
  --noconsole ^
  --name app ^
  --add-data "arial.ttf;." ^
  --add-data "version.txt;." ^
  app.py || goto :fail

echo.
echo Built: dist\app.exe

set "ISCC_PATH="
for /f "usebackq delims=" %%I in (`where iscc.exe 2^>nul`) do if not defined ISCC_PATH set "ISCC_PATH=%%I"
if defined ISCC_PATH (
  set /p APP_VERSION=<version.txt
  echo Compiling installer with Inno Setup (ISCC=%ISCC_PATH%)...
  "%ISCC_PATH%" /Qp /DMyAppVersion=%APP_VERSION% installer.iss || goto :fail
  echo Built installer: dist\OzonLabelToolSetup-%APP_VERSION%.exe
) else (
  echo Inno Setup compiler not found in PATH; installer not built.
)

echo.
echo Next:  python ..\license server\sign_release.py dist\app.exe
echo Then:  upload dist\app.exe and dist\app.exe.sig to server release/ folder
echo And:   bump LATEST_VERSION env var on the server to match version.txt
pause
exit /b 0

:fail
echo Build failed.
pause
exit /b 1
