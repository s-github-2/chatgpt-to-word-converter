@echo off
set "HOST_NAME=com.sjsha.chatgpt_converter"
set "MANIFEST_PATH=%~dp0..\com.sjsha.chatgpt_converter.json"

:: Get the absolute path
for %%I in ("%MANIFEST_PATH%") do set "MANIFEST_PATH=%%~fI"

echo Registering Native Messaging Host: %HOST_NAME%
echo Manifest Path: %MANIFEST_PATH%

:: Add to registry
reg add "HKCU\Software\Google\Chrome\NativeMessagingHosts\%HOST_NAME%" /ve /t REG_SZ /d "%MANIFEST_PATH%" /f

if %errorlevel% equ 0 (
    echo Successfully registered!
) else (
    echo Failed to register.
)
pause
