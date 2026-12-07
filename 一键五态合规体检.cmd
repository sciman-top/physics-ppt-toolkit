@echo off
setlocal
for /f "tokens=2 delims=:" %%i in ('chcp') do set /a "OLDCP=%%i"
chcp 65001 >nul

set "SCRIPT_DIR=%~dp0"
set "INPUT=%~1"

if "%INPUT%"=="" (
  echo 请将 .pptx 或 .potx 课件文件拖拽到本图标上，或在命令行传入文件路径。
  pause
  chcp %OLDCP% >nul
  exit /b 1
)

set "PPTKIT_DLL=%SCRIPT_DIR%src\PptKit.Cli\bin\Release\net10.0\pptkit.dll"
if exist "%PPTKIT_DLL%" (
  dotnet "%PPTKIT_DLL%" lint --input "%INPUT%" --repo "%SCRIPT_DIR%." --strict
) else (
  dotnet run --project "%SCRIPT_DIR%src\PptKit.Cli\PptKit.Cli.csproj" -c Release -- lint --input "%INPUT%" --repo "%SCRIPT_DIR%." --strict
)

set "EXIT_CODE=%ERRORLEVEL%"
echo.
if "%EXIT_CODE%"=="0" (
  echo 五态合规体检完成：已实现确定性规则零违规（请同时留意上方 Indeterminate 人工/组合复核项）。
) else (
  echo 五态合规体检发现违规项（exit=%EXIT_CODE%），请核对上方 Violated 列表。
)
pause
chcp %OLDCP% >nul
exit /b %EXIT_CODE%
