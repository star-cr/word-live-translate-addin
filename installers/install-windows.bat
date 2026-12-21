@echo off
chcp 65001 >nul
setlocal

set "INSTALL_DIR=%USERPROFILE%\WordAddins\word-live-translate"
set "MANIFEST_PATH=%INSTALL_DIR%\manifest.xml"
set "MANIFEST_URL=https://star-cr.github.io/word-live-translate-addin/manifest.xml"
set "ADDIN_ID=8f3c2e10-7b4d-4c9a-9f5e-2b6d8a1c3e4f"

echo ==========================================
echo   Word 实时双语同步翻译插件 - Windows 安装
echo ==========================================
echo.

if not exist "%INSTALL_DIR%" mkdir "%INSTALL_DIR%"

if exist "%~dp0manifest.xml" (
  copy /Y "%~dp0manifest.xml" "%MANIFEST_PATH%" >nul
  echo [OK] 已从当前目录复制 manifest.xml
) else if exist "%~dp0..\manifest.xml" (
  copy /Y "%~dp0..\manifest.xml" "%MANIFEST_PATH%" >nul
  echo [OK] 已从项目目录复制 manifest.xml
) else (
  echo 正在下载最新 manifest.xml ...
  curl -fsSL "%MANIFEST_URL%" -o "%MANIFEST_PATH%"
  if errorlevel 1 (
    echo [错误] 下载失败，请检查网络连接后重试。
    pause
    exit /b 1
  )
  echo [OK] 下载完成
)

reg add "HKCU\Software\Microsoft\Office\16.0\WEF\Developer" /v "%ADDIN_ID%" /t REG_SZ /d "%MANIFEST_PATH%" /f >nul
if errorlevel 1 (
  echo [错误] 写入 Word 插件注册表失败。
  pause
  exit /b 1
)

echo.
echo 安装成功！
echo 插件清单位置: %MANIFEST_PATH%
echo.
echo 接下来请：
echo   1. 完全关闭并重新打开 Microsoft Word；
echo   2. 新建文档后，在顶部「开始」选项卡右侧即可看到「实时翻译」按钮。
echo.
pause
