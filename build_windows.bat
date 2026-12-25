@echo off
setlocal
cd /d "%~dp0"

echo [SNC Diff] 检查 Python...
python --version
if errorlevel 1 (
  echo 未找到 Python，请先安装 Python 3.10 或更高版本，并勾选 Add to PATH。
  exit /b 1
)

echo [SNC Diff] 安装依赖...
python -m pip install --upgrade pip
python -m pip install -r requirements.txt
if errorlevel 1 (
  echo 依赖安装失败。
  exit /b 1
)

echo [SNC Diff] 运行测试...
python -m pytest
if errorlevel 1 (
  echo 测试未通过，已停止打包。
  exit /b 1
)

echo [SNC Diff] 开始打包 SNC-Diff.exe ...
python -m PyInstaller --noconfirm --clean snc_diff.spec
if errorlevel 1 (
  echo 打包失败。
  exit /b 1
)

echo.
echo 打包完成：dist\SNC-Diff.exe
echo 可将该文件复制到任意 Windows 电脑直接运行。
endlocal
