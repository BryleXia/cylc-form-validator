@echo off
chcp 65001 >nul
echo ================================================================================
echo 入团积极分子考察表 - 一键验证工具
echo ================================================================================
echo.

REM 检查 Python 是否安装
python --version > nul 2>&1
if errorlevel 1 (
    echo ❌ 未检测到 Python，请先安装 Python 3.9 或更高版本。
    echo 下载地址：https://www.python.org/downloads/
    pause
    exit /b 1
)

REM 检查是否有参数传入
if "%~1"=="" (
    echo 请将要验证的文件夹拖拽到此批处理文件上！
    echo.
    echo 或者手动输入文件夹路径：
    set /p folder_path="请输入文件夹路径: "
) else (
    set folder_path=%~1
)

echo.
echo 正在验证文件夹：%folder_path%
echo.

REM 切换到脚本所在目录，确保能找到 src 下的 document_validator 包
pushd "%~dp0"
python src/batch_validate_all.py "%folder_path%"
popd

echo.
echo ================================================================================
echo 验证完成！请查看生成的验证报告。
echo ================================================================================
echo.
pause
