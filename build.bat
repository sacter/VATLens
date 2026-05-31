@echo off
chcp 65001 >nul
echo ========================================
echo  VATLens - PDF增值税申报表信息提取工具 - 打包脚本
echo ========================================
echo.

echo [1/2] 安装依赖...
python -m pip install pdfplumber openpyxl pyinstaller -i https://pypi.tuna.tsinghua.edu.cn/simple
echo.

echo [2/2] 开始打包...
pyinstaller --onefile --windowed --name=VATLens --noconfirm main.py
echo.

if exist "dist\VATLens.exe" (
    echo ========================================
    echo  打包成功！
    echo  输出文件: dist\VATLens.exe
    echo ========================================
) else (
    echo ========================================
    echo  打包失败，请检查错误信息
    echo ========================================
)

pause
