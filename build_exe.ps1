# 把 docx_editor.py 打包成单文件 exe（目标机器不需要装 Python）
# 用法：powershell -ExecutionPolicy Bypass -File build_exe.ps1
$ErrorActionPreference = "Stop"

Set-Location -LiteralPath $PSScriptRoot

Write-Host "==> 检查 tkinter（精简版 Python 会在这里报错）"
python -c "import tkinter; print('tkinter OK')"

Write-Host "==> 安装 / 升级 pyinstaller"
python -m pip install --upgrade pyinstaller

Write-Host "==> 打包"
python -m PyInstaller --noconfirm --clean --onefile --windowed `
    --name DocxParagraphEditor `
    docx_editor.py

Write-Host ""
Write-Host "完成：dist\DocxParagraphEditor.exe"
