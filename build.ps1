$ErrorActionPreference = "Stop"
Set-Location $PSScriptRoot

Write-Host "== Word2Markdown GUI build ==" -ForegroundColor Cyan
py -3.11 -m venv .venv
& .\.venv\Scripts\python.exe -m pip install --upgrade pip
& .\.venv\Scripts\python.exe -m pip install -r requirements.txt pyinstaller

if (!(Test-Path ".\pandoc.exe")) {
    throw "未找到 pandoc.exe。下载 Pandoc Windows x64 ZIP 并将 pandoc.exe 放在项目根目录。"
}

& .\.venv\Scripts\pyinstaller.exe --noconfirm --clean --windowed --onedir `
    --name Word2Markdown `
    --add-binary "pandoc.exe;." `
    --collect-all PySide6 `
    main.py

Write-Host "GUI 构建完成：dist\Word2Markdown\Word2Markdown.exe" -ForegroundColor Green
Write-Host "注意：此脚本不打包 LibreOffice；旧版 DOC 需另有 LibreOffice。完整便携发行包请使用 GitHub Actions 工作流。"
