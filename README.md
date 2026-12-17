# Word2Markdown - Windows x64 Portable

DOC/DOCX 批量转 Markdown 的 Windows 桌面工具。

## 最终便携版构建

GitHub Actions 工作流位于 `.github/workflows/windows-portable.yml`。它会在 Windows x64 runner 上：
- 下载 Pandoc；
- 构建 PySide6 桌面程序；
- 下载并打包 LibreOffice Portable（含简体/繁体中文语言支持）；
- 生成 `Word2Markdown-Windows-x64-Portable.zip`。

### 生成发布包

1. 将整个项目上传到自己的 GitHub 仓库。
2. 在仓库 Settings → Actions → General 中允许 Actions 运行。
3. 打开 Actions → `Build final Windows portable package` → Run workflow。
4. 等待构建成功，在运行记录的 Artifacts 下载 `Word2Markdown-Windows-x64-Portable`。
5. 解压后双击 `Word2Markdown.exe`。请保留整个目录，不要单独移动 EXE。

也可以推送版本标签（例如 `v1.0.0`），工作流会自动创建 GitHub Release 并附上 ZIP。

## 主要功能

- DOC、DOCX 批量转换；拖拽文件、递归添加文件夹
- 提取图片到独立资源目录
- 标题层级、链接及 GFM 表格转换
- Markdown 源文本预览
- 深色/浅色主题、进度和错误日志

## 运行要求与边界

- 目标平台：Windows 10/11 x64。
- 最终自动构建包会携带 Python GUI 运行时、Pandoc 和 LibreOffice Portable；目标电脑无需另装 Python、Office 或 LibreOffice。
- 不承诺在所有 Windows 版本、精简系统、受企业策略限制的电脑上运行；安全软件可能拦截未签名的自编译程序。
- `.doc` 是旧版二进制格式，依赖 LibreOffice 转换；`.docx` 直接由 Pandoc 转换。
- Markdown 不支持 Word 的复杂合并单元格/嵌套表格布局，复杂表格只能尽可能保留内容。
- Markdown 预览当前显示源文本，并非所见即所得的 HTML 渲染器。

## 本机手动构建（仅构建 GUI，不含 LibreOffice）

需要 Python 3.11 x64 和 Pandoc。将 `pandoc.exe` 放在项目根目录后运行 `build.ps1`。若要制作包含 DOC 支持的完整便携发行包，请使用上述 GitHub Actions 工作流。
