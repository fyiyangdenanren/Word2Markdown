from __future__ import annotations
import os, sys, shutil, subprocess, tempfile, traceback
from pathlib import Path
from PySide6.QtCore import Qt, QThread, Signal
from PySide6.QtGui import QAction, QFont
from PySide6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout, QLabel,
    QPushButton, QListWidget, QListWidgetItem, QFileDialog, QLineEdit,
    QProgressBar, QPlainTextEdit, QSplitter, QMessageBox, QCheckBox,
    QGroupBox, QComboBox, QFrame
)

APP_NAME = "Word2Markdown"
SUPPORTED = {".doc", ".docx"}

def app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parent

def find_pandoc() -> str | None:
    candidates = [
        app_dir() / "pandoc.exe",
        app_dir() / "_internal" / "pandoc.exe",
        app_dir() / "tools" / "pandoc.exe",
    ]
    for p in candidates:
        if p.exists():
            return str(p)
    return shutil.which("pandoc")

def find_soffice() -> str | None:
    base = app_dir()
    candidates = [
        base / "LibreOfficePortable" / "App" / "libreoffice" / "program" / "soffice.exe",
        base / "LibreOfficePortable" / "App" / "LibreOffice" / "program" / "soffice.exe",
        base / "LibreOffice" / "program" / "soffice.exe",
        Path(os.environ.get("PROGRAMFILES", r"C:\Program Files")) / "LibreOffice" / "program" / "soffice.exe",
        Path(os.environ.get("PROGRAMFILES(X86)", r"C:\Program Files (x86)")) / "LibreOffice" / "program" / "soffice.exe",
    ]
    for candidate in candidates:
        if candidate.exists():
            return str(candidate)
    # PortableApps internal folder names may differ between releases.
    portable_root = base / "LibreOfficePortable"
    if portable_root.exists():
        for candidate in portable_root.rglob("soffice.exe"):
            return str(candidate)
    return shutil.which("soffice")

def convert_one(src: Path, out_dir: Path, extract_images: bool, pandoc: str, soffice: str | None) -> Path:
    out_dir.mkdir(parents=True, exist_ok=True)
    md_path = out_dir / (src.stem + ".md")
    media_dir = out_dir / (src.stem + "_assets")

    input_file = src
    temp_dir = None
    if src.suffix.lower() == ".doc":
        if not soffice:
            raise RuntimeError("旧版 .doc 需要 LibreOffice。请安装 LibreOffice，或先另存为 .docx。")
        temp_dir = tempfile.TemporaryDirectory(prefix="w2m_")
        tmp = Path(temp_dir.name)
        cmd = [soffice, "--headless", "--convert-to", "docx", "--outdir", str(tmp), str(src)]
        p = subprocess.run(cmd, capture_output=True, text=True, timeout=180)
        converted = tmp / (src.stem + ".docx")
        if p.returncode != 0 or not converted.exists():
            raise RuntimeError("DOC 转 DOCX 失败：" + (p.stderr or p.stdout or "LibreOffice 未返回文件"))
        input_file = converted

    try:
        cmd = [
            pandoc, str(input_file), "-f", "docx", "-t", "gfm",
            "--wrap=none", "--markdown-headings=atx",
            "--output", str(md_path)
        ]
        if extract_images:
            cmd += ["--extract-media=" + str(media_dir)]
        p = subprocess.run(cmd, capture_output=True, text=True, timeout=300)
        if p.returncode != 0 or not md_path.exists():
            raise RuntimeError("Pandoc 转换失败：" + (p.stderr or p.stdout or "未知错误"))
        return md_path
    finally:
        if temp_dir:
            temp_dir.cleanup()

class Worker(QThread):
    progress = Signal(int, int, str)
    log = Signal(str)
    finished_all = Signal(int, int)

    def __init__(self, files, out_dir, images):
        super().__init__()
        self.files = files
        self.out_dir = Path(out_dir)
        self.images = images

    def run(self):
        pandoc = find_pandoc()
        if not pandoc:
            self.log.emit("错误：未找到 pandoc.exe。请将 pandoc.exe 放在程序目录或加入 PATH。")
            self.finished_all.emit(0, len(self.files))
            return
        soffice = find_soffice()
        ok = 0
        for i, src in enumerate(self.files, 1):
            try:
                result = convert_one(Path(src), self.out_dir, self.images, pandoc, soffice)
                ok += 1
                self.log.emit(f"成功：{Path(src).name}  →  {result.name}")
            except Exception as e:
                self.log.emit(f"失败：{Path(src).name}  |  {e}")
            self.progress.emit(i, len(self.files), Path(src).name)
        self.finished_all.emit(ok, len(self.files))

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Word2Markdown - Word 文档转换器")
        self.resize(980, 700)
        self.files = []
        self.worker = None
        self.dark = False
        self.build_ui()
        self.apply_theme(False)

    def build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        layout = QVBoxLayout(central)
        layout.setContentsMargins(18, 16, 18, 16)
        layout.setSpacing(12)

        header = QHBoxLayout()
        title = QLabel("Word2Markdown")
        title.setObjectName("title")
        subtitle = QLabel("DOC / DOCX  →  Markdown")
        subtitle.setObjectName("muted")
        header.addWidget(title)
        header.addWidget(subtitle)
        header.addStretch()
        self.theme_btn = QPushButton("切换深色主题")
        self.theme_btn.clicked.connect(self.toggle_theme)
        header.addWidget(self.theme_btn)
        layout.addLayout(header)

        desc = QLabel("批量转换 Word 文档，保留标题、表格、链接，并可提取图片资源。")
        desc.setObjectName("muted")
        layout.addWidget(desc)

        splitter = QSplitter(Qt.Horizontal)
        left = QWidget()
        left_l = QVBoxLayout(left)
        left_l.setContentsMargins(0, 0, 0, 0)
        row = QHBoxLayout()
        self.add_btn = QPushButton("添加文件")
        self.add_btn.clicked.connect(self.add_files)
        self.folder_btn = QPushButton("添加文件夹")
        self.folder_btn.clicked.connect(self.add_folder)
        self.remove_btn = QPushButton("移除选中")
        self.remove_btn.clicked.connect(self.remove_selected)
        self.clear_btn = QPushButton("清空")
        self.clear_btn.clicked.connect(self.clear_files)
        for b in (self.add_btn, self.folder_btn, self.remove_btn, self.clear_btn):
            row.addWidget(b)
        left_l.addLayout(row)
        self.file_list = QListWidget()
        self.file_list.setAcceptDrops(True)
        self.file_list.setDragDropMode(QListWidget.DropOnly)
        self.file_list.setToolTip("可将 .doc 或 .docx 文件拖到此处")
        self.file_list.dragEnterEvent = self.drag_enter
        self.file_list.dropEvent = self.drop_files
        left_l.addWidget(self.file_list, 1)
        self.file_count = QLabel("尚未添加文件")
        self.file_count.setObjectName("muted")
        left_l.addWidget(self.file_count)
        splitter.addWidget(left)

        right = QWidget()
        right_l = QVBoxLayout(right)
        right_l.setContentsMargins(0, 0, 0, 0)
        options = QGroupBox("转换设置")
        opt_l = QVBoxLayout(options)
        self.images_cb = QCheckBox("提取图片到独立资源目录")
        self.images_cb.setChecked(True)
        self.images_cb.setToolTip("图片保存到 文件名_assets/media/，Markdown 使用相对路径引用")
        self.tables_cb = QCheckBox("使用 GitHub Flavored Markdown 表格")
        self.tables_cb.setChecked(True)
        self.tables_cb.setEnabled(False)
        self.tables_cb.setToolTip("当前转换默认使用 GFM 表格格式")
        opt_l.addWidget(self.images_cb)
        opt_l.addWidget(self.tables_cb)
        right_l.addWidget(options)

        out_group = QGroupBox("输出目录")
        out_l = QHBoxLayout(out_group)
        self.out_edit = QLineEdit(str(Path.home() / "Documents" / "Markdown输出"))
        self.browse_btn = QPushButton("浏览…")
        self.browse_btn.clicked.connect(self.choose_output)
        out_l.addWidget(self.out_edit, 1)
        out_l.addWidget(self.browse_btn)
        right_l.addWidget(out_group)

        self.convert_btn = QPushButton("开始批量转换")
        self.convert_btn.setObjectName("primary")
        self.convert_btn.clicked.connect(self.start_convert)
        right_l.addWidget(self.convert_btn)

        self.progress = QProgressBar()
        self.progress.setValue(0)
        right_l.addWidget(self.progress)
        self.status = QLabel("准备就绪")
        self.status.setObjectName("muted")
        right_l.addWidget(self.status)

        preview_label = QLabel("Markdown 预览（选择已生成的 .md 文件后可加载）")
        preview_label.setObjectName("section")
        right_l.addWidget(preview_label)
        self.preview = QPlainTextEdit()
        self.preview.setPlaceholderText("转换完成后，双击左侧生成的 Markdown 文件即可在此预览。")
        self.preview.setReadOnly(True)
        right_l.addWidget(self.preview, 1)
        self.open_out_btn = QPushButton("打开输出目录")
        self.open_out_btn.clicked.connect(self.open_output)
        right_l.addWidget(self.open_out_btn)
        splitter.addWidget(right)
        splitter.setSizes([400, 560])
        layout.addWidget(splitter, 1)

        self.file_list.itemDoubleClicked.connect(self.preview_item)
        self.log_box = QPlainTextEdit()
        self.log_box.setReadOnly(True)
        self.log_box.setMaximumHeight(105)
        self.log_box.setPlaceholderText("转换日志…")
        layout.addWidget(self.log_box)

        self.setAcceptDrops(True)

    def drag_enter(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def drop_files(self, event):
        paths = [u.toLocalFile() for u in event.mimeData().urls()]
        self.add_paths(paths)
        event.acceptProposedAction()

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):
        self.add_paths([u.toLocalFile() for u in event.mimeData().urls()])
        event.acceptProposedAction()

    def add_files(self):
        paths, _ = QFileDialog.getOpenFileNames(self, "选择 Word 文件", "", "Word 文件 (*.doc *.docx)")
        self.add_paths(paths)

    def add_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "选择包含 Word 文件的文件夹")
        if folder:
            paths = [str(p) for p in Path(folder).rglob("*") if p.is_file() and p.suffix.lower() in SUPPORTED]
            self.add_paths(paths)

    def add_paths(self, paths):
        existing = set(self.files)
        for raw in paths:
            p = Path(raw)
            if p.is_file() and p.suffix.lower() in SUPPORTED and str(p) not in existing:
                self.files.append(str(p))
                self.file_list.addItem(QListWidgetItem(p.name + "   —   " + str(p.parent)))
                existing.add(str(p))
        self.file_count.setText(f"已添加 {len(self.files)} 个文件")

    def remove_selected(self):
        rows = sorted({self.file_list.row(i) for i in self.file_list.selectedItems()}, reverse=True)
        for row in rows:
            self.file_list.takeItem(row)
            self.files.pop(row)
        self.file_count.setText(f"已添加 {len(self.files)} 个文件")

    def clear_files(self):
        self.files.clear()
        self.file_list.clear()
        self.file_count.setText("尚未添加文件")
        self.preview.clear()

    def choose_output(self):
        folder = QFileDialog.getExistingDirectory(self, "选择输出目录", self.out_edit.text())
        if folder:
            self.out_edit.setText(folder)

    def start_convert(self):
        if not self.files:
            QMessageBox.information(self, "提示", "请先添加 DOC 或 DOCX 文件。")
            return
        out = self.out_edit.text().strip()
        if not out:
            QMessageBox.warning(self, "提示", "请先选择输出目录。")
            return
        self.convert_btn.setEnabled(False)
        self.progress.setMaximum(len(self.files))
        self.progress.setValue(0)
        self.log_box.clear()
        self.worker = Worker(list(self.files), out, self.images_cb.isChecked())
        self.worker.log.connect(self.append_log)
        self.worker.progress.connect(self.on_progress)
        self.worker.finished_all.connect(self.on_finished)
        self.worker.start()

    def append_log(self, text):
        self.log_box.appendPlainText(text)

    def on_progress(self, current, total, name):
        self.progress.setValue(current)
        self.status.setText(f"正在处理 {current}/{total}：{name}")

    def on_finished(self, ok, total):
        self.convert_btn.setEnabled(True)
        self.status.setText(f"处理完成：成功 {ok} / {total}")
        self.append_log(f"全部完成：成功 {ok} 个，失败 {total-ok} 个。")

    def preview_item(self, item):
        row = self.file_list.row(item)
        if row < 0 or row >= len(self.files):
            return
        src = Path(self.files[row])
        md = Path(self.out_edit.text()) / (src.stem + ".md")
        if md.exists():
            try:
                self.preview.setPlainText(md.read_text(encoding="utf-8"))
            except Exception as e:
                self.preview.setPlainText(f"读取预览失败：{e}")
        else:
            self.preview.setPlainText("尚未找到对应的输出文件。请先完成转换。")

    def open_output(self):
        path = Path(self.out_edit.text())
        path.mkdir(parents=True, exist_ok=True)
        if sys.platform == "win32":
            os.startfile(str(path))
        else:
            subprocess.Popen(["xdg-open", str(path)])

    def toggle_theme(self):
        self.dark = not self.dark
        self.apply_theme(self.dark)
        self.theme_btn.setText("切换浅色主题" if self.dark else "切换深色主题")

    def apply_theme(self, dark):
        if dark:
            self.setStyleSheet("""
                QMainWindow, QWidget { background:#20242b; color:#e8edf3; }
                QGroupBox { border:1px solid #414956; border-radius:8px; margin-top:10px; padding:10px; }
                QGroupBox::title { subcontrol-origin:margin; left:10px; padding:0 5px; }
                QLineEdit, QListWidget, QPlainTextEdit { background:#171b21; color:#e8edf3; border:1px solid #414956; border-radius:6px; padding:7px; }
                QPushButton { background:#343c48; color:#f4f6f8; border:1px solid #4b5665; border-radius:6px; padding:8px 12px; }
                QPushButton:hover { background:#465365; }
                QPushButton#primary { background:#2878d0; border:0; font-weight:600; padding:11px; }
                QLabel#title { font-size:23px; font-weight:700; }
                QLabel#section { font-weight:600; }
                QLabel#muted { color:#aab5c2; }
                QProgressBar { border:1px solid #414956; border-radius:5px; text-align:center; }
                QProgressBar::chunk { background:#2878d0; border-radius:4px; }
            """)
        else:
            self.setStyleSheet("""
                QMainWindow, QWidget { background:#f5f7fa; color:#202938; }
                QGroupBox { border:1px solid #d8dee8; border-radius:8px; margin-top:10px; padding:10px; }
                QGroupBox::title { subcontrol-origin:margin; left:10px; padding:0 5px; }
                QLineEdit, QListWidget, QPlainTextEdit { background:white; color:#202938; border:1px solid #d8dee8; border-radius:6px; padding:7px; }
                QPushButton { background:white; color:#263445; border:1px solid #d1d9e4; border-radius:6px; padding:8px 12px; }
                QPushButton:hover { background:#eaf1f9; }
                QPushButton#primary { background:#2376cc; color:white; border:0; font-weight:600; padding:11px; }
                QLabel#title { font-size:23px; font-weight:700; }
                QLabel#section { font-weight:600; }
                QLabel#muted { color:#718096; }
                QProgressBar { border:1px solid #d1d9e4; border-radius:5px; text-align:center; background:white; }
                QProgressBar::chunk { background:#2376cc; border-radius:4px; }
            """)

def main():
    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setFont(QFont("Microsoft YaHei UI", 9))
    w = MainWindow()
    w.show()
    sys.exit(app.exec())

if __name__ == "__main__":
    main()
