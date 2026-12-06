# -*- coding: utf-8 -*-
"""小睦文件转换器 · 主窗口壳：顶部切换「页面提取 / 图片转 ICO」两个工具页。"""
from __future__ import annotations

import sys
from pathlib import Path

from PySide6.QtCore import Qt
from PySide6.QtGui import QAction, QActionGroup, QColor, QIcon, QPainter, QPixmap
from PySide6.QtWidgets import (
    QApplication,
    QFrame,
    QHBoxLayout,
    QLabel,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QStackedWidget,
    QVBoxLayout,
    QWidget,
)

from core.iconizer import IMAGE_EXTS
from core.models import SUPPORTED_EXTS
from core.sheetconv import CONVERT_EXTS
from core.toc import DOCX_EXTS as TOC_EXTS
from ui import settings
from ui import theme as theme_mod
from ui.dnd import FileDropRouter, collect_by_ext
from ui.extract_page import ExtractPage
from ui.ico_page import IcoPage
from ui.sheet_page import SheetPage
from ui.toc_page import TocPage

APP_NAME = "小睦文件转换器"


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle(APP_NAME)
        self.resize(1280, 820)
        self.setWindowIcon(_make_icon())

        self._pref = settings.load()          # system / light / dark
        self._theme_actions: dict[str, QAction] = {}

        self.extract_page = ExtractPage()
        self.ico_page = IcoPage()
        self.toc_page = TocPage()
        self.sheet_page = SheetPage()

        self._build_ui()
        self._build_menu()
        self._sync_theme_ui()

        # 拖放统一在应用层接管：拖到窗口任何角落（包括输入框、日志、顶栏）都认
        self.setAcceptDrops(True)
        self.drop_router = FileDropRouter(
            self,
            hint_provider=self._drop_hint,
            handler=self.handle_dropped_paths,
            # 用实际生效的调色板取色，而不是偏好设置——跟随系统时两者可能不同
            overlay_palette=lambda: theme_mod.palette(theme_mod.applied_mode()),
        )

    # ------------------------------------------------------------------ 界面
    def _build_ui(self) -> None:
        central = QWidget()
        central.setObjectName("Root")
        self.setCentralWidget(central)
        outer = QVBoxLayout(central)
        outer.setContentsMargins(0, 0, 0, 0)
        outer.setSpacing(0)

        # 顶栏：品牌 + 工具切换
        bar = QFrame()
        bar.setObjectName("TopBar")
        bl = QHBoxLayout(bar)
        bl.setContentsMargins(14, 8, 14, 8)
        bl.setSpacing(12)

        brand = QLabel(APP_NAME)
        brand.setObjectName("Brand")
        bl.addWidget(brand)
        brand_sub = QLabel("多格式文档提取 · 图片转 ICO · Word 目录 · 表格转换")
        brand_sub.setObjectName("Muted")
        bl.addWidget(brand_sub)
        bl.addStretch(1)

        self.btn_extract = self._nav_button("页面提取")
        self.btn_ico = self._nav_button("图片转 ICO")
        self.btn_toc = self._nav_button("Word 目录")
        self.btn_sheet = self._nav_button("表格转换")
        self._nav_buttons = [self.btn_extract, self.btn_ico, self.btn_toc, self.btn_sheet]
        for btn in self._nav_buttons:
            btn.setCheckable(True)
        self.btn_extract.setChecked(True)
        self.btn_extract.clicked.connect(lambda: self._switch(0))
        self.btn_ico.clicked.connect(lambda: self._switch(1))
        self.btn_toc.clicked.connect(lambda: self._switch(2))
        self.btn_sheet.clicked.connect(lambda: self._switch(3))
        for btn in self._nav_buttons:
            bl.addWidget(btn)

        # 外观切换
        self.btn_theme = QPushButton()
        self.btn_theme.setObjectName("ThemeToggle")
        self.btn_theme.setCursor(Qt.CursorShape.PointingHandCursor)
        self.btn_theme.clicked.connect(self._toggle_theme)
        bl.addWidget(self.btn_theme)

        outer.addWidget(bar)

        # 工具页
        self.stack = QStackedWidget()
        self.stack.addWidget(self.extract_page)
        self.stack.addWidget(self.ico_page)
        self.stack.addWidget(self.toc_page)
        self.stack.addWidget(self.sheet_page)
        outer.addWidget(self.stack, 1)

    def _nav_button(self, text: str) -> QPushButton:
        b = QPushButton(text)
        b.setObjectName("Nav")
        b.setCursor(Qt.CursorShape.PointingHandCursor)
        return b

    def _switch(self, index: int) -> None:
        self.stack.setCurrentIndex(index)
        # 按列表统一置位：以后再加页面不用回来改这里（原来写死 0/1，第三个按钮永远不高亮）
        for i, btn in enumerate(self._nav_buttons):
            btn.setChecked(i == index)

    def _build_menu(self) -> None:
        bar = self.menuBar()

        # 视图：外观三选一（互斥）
        m_view = bar.addMenu("视图(&V)")
        group = QActionGroup(self)
        group.setExclusive(True)
        for key, label in (
            (settings.PREF_SYSTEM, "跟随系统外观"),
            (settings.PREF_LIGHT, "浅色"),
            (settings.PREF_DARK, "深色"),
        ):
            act = QAction(label, self)
            act.setCheckable(True)
            act.triggered.connect(lambda _checked=False, k=key: self._set_preference(k))
            group.addAction(act)
            m_view.addAction(act)
            self._theme_actions[key] = act
        m_view.addSeparator()
        a_toggle = QAction("切换深色 / 浅色", self)
        a_toggle.setShortcut("Ctrl+Shift+D")
        a_toggle.triggered.connect(self._toggle_theme)
        m_view.addAction(a_toggle)

        m_help = bar.addMenu("帮助(&H)")
        a_about = QAction("关于", self)
        a_about.triggered.connect(self._about)
        m_help.addAction(a_about)

        m_file = bar.addMenu("文件(&F)")
        a_quit = QAction("退出", self)
        a_quit.setShortcut("Ctrl+Q")
        a_quit.triggered.connect(self.close)
        m_file.addAction(a_quit)

    # ------------------------------------------------------------- 外观切换
    def _toggle_theme(self) -> None:
        """在深色 / 浅色之间切换。

        当前若是「跟随系统」，就按实际生效的那一套取反，并把结果固化
        成显式偏好——用户手动点过之后，就不该再被系统设置悄悄改回去。
        """
        current = theme_mod.resolve(self._pref)
        self._set_preference(
            settings.PREF_LIGHT if current == theme_mod.MODE_DARK else settings.PREF_DARK
        )

    def _set_preference(self, preference: str) -> None:
        self._pref = preference
        settings.save(preference)
        mode = theme_mod.resolve(preference)
        theme_mod.apply(QApplication.instance(), mode)
        theme_mod.apply_titlebar(self, mode == theme_mod.MODE_DARK)
        self._sync_theme_ui()

    def _sync_theme_ui(self) -> None:
        """同步按钮文案与菜单勾选。"""
        mode = theme_mod.resolve(self._pref)
        if mode == theme_mod.MODE_DARK:
            self.btn_theme.setText("☀ 浅色")
            self.btn_theme.setToolTip("切回浅色外观（Ctrl+Shift+D）")
        else:
            self.btn_theme.setText("☾ 深色")
            self.btn_theme.setToolTip("切换到深色外观（Ctrl+Shift+D）")

        act = self._theme_actions.get(self._pref)
        if act is not None and not act.isChecked():
            act.setChecked(True)

    def showEvent(self, event):  # noqa: N802
        super().showEvent(event)
        # 窗口句柄要等 show 之后才有效，标题栏配色放在这里
        theme_mod.apply_titlebar(self, theme_mod.resolve(self._pref) == theme_mod.MODE_DARK)

    def resizeEvent(self, event):  # noqa: N802
        super().resizeEvent(event)
        router = getattr(self, "drop_router", None)
        if router is not None:
            router.sync_geometry()

    # ------------------------------------------------------------- 拖放
    def _on_extract_page(self) -> bool:
        return self.stack.currentWidget() is self.extract_page

    def _on_toc_page(self) -> bool:
        return self.stack.currentWidget() is self.toc_page

    def _on_sheet_page(self) -> bool:
        return self.stack.currentWidget() is self.sheet_page

    def _drop_hint(self, raw_paths: list[str]) -> tuple[str, str]:
        """悬停提示：松手之前就告诉用户会发生什么。"""
        docs = collect_by_ext(raw_paths, SUPPORTED_EXTS)
        imgs = collect_by_ext(raw_paths, IMAGE_EXTS)
        tocable = collect_by_ext(raw_paths, TOC_EXTS)
        sheets = collect_by_ext(raw_paths, CONVERT_EXTS)

        if self._on_sheet_page():
            if sheets:
                names = {Path(p).suffix.lower() for p in sheets}
                if names <= {".csv", ".tsv"}:
                    sub = "CSV / TSV → XLSX，首行自动做成表头"
                elif names <= {".xlsx", ".xlsm"}:
                    sub = "XLSX → CSV，多张工作表会各出一个文件"
                else:
                    sub = "混着拖也行：CSV 转 Excel，Excel 转 CSV，各按各的来"
                return f"松手即可添加 {len(sheets)} 个表格", sub
            if docs or imgs:
                return "这些文件不是表格", "表格转换只认 CSV / TSV / XLSX / XLSM"
            return "这些文件不支持", "表格转换只认 CSV / TSV / XLSX / XLSM"

        if self._on_toc_page():
            if tocable:
                if len(tocable) > 1:
                    return f"松手为第 1 份文档生成目录（共 {len(tocable)} 份）", "目录一次只处理一份，其余的可以逐个来"
                return "松手就为这份 Word 生成目录", "原文件不动，另存为「原名_带目录.docx」"
            if docs:
                return "这些文档不是 .docx", "Word 目录只认 .docx，.doc / .rtf 请先在 Word 里另存"
            return "这些文件不支持", "Word 目录只认 .docx 文档"

        if self._on_extract_page():
            if docs:
                sub = "支持 PDF / Word / PPT / Excel，也可以直接拖整个文件夹"
                if imgs:
                    sub = f"其中 {len(imgs)} 张图片会被忽略（图片请用「图片转 ICO」）"
                return f"松手即可添加 {len(docs)} 个文件", sub
            if sheets:
                return "松手用「表格转换」打开这些 CSV", "页面提取不处理 CSV，会自动切到表格转换"
            if imgs:
                return "松手就用「图片转 ICO」打开这张图", "图片不能做页面提取，会自动切到图标工具"
            return "这些文件不支持", "页面提取只认 PDF / Word / PPT / Excel"

        if imgs:
            title = "松手即可载入这张图片" if len(imgs) == 1 else f"松手载入第 1 张（共 {len(imgs)} 张）"
            return title, "JPG / PNG / BMP / GIF / WebP / TIFF"
        if docs:
            return f"松手切到「页面提取」并添加 {len(docs)} 个文件", "图片转 ICO 只吃图片"
        return "这些文件不支持", "图片转 ICO 只认图片文件"

    def handle_dropped_paths(self, raw_paths: list[str]) -> None:
        """松手后按当前页分流。两种文件都拖进来时，先处理本页能用的。"""
        docs = collect_by_ext(raw_paths, SUPPORTED_EXTS)
        imgs = collect_by_ext(raw_paths, IMAGE_EXTS)
        tocable = collect_by_ext(raw_paths, TOC_EXTS)
        sheets = collect_by_ext(raw_paths, CONVERT_EXTS)

        if self._on_sheet_page():
            if sheets:
                self.sheet_page.add_paths(sheets)
                extra = len(raw_paths) - len(sheets)
                if extra > 0:
                    self.sheet_page.notify(
                        f"已添加 {len(sheets)} 个表格，另外 {extra} 项不是表格已忽略"
                    )
                return
            self.sheet_page.notify("这里只认表格：CSV / TSV / XLSX / XLSM")
            return

        if self._on_toc_page():
            if tocable:
                self.toc_page.add_paths(tocable)
                return
            self.toc_page.notify("这里只认 .docx：老的 .doc / .rtf 请先在 Word 里另存为 .docx 再拖进来")
            return

        if self._on_extract_page():
            if docs:
                self.extract_page.add_paths(docs)
                if imgs:
                    self.extract_page.notify(
                        f"有 {len(imgs)} 张图片被跳过：页面提取只认 PDF / Word / PPT / Excel，"
                        "图片请切到「图片转 ICO」"
                    )
                return
            if sheets:
                self._switch(3)
                self.sheet_page.add_paths(sheets)
                self.sheet_page.notify(f"CSV 不走页面提取，已切到「表格转换」并添加 {len(sheets)} 个文件")
                return
            if imgs:
                self._switch(1)
                self.ico_page.load_path(imgs[0])
                if len(imgs) > 1:
                    self.ico_page.notify(
                        f"一次只能转换一张，已载入 {Path(imgs[0]).name}（另外 {len(imgs) - 1} 张忽略）"
                    )
                return
            self.extract_page.notify("拖进来的文件不支持：只认 PDF / Word / PPT / Excel，也可以直接拖文件夹")
            return

        # 当前在「图片转 ICO」页
        if imgs:
            self.ico_page.load_path(imgs[0])
            if len(imgs) > 1:
                self.ico_page.notify(
                    f"一次只能转换一张，已载入 {Path(imgs[0]).name}（另外 {len(imgs) - 1} 张忽略）"
                )
            return
        if docs:
            self.extract_page.add_paths(docs)
            self._switch(0)
            self.extract_page.notify(f"拖进来的是文档，已切到「页面提取」并添加 {len(docs)} 个文件")
            return
        if sheets:
            self._switch(3)
            self.sheet_page.add_paths(sheets)
            self.sheet_page.notify(f"拖进来的是表格，已切到「表格转换」并添加 {len(sheets)} 个文件")
            return
        self.ico_page.notify("拖进来的文件不是图片：支持 JPG / PNG / BMP / GIF / WebP / TIFF")

    def _about(self) -> None:
        QMessageBox.about(
            self, f"关于 {APP_NAME}",
            f"{APP_NAME} (MuFileTools)\n\n"
            "· 页面提取：PDF / Word / PPT 按页提取，Excel 按工作表提取，\n"
            "  可存为 PNG / JPG / PDF / Word / Excel / PowerPoint。\n"
            "· 图片转 ICO：圆角实时预览，一键导出七档尺寸的 .ico 图标。\n"
            "· Word 目录：为 .docx 一键插入原生目录（1–4 级标题），原文件不动。\n"
            "· 表格转换：CSV / TSV 与 XLSX 双向互转，自动识别编码与分隔符。\n\n"
            "渲染引擎：PyMuPDF + Microsoft Office（未安装时降级 LibreOffice / openpyxl）\n"
            "图标引擎：Pillow（逐档缩放 + 抗锯齿圆角）\n"
            "表格引擎：openpyxl（纯 Python，不需要装 Excel）",
        )

    def closeEvent(self, event):  # noqa: N802
        router = getattr(self, "drop_router", None)
        if router is not None:
            router.detach()
        self.extract_page.shutdown()
        self.toc_page.shutdown()
        self.sheet_page.shutdown()
        super().closeEvent(event)


def _make_icon() -> QIcon:
    """优先用项目自带的 app_icon.ico，缺失时用代码画一个兜底图标。

    打包成 exe 后 __file__ 位于解压目录里，所以这里多试几个位置：
    源码运行、onefile 解压目录（sys._MEIPASS）、exe 同目录、当前工作目录。
    """
    from pathlib import Path

    candidates = []
    try:
        candidates.append(Path(__file__).resolve().parents[1] / "app_icon.ico")
    except Exception:
        pass
    meipass = getattr(sys, "_MEIPASS", None)
    if meipass:
        candidates.append(Path(meipass) / "app_icon.ico")
    try:
        candidates.append(Path(sys.executable).resolve().parent / "app_icon.ico")
    except Exception:
        pass
    candidates.append(Path.cwd() / "app_icon.ico")

    for ico in candidates:
        if not ico.exists():
            continue
        icon = QIcon(str(ico))
        if not icon.isNull():
            return icon
    pix = QPixmap(64, 64)
    pix.fill(QColor(0, 0, 0, 0))
    p = QPainter(pix)
    p.setRenderHint(QPainter.RenderHint.Antialiasing)
    p.setBrush(QColor("#2f6fed"))
    p.setPen(Qt.PenStyle.NoPen)
    p.drawRoundedRect(4, 6, 56, 52, 10, 10)
    p.setBrush(QColor("#ffffff"))
    p.drawRoundedRect(14, 14, 22, 26, 3, 3)
    p.setBrush(QColor("#bcd3ff"))
    p.drawRoundedRect(30, 24, 20, 16, 3, 3)
    p.end()
    return QIcon(pix)
