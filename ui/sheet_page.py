# -*- coding: utf-8 -*-
"""「表格转换」工具页：CSV / TSV ↔ XLSX 双向转换。

设计上的几个取舍
----------------
· **方向按后缀自动判断**：.csv/.tsv → .xlsx，.xlsx/.xlsm → .csv。不让人
  先选方向再选文件，拖一堆混着的表格进来也能一次跑完。
· **默认不覆盖**：输出目录里已有同名文件时自动加 `(2)`。转换这种东西
  一旦把人家的原表盖了，是找不回来的。
· **预览只读前几行**：几十万行的表也要能瞬间看到内容，不能为了预览把
  整个文件读进内存。
"""
from __future__ import annotations

import os
from pathlib import Path

from PySide6.QtCore import QSettings, Qt, QThread, QUrl, Signal
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
)

from core import sheetconv
from core.sheetconv import (
    CONVERT_EXTS,
    CSV_EXTS,
    CsvToXlsxOptions,
    XlsxToCsvOptions,
)

FILTER = (
    "表格文件 (*.csv *.tsv *.xlsx *.xlsm);;"
    "CSV (*.csv *.tsv);;"
    "Excel (*.xlsx *.xlsm);;"
    "所有文件 (*.*)"
)

DIRECTION_LABEL = {"csv2xlsx": "XLSX", "xlsx2csv": "CSV", "": "？"}


def _direction_of(path: str) -> str:
    suffix = Path(path).suffix.lower()
    if suffix in CSV_EXTS:
        return "csv2xlsx"
    if suffix in sheetconv.XLSX_EXTS:
        return "xlsx2csv"
    return ""


class _ConvertWorker(QThread):
    """批量转换放后台：一个几百 MB 的表能跑十几秒，卡住界面就等于不能用。"""

    progress = Signal(int, int, str)
    done = Signal(list)              # list[sheetconv.ConvertResult]

    def __init__(self, paths: list[str], out_dir: str, overwrite: str,
                 csv_opts: CsvToXlsxOptions, xlsx_opts: XlsxToCsvOptions, parent=None):
        super().__init__(parent)
        self._paths = list(paths)
        self._out_dir = out_dir
        self._overwrite = overwrite
        self._csv_opts = csv_opts
        self._xlsx_opts = xlsx_opts

    def run(self) -> None:  # noqa: D102
        results: list[sheetconv.ConvertResult] = []
        total = len(self._paths)
        for i, path in enumerate(self._paths, start=1):
            self.progress.emit(i - 1, total, f"正在转换 {Path(path).name}")
            try:
                res = sheetconv.convert_file(
                    path,
                    self._out_dir or None,
                    overwrite=self._overwrite,
                    csv_opts=self._csv_opts,
                    xlsx_opts=self._xlsx_opts,
                )
            except Exception as exc:  # noqa: BLE001
                res = sheetconv.ConvertResult(src=Path(path), error=str(exc))
            results.append(res)
            self.progress.emit(i, total, f"{Path(path).name} 完成")
        self.done.emit(results)


class SheetPage(QWidget):
    """把 CSV / TSV 变成 Excel，或把 Excel 拆成 CSV。"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setObjectName("Root")
        self.setAcceptDrops(True)

        self.paths: list[str] = []
        self._worker: _ConvertWorker | None = None
        self._last_out_dir: str = ""
        self._settings = QSettings("MuFileTools", "SheetPage")

        self._build_ui()
        self._restore_settings()
        self._refresh_list()
        self._refresh_preview()

    # ------------------------------------------------------------------ 界面
    def _build_ui(self) -> None:
        outer = QVBoxLayout(self)
        outer.setContentsMargins(14, 12, 14, 10)
        outer.setSpacing(10)

        head = QHBoxLayout()
        title_box = QVBoxLayout()
        title_box.setSpacing(2)
        t = QLabel("表格转换 CSV ↔ XLSX")
        t.setObjectName("Title")
        sub = QLabel("把 CSV / TSV 变成 Excel 表格，或把 Excel 拆成 CSV；方向按后缀自动判断")
        sub.setObjectName("Subtitle")
        title_box.addWidget(t)
        title_box.addWidget(sub)
        head.addLayout(title_box)
        head.addStretch(1)
        self.btn_add = QPushButton("添加表格…")
        self.btn_add.clicked.connect(self.choose_files)
        head.addWidget(self.btn_add)
        self.btn_clear = QPushButton("清空")
        self.btn_clear.setObjectName("Ghost")
        self.btn_clear.clicked.connect(self.clear)
        head.addWidget(self.btn_clear)
        outer.addLayout(head)

        body = QHBoxLayout()
        body.setSpacing(10)

        # ---------------------------------------------------------- 左：文件列表
        left = QFrame()
        left.setObjectName("Panel")
        lv = QVBoxLayout(left)
        lv.setContentsMargins(12, 12, 12, 12)
        lv.setSpacing(8)
        lsec = QLabel("待转换文件")
        lsec.setObjectName("Section")
        lv.addWidget(lsec)
        self.list = QListWidget()
        self.list.setObjectName("Files")
        self.list.setMinimumHeight(220)
        self.list.setSelectionMode(QListWidget.SelectionMode.ExtendedSelection)
        self.list.currentRowChanged.connect(self._refresh_preview)
        lv.addWidget(self.list, 1)
        tip = QLabel(
            "CSV / TSV → XLSX ，XLSX / XLSM → CSV。\n"
            "可一次拖多个（也支持整个文件夹）；同名文件自动加序号，不会盖掉原件。"
        )
        tip.setObjectName("Muted")
        tip.setWordWrap(True)
        lv.addWidget(tip)
        body.addWidget(left, 3)

        # ---------------------------------------------------------- 右：选项 + 预览
        right = QFrame()
        right.setObjectName("Panel")
        rv = QVBoxLayout(right)
        rv.setContentsMargins(12, 12, 12, 12)
        rv.setSpacing(8)
        rsec = QLabel("转换选项")
        rsec.setObjectName("Section")
        rv.addWidget(rsec)

        # 方向提示：跟着当前选中的文件走。以前这里是一行写死的标题，
        # 选着 Excel 也照样显示「CSV → XLSX」，看着像转换方向选错了。
        self.dir_hint = QLabel()
        self.dir_hint.setObjectName("Hint")
        self.dir_hint.setWordWrap(True)
        self.dir_hint.setStyleSheet(
            "font-weight: 600; padding: 4px 8px; border-radius: 6px;"
            "background: rgba(120, 150, 220, 0.12);"
        )
        rv.addWidget(self.dir_hint)

        self.csv_block, csv_lay = self._option_block("CSV → XLSX（读 CSV，写 Excel）")
        grid1 = QGridLayout()
        grid1.setHorizontalSpacing(8)
        grid1.setVerticalSpacing(6)
        grid1.addWidget(QLabel("读取编码"), 0, 0)
        self.enc_read = QComboBox()
        for key, label in (("auto", "自动识别"), ("utf-8", "UTF-8"),
                           ("gb18030", "GBK / GB18030")):
            self.enc_read.addItem(label, key)
        self.enc_read.setToolTip("自动：先按 BOM，再试 UTF-8，最后按 GBK 解。Windows 上 Excel 存的 CSV 基本都是 GBK。")
        grid1.addWidget(self.enc_read, 0, 1)
        grid1.addWidget(QLabel("分隔符"), 1, 0)
        self.delim_read = QComboBox()
        for key, label in (("auto", "自动识别"), (",", "逗号 ,"), (";", "分号 ;"),
                           ("\t", "制表符 Tab"), ("|", "竖线 |")):
            self.delim_read.addItem(label, key)
        grid1.addWidget(self.delim_read, 1, 1)
        csv_lay.addLayout(grid1)
        self.opt_header = QCheckBox("首行作为表头（加粗 + 筛选 + 冻结首行）")
        self.opt_header.setChecked(True)
        self.opt_infer = QCheckBox("智能识别数字与日期（前导零、长数字保留为文本）")
        self.opt_infer.setChecked(True)
        self.opt_infer.setToolTip(
            "00123 这类前导零、以及 16 位以上的身份证 / 银行卡号会保持文本，避免丢零和丢精度。"
        )
        csv_lay.addWidget(self.opt_header)
        csv_lay.addWidget(self.opt_infer)
        rv.addWidget(self.csv_block)

        self.xlsx_block, xlsx_lay = self._option_block("XLSX → CSV（读 Excel，写 CSV）")
        grid2 = QGridLayout()
        grid2.setHorizontalSpacing(8)
        grid2.setVerticalSpacing(6)
        grid2.addWidget(QLabel("写出编码"), 0, 0)
        self.enc_write = QComboBox()
        for key, label in (("utf-8-sig", "UTF-8（带 BOM，Excel 双击不乱码）"),
                           ("utf-8", "UTF-8（无 BOM）"),
                           ("gb18030", "GBK / GB18030")):
            self.enc_write.addItem(label, key)
        grid2.addWidget(self.enc_write, 0, 1)
        grid2.addWidget(QLabel("分隔符"), 1, 0)
        self.delim_write = QComboBox()
        for key, label in ((",", "逗号 ,"), ("\t", "制表符 Tab"), (";", "分号 ;")):
            self.delim_write.addItem(label, key)
        grid2.addWidget(self.delim_write, 1, 1)
        grid2.addWidget(QLabel("工作表"), 2, 0)
        self.sheet_scope = QComboBox()
        self.sheet_scope.addItem("每张表各出一个 CSV", True)
        self.sheet_scope.addItem("只导第一张表", False)
        grid2.addWidget(self.sheet_scope, 2, 1)
        xlsx_lay.addLayout(grid2)
        rv.addWidget(self.xlsx_block)

        # 重名策略两个方向都用得上（CSV→XLSX 也会自动加序号），所以放共用区，
        # 不能跟着某一组一起置灰。
        rv.addSpacing(4)
        grid3 = QGridLayout()
        grid3.setHorizontalSpacing(8)
        grid3.setVerticalSpacing(6)
        grid3.addWidget(self._group_label("输出"), 0, 0, 1, 2)
        grid3.addWidget(QLabel("重名时"), 1, 0)
        self.overwrite_box = QComboBox()
        self.overwrite_box.addItem("自动加序号（推荐）", "rename")
        self.overwrite_box.addItem("直接覆盖", "overwrite")
        self.overwrite_box.addItem("跳过不转", "skip")
        grid3.addWidget(self.overwrite_box, 1, 1)
        rv.addLayout(grid3)

        psec = QLabel("预览")
        psec.setObjectName("Section")
        rv.addWidget(psec)
        self.preview_info = QLabel("还没有选择文件")
        self.preview_info.setObjectName("Muted")
        rv.addWidget(self.preview_info)
        self.preview = QTableWidget(0, 0)
        self.preview.setMinimumHeight(150)
        self.preview.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.preview.setSelectionMode(QTableWidget.SelectionMode.NoSelection)
        self.preview.setAlternatingRowColors(False)
        self.preview.horizontalHeader().setDefaultSectionSize(96)
        self.preview.verticalHeader().setDefaultSectionSize(24)
        rv.addWidget(self.preview, 1)
        body.addWidget(right, 2)

        outer.addLayout(body, 1)

        # ---------------------------------------------------------- 底栏
        bar = QFrame()
        bar.setObjectName("Panel")
        bh = QHBoxLayout(bar)
        bh.setContentsMargins(12, 10, 12, 10)
        bh.setSpacing(8)
        bh.addWidget(QLabel("输出到"))
        self.out_dir = QLineEdit()
        self.out_dir.setPlaceholderText("留空 = 与源文件同目录")
        bh.addWidget(self.out_dir, 1)
        b_browse = QPushButton("…")
        b_browse.setFixedWidth(36)
        b_browse.clicked.connect(self._choose_outdir)
        bh.addWidget(b_browse)
        self.btn_open = QPushButton("打开输出目录")
        self.btn_open.setObjectName("Ghost")
        self.btn_open.setEnabled(False)
        self.btn_open.clicked.connect(self._open_out_dir)
        bh.addWidget(self.btn_open)
        self.btn_go = QPushButton("开始转换")
        self.btn_go.setObjectName("Primary")
        self.btn_go.setMinimumHeight(36)
        self.btn_go.clicked.connect(self.start)
        bh.addWidget(self.btn_go)
        outer.addWidget(bar)

        self.status = QLabel("就绪 — 把 CSV / TSV / Excel 拖到窗口任意位置，或点「添加表格…」")
        self.status.setObjectName("Muted")
        outer.addWidget(self.status)

    def _group_label(self, text: str) -> QLabel:
        label = QLabel(text)
        label.setObjectName("Hint")
        label.setStyleSheet("font-weight: 600; margin-top: 2px;")
        return label

    def _option_block(self, title: str) -> tuple[QWidget, QVBoxLayout]:
        """把一组选项（标题 + 控件）装进一个容器，好整组置灰。"""
        box = QWidget()
        lay = QVBoxLayout(box)
        lay.setContentsMargins(0, 0, 0, 0)
        lay.setSpacing(6)
        lay.addWidget(self._group_label(title))
        return box, lay

    # ------------------------------------------------------------------ 方向
    def _refresh_direction(self) -> None:
        """「当前方向」必须跟着文件走。

        列表里可以混着 CSV 和 Excel，所以分三种情况：
        · 空列表      —— 不说死，只提示按后缀判断
        · 方向一致    —— 明确写出方向，并把另一组用不上的选项置灰
        · 混着来      —— 说明各转各的，两组选项都留着（批量里两种都要用）
        """
        if not hasattr(self, "dir_hint"):      # 构造期还没建好控件
            return
        kinds = [_direction_of(p) for p in self.paths]
        n_csv = kinds.count("csv2xlsx")
        n_xlsx = kinds.count("xlsx2csv")
        total = len(kinds)

        if not total:
            self.dir_hint.setText("方向：按文件后缀自动判断（.csv/.tsv → 表格，.xlsx → CSV）")
            self.csv_block.setEnabled(True)
            self.xlsx_block.setEnabled(True)
            return

        if n_csv and n_xlsx:
            dirs = {"csv2xlsx": "CSV → XLSX", "xlsx2csv": "XLSX → CSV"}
            row = self.list.currentRow()
            cur = kinds[row] if 0 <= row < total else ""
            if cur:
                self.dir_hint.setText(
                    f"当前「{Path(self.paths[row]).name}」：{dirs[cur]} · "
                    f"这批混着 {n_csv} 个 CSV → XLSX、{n_xlsx} 个 XLSX → CSV"
                )
            else:
                self.dir_hint.setText(
                    f"方向：混合 · CSV → XLSX {n_csv} 个 · XLSX → CSV {n_xlsx} 个（各按后缀处理）"
                )
            self.csv_block.setEnabled(True)
            self.xlsx_block.setEnabled(True)
            return

        if n_csv:
            self.dir_hint.setText(f"当前方向：CSV → XLSX · 共 {n_csv} 个文件")
            self.csv_block.setEnabled(True)
            self.xlsx_block.setEnabled(False)
        else:
            self.dir_hint.setText(f"当前方向：XLSX → CSV · 共 {n_xlsx} 个文件")
            self.csv_block.setEnabled(False)
            self.xlsx_block.setEnabled(True)

    # ------------------------------------------------------------------ 设置
    def _restore_settings(self) -> None:
        s = self._settings
        for box, key in ((self.enc_read, "enc_read"), (self.delim_read, "delim_read"),
                         (self.enc_write, "enc_write"), (self.delim_write, "delim_write"),
                         (self.overwrite_box, "overwrite")):
            value = s.value(key, "")
            if value:
                idx = box.findData(value)
                if idx >= 0:
                    box.setCurrentIndex(idx)
        idx = self.sheet_scope.findData(s.value("all_sheets", "true") in (True, "true"))
        if idx >= 0:
            self.sheet_scope.setCurrentIndex(idx)
        self.opt_header.setChecked(s.value("header", "true") in (True, "true"))
        self.opt_infer.setChecked(s.value("infer", "true") in (True, "true"))
        self.out_dir.setText(str(s.value("out_dir", "") or ""))

    def _save_settings(self) -> None:
        s = self._settings
        s.setValue("enc_read", self.enc_read.currentData())
        s.setValue("delim_read", self.delim_read.currentData())
        s.setValue("enc_write", self.enc_write.currentData())
        s.setValue("delim_write", self.delim_write.currentData())
        s.setValue("overwrite", self.overwrite_box.currentData())
        s.setValue("all_sheets", "true" if self.sheet_scope.currentData() else "false")
        s.setValue("header", "true" if self.opt_header.isChecked() else "false")
        s.setValue("infer", "true" if self.opt_infer.isChecked() else "false")
        s.setValue("out_dir", self.out_dir.text().strip())

    # ------------------------------------------------------------------ 文件
    def choose_files(self) -> None:
        paths, _ = QFileDialog.getOpenFileNames(self, "选择表格", str(Path.home()), FILTER)
        if paths:
            self.add_paths(paths)

    def add_paths(self, paths: list[str]) -> None:
        """给主窗口的拖放路由用。文件夹由路由层递归展开。"""
        if not paths:
            return
        known = {os.path.normcase(os.path.abspath(p)) for p in self.paths}
        added, skipped = 0, 0
        for raw in paths:
            p = Path(raw)
            if not p.is_file() or p.suffix.lower() not in CONVERT_EXTS:
                skipped += 1
                continue
            key = os.path.normcase(os.path.abspath(str(p)))
            if key in known:
                continue
            known.add(key)
            self.paths.append(str(p))
            added += 1
        self._refresh_list()
        if added:
            self.list.setCurrentRow(0)
            self.notify(f"已添加 {added} 个文件" + (f"，{skipped} 个不支持已忽略" if skipped else ""))
        elif skipped:
            self.notify("这些文件不支持：只认 CSV / TSV / XLSX / XLSM")

    def clear(self) -> None:
        if self._worker is not None:
            return
        self.paths = []
        self._refresh_list()
        self._refresh_preview()
        self.btn_open.setEnabled(False)
        self.notify("就绪 — 把 CSV / TSV / Excel 拖到窗口任意位置，或点「添加表格…」")

    def notify(self, text: str) -> None:
        """给外部（主窗口的拖放路由）用的提示入口。"""
        self.status.setText(text)

    def _refresh_list(self) -> None:
        self.list.blockSignals(True)
        self.list.clear()
        for path in self.paths:
            p = Path(path)
            target = DIRECTION_LABEL[_direction_of(path)]
            item = QListWidgetItem(f"{p.name}   →   {target}")
            item.setToolTip(path)
            self.list.addItem(item)
        self.list.blockSignals(False)
        if not self.paths:
            self.list.clearSelection()
        elif self.list.currentRow() < 0:
            self.list.setCurrentRow(0)
        self._refresh_direction()

    # ------------------------------------------------------------------ 预览
    def _refresh_preview(self, *_args) -> None:
        self._refresh_direction()
        row = self.list.currentRow()
        if row < 0 or row >= len(self.paths):
            self.preview.clear()
            self.preview.setRowCount(0)
            self.preview.setColumnCount(0)
            self.preview_info.setText("还没有选择文件")
            return

        path = self.paths[row]
        QApplication.setOverrideCursor(Qt.CursorShape.WaitCursor)
        try:
            data = sheetconv.preview_table(path)
        except Exception as exc:  # noqa: BLE001
            QApplication.restoreOverrideCursor()
            self.preview_info.setText(f"读不了这个文件：{exc}")
            self.preview.clear()
            self.preview.setRowCount(0)
            self.preview.setColumnCount(0)
            return
        finally:
            QApplication.restoreOverrideCursor()

        rows = data.get("rows") or []
        cols = max((len(r) for r in rows), default=0)
        self.preview.clear()
        self.preview.setRowCount(len(rows))
        self.preview.setColumnCount(cols)
        if cols:
            self.preview.setHorizontalHeaderLabels(
                [chr(ord("A") + i) if i < 26 else f"列{i + 1}" for i in range(cols)]
            )
        self.preview.setVerticalHeaderLabels([str(i + 1) for i in range(len(rows))])
        for r, line in enumerate(rows):
            for c, text in enumerate(line):
                item = QTableWidgetItem(text)
                item.setToolTip(text)
                self.preview.setItem(r, c, item)

        note = data.get("note", "")
        shape = f"预览 {len(rows)} 行 × {cols} 列" if rows else "没有读到内容"
        self.preview_info.setText(f"{note} · {shape}" if note else shape)

    # ------------------------------------------------------------------ 转换
    def start(self) -> None:
        if self._worker is not None:
            return
        if not self.paths:
            QMessageBox.information(self, "提示", "先添加要转换的表格。")
            return
        out_text = self.out_dir.text().strip()
        if out_text:
            try:
                Path(out_text).mkdir(parents=True, exist_ok=True)
            except OSError as exc:
                QMessageBox.critical(self, "输出目录不可用", f"{out_text}\n\n{exc}")
                return

        csv_opts = CsvToXlsxOptions(
            encoding=self.enc_read.currentData(),
            delimiter=self.delim_read.currentData(),
            header=self.opt_header.isChecked(),
            infer=self.opt_infer.isChecked(),
        )
        xlsx_opts = XlsxToCsvOptions(
            encoding=self.enc_write.currentData(),
            delimiter=self.delim_write.currentData(),
            all_sheets=bool(self.sheet_scope.currentData()),
        )

        self._save_settings()
        self.btn_go.setEnabled(False)
        self.btn_add.setEnabled(False)
        self.btn_clear.setEnabled(False)
        self.btn_open.setEnabled(False)
        self.status.setText(f"正在转换 {len(self.paths)} 个文件…")

        self._worker = _ConvertWorker(
            self.paths, out_text, self.overwrite_box.currentData(), csv_opts, xlsx_opts, self
        )
        self._worker.progress.connect(self._on_progress)
        self._worker.done.connect(self._on_done)
        self._worker.finished.connect(self._worker.deleteLater)
        self._worker.start()

    def _on_progress(self, done: int, total: int, message: str) -> None:
        if total:
            self.status.setText(f"[{done}/{total}] {message}")

    def _on_done(self, results: list) -> None:
        self._worker = None
        self.btn_go.setEnabled(True)
        self.btn_add.setEnabled(True)
        self.btn_clear.setEnabled(True)

        ok = [r for r in results if r.ok and r.outputs]
        skipped = [r for r in results if r.ok and not r.outputs]
        failed = [r for r in results if not r.ok]
        warnings: list[str] = []
        for r in results:
            for w in r.warnings:
                warnings.append(f"{r.src.name}：{w}")

        outs = [p for r in ok for p in r.outputs]
        self._last_out_dir = str(outs[0].parent) if outs else ""
        self.btn_open.setEnabled(bool(self._last_out_dir))

        parts = [f"成功 {len(ok)} 个"]
        if skipped:
            parts.append(f"跳过 {len(skipped)} 个")
        if failed:
            parts.append(f"失败 {len(failed)} 个")
        where = f" → {self._last_out_dir}" if self._last_out_dir else ""
        self.status.setText("转换完成：" + "，".join(parts) + where)

        if failed or warnings:
            lines: list[str] = []
            if failed:
                lines.append("没有转成功的：")
                lines.extend(f"· {r.src.name}：{r.error}" for r in failed[:6])
                if len(failed) > 6:
                    lines.append(f"· 还有 {len(failed) - 6} 个…")
            if warnings:
                if lines:
                    lines.append("")
                lines.append("需要留意的提示：")
                lines.extend(f"· {w}" for w in warnings[:6])
                if len(warnings) > 6:
                    lines.append(f"· 还有 {len(warnings) - 6} 条…")
            QMessageBox.warning(self, "转换完成，但有问题需要看看", "\n".join(lines))
        elif ok:
            detail = "\n".join(
                f"· {r.src.name}" + (f" → {r.outputs[0].name}" if len(r.outputs) == 1
                                     else f" → {len(r.outputs)} 个文件")
                for r in ok[:8]
            )
            if len(ok) > 8:
                detail += f"\n· 还有 {len(ok) - 8} 个…"
            QMessageBox.information(
                self, "转换完成",
                f"共 {len(ok)} 个文件，输出到：\n{self._last_out_dir or '源文件同目录'}\n\n{detail}",
            )

    def _choose_outdir(self) -> None:
        start = self.out_dir.text().strip() or str(Path.home())
        path = QFileDialog.getExistingDirectory(self, "选择输出目录", start)
        if path:
            self.out_dir.setText(path)

    def _open_out_dir(self) -> None:
        if not self._last_out_dir:
            return
        QDesktopServices.openUrl(QUrl.fromLocalFile(self._last_out_dir))

    # ------------------------------------------------------------------ 收尾
    def shutdown(self) -> None:
        self._save_settings()
        worker = self._worker
        if worker is not None:
            try:
                worker.wait(3000)
            except Exception:  # noqa: BLE001
                pass
            self._worker = None

    def dragEnterEvent(self, event):  # noqa: N802
        if event.mimeData().hasUrls():
            event.acceptProposedAction()

    def dropEvent(self, event):  # noqa: N802
        # 拖放统一由 ui/dnd.FileDropRouter 接管，这里只是没有路由时的兜底
        paths = [u.toLocalFile() for u in event.mimeData().urls() if u.isLocalFile()]
        handler = getattr(self.window(), "handle_dropped_paths", None)
        if handler is not None:
            handler(paths)
            return
        self.add_paths(paths)
