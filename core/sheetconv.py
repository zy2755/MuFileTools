# -*- coding: utf-8 -*-
"""CSV ↔ XLSX 双向转换。

为什么单独开一个模块
--------------------
页面提取走的是「渲染 + 抽页」，而表格转换只关心**单元格里的值**，两者
的取舍完全相反：

  · 转 CSV 时不保留格式（也没有格式可留），但数字/日期要还原成 Excel
    认得的样子，否则一列金额全变成文本，排序、求和都用不了；
  · 转 XLSX 时不能"贴心"过头：`00123`、`13800138000`、18 位身份证号
    这类内容一旦被当成数字就会丢前导零、丢精度，而且**无法从结果看出来**。
    所以宁可按文本存，也绝不猜。

编码这块也踩过坑：Windows 上 Excel 默认另存的 CSV 是 GBK，而有 BOM 的
UTF-8 又会被某些工具读成 "\\ufeff姓名"。这里统一按
「BOM → UTF-8 → GB18030」的顺序试，并把最终用了哪种编码回报给界面。

公开接口
--------
    decode_bytes(data, preference)          -> (text, encoding, warning)
    sniff_delimiter(text)                   -> ","
    csv_to_xlsx(src, dst, opts)             -> {rows, cols, encoding, ...}
    xlsx_to_csv(src, out_dir, opts)         -> {outputs, warnings, ...}
    convert_file(src, out_dir, ...)         -> ConvertResult
"""
from __future__ import annotations

import codecs
import csv
import datetime as dt
import io
import math
import re
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable, Sequence

from openpyxl import Workbook, load_workbook
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

# 认哪些后缀。.tsv 走同一套流程，只是默认分隔符是制表符。
CSV_EXTS = {".csv", ".tsv"}
XLSX_EXTS = {".xlsx", ".xlsm"}
CONVERT_EXTS = CSV_EXTS | XLSX_EXTS

# Excel 的硬上限
MAX_ROWS = 1_048_576
MAX_COLS = 16_384
MAX_CELL_TEXT = 32_767          # 单个单元格最多 32767 个字符

DELIMITERS = {
    "comma": ",",
    "semicolon": ";",
    "tab": "\t",
    "pipe": "|",
}
_DELIM_LABEL = {",": "逗号", ";": "分号", "\t": "制表符", "|": "竖线"}

ENCODINGS = {
    "auto": "自动识别",
    "utf-8-sig": "UTF-8（带 BOM）",
    "utf-8": "UTF-8",
    "gb18030": "GBK / GB18030（Excel 默认）",
    "utf-16": "UTF-16",
}


@dataclass
class CsvToXlsxOptions:
    """CSV → XLSX 的选项。"""

    encoding: str = "auto"        # auto / utf-8-sig / utf-8 / gb18030 / utf-16
    delimiter: str = "auto"       # auto / 具体分隔符
    header: bool = True           # 首行当表头：加粗 + 筛选 + 冻结
    infer: bool = True            # 识别数字与日期
    sheet_name: str = ""          # 空 = 用文件名


@dataclass
class XlsxToCsvOptions:
    """XLSX → CSV 的选项。"""

    encoding: str = "utf-8-sig"   # 默认带 BOM：Windows 上双击不乱码
    delimiter: str = ","
    all_sheets: bool = True       # 每张工作表各出一个 CSV
    formula_fallback: bool = True # 公式没有缓存值时，导出公式原文而不是空


@dataclass
class ConvertResult:
    """一个源文件的转换结果。"""

    src: Path
    direction: str = ""           # csv2xlsx / xlsx2csv / ""
    outputs: list[Path] = field(default_factory=list)
    detail: str = ""
    warnings: list[str] = field(default_factory=list)
    error: str = ""

    @property
    def ok(self) -> bool:
        return not self.error


# --------------------------------------------------------------------------- 编码

_BOMS: tuple[tuple[bytes, str], ...] = (
    (codecs.BOM_UTF32_LE, "utf-32"),
    (codecs.BOM_UTF32_BE, "utf-32"),
    (codecs.BOM_UTF8, "utf-8-sig"),
    (codecs.BOM_UTF16_LE, "utf-16"),
    (codecs.BOM_UTF16_BE, "utf-16"),
)


def _looks_like_utf16(data: bytes) -> str:
    """没有 BOM 的 UTF-16：ASCII 文本每隔一个字节就是 0x00。

    只在前 4KB 里判断，命中率足够，误判概率极低（普通 GBK 文本里
    几乎不会出现 NUL 字节）。
    """
    head = data[:4000]
    if len(head) < 8 or b"\x00" not in head:
        return ""
    even_zero = head[0::2].count(0)
    odd_zero = head[1::2].count(0)
    half = len(head) // 2
    if odd_zero > half * 0.6 and even_zero < half * 0.2:
        return "utf-16-le"
    if even_zero > half * 0.6 and odd_zero < half * 0.2:
        return "utf-16-be"
    return ""


def decode_bytes(data: bytes, preference: str = "auto") -> tuple[str, str, str]:
    """把字节流解成文本，返回 (文本, 实际编码, 提示)。

    顺序：显式指定 → BOM → UTF-16 特征 → UTF-8 严格 → GB18030。
    UTF-8 一定要**严格**试：GB18030 能把几乎任何字节解出来，先试它会
    把正常的 UTF-8 中文解成乱码，而且不报错。
    """
    if not data:
        return "", preference if preference != "auto" else "utf-8", ""

    skipped = ""
    if preference and preference != "auto":
        try:
            return data.decode(preference), preference, ""
        except (LookupError, UnicodeDecodeError):
            # 指定的编码解不动就退回自动识别，但要把这件事说清楚，
            # 否则用户以为"我明明选了 UTF-8"，却拿到另一种编码的结果
            skipped = preference

    def _done(text: str, enc: str, note: str = "") -> tuple[str, str, str]:
        if skipped:
            label = ENCODINGS.get(skipped, skipped)
            extra = f"按 {label} 解不开，已自动改用 {ENCODINGS.get(enc, enc)}。"
            note = f"{extra}{note}"
        return text, enc, note

    for bom, enc in _BOMS:
        if data.startswith(bom):
            try:
                return _done(data.decode(enc), enc)
            except UnicodeDecodeError:
                break

    guess = _looks_like_utf16(data)
    if guess:
        try:
            return _done(data.decode(guess), guess)
        except UnicodeDecodeError:
            pass

    try:
        return _done(data.decode("utf-8"), "utf-8")
    except UnicodeDecodeError:
        pass

    try:
        return _done(data.decode("gb18030"), "gb18030")
    except UnicodeDecodeError:
        pass

    # 真的解不动了：宁可给个能看见的乱码，也不要抛异常让整批任务停掉
    return (
        data.decode("utf-8", errors="replace"),
        "utf-8",
        "这个文件既不是 UTF-8 也不是 GB18030，已强制按 UTF-8 解码，个别字符可能是乱码。",
    )


# --------------------------------------------------------------------------- 分隔符

def _score_delimiter(text: str, delim: str) -> tuple[float, int]:
    """给候选分隔符打分：列数一致的行越多分越高，列多者优先。"""
    sample = text[:200_000]
    try:
        rows = list(csv.reader(io.StringIO(sample), delimiter=delim))
    except csv.Error:
        return (0.0, 0)
    rows = [r for r in rows if any(c.strip() for c in r)]
    if not rows:
        return (0.0, 0)

    counts = [len(r) for r in rows]
    freq: dict[int, int] = {}
    for c in counts:
        freq[c] = freq.get(c, 0) + 1
    mode, hits = max(freq.items(), key=lambda kv: kv[1])
    if mode < 2:
        return (0.0, 0)
    # 一致率为主，列数为辅（权重压低，避免把正文里的逗号当成更多列）
    return (hits / len(counts), mode)


def sniff_delimiter(text: str, fallback: str = ",") -> str:
    """从 , ; \\t | 里挑最像分隔符的那个。

    做法是拿每个候选真的切一遍，看哪种切法"每行列数最整齐"——比单纯数
    字符出现次数靠谱：正文里带逗号的文件（例如 `名称,备注`，备注写满
    逗号）也能选对。
    """
    best: tuple[float, int] = (-1.0, 0)
    best_delim = fallback
    for delim in DELIMITERS.values():
        score, width = _score_delimiter(text, delim)
        if score > best[0] + 1e-9 or (abs(score - best[0]) < 1e-9 and width > best[1]):
            best = (score, width)
            best_delim = delim
    return best_delim if best[1] >= 2 else fallback


def delimiter_label(delim: str) -> str:
    return _DELIM_LABEL.get(delim, repr(delim))


# --------------------------------------------------------------------------- 类型识别

_FLOAT_RE = re.compile(r"\d+(?:\.\d*)?(?:[eE][+-]?\d+)?")
_ISO_DATE_RE = re.compile(r"^(\d{4})-(\d{1,2})-(\d{1,2})$")
_ISO_DT_RE = re.compile(
    r"^(\d{4})-(\d{1,2})-(\d{1,2})[ T](\d{1,2}):(\d{2})(?::(\d{2}))?$"
)


def coerce_cell(raw: str) -> tuple[object, str | None]:
    """把 CSV 里的一段文本转成合适的 Excel 值，返回 (值, 数字格式)。

    保守原则：**看着像但不确定的一律留文本**。具体是这些情况：
      · 有前后空格            → 文本（空格可能有意义）
      · 前导零（00123）        → 文本（编号、邮编、工号）
      · 16 位以上纯数字        → 文本（身份证 / 银行卡，float 存不下）
      · 带 + 号（+86…）        → 文本（电话）
      · 百分比、千分位、货币    → 文本（不同地区格式太杂）
      · 只有 YYYY-MM-DD 与 YYYY-MM-DD HH:MM[:SS] 才认成日期
    """
    text = raw
    if not text or text != text.strip():
        return text, None
    if len(text) > 32:
        return text, None

    body = text
    negative = False
    if body[0] == "-":
        negative = True
        body = body[1:]
    elif body[0] == "+":
        return text, None          # +86… / +1.5：保留原样，别自作聪明
    if not body:
        return text, None

    # ---- 纯整数
    if body.isascii() and body.isdigit():
        if len(body) > 1 and body[0] == "0":
            return text, None
        if len(body) >= 16:
            return text, None
        value = int(body)
        return (-value if negative else value), None

    # ---- 小数 / 科学计数法
    if _FLOAT_RE.fullmatch(body) and ("." in body or "e" in body.lower()):
        digits = re.sub(r"[^0-9]", "", body)
        if len(digits) > 15:
            return text, None
        try:
            value = float(body)
        except ValueError:
            return text, None
        if not math.isfinite(value):            # 1e1000 之类的溢出不进单元格
            return text, None
        return (-value if negative else value), None

    if negative:
        return text, None

    # ---- 日期 / 日期时间
    m = _ISO_DATE_RE.fullmatch(text)
    if m:
        try:
            return dt.date(int(m[1]), int(m[2]), int(m[3])), "yyyy-mm-dd"
        except ValueError:
            return text, None
    m = _ISO_DT_RE.fullmatch(text)
    if m:
        try:
            return (
                dt.datetime(int(m[1]), int(m[2]), int(m[3]),
                            int(m[4]), int(m[5]), int(m[6] or 0)),
                "yyyy-mm-dd hh:mm:ss",
            )
        except ValueError:
            return text, None

    return text, None


def _display_width(text: str) -> int:
    """估算显示宽度：中日韩字符按 2 个字符宽算。"""
    return sum(2 if ord(ch) > 0x2E7F else 1 for ch in text)


# --------------------------------------------------------------------------- 名称

_INVALID_SHEET_CHARS = set('[]:*?/\\')
_INVALID_FILE_CHARS = set('<>:"/\\|?*')
_RESERVED_NAMES = {
    "CON", "PRN", "AUX", "NUL",
    *(f"COM{i}" for i in range(1, 10)),
    *(f"LPT{i}" for i in range(1, 10)),
}


def safe_sheet_title(name: str, used: Iterable[str] = ()) -> str:
    """Excel 工作表名：≤31 字符，不能含 []:*?/\\，不能重名。"""
    text = "".join("_" if ch in _INVALID_SHEET_CHARS else ch for ch in (name or ""))
    text = text.strip().strip("'")[:31].strip()
    if not text:
        text = "Sheet1"
    taken = {u.lower() for u in used}
    if text.lower() not in taken:
        return text
    i = 2
    while True:
        tail = f"({i})"
        clip = text[: 31 - len(tail)].rstrip()
        cand = f"{clip}{tail}"
        if cand.lower() not in taken:
            return cand
        i += 1


def safe_file_stem(name: str, fallback: str = "sheet") -> str:
    """Windows 文件名里不能出现的字符，换成下划线。"""
    text = "".join("_" if (ch in _INVALID_FILE_CHARS or ord(ch) < 32) else ch
                   for ch in (name or ""))
    text = text.strip().rstrip(". ").strip()
    if not text:
        text = fallback
    if text.upper() in _RESERVED_NAMES:
        text = f"_{text}"
    return text[:80]


def _unique_path(path: Path, mode: str) -> Path | None:
    """mode: rename（自动加序号，默认）/ overwrite / skip。"""
    if not path.exists():
        return path
    if mode == "overwrite":
        return path
    if mode == "skip":
        return None
    i = 2
    while True:
        cand = path.with_name(f"{path.stem}({i}){path.suffix}")
        if not cand.exists():
            return cand
        i += 1


# --------------------------------------------------------------------------- CSV → XLSX

def read_csv_rows(text: str, delimiter: str, *, tolerant: bool = False) -> list[list[str]]:
    """按分隔符切行，顺手砍掉末尾的空行 / 空列。

    tolerant=True 给预览用：只读了文件前 2MB，最后一行可能被截断在引号里，
    这时 csv 会报 unexpected end of data —— 已经拿到的行照样能预览。
    """
    if not text.strip():
        return []
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=delimiter)
    rows: list[list[str]] = []
    try:
        for row in reader:
            rows.append(list(row))
    except csv.Error as exc:
        if not tolerant:
            raise ValueError(f"CSV 格式有问题（第 {reader.line_num} 行附近）：{exc}") from exc

    while rows and not any(cell.strip() for cell in rows[-1]):
        rows.pop()
    for row in rows:
        while row and row[-1] == "":
            row.pop()
    if len(rows) > MAX_ROWS - 1:
        raise ValueError(f"行数 {len(rows)} 超过 Excel 上限（{MAX_ROWS - 1} 行），请先拆分文件。")
    widest = max((len(r) for r in rows), default=0)
    if widest > MAX_COLS:
        raise ValueError(f"列数 {widest} 超过 Excel 上限（{MAX_COLS} 列），请先拆分文件。")
    return rows


def csv_to_xlsx(src: Path, dst: Path, opts: CsvToXlsxOptions | None = None) -> dict:
    """CSV / TSV → XLSX。返回统计信息（行数、列数、编码、分隔符、提示）。"""
    opts = opts or CsvToXlsxOptions()
    src, dst = Path(src), Path(dst)

    data = src.read_bytes()
    text, encoding, warning = decode_bytes(data, opts.encoding)
    text = text.lstrip("\ufeff")
    warnings = [warning] if warning else []

    default_delim = "\t" if src.suffix.lower() == ".tsv" else ","
    delimiter = opts.delimiter
    if delimiter == "auto" or not delimiter:
        delimiter = sniff_delimiter(text, fallback=default_delim)

    rows = read_csv_rows(text, delimiter)
    if not rows:
        raise ValueError("这个文件里没有任何内容（空文件或全是空行）。")

    wb = Workbook()
    ws = wb.active
    ws.title = safe_sheet_title(opts.sheet_name or src.stem)

    illegal = 0
    truncated = 0
    max_width = [0] * max(len(r) for r in rows)

    for r_idx, row in enumerate(rows, start=1):
        for c_idx, raw in enumerate(row, start=1):
            text_val = raw
            if ILLEGAL_CHARACTERS_RE.search(text_val):
                text_val = ILLEGAL_CHARACTERS_RE.sub("", text_val)
                illegal += 1
            if len(text_val) > MAX_CELL_TEXT:
                text_val = text_val[:MAX_CELL_TEXT]
                truncated += 1

            if opts.infer and text_val == raw:
                value, fmt = coerce_cell(text_val)
            else:
                value, fmt = text_val, None

            cell = ws.cell(row=r_idx, column=c_idx, value=value)
            if fmt:
                cell.number_format = fmt
            elif isinstance(value, str) and value.startswith("="):
                # CSV 里的 "=1+1" 是数据，不是公式。openpyxl 见到 = 会当公式写，
                # 打开后要么变成算式、要么触发外部引用警告，所以强制按字符串存。
                cell.data_type = "s"

            if isinstance(value, str):
                max_width[c_idx - 1] = max(
                    max_width[c_idx - 1], _display_width(value)
                )

    if opts.header and len(rows) > 1:
        head_font = Font(bold=True)
        head_fill = PatternFill("solid", fgColor="E8EEF9")
        for c_idx in range(1, len(rows[0]) + 1):
            cell = ws.cell(row=1, column=c_idx)
            cell.font = head_font
            cell.fill = head_fill
            cell.alignment = Alignment(vertical="center")
        last_col = get_column_letter(len(rows[0]))
        ws.auto_filter.ref = f"A1:{last_col}{len(rows)}"
        ws.freeze_panes = "A2"

    for idx, width in enumerate(max_width, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = max(8, min(60, width + 2))

    dst.parent.mkdir(parents=True, exist_ok=True)
    wb.save(dst)

    if illegal:
        warnings.append(f"有 {illegal} 个单元格含 Excel 不允许的控制字符，已去掉。")
    if truncated:
        warnings.append(f"有 {truncated} 个单元格超过 32767 字符，已截断。")

    return {
        "rows": len(rows),
        "cols": max(len(r) for r in rows),
        "encoding": encoding,
        "delimiter": delimiter,
        "warnings": warnings,
    }


# --------------------------------------------------------------------------- XLSX → CSV

def _float_text(value: float) -> str:
    """Excel 风格的数字文本：1.0 → 1，不出现 1.0000000000000002。"""
    if value != value or value in (float("inf"), float("-inf")):
        return str(value)
    if float(value).is_integer() and abs(value) < 1e16:
        return str(int(value))
    return format(value, ".15g")


def _date_text(value: dt.date | dt.datetime | dt.time, number_format: str) -> str:
    """按单元格格式决定要不要带时间 —— 日期格式却导出 00:00:00 很碍眼。"""
    fmt = (number_format or "").lower()
    has_time = any(tok in fmt for tok in ("h", "s"))
    if isinstance(value, dt.datetime):
        return value.strftime("%Y-%m-%d %H:%M:%S" if has_time else "%Y-%m-%d")
    if isinstance(value, dt.date):
        return value.strftime("%Y-%m-%d")
    return value.strftime("%H:%M:%S")


def _has_formulas(src: Path) -> bool:
    """直接扫 zip 里的 sheet XML 判断有没有公式，比 openpyxl 解析快得多。"""
    try:
        with zipfile.ZipFile(src) as zf:
            for name in zf.namelist():
                if not (name.startswith("xl/worksheets/") and name.endswith(".xml")):
                    continue
                # 只读前 2MB 就够判断（正常工作表的公式都在数据区靠前的位置）
                with zf.open(name) as fh:
                    if b"<f" in fh.read(2_000_000):
                        return True
    except (zipfile.BadZipFile, OSError, KeyError):
        return False
    return False


def _cell_text(value, number_format: str) -> str:
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, dt.datetime):
        return _date_text(value, number_format)
    if isinstance(value, dt.date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, dt.time):
        return value.strftime("%H:%M:%S")
    if isinstance(value, float):
        return _float_text(value)
    if isinstance(value, int):
        return str(value)
    return str(value)


def _trim(row: Sequence) -> list:
    cells = list(row)
    while cells and (cells[-1] is None or cells[-1] == ""):
        cells.pop()
    return cells


def xlsx_to_csv(
    src: Path,
    out_dir: Path,
    opts: XlsxToCsvOptions | None = None,
    overwrite: str = "rename",
) -> dict:
    """XLSX → CSV。多张工作表默认各出一个文件（否则多表会被叠成一坨）。"""
    opts = opts or XlsxToCsvOptions()
    src, out_dir = Path(src), Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    warnings: list[str] = []
    outputs: list[Path] = []

    try:
        wb = load_workbook(src, read_only=True, data_only=True)
    except Exception as exc:  # noqa: BLE001
        raise ValueError(f"读不了这个工作簿：{exc}") from exc

    formula_wb = None
    if opts.formula_fallback and _has_formulas(src):
        try:
            formula_wb = load_workbook(src, read_only=True, data_only=False)
        except Exception:  # noqa: BLE001
            formula_wb = None

    sheets = list(wb.worksheets)
    if not sheets:
        wb.close()
        raise ValueError("这个工作簿里一张工作表都没有。")
    targets = sheets if opts.all_sheets else sheets[:1]
    multi = len(targets) > 1
    stem = safe_file_stem(src.stem)

    encoding = opts.encoding if opts.encoding else "utf-8-sig"
    formula_cells = 0

    try:
        for idx, ws in enumerate(targets):
            fws = None
            if formula_wb is not None and idx < len(formula_wb.worksheets):
                fws = formula_wb.worksheets[idx]

            name = f"{stem}_{safe_file_stem(ws.title)}.csv" if multi else f"{stem}.csv"
            target = _unique_path(out_dir / name, overwrite)
            if target is None:
                warnings.append(f"已存在同名文件，按设置跳过：{name}")
                continue

            rows_written = 0
            blank_run = 0            # 先攒着：中间的空行要留，末尾的空行要丢
            with open(target, "w", encoding=encoding, newline="") as fh:
                writer = csv.writer(fh, delimiter=opts.delimiter, lineterminator="\r\n")
                v_iter = ws.iter_rows()
                f_iter = fws.iter_rows() if fws is not None else None
                for v_row in v_iter:
                    f_row = next(f_iter, ()) if f_iter is not None else ()
                    line = []
                    for i, cell in enumerate(v_row):
                        value, fmt = cell.value, cell.number_format
                        if value is None and f_row and i < len(f_row):
                            fcell = f_row[i]
                            if fcell.data_type == "f" and fcell.value:
                                line.append(str(fcell.value))
                                formula_cells += 1
                                continue
                        line.append(_cell_text(value, fmt))
                    line = _trim(line)
                    if not any(item.strip() for item in line):
                        blank_run += 1
                        continue
                    # 只在已经写过内容之后才补空行 —— 表头上方的空白没有意义
                    if rows_written:
                        for _ in range(blank_run):
                            writer.writerow([])
                            rows_written += 1
                    blank_run = 0
                    writer.writerow(line)
                    rows_written += 1
            outputs.append(target)
    finally:
        wb.close()
        if formula_wb is not None:
            formula_wb.close()

    if formula_cells:
        warnings.append(
            f"有 {formula_cells} 个公式单元格没有缓存结果（文件不是 Excel 保存的），"
            "已导出公式原文；用 Excel 打开另存一次再转会得到计算结果。"
        )
    return {"outputs": outputs, "warnings": warnings}


# --------------------------------------------------------------------------- 统一入口

def convert_file(
    src: Path | str,
    out_dir: Path | str | None = None,
    *,
    overwrite: str = "rename",
    csv_opts: CsvToXlsxOptions | None = None,
    xlsx_opts: XlsxToCsvOptions | None = None,
) -> ConvertResult:
    """按后缀自动判断方向：CSV/TSV → XLSX，XLSX/XLSM → CSV。"""
    src = Path(src)
    res = ConvertResult(src=src)
    suffix = src.suffix.lower()

    if suffix in CSV_EXTS:
        res.direction = "csv2xlsx"
        out = Path(out_dir) if out_dir else src.parent
        target = _unique_path(out / f"{safe_file_stem(src.stem)}.xlsx", overwrite)
        if target is None:
            res.detail = "已存在同名 .xlsx，按设置跳过"
            return res
        try:
            info = csv_to_xlsx(src, target, csv_opts)
        except (ValueError, OSError) as exc:
            # 单份文件出问题不该拖垮整批：把原因写进结果，界面统一展示
            res.error = str(exc)
            return res
        res.outputs = [target]
        res.warnings.extend(info["warnings"])
        res.detail = (
            f"{info['rows']} 行 × {info['cols']} 列 · "
            f"{ENCODINGS.get(info['encoding'], info['encoding'])} · "
            f"分隔符{delimiter_label(info['delimiter'])}"
        )
        return res

    if suffix in XLSX_EXTS:
        res.direction = "xlsx2csv"
        out = Path(out_dir) if out_dir else src.parent
        try:
            info = xlsx_to_csv(src, out, xlsx_opts, overwrite)
        except (ValueError, OSError) as exc:
            res.error = str(exc)
            return res
        res.outputs = info["outputs"]
        res.warnings.extend(info["warnings"])
        n = len(info["outputs"])
        res.detail = f"导出 {n} 个 CSV 文件" if n else "没有导出任何文件"
        return res

    if suffix == ".xls":
        res.error = "旧版 .xls 读不了：请在 Excel / WPS 里「另存为」一份 .xlsx 再转换。"
        return res

    res.error = f"不支持的后缀 {suffix or '（无扩展名）'}：这里只认 CSV / TSV / XLSX / XLSM"
    return res


def preview_table(path: Path | str, max_rows: int = 12, max_cols: int = 10) -> dict:
    """给界面用的预览：只读前若干行，绝不把整份大文件读进内存。"""
    path = Path(path)
    suffix = path.suffix.lower()
    info: dict = {"kind": "", "sheet": "", "rows": [], "width": 0, "note": ""}

    if suffix in CSV_EXTS:
        data = path.read_bytes()[:2_000_000]
        text, encoding, warn = decode_bytes(data, "auto")
        text = text.lstrip("\ufeff")
        default_delim = "\t" if suffix == ".tsv" else ","
        delimiter = sniff_delimiter(text, fallback=default_delim)
        rows = read_csv_rows(text, delimiter, tolerant=True)[:max_rows] if text.strip() else []
        info.update(
            kind="csv",
            rows=[r[:max_cols] for r in rows],
            width=max((len(r) for r in rows), default=0),
            note=(
                f"CSV · {ENCODINGS.get(encoding, encoding)} · 分隔符{delimiter_label(delimiter)}"
                + ("（预览按前 2MB 取样）" if warn else "")
            ),
        )
        return info

    if suffix in XLSX_EXTS:
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb.worksheets[0]
            rows = []
            for row in ws.iter_rows(max_row=max_rows):
                rows.append([_cell_text(c.value, c.number_format) for c in row[:max_cols]])
            width = max((len(r) for r in rows), default=0)
            info.update(
                kind="xlsx",
                sheet=ws.title,
                rows=rows,
                width=width,
                note=f"Excel · 共 {len(wb.worksheets)} 张工作表 · 当前预览「{ws.title}」",
            )
        finally:
            wb.close()
        return info

    info["note"] = f"不支持的后缀 {suffix}"
    return info
