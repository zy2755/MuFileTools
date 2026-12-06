# -*- coding: utf-8 -*-
"""表格转换（CSV ↔ XLSX）自测。

运行： python tests/test_sheetconv.py

覆盖的都是**会悄悄出错**的地方：编码认错、前导零被吃掉、公式被当算式、
多张工作表叠成一个文件、日期变成 00:00:00 之类。
"""
from __future__ import annotations

import csv
import datetime as dt
import shutil
import sys
import tempfile
import traceback
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from openpyxl import Workbook, load_workbook  # noqa: E402

from core import sheetconv as sc  # noqa: E402

_results: list[tuple[bool, str, str]] = []


def check(label: str, fn) -> None:
    try:
        detail = fn() or ""
        _results.append((True, label, str(detail)))
    except Exception as exc:  # noqa: BLE001
        _results.append((False, label, f"{exc}"))
        traceback.print_exc()


TMP = Path(tempfile.mkdtemp(prefix="sheetconv_"))


def make_csv(name: str, text: str, encoding: str = "utf-8") -> Path:
    path = TMP / name
    path.write_bytes(text.encode(encoding))
    return path


def read_csv(path: Path, encoding: str = "utf-8-sig") -> list[list[str]]:
    with open(path, encoding=encoding, newline="") as fh:
        return list(csv.reader(fh))


# --------------------------------------------------------------------------- 用例

def case_gbk_detect() -> str:
    src = make_csv(
        "订单.csv",
        "订单号,客户,数量,金额,日期,工号,电话\n"
        "00123,张三,3,1200.50,2024-03-05,0007,13800138000\n"
        "456,李四,10,99,2024-12-31,0042,13900139000\n",
        "gbk",
    )
    dst = TMP / "订单.xlsx"
    info = sc.csv_to_xlsx(src, dst)
    assert info["encoding"] == "gb18030", info
    ws = load_workbook(dst).active

    assert ws["A2"].value == "00123", "前导零被吃掉了"
    assert ws["A2"].data_type == "s"
    assert ws["C2"].value == 3 and ws["C2"].data_type == "n"
    assert abs(ws["D2"].value - 1200.5) < 1e-9
    assert ws["E2"].value == dt.datetime(2024, 3, 5)
    assert ws["E2"].number_format == "yyyy-mm-dd"
    assert ws["F2"].value == "0007"
    assert ws["G2"].value == 13800138000
    assert ws.freeze_panes == "A2"
    assert ws.auto_filter.ref == "A1:G3"
    assert ws["A1"].font.bold is True
    return f"{info['rows']}行 编码={info['encoding']}"


def case_utf8_bom_quotes() -> str:
    src = make_csv(
        "带引号.csv",
        '\ufeff名称,备注,金额\n'
        '"苹果,红的","第一行\n第二行",12.5\n'
        '梨,"含""引号""",3\n',
        "utf-8",
    )
    dst = TMP / "带引号.xlsx"
    info = sc.csv_to_xlsx(src, dst)
    assert info["encoding"] == "utf-8-sig", info
    ws = load_workbook(dst).active
    assert ws["A2"].value == "苹果,红的"
    assert ws["B2"].value == "第一行\n第二行"
    assert ws["B3"].value == '含"引号"'
    assert ws["A1"].value == "名称", "BOM 应该被去掉"
    return "引号/换行/BOM 正常"


def case_semicolon_delimiter() -> str:
    src = make_csv("分号.csv", "姓名;城市;备注\n王五;济南;无\n赵六;滨州;有\n")
    dst = TMP / "分号.xlsx"
    info = sc.csv_to_xlsx(src, dst)
    assert info["delimiter"] == ";", info
    ws = load_workbook(dst).active
    assert ws["B2"].value == "济南"
    return "识别为分号"


def case_tab_tsv() -> str:
    src = make_csv("表格.tsv", "A\tB\tC\n1\t2\t3\n")
    info = sc.csv_to_xlsx(src, TMP / "表格.xlsx")
    assert info["delimiter"] == "\t", info
    return "TSV 默认制表符"


def case_infer_off() -> str:
    src = make_csv("纯文本.csv", "编号,数量,日期\n00123,3,2024-03-05\n")
    dst = TMP / "纯文本.xlsx"
    sc.csv_to_xlsx(src, dst, sc.CsvToXlsxOptions(infer=False))
    ws = load_workbook(dst).active
    assert ws["B2"].value == "3" and ws["B2"].data_type == "s"
    assert ws["C2"].value == "2024-03-05"
    return "全部按文本"


def case_formula_text() -> str:
    src = make_csv("公式.csv", "a,b\n=1+1,=SUM(A1:A2)\n")
    dst = TMP / "公式.xlsx"
    sc.csv_to_xlsx(src, dst)
    ws = load_workbook(dst).active
    assert ws["A2"].value == "=1+1"
    assert ws["A2"].data_type == "s", "CSV 里的 = 被写成了真公式"
    # 打开 data_only 也应该是这段文字，而不是计算结果
    cached = load_workbook(dst, data_only=True).active["A2"].value
    assert cached == "=1+1"
    return "公式按文本落盘"


def case_long_numbers() -> str:
    src = make_csv(
        "长数字.csv",
        "身份证,卡号,邮编,负数\n"
        "110101199003071234,6222021234567890123,010010,-42\n",
    )
    dst = TMP / "长数字.xlsx"
    sc.csv_to_xlsx(src, dst)
    ws = load_workbook(dst).active
    assert ws["A2"].value == "110101199003071234"
    assert ws["B2"].value == "6222021234567890123"
    assert ws["C2"].value == "010010"
    assert ws["D2"].value == -42
    return "16 位以上与前导零都保住了"


def case_xlsx_multi_sheet() -> str:
    wb = Workbook()
    ws1 = wb.active
    ws1.title = "汇总"
    ws1.append(["项目", "数值"])
    ws1.append(["甲", 1.0])
    ws1.append(["乙", 2.25])
    ws2 = wb.create_sheet("明细")
    ws2.append(["日期", "开关"])
    ws2.append([dt.date(2024, 5, 1), True])
    ws2.append([dt.datetime(2024, 5, 1, 8, 30, 0), False])
    src = TMP / "多表.xlsx"
    wb.save(src)

    out = TMP / "多表输出"
    res = sc.convert_file(src, out)
    names = sorted(p.name for p in res.outputs)
    assert names == sorted(["多表_汇总.csv", "多表_明细.csv"]), names
    summary = read_csv(out / "多表_汇总.csv")
    detail = read_csv(out / "多表_明细.csv")
    assert summary[1][1] == "1", summary       # 1.0 不能写成 1.0
    assert summary[2][1] == "2.25"
    assert detail[1] == ["2024-05-01", "TRUE"], detail[1]
    assert detail[2] == ["2024-05-01 08:30:00", "FALSE"], detail[2]
    return "两表分开，数字/日期/布尔都对"


def case_only_first_sheet() -> str:
    wb = Workbook()
    wb.active.title = "一"
    wb.active.append(["x"])
    wb.create_sheet("二").append(["y"])
    src = TMP / "只导第一张.xlsx"
    wb.save(src)
    out = TMP / "只导第一张输出"
    res = sc.convert_file(src, out, xlsx_opts=sc.XlsxToCsvOptions(all_sheets=False))
    assert [p.name for p in res.outputs] == ["只导第一张.csv"], res.outputs
    return "只出第一个文件"


def case_formula_fallback() -> str:
    wb = Workbook()
    ws = wb.active
    ws.append(["单价", "数量", "小计"])
    ws.append([3.5, 2, "=A2*B2"])
    src = TMP / "无缓存公式.xlsx"
    wb.save(src)            # openpyxl 不写缓存值，正好模拟"不是 Excel 存的"

    out = TMP / "公式输出"
    res = sc.convert_file(src, out)
    rows = read_csv(out / "无缓存公式.csv")
    assert rows[1][2] == "=A2*B2", rows
    assert any("公式" in w for w in res.warnings), res.warnings
    return "回退公式原文并给出提示"


def case_overwrite_policies() -> str:
    src = make_csv("覆盖.csv", "a,b\n1,2\n")
    out = TMP / "覆盖输出"
    first = sc.convert_file(src, out)
    second = sc.convert_file(src, out)
    assert first.outputs[0] == out / "覆盖.xlsx"
    assert second.outputs[0] == out / "覆盖(2).xlsx", second.outputs
    third = sc.convert_file(src, out, overwrite="overwrite")
    assert third.outputs[0] == out / "覆盖.xlsx"
    skipped = sc.convert_file(src, out, overwrite="skip")
    assert not skipped.outputs and "跳过" in skipped.detail
    return "rename / overwrite / skip 都符合预期"


def case_unsupported() -> str:
    old = TMP / "旧表.xls"
    old.write_bytes(b"\xd0\xcf\x11\xe0 dummy")
    res = sc.convert_file(old, TMP / "输出")
    assert not res.ok and ".xlsx" in res.error, res.error

    txt = TMP / "说明.txt"
    txt.write_text("hi", encoding="utf-8")
    res2 = sc.convert_file(txt, TMP / "输出")
    assert not res2.ok and "不支持" in res2.error
    return "老 .xls / .txt 有明确提示"


def case_naming() -> str:
    assert sc.safe_sheet_title("a/b:c*d?e[f]g\\h", []) == "a_b_c_d_e_f_g_h"
    long_name = sc.safe_sheet_title("表" * 40, [])
    assert len(long_name) == 31, len(long_name)
    assert sc.safe_sheet_title("汇总", ["汇总"]) == "汇总(2)"
    assert sc.safe_file_stem("a:b*c?") == "a_b_c_"
    assert sc.safe_file_stem("尾点. ") == "尾点"
    assert sc.safe_file_stem("CON") == "_CON"
    assert sc.safe_file_stem("   ") == "sheet"
    return "工作表名/文件名清洗正常"


def case_roundtrip() -> str:
    text = "编号,名称,金额,日期\n001,螺丝,1.5,2024-01-01\n002,螺母,2,2024-02-02\n"
    src = make_csv("往返.csv", text, "utf-8")
    xlsx = TMP / "往返.xlsx"
    sc.csv_to_xlsx(src, xlsx)
    out = TMP / "往返输出"
    res = sc.convert_file(xlsx, out)
    rows = read_csv(out / "往返.csv")
    expect = [["编号", "名称", "金额", "日期"],
              ["001", "螺丝", "1.5", "2024-01-01"],
              ["002", "螺母", "2", "2024-02-02"]]
    assert rows == expect, rows
    return "往返后数据一致"


def case_utf16() -> str:
    src = make_csv("utf16.csv", "姓名,城市\n张三,滨州\n", "utf-16")
    info = sc.csv_to_xlsx(src, TMP / "utf16.xlsx")
    assert info["encoding"].startswith("utf-16"), info
    ws = load_workbook(TMP / "utf16.xlsx").active
    assert ws["A2"].value == "张三"
    return "UTF-16 识别正常"


def case_blank_rows() -> str:
    wb = Workbook()
    ws = wb.active
    ws["A1"] = "表头"
    ws["A2"] = "内容"
    ws["A6"] = "尾部"
    src = TMP / "空行.xlsx"
    wb.save(src)
    res = sc.convert_file(src, TMP / "空行输出")
    text = (res.outputs[0]).read_text(encoding="utf-8-sig")
    lines = text.splitlines()
    assert lines[0] == "表头" and lines[1] == "内容", lines
    assert lines[-1] == "尾部", "末尾空行应该被裁掉"
    assert "" in lines, "中间的空行应该保留"
    return f"{len(lines)} 行"


def case_empty_sheet() -> str:
    wb = Workbook()
    src = TMP / "空表.xlsx"
    wb.save(src)
    res = sc.convert_file(src, TMP / "空表输出")
    assert res.outputs and res.outputs[0].stat().st_size == 0
    return "空表导出空文件，不抛异常"


def case_preview() -> str:
    p1 = sc.preview_table(TMP / "订单.csv")
    assert p1["kind"] == "csv" and p1["rows"][0][0] == "订单号", p1
    p2 = sc.preview_table(TMP / "多表.xlsx")
    assert p2["kind"] == "xlsx" and p2["sheet"] == "汇总", p2
    assert p2["rows"][1] == ["甲", "1"], p2["rows"][1]
    return "CSV / XLSX 预览都正常"


def case_empty_csv() -> str:
    src = make_csv("空.csv", "\n\n  \n")
    res = sc.convert_file(src, TMP / "空csv输出")
    assert not res.ok and "没有任何内容" in res.error, res.error
    return "空文件有明确提示"


def main() -> int:
    try:
        check("GBK 编码识别 + 类型推断", case_gbk_detect)
        check("UTF-8 BOM / 引号 / 单元格内换行", case_utf8_bom_quotes)
        check("分号分隔符嗅探", case_semicolon_delimiter)
        check("TSV 默认制表符", case_tab_tsv)
        check("关闭智能识别后全是文本", case_infer_off)
        check("以 = 开头的文本不当公式", case_formula_text)
        check("长数字与前导零不被吞", case_long_numbers)
        check("XLSX 多工作表分别导出", case_xlsx_multi_sheet)
        check("只导出第一张工作表", case_only_first_sheet)
        check("公式无缓存时回退原文", case_formula_fallback)
        check("重名文件的三种策略", case_overwrite_policies)
        check("不支持的后缀提示", case_unsupported)
        check("工作表名 / 文件名清洗", case_naming)
        check("CSV→XLSX→CSV 数据往返", case_roundtrip)
        check("UTF-16 编码识别", case_utf16)
        check("空行保留与末尾裁剪", case_blank_rows)
        check("空工作表导出", case_empty_sheet)
        check("预览接口", case_preview)
        check("空 CSV 报错", case_empty_csv)
    finally:
        ok = sum(1 for r in _results if r[0])
        print("\n" + "=" * 60)
        for passed, label, detail in _results:
            print(f"{'✔ PASS' if passed else '✘ FAIL'}  {label:30s} {detail}")
        print("=" * 60)
        print(f"合计 {ok}/{len(_results)} 通过")
        shutil.rmtree(TMP, ignore_errors=True)
    return 0 if _results and all(r[0] for r in _results) else 1


if __name__ == "__main__":
    raise SystemExit(main())
