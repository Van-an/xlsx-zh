# -*- coding: utf-8 -*-
"""表格交付前自检：把「这张表能不能交给别人用」拆成 10 条能判定的检查。

用法：python check_xlsx.py 月报_A.xlsx 月报_B.xlsx
"""
import json, os, re, sys
from openpyxl import load_workbook

ERR = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NULL!", "#NUM!")


def check(path):
    wb = load_workbook(path)
    formulas = hard_nums = texts = errs = 0
    fonts, widths_empty = set(), 0
    has_money_fmt = has_pct_fmt = has_freeze = 0
    sheets = []
    for ws in wb.worksheets:
        f = n = 0
        for row in ws.iter_rows():
            for c in row:
                if c.data_type == "f":
                    f += 1
                elif c.data_type == "n":
                    n += 1
                elif c.data_type == "s":
                    texts += 1
                if isinstance(c.value, str) and c.value.strip() in ERR:
                    errs += 1
                if c.font and c.font.name:
                    fonts.add(c.font.name)
                fmt = str(c.number_format or "")
                if re.search(r"[#0],|,\"|\\u00a5|￥", fmt) or ("0.00" in fmt and "," in fmt):
                    has_money_fmt = 1
                if "%" in fmt:
                    has_pct_fmt = 1
        if ws.freeze_panes:
            has_freeze = 1
        sheets.append({"name": ws.title, "formulas": f, "numbers": n,
                       "dims": ws.dimensions,
                       "empty_width_cols": sum(1 for k, d in ws.column_dimensions.items() if not d.width)})
        formulas += f
        hard_nums += n
        widths_empty += sheets[-1]["empty_width_cols"]

    first = wb.worksheets[0]
    # 明细是否独立成表：表数 >= 3 且存在一张「行数最多」的表
    data_sheet = len(sheets) >= 3

    # 公式占比只算「汇总表」：剔除行数最多的那张（原始明细）
    biggest = max(sheets, key=lambda s: s["numbers"] + s["formulas"])["name"]
    summary_f = sum(s["formulas"] for s in sheets if s["name"] != biggest)
    summary_n = sum(s["numbers"] for s in sheets if s["name"] != biggest)
    summary_ratio = summary_f / (summary_f + summary_n) if (summary_f + summary_n) else 0

    # 月份列有没有被 Excel 改成数字
    month_ok = None
    for ws in wb.worksheets:
        for row in ws.iter_rows(min_row=2, max_row=min(4, ws.max_row)):
            v = row[0].value
            if isinstance(v, str) and re.match(r"^\d{4}-\d{2}", v):
                month_ok = True
            elif isinstance(v, (int, float)):
                month_ok = False if month_ok is None else month_ok

    res = {
        "file": os.path.basename(path),
        "算式个数": formulas,
        "硬写死的数字": hard_nums,
        "公式占比": round(summary_ratio, 3),
        "错误值": errs,
        "表数": len(sheets),
        "明细单独成表": data_sheet,
        "月份保留成 2026-01": bool(month_ok),
        "金额千分位": bool(has_money_fmt),
        "百分比格式": bool(has_pct_fmt),
        "冻结首行": bool(has_freeze),
        "列宽全设了": widths_empty == 0,
        "字体": sorted(fonts)[:3],
    }
    # 十项打分
    items = {
        "有算式（不是全写死）": formulas > 0,
        "汇总表里以算式为主": summary_ratio >= 0.5,
        "没有错误值": errs == 0,
        "明细单独成表": data_sheet,
        "月份没被改坏": bool(month_ok),
        "金额有千分位": bool(has_money_fmt),
        "占比是百分比": bool(has_pct_fmt),
        "冻结了首行": bool(has_freeze),
        "列宽调过": res["列宽全设了"],
        "字体没缺": bool(fonts),
    }
    res["得分"] = f"{sum(items.values())}/10"
    res["没做到"] = [k for k, v in items.items() if not v]
    return res


if __name__ == "__main__":
    out = []
    for p in sys.argv[1:]:
        r = check(p)
        out.append(r)
        print(f"{r['file']:<16}{r['得分']:>6}  算式 {r['算式个数']:>3}  死数字 {r['硬写死的数字']:>4}  "
              f"表数 {r['表数']}  错误 {r['错误值']}  缺: {','.join(r['没做到']) or '无'}")
    with open(os.path.join(os.path.dirname(os.path.abspath(__file__)), "check_result.json"), "w", encoding="utf-8") as f:
        f.write(json.dumps(out, ensure_ascii=False, indent=1))
