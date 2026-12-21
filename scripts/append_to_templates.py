#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
基于用户已有的两份补充表格模板，追加新批次数据（同一套列结构 + 添加时间 + 不同颜色）。

两份模板：
  A) 主数据库：对虾养殖产业数据库_含厄瓜多尔补充.xlsx
     - 补充行走原表列，末尾加「添加时间」列，整行高亮（批次色）
  B) 指标公式表：数据库数据收集sill建立_含厄瓜多尔.xlsx
     - 新增一组案例列：案例<批次> / <批次>数据来源 / 置信度 / 计算说明 / 添加时间
     - 每列按批次色高亮，缺失值标红

输入：一个 JSON 文件描述新批次数据（见下方 --data 格式）。
输出：两份新 Excel（不覆盖模板），文件名带批次名。

用法：
  python3 append_to_templates.py --data new_batch.json --batch 巴西 \
      --db-template ~/Desktop/对虾养殖产业数据库_含厄瓜多尔补充.xlsx \
      --param-template ~/Desktop/数据库数据收集sill建立_含厄瓜多尔.xlsx \
      --out-dir ~/WorkBuddy/output

--data JSON 格式：
{
  "add_time": "2026-12-21",
  "color": "E2EFDA",              # 可选，不填则自动分配：浅绿→浅蓝→浅紫→浅橙
  "db_rows": {                    # 要追加到主数据库各表的行
    "水质参数数据": [
      {"养殖模式（中文）": "...", "数据来源": "...", "水温 (°C)": "28", ...}
    ],
    "生长参数": [ {...} ]
  },
  "param_values": {               # 指标公式表的新案例列（按参数名匹配）
    "初始数量 n0（ind/m²）": {"value": 30, "source": "作者 年份 DOI", "confidence": "中", "note": "说明"},
    ...
  }
}
"""
import argparse
import datetime as dt
import json
import os
import shutil
import sys
from pathlib import Path

try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
except ImportError:
    sys.exit("缺少 openpyxl，请先安装：pip install openpyxl")

# 批次颜色轮转（厄瓜多尔已用 FFF2CC 浅黄，新批次从浅绿开始）
BATCH_COLORS = ["E2EFDA", "DDEBF7", "E4DFEC", "FCE4D6", "D9E1F2", "FFF2CC"]
MISSING_FILL = "FCE4D6"   # 缺失值标红
HDR_FILL = "548235"        # 指标表新增列表头绿

# 主数据库各表表头行
HEADER_ROW = {
    "水质参数数据": 2, "生长参数": 2, "产污与污染当量": 2,
    "基础设施与饲养": 2, "环境影响": 2, "生物絮团养殖": 2,
    "经济效益分析": 2, "成本构成明细": 2, "环境成本及效率": 3,
    "水质参数与生长参数对应数据": 1, "动态模型参数": 1, "社会评估": 1,
}

thin = Side(style="thin", color="BFBFBF")
BD = Border(left=thin, right=thin, top=thin, bottom=thin)


def get_header(ws, hr):
    h = [("" if c.value is None else str(c.value).strip()) for c in ws[hr]]
    while h and h[-1] == "":
        h.pop()
    return h


def last_nonempty_row(ws):
    last = 0
    for r in range(ws.max_row, 0, -1):
        if any(ws.cell(r, c).value not in (None, "") for c in range(1, ws.max_column + 1)):
            last = r
            break
    return last


def fill_row(ws, r, ncols, color_hex):
    f = PatternFill("solid", fgColor=color_hex)
    for c in range(1, ncols + 1):
        cell = ws.cell(r, c)
        cell.fill = f
        cell.border = BD
        cell.alignment = Alignment(vertical="center", wrap_text=True)


def append_db(db_template, db_rows, batch, add_time, color, out_path):
    shutil.copy(db_template, out_path)
    wb = openpyxl.load_workbook(out_path)
    report = {}
    for sheet, rows in db_rows.items():
        if sheet not in wb.sheetnames:
            report[sheet] = {"error": "表不存在"}
            continue
        ws = wb[sheet]
        hr = HEADER_ROW.get(sheet.strip(), 1)
        header = get_header(ws, hr)
        # 确保「添加时间」列
        if "添加时间" not in header:
            header.append("添加时间")
            tc = ws.cell(hr, len(header), "添加时间")
            tc.fill = PatternFill("solid", fgColor="548235")
            tc.font = Font(color="FFFFFF", bold=True)
            tc.border = BD
        tcol = header.index("添加时间") + 1  # 1-based
        added = 0
        start = last_nonempty_row(ws) + 1
        for i, rowdict in enumerate(rows):
            r = start + i
            for col, val in rowdict.items():
                if col in header:
                    ci = header.index(col) + 1
                    ws.cell(r, ci, val)
            ws.cell(r, tcol, add_time)
            fill_row(ws, r, len(header), color)
            added += 1
        report[sheet] = {"added": added, "color": color, "add_time": add_time}
    wb.save(out_path)
    return report


def append_params(param_template, param_values, batch, add_time, color, out_path):
    shutil.copy(param_template, out_path)
    wb = openpyxl.load_workbook(out_path)
    ws = wb["Sheet1"]
    hr = 37  # 指标公式表表头行（固定）
    # 找已有列数
    maxc = ws.max_column
    # 新列组
    col_names = [f"案例{batch}", f"{batch}数据来源", "置信度", "计算说明", "添加时间"]
    start_col = maxc + 1
    for j, name in enumerate(col_names):
        c = ws.cell(hr, start_col + j, name)
        c.fill = PatternFill("solid", fgColor=HDR_FILL)
        c.font = Font(color="FFFFFF", bold=True)
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        c.border = BD
    # 按参数名匹配（第1列）
    matched = 0
    for r in range(hr + 1, ws.max_row + 1):
        pname = ws.cell(r, 1).value
        if not pname:
            continue
        key = str(pname).strip()
        d = param_values.get(key)
        if not d:
            # 尝试模糊匹配
            for k, v in param_values.items():
                if k in key or key in k:
                    d = v
                    break
        if not d:
            continue
        val = d.get("value", "")
        src = d.get("source", "")
        conf = d.get("confidence", "")
        note = d.get("note", "")
        vals = [val, src, conf, note, add_time]
        for j, v in enumerate(vals):
            c = ws.cell(r, start_col + j, v)
            c.border = BD
            c.alignment = Alignment(vertical="center", wrap_text=True)
            c.fill = PatternFill("solid", fgColor=MISSING_FILL if (v == "" or str(v) == "未获取") else color)
            if str(v) == "未获取" or v == "":
                c.font = Font(color="C00000")
        matched += 1
    # 更新「计算说明」sheet：加一个批次说明sheet
    sheet_name = f"{batch}参数计算说明"
    if sheet_name not in wb.sheetnames:
        info = wb.create_sheet(sheet_name)
        info.append(["参数", f"{batch}值", "单位/说明", "来源", "置信度", "计算过程/备注", "添加时间"])
        for c in info[1]:
            c.fill = PatternFill("solid", fgColor="1F4E78")
            c.font = Font(color="FFFFFF", bold=True)
        for pname, d in param_values.items():
            info.append([pname, d.get("value", ""), "", d.get("source", ""),
                         d.get("confidence", ""), d.get("note", ""), add_time])
        for row in info.iter_rows(min_row=2, max_row=info.max_row, max_col=7):
            for c in row:
                c.border = BD
                c.alignment = Alignment(vertical="center", wrap_text=True)
        for i, w in enumerate([34, 14, 12, 46, 10, 66, 14], 1):
            info.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    wb.save(out_path)
    return {"matched": matched, "new_columns": col_names, "color": color, "add_time": add_time}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--data", required=True, help="新批次数据 JSON")
    ap.add_argument("--batch", required=True, help="批次名（如 巴西、越南2026）")
    ap.add_argument("--db-template", default=str(Path.home() / "Desktop/对虾养殖产业数据库_含厄瓜多尔补充.xlsx"))
    ap.add_argument("--param-template", default=str(Path.home() / "Desktop/数据库数据收集sill建立_含厄瓜多尔.xlsx"))
    ap.add_argument("--out-dir", default=str(Path.cwd()))
    ap.add_argument("--add-time")
    args = ap.parse_args()

    data = json.loads(Path(args.data).read_text(encoding="utf-8"))
    add_time = args.add_time or data.get("add_time") or dt.date.today().isoformat()
    color = data.get("color") or BATCH_COLORS[hash(args.batch) % len(BATCH_COLORS)]

    out_dir = Path(args.out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    db_out = out_dir / f"对虾养殖产业数据库_含{args.batch}补充.xlsx"
    param_out = out_dir / f"数据库数据收集sill建立_含{args.batch}.xlsx"

    db_report = append_db(args.db_template, data.get("db_rows", {}), args.batch, add_time, color, db_out)
    param_report = append_params(args.param_template, data.get("param_values", {}), args.batch, add_time, color, param_out)

    print(json.dumps({
        "batch": args.batch, "add_time": add_time, "color": color,
        "db_output": str(db_out), "db_report": db_report,
        "param_output": str(param_out), "param_report": param_report,
        "note": "模板未被修改；两份新文件已按原补充列结构追加，可用颜色筛选后修改/删除"
    }, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
