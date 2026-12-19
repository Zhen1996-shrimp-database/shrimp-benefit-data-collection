#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
对虾养殖产业数据库 检索工具 (shrimp-benefit-data-collection)

只读检索 assets/ 下的两个 Excel 数据源，不修改任何文件、不触碰在线工作台。
子命令:
  list                          列出所有数据表、行数、表头
  tables                        同 list，仅表清单
  cols <表名>                   列出某表的列(表头)及每列非空样本数
  search <关键词> [--sheet X] [--limit N]
                                全文检索：在单元格中查找关键词，返回命中行(带表头)
  col <列名或别名> [--sheet X] [--limit N]
                                按列名定位并输出该列所有非空值(含统计)
  which <指标名/别名>           定位指标 — 它出现在哪些表的哪些列(基于映射+模糊匹配)
  trace <指标名/别名>           公式链递归追溯：展开下级指标并逐一在数据表中定位/取值
  category <economic|ecological|social|all>
                                按 经济/生态/社会 三类列出相关指标、公式与数据表
  params [--case 案例名]        查看“动态模型参数”表(全部案例或单个案例列)
  param <参数名/别名>           查看单个模型参数在各案例下的取值

示例:
  python retrieve.py search "溶解氧" --sheet 水质参数数据 --limit 10
  python retrieve.py col "终体重" --sheet 生长参数
  python retrieve.py which poll_daily
  python retrieve.py trace poll_daily
  python retrieve.py category economic
  python retrieve.py params --case 案例PMC
"""
import argparse
import json
import os
import re
import sys
from collections import OrderedDict

try:
    import openpyxl
except ImportError:
    sys.exit("缺少依赖 openpyxl，请先安装：pip install openpyxl")

SKILL_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
DB_PATH = os.path.join(SKILL_DIR, "assets", "shrimp_database.xlsx")
FORMULA_PATH = os.path.join(SKILL_DIR, "assets", "indicator_formulas.xlsx")
MAP_PATH = os.path.join(SKILL_DIR, "references", "indicator_map.json")

# 各表表头所在行(1-based)。标题行/副标题行需跳过。
HEADER_ROW = {
    "水质参数数据": 2,
    "生长参数": 2,
    "产污与污染当量": 2,
    "基础设施与饲养": 2,
    "环境影响": 2,
    "生物絮团养殖": 2,
    "经济效益分析": 2,
    "成本构成明细": 2,
    "环境成本及效率": 3,
    "东营工厂化数据库": 2,
    "水质参数与生长参数对应数据": 1,
    "调研与养殖试验数据": 4,
    "动态模型参数": 1,
}

_wb_cache = None


def wb():
    global _wb_cache
    if _wb_cache is None:
        _wb_cache = openpyxl.load_workbook(DB_PATH, data_only=True, read_only=True)
    return _wb_cache


def sheet_names():
    return wb().sheetnames


def resolve_sheet(name):
    """按精确/包含匹配解析表名。"""
    if name is None:
        return None
    names = sheet_names()
    if name in names:
        return name
    hits = [n for n in names if name in n or name.strip() in n]
    if len(hits) == 1:
        return hits[0]
    if len(hits) > 1:
        sys.exit(f"表名 '{name}' 匹配到多个表: {hits}；请写全名。可选: {names}")
    sys.exit(f"未找到表 '{name}'。可选表: {names}")


def header_of(ws, sname):
    hr = HEADER_ROW.get(sname.strip(), HEADER_ROW.get(sname, 1))
    rows = list(ws.iter_rows(min_row=hr, max_row=hr, values_only=True))
    hdr = [("" if c is None else str(c).strip()) for c in rows[0]] if rows else []
    # 去除尾部连续空列
    while hdr and hdr[-1] == "":
        hdr.pop()
    return hr, hdr


def norm(s):
    return re.sub(r"\s+", "", str(s or "")).lower()


def load_map():
    if not os.path.exists(MAP_PATH):
        sys.exit(f"缺少指标映射文件: {MAP_PATH}")
    with open(MAP_PATH, "r", encoding="utf-8") as f:
        return json.load(f)


def find_indicator(key, exact=False):
    """在映射中按名称/别名查找指标定义。exact=True 时只做精确匹配(用于递归防环)。"""
    m = load_map()
    k = norm(key)
    for ind in m["indicators"]:
        cand = [ind["name"]] + ind.get("aliases", [])
        if any(norm(c) == k for c in cand):
            return ind
    if exact:
        return None
    # 模糊：包含匹配
    for ind in m["indicators"]:
        cand = [ind["name"]] + ind.get("aliases", [])
        if any(k in norm(c) or norm(c) in k for c in cand if norm(c)):
            return ind
    return None


# ------------------------------ 命令实现 ------------------------------

def cmd_tables(args):
    print("对虾养殖产业数据库 · 数据表清单（只读）\n")
    for s in sheet_names():
        ws = wb()[s]
        hr, hdr = header_of(ws, s)
        print(f"• {s}  （表头第{hr}行，共 {ws.max_row} 行 × {ws.max_column} 列）")
    print(f"\n共 {len(sheet_names())} 张表。数据源: {os.path.basename(DB_PATH)}")


def cmd_list(args):
    for s in sheet_names():
        ws = wb()[s]
        hr, hdr = header_of(ws, s)
        print("=" * 70)
        print(f"【{s}】 表头第{hr}行 · {ws.max_row}行×{ws.max_column}列")
        print("  列: " + " | ".join(hdr))


def cmd_cols(args):
    s = resolve_sheet(args.sheet)
    ws = wb()[s]
    hr, hdr = header_of(ws, s)
    print(f"【{s}】列清单（表头第{hr}行）\n")
    for i, h in enumerate(hdr, 1):
        nonempty = 0
        sample = ""
        for row in ws.iter_rows(min_row=hr + 1, max_row=min(hr + 60, ws.max_row), values_only=True):
            v = row[i - 1] if i - 1 < len(row) else None
            if v is not None and str(v).strip():
                nonempty += 1
                if not sample:
                    sample = str(v).strip().replace("\n", " ")[:30]
        print(f"  {i:>2}. {h}   (前60行非空 {nonempty}, 样例: {sample})")


def _iter_rows_with_header(s, keyword=None, col_filter=None, limit=20):
    ws = wb()[s]
    hr, hdr = header_of(ws, s)
    out = []
    kw = norm(keyword)
    for ridx, row in enumerate(ws.iter_rows(min_row=hr + 1, values_only=True), hr + 1):
        cells = [("" if c is None else str(c).strip()) for c in row]
        if not any(cells):
            continue
        matched = False
        if keyword is None:
            matched = True
        elif kw in norm(" ".join(cells)):
            matched = True
        if matched:
            # 跳过表内重复的表头行：若多数列的单元格文本等于对应表头文本，视为表头行
            if hdr:
                eq = sum(1 for i in range(min(len(hdr), len(cells)))
                         if cells[i] and norm(cells[i]) == norm(hdr[i]))
                if len(hdr) >= 3 and eq >= max(3, len(hdr) // 2):
                    continue
            out.append((ridx, cells))
            if len(out) >= limit:
                break
    return hdr, out


def cmd_search(args):
    sheets = [resolve_sheet(args.sheet)] if args.sheet else sheet_names()
    kw = args.keyword
    total = 0
    for s in sheets:
        hdr, rows = _iter_rows_with_header(s, keyword=kw, limit=args.limit)
        if rows:
            print("=" * 70)
            print(f"【{s}】命中 {len(rows)} 行（上限 {args.limit}）")
            print("  列: " + " | ".join(hdr))
            for ridx, cells in rows:
                pairs = [f"{hdr[i]}={cells[i]}" for i in range(min(len(hdr), len(cells)))
                         if cells[i] and i < len(hdr)]
                print(f"  行{ridx}: " + "；".join(pairs))
            total += len(rows)
    if total == 0:
        print(f"未在任何表中找到关键词 '{kw}'。")
    else:
        print(f"\n合计命中 {total} 行。")


def _col_values(s, colname):
    ws = wb()[s]
    hr, hdr = header_of(ws, s)
    nk = norm(colname)
    idxs = [i for i, h in enumerate(hdr) if nk and norm(h) and (nk == norm(h) or nk in norm(h) or norm(h) in nk)]
    if not idxs:
        return hdr, [], []
    vals = []
    for ridx, row in enumerate(ws.iter_rows(min_row=hr + 1, values_only=True), hr + 1):
        for i in idxs:
            v = row[i] if i < len(row) else None
            if v is not None and str(v).strip():
                vals.append((ridx, hdr[i], str(v).strip()))
    return hdr, idxs, vals


def cmd_col(args):
    sheets = [resolve_sheet(args.sheet)] if args.sheet else sheet_names()
    total = 0
    for s in sheets:
        hdr, idxs, vals = _col_values(s, args.column)
        if idxs:
            print("=" * 70)
            print(f"【{s}】匹配列: {[hdr[i] for i in idxs]}  非空值 {len(vals)} 个")
            for ridx, cname, v in vals[:args.limit]:
                print(f"  行{ridx} [{cname}]: {v}")
            if len(vals) > args.limit:
                print(f"  ... 其余 {len(vals) - args.limit} 个值省略（--limit 调整）")
            total += len(vals)
    if total == 0:
        print(f"未找到列/值包含 '{args.column}' 的数据。")


def cmd_which(args):
    ind = find_indicator(args.indicator)
    if ind:
        print(f"指标定义: {ind['name']}")
        print(f"  单位: {ind.get('unit','—')}   类别: {ind.get('category','—')}")
        if ind.get("formula"):
            print(f"  公式: {ind['formula']}")
    k = norm(args.indicator)
    aliases = ([args.indicator] + ind.get("aliases", [])) if ind else [args.indicator]
    hit_any = False
    for s in sheet_names():
        ws = wb()[s]
        hr, hdr = header_of(ws, s)
        matched_cols = [(i, h) for i, h in enumerate(hdr)
                        if norm(h) and any(norm(a) and (norm(a) == norm(h) or norm(a) in norm(h) or norm(h) in norm(a))
                               for a in aliases)]
        if matched_cols:
            hit_any = True
            print(f"\n  ▸ 数据表【{s}】: " + ", ".join(f"{h}" for i, h in matched_cols))
    if not hit_any:
        print("\n  数据表中未找到同名/近名列；该指标可能需要通过公式用下级指标推算（用 trace）。")


def cmd_trace(args, depth=0, seen=None):
    if seen is None:
        seen = set()
    ind = find_indicator(args.indicator)
    if not ind:
        sys.exit(f"映射库中未找到指标 '{args.indicator}'。可先用 list/category 查看支持的指标。")
    if depth == 0:
        seen.add(norm(ind["name"]))
        print(f"# 公式链追溯报告：{ind['name']}")
        print(f"- 类别：{ind.get('category','—')} ｜ 单位：{ind.get('unit','—')}")
        print(f"- 目标公式：{ind.get('formula','（直接指标，无下级公式）')}")
        print(f"- 案例取值见『动态模型参数』表，可用 param 命令查询。\n")

    children = ind.get("children", [])
    if not children:
        print(f"{'  '*depth}└─ {ind['name']}（末端指标，直接采集）")
        _print_sources(ind.get("sources", []), depth + 1)
        return

    print(f"{'  '*depth}├─ {ind['name']}")
    for i, ch in enumerate(children):
        last = i == len(children) - 1
        branch = "└─" if last else "├─"
        print(f"{'  '*(depth+1)}{branch} {ch['name']}" + (f"  [{ch.get('unit','')}]" if ch.get("unit") else ""))
        _print_sources(ch.get("sources", []), depth + 2)
        sub = find_indicator(ch["name"], exact=True)
        # 仅当子指标是映射中独立定义过、有自己的下级、且未访问过时才递归（防环）
        if sub and sub.get("children") and norm(sub["name"]) not in seen:
            seen.add(norm(sub["name"]))
            saved = args.indicator
            args.indicator = sub["name"]
            cmd_trace(args, depth=depth + 2, seen=seen)
            args.indicator = saved


def _print_sources(sources, depth):
    if not sources:
        print(f"{'  '*depth}··· 数据源：数据库中暂无直接列，需外部收集/推算")
        return
    parts = []
    for src in sources:
        parts.append(f"{src.get('sheet','?')}.{src.get('column','?')}")
    print(f"{'  '*depth}··· 数据源: " + "; ".join(parts))


def cmd_category(args):
    m = load_map()
    cats = m["categories"]
    keys = ["economic", "ecological", "social"] if args.category == "all" else [args.category]
    for key in keys:
        c = cats.get(key)
        if not c:
            print(f"未知类别: {key}")
            continue
        print("=" * 70)
        print(f"【{c['label']}类 · {key}】{c.get('desc','')}")
        print("  相关数据表: " + ", ".join(c.get("sheets", [])))
        print("  核心指标:")
        for name in c.get("indicators", []):
            ind = next((x for x in m["indicators"] if x["name"] == name), None)
            if ind:
                print(f"    • {name}  [{ind.get('unit','')}]")
                if ind.get("formula"):
                    print(f"        公式: {ind['formula']}")
            else:
                print(f"    • {name}")


def cmd_params(args):
    ws = wb()["动态模型参数"]
    hr, hdr = header_of(ws, "动态模型参数")
    case_cols = hdr[1:]
    if args.case:
        nk = norm(args.case)
        cases = [h for h in case_cols if nk == norm(h)]  # 先精确
        if not cases:
            cases = [h for h in case_cols if nk in norm(h)]  # 再包含
        if not cases:
            sys.exit(f"未找到案例 '{args.case}'。可选: {case_cols}")
    else:
        cases = case_cols
    idxs = [hdr.index(c) for c in cases]
    print("动态模型参数" + (f" · {', '.join(cases)}" if args.case else "（全部案例）") + "\n")
    for row in ws.iter_rows(min_row=hr + 1, values_only=True):
        name = row[0] if row else None
        if not name:
            continue
        vals = [("" if i >= len(row) or row[i] is None else str(row[i])) for i in idxs]
        print(f"  {name}: " + " | ".join(f"{c}={v}" for c, v in zip(cases, vals)))


def cmd_param(args):
    ind = find_indicator(args.param)
    if not ind:
        sys.exit(f"未找到参数 '{args.param}'")
    ws = wb()["动态模型参数"]
    hr, hdr = header_of(ws, "动态模型参数")
    nk = norm(ind["name"])
    aliases = [ind["name"]] + ind.get("aliases", [])
    all_rows = [row for row in ws.iter_rows(min_row=hr + 1, values_only=True) if row and row[0]]
    target_row = None
    # 按别名优先顺序逐轮匹配（主名称优先，避免短别名误命中其他参数行的公式文本）
    for alias in aliases:
        na = norm(alias)
        if not na:
            continue
        for row in all_rows:
            if na == norm(row[0]):
                target_row = row
                break
        if target_row is not None:
            break
    if target_row is None:
        for alias in aliases:  # 仍按主名称→别名顺序（较长的名称更具体）逐轮匹配
            na = norm(alias)
            if not na or len(na) < 2:
                continue
            for row in all_rows:
                if na in norm(row[0]):
                    target_row = row
                    break
            if target_row is not None:
                break
    if not target_row:
        sys.exit(f"参数表中未找到行: {ind['name']}")
    print(f"# {ind['name']}")
    if ind.get("formula"):
        print(f"公式/定义: {ind['formula']}")
    print("\n各案例取值:")
    for i, c in enumerate(hdr[1:], 1):
        v = target_row[i] if i < len(target_row) else None
        print(f"  {c}: {'' if v is None else v}")


def main():
    p = argparse.ArgumentParser(description="对虾养殖产业数据库 检索工具（只读）")
    sub = p.add_subparsers(dest="cmd")

    sub.add_parser("list", help="列出所有表及表头").set_defaults(func=cmd_list)
    sub.add_parser("tables", help="仅列数据表清单").set_defaults(func=cmd_tables)

    pc = sub.add_parser("cols", help="列出某表的列与样本")
    pc.add_argument("sheet")
    pc.set_defaults(func=cmd_cols)

    ps = sub.add_parser("search", help="全文关键词检索")
    ps.add_argument("keyword")
    ps.add_argument("--sheet")
    ps.add_argument("--limit", type=int, default=20)
    ps.set_defaults(func=cmd_search)

    pcl = sub.add_parser("col", help="按列名检索取值")
    pcl.add_argument("column")
    pcl.add_argument("--sheet")
    pcl.add_argument("--limit", type=int, default=30)
    pcl.set_defaults(func=cmd_col)

    pw = sub.add_parser("which", help="定位指标出现在哪些表/列")
    pw.add_argument("indicator")
    pw.set_defaults(func=cmd_which)

    pt = sub.add_parser("trace", help="公式链递归追溯+数据定位")
    pt.add_argument("indicator")
    pt.set_defaults(func=cmd_trace)

    pcat = sub.add_parser("category", help="按经济/生态/社会分类查看")
    pcat.add_argument("category", choices=["economic", "ecological", "social", "all"])
    pcat.set_defaults(func=cmd_category)

    pp = sub.add_parser("params", help="查看动态模型参数表")
    pp.add_argument("--case")
    pp.set_defaults(func=cmd_params)

    pp2 = sub.add_parser("param", help="查看单个模型参数各案例取值")
    pp2.add_argument("param")
    pp2.set_defaults(func=cmd_param)

    args = p.parse_args()
    if not args.cmd:
        p.print_help()
        return
    args.func(args)


if __name__ == "__main__":
    main()
