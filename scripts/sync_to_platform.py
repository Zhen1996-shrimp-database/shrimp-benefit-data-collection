#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
连接 agent 与数据平台：把「用户整理好的 Excel 表格」同步到线上工作台 database.html。

工作流：
  1) agent 用 retrieve.py / 联网采集生成候选表格；
  2) 用户人工整理好表格（增删行、改值、确认）；
  3) 用户通过 agent 说"把整理好的表格更新到平台"；
  4) agent 调用本脚本，读取整理好的 Excel，按表结构并入 database.html 的 allSheets，
     新增/更新「添加时间」列，推送到 GitHub Pages。

Token 只从环境变量 SHRIMP_GITHUB_TOKEN 或本地文件读取，绝不写入公开仓库。

用法：
  python3 sync_to_platform.py --excel <整理好的.xlsx> --dry-run
  python3 sync_to_platform.py --excel <整理好的.xlsx> --publish \
      --repo Zhen1996-shrimp-database/shrimp-aqua-workbench --branch main
  # 只同步指定表：--sheets 水质参数数据,生长参数
  # 指定添加时间：--add-time 2026-12-20
"""
import argparse
import base64
import datetime as dt
import json
import os
import re
import sys
import urllib.request
from pathlib import Path

try:
    import openpyxl
except ImportError:
    sys.exit("缺少 openpyxl，请先安装：pip install openpyxl")

API = "https://api.github.com"
TOKEN_FILE = Path.home() / ".workbuddy" / "secrets" / "shrimp-workbench-github.token"
ADD_TIME_HEADER = "添加时间"

# 目标表 → 表头所在行（1-based）
HEADER_ROW = {
    "水质参数数据": 2, "生长参数": 2, "产污与污染当量": 2,
    "基础设施与饲养": 2, "环境影响": 2, "生物絮团养殖": 2,
    "经济效益分析": 2, "成本构成明细": 2, "环境成本及效率": 3,
    "水质参数与生长参数对应数据": 1, "动态模型参数": 1,
    "社会评估": 1,
}


def get_token():
    tok = os.environ.get("SHRIMP_GITHUB_TOKEN", "").strip()
    if tok:
        return tok
    if TOKEN_FILE.exists():
        return TOKEN_FILE.read_text(encoding="utf-8").strip()
    return ""


def read_excel_sheets(excel_path, only=None):
    """读取整理好的 Excel，返回 {sheet名: (表头list, 数据行list of list)}。"""
    wb = openpyxl.load_workbook(excel_path, data_only=True)
    out = {}
    for ws in wb.worksheets:
        if only and ws.title not in only:
            continue
        hr = HEADER_ROW.get(ws.title.strip(), 1)
        rows = [list(r) for r in ws.iter_rows(min_row=hr, values_only=True)]
        if not rows:
            continue
        header = ["" if c is None else str(c).strip() for c in rows[0]]
        while header and header[-1] == "":
            header.pop()
        data = []
        for r in rows[1:]:
            cells = ["" if c is None else str(c).strip() for c in r[:len(header)]]
            if not any(cells):
                continue
            data.append(cells)
        out[ws.title] = (header, data)
    wb.close()
    return out


def api_get(path, token):
    req = urllib.request.Request(API + path, headers={
        "Authorization": "token " + token, "Accept": "application/vnd.github+json",
        "User-Agent": "shrimp-benefit-data-collection"})
    with urllib.request.urlopen(req, timeout=60) as r:
        raw = r.read()
    return json.loads(raw.decode("utf-8"))


def fetch_database_text(repo, branch, token):
    """用 raw 端点读内容（大文件走 contents API base64 会截断），git tree 取 sha。"""
    owner, reponame = repo.split("/", 1)
    raw_url = f"https://raw.githubusercontent.com/{repo}/{branch}/database.html"
    import time
    text = None
    for attempt in range(4):
        try:
            req = urllib.request.Request(raw_url, headers={
                "User-Agent": "shrimp-benefit-data-collection", "Authorization": "token " + token})
            with urllib.request.urlopen(req, timeout=60) as r:
                text = r.read().decode("utf-8")
            break
        except Exception:
            if attempt == 3:
                raise
            time.sleep(2)
    tree = api_get(f"/repos/{owner}/{reponame}/git/trees/{branch}", token)
    sha = next((it["sha"] for it in tree.get("tree", []) if it["path"] == "database.html"), "")
    return text, sha


def parse_all_sheets(text):
    m = re.search(r"const allSheets = (\{.*?\});\s*const sheetStats", text, re.S) \
        or re.search(r"const allSheets = (\{.*?\});", text, re.S)
    if not m:
        raise RuntimeError("database.html 未找到 const allSheets")
    return json.loads(m.group(1)), m.span(1)


def sync_into_all_sheets(all_sheets, excel_sheets, add_time, mode="append"):
    """把整理好的 Excel 表并入 allSheets。返回报告。"""
    report = {"add_time": add_time, "mode": mode, "by_sheet": {}, "errors": []}
    for sheet, (header, data) in excel_sheets.items():
        target = all_sheets.get(sheet)
        if target is None:
            all_sheets[sheet] = [header] + data
            report["by_sheet"][sheet] = {"added": len(data), "created": True}
            continue
        # 找表头行（兼容标题行）
        KEYS = ("养殖模式", "年份", "水温", "溶解氧", "数据来源", "终体重", "存活率", "成本项目", "指标", "参数", "项目")
        hi = 0
        for i, row in enumerate(target[:5]):
            if sum(1 for c in row if any(k in str(c) for k in KEYS)) > sum(1 for c in target[hi] if any(k in str(c) for k in KEYS)):
                hi = i
        cur_header = target[hi]
        # 确保「添加时间」列
        try:
            tcol = cur_header.index(ADD_TIME_HEADER)
        except ValueError:
            tcol = len(cur_header)
            cur_header.append(ADD_TIME_HEADER)
        for row in target:
            while len(row) <= tcol:
                row.append("")
        # 追加整理好的行
        added = 0
        for src_row in data:
            new_row = [""] * (tcol + 1)
            for j, col in enumerate(header):
                if col == ADD_TIME_HEADER:
                    continue
                if col in cur_header:
                    new_row[cur_header.index(col)] = src_row[j]
            new_row[tcol] = add_time
            target.append(new_row)
            added += 1
        report["by_sheet"][sheet] = {"added": added, "created": False}
    return report


def push_database(text, repo, branch, token, sha, message):
    payload = {
        "message": message,
        "content": base64.b64encode(text.encode("utf-8")).decode("ascii"),
        "branch": branch,
    }
    if sha:
        payload["sha"] = sha
    req = urllib.request.Request(API + f"/repos/{repo}/contents/database.html",
        data=json.dumps(payload).encode("utf-8"), method="PUT",
        headers={"Authorization": "token " + token, "Accept": "application/vnd.github+json",
                 "User-Agent": "shrimp-benefit-data-collection", "Content-Type": "application/json"})
    with urllib.request.urlopen(req, timeout=90) as r:
        return json.loads(r.read().decode("utf-8"))


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--excel", required=True, help="用户整理好的 Excel 路径")
    ap.add_argument("--repo", default="Zhen1996-shrimp-database/shrimp-aqua-workbench")
    ap.add_argument("--branch", default="main")
    ap.add_argument("--sheets", help="只同步指定表，逗号分隔")
    ap.add_argument("--add-time", default=dt.date.today().isoformat())
    ap.add_argument("--dry-run", action="store_true")
    ap.add_argument("--publish", action="store_true")
    args = ap.parse_args()

    only = [s.strip() for s in args.sheets.split(",")] if args.sheets else None
    excel_sheets = read_excel_sheets(args.excel, only)
    print(json.dumps({"excel": args.excel, "sheets": {k: len(v[1]) for k, v in excel_sheets.items()}},
                     ensure_ascii=False, indent=2))

    if args.dry_run:
        return

    token = get_token()
    if not token:
        sys.exit("缺少 GitHub token：设置 SHRIMP_GITHUB_TOKEN 或创建 " + str(TOKEN_FILE))

    db_text, db_sha = fetch_database_text(args.repo, args.branch, token)
    all_sheets, span = parse_all_sheets(db_text)
    report = sync_into_all_sheets(all_sheets, excel_sheets, args.add_time)

    payload = json.dumps(all_sheets, ensure_ascii=False, separators=(",", ":"))
    new_text = db_text[:span[0]] + payload + db_text[span[1]:]

    if args.publish:
        res = push_database(new_text, args.repo, args.branch, token, db_sha,
                            f"data: agent sync from curated excel (添加时间 {args.add_time})")
        report["published"] = True
        report["commit"] = res.get("commit", {}).get("sha", "")[:12]
    else:
        report["published"] = False
    print(json.dumps(report, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
