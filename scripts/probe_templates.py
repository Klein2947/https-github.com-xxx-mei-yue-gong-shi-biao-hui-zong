#!/usr/bin/env python3
# -*- coding: utf-8 -*-

import os
import re
import sys
import json
import argparse
from pathlib import Path
from typing import Dict, List, Optional, Tuple

try:
    import openpyxl
except ImportError:
    print(json.dumps({"status": "error", "message": "缺少 openpyxl，请先安装"}, ensure_ascii=False))
    sys.exit(2)


MONTH_RE = re.compile(r'(20\d{2})(0[1-9]|1[0-2])')
DATE_HEADER_SET = {str(i) for i in range(1, 32)} | {f"{i:02d}" for i in range(1, 32)}
BASE_REQUIRED = [
    "工时表人员名单.xlsx",
]
BASE_OPTIONAL_PREFIX = [
    "加班统计表-",
    "年休假申请汇总_",
    "当月离职人员名单",
    "当月入职人员名单",
]


def normalize(v) -> str:
    if v is None:
        return ""
    return str(v).strip()


def find_month_from_filenames(files: List[str]) -> Dict:
    hits = []
    for name in files:
        m = MONTH_RE.search(name)
        if m:
            hits.append(m.group(0))
    uniq = sorted(set(hits))
    return {
        "hits": hits,
        "unique": uniq,
        "selected": uniq[0] if len(uniq) == 1 else None,
        "consistent": len(uniq) == 1,
    }


def list_xlsx_files(folder: Path) -> List[str]:
    if not folder.exists():
        return []
    return sorted([p.name for p in folder.iterdir() if p.is_file() and p.suffix.lower() == '.xlsx' and not p.name.startswith('~$')])


def detect_base_files(base_dir: Path) -> Dict:
    files = list_xlsx_files(base_dir)
    result = {
        "present": files,
        "required": {},
        "optional": {},
    }
    for name in BASE_REQUIRED:
        result["required"][name] = name in files
    for prefix in BASE_OPTIONAL_PREFIX:
        matches = [f for f in files if f.startswith(prefix)]
        result["optional"][prefix] = matches
    return result


def scan_sheet(ws, max_rows=25, max_cols=40) -> Dict:
    rows = min(ws.max_row, max_rows)
    cols = min(ws.max_column, max_cols)
    cells = []
    for r in range(1, rows + 1):
        row_vals = []
        for c in range(1, cols + 1):
            row_vals.append(normalize(ws.cell(r, c).value))
        cells.append(row_vals)
    return {
        "title_hit": any("工时统计表" in v for row in cells for v in row if v),
        "daily_header_hit": any("每日工时信息" in v for row in cells for v in row if v),
        "employee_header_row": detect_employee_header_row(cells),
        "date_header": detect_date_header_row(cells),
    }


def detect_employee_header_row(cells: List[List[str]]) -> Optional[int]:
    for idx, row in enumerate(cells, start=1):
        rowset = set(v for v in row if v)
        if "工号" in rowset and "姓名" in rowset:
            return idx
    return None


def detect_date_header_row(cells: List[List[str]]) -> Optional[Dict]:
    best = None
    for ridx, row in enumerate(cells, start=1):
        runs = []
        start = None
        last_num = None
        for cidx, v in enumerate(row, start=1):
            if v in DATE_HEADER_SET:
                num = int(v)
                if start is None:
                    start = (cidx, num)
                    last_num = num
                elif num == last_num + 1:
                    last_num = num
                else:
                    runs.append((start[0], start[1], cidx - 1, last_num))
                    start = (cidx, num)
                    last_num = num
            else:
                if start is not None:
                    runs.append((start[0], start[1], cidx - 1, last_num))
                    start = None
                    last_num = None
        if start is not None:
            runs.append((start[0], start[1], len(row), last_num))
        if not runs:
            continue
        runs.sort(key=lambda x: (x[3] - x[1], -(x[0])), reverse=True)
        s = runs[0]
        length = s[3] - s[1] + 1
        if length >= 10:
            cand = {
                "row": ridx,
                "start_col": s[0],
                "start_day": s[1],
                "end_col": s[2],
                "end_day": s[3],
                "length": length,
            }
            if best is None or cand["length"] > best["length"]:
                best = cand
    return best


def infer_columns(cells: List[List[str]], header_row: int) -> Dict:
    row = cells[header_row - 1]
    mapping = {}
    for cidx, v in enumerate(row, start=1):
        if v == "工号":
            mapping["employee_id_col"] = cidx
        elif v == "姓名":
            mapping["employee_name_col"] = cidx
        elif v == "工作内容":
            mapping["work_content_col"] = cidx
        elif v == "备注":
            mapping["remark_col"] = cidx
    return mapping


def score_sheet(ws) -> Dict:
    scanned = scan_sheet(ws)
    score = 0
    reasons = []
    if scanned["title_hit"]:
        score += 4
        reasons.append("包含‘工时统计表’")
    if scanned["daily_header_hit"]:
        score += 4
        reasons.append("包含‘每日工时信息’")
    if scanned["employee_header_row"]:
        score += 3
        reasons.append(f"识别到员工表头行 r{scanned['employee_header_row']}")
    if scanned["date_header"]:
        score += min(6, scanned["date_header"]["length"] // 4)
        reasons.append(
            f"识别到连续日期列 r{scanned['date_header']['row']} c{scanned['date_header']['start_col']}-c{scanned['date_header']['end_col']}"
        )
    header_cols = infer_columns(scan_sheet_values(ws), scanned["employee_header_row"]) if scanned["employee_header_row"] else {}
    if header_cols.get("employee_id_col"):
        score += 2
        reasons.append("识别到工号列")
    if header_cols.get("employee_name_col"):
        score += 2
        reasons.append("识别到姓名列")
    return {
        "sheet": ws.title,
        "score": score,
        "reasons": reasons,
        "scan": scanned,
        "columns": header_cols,
        "hidden": ws.sheet_state != 'visible',
    }


def scan_sheet_values(ws, max_rows=25, max_cols=40) -> List[List[str]]:
    rows = min(ws.max_row, max_rows)
    cols = min(ws.max_column, max_cols)
    cells = []
    for r in range(1, rows + 1):
        row_vals = []
        for c in range(1, cols + 1):
            row_vals.append(normalize(ws.cell(r, c).value))
        cells.append(row_vals)
    return cells


def probe_template_file(path: Path) -> Dict:
    wb = openpyxl.load_workbook(path, data_only=False)
    candidates = []
    for ws in wb.worksheets:
        s = score_sheet(ws)
        candidates.append(s)
    sorted_cands = sorted(candidates, key=lambda x: (x["score"], 0 if not x["hidden"] else -1), reverse=True)
    selected = sorted_cands[0] if sorted_cands and sorted_cands[0]["score"] > 0 else None
    ambiguous = False
    if len(sorted_cands) >= 2 and selected:
        ambiguous = sorted_cands[1]["score"] == selected["score"] and selected["score"] >= 6
    issues = []
    if not selected:
        issues.append("未识别到可用主处理sheet")
    else:
        if ambiguous:
            issues.append("存在多个高分候选sheet，无法唯一判断")
        if not selected["scan"].get("employee_header_row"):
            issues.append("未识别到员工表头行")
        if not selected["columns"].get("employee_id_col"):
            issues.append("未识别到工号列")
        if not selected["scan"].get("date_header"):
            issues.append("未识别到连续日期列")
    return {
        "file": path.name,
        "sheet_count": len(wb.sheetnames),
        "sheets": [
            {
                "sheet": c["sheet"],
                "score": c["score"],
                "hidden": c["hidden"],
                "reasons": c["reasons"],
                "scan": c["scan"],
                "columns": c["columns"],
            }
            for c in sorted_cands
        ],
        "selected_sheet": selected["sheet"] if selected else None,
        "ambiguous": ambiguous,
        "issues": issues,
    }


def probe_summary_base(path: Path) -> Dict:
    wb = openpyxl.load_workbook(path, data_only=False)
    ws = wb[wb.sheetnames[0]]
    cells = scan_sheet_values(ws, max_rows=10, max_cols=40)
    header_row = detect_employee_header_row(cells)
    date_header = detect_date_header_row(cells)
    cols = infer_columns(cells, header_row) if header_row else {}
    issues = []
    if not header_row:
        issues.append("未识别到汇总底表员工表头行")
    if not cols.get("employee_id_col"):
        issues.append("未识别到汇总底表工号列")
    if not date_header:
        issues.append("未识别到汇总底表日期列")
    return {
        "sheet": ws.title,
        "header_row": header_row,
        "columns": cols,
        "date_header": date_header,
        "issues": issues,
    }


def main():
    ap = argparse.ArgumentParser(description="工时表样板探测")
    ap.add_argument("parent_dir", help="工时处理父目录")
    ap.add_argument("--output", help="输出 JSON 文件路径")
    args = ap.parse_args()

    parent = Path(args.parent_dir).expanduser().resolve()
    base_dir = parent / "基础数据模板"
    template_dir = parent / "生成数据模板"

    if not parent.exists():
        print(json.dumps({"status": "error", "message": f"目录不存在: {parent}"}, ensure_ascii=False))
        sys.exit(2)

    base_files = list_xlsx_files(base_dir)
    template_files = list_xlsx_files(template_dir)
    month_info = find_month_from_filenames(base_files + template_files)

    result = {
        "status": "ok",
        "parent_dir": str(parent),
        "base_dir": str(base_dir),
        "template_dir": str(template_dir),
        "month_detection": month_info,
        "base_files": detect_base_files(base_dir),
        "summary_template": None,
        "template_probes": [],
        "issues": [],
        "ready_for_fill": False,
    }

    summary_path = base_dir / "工时表人员名单.xlsx"
    if summary_path.exists():
        result["summary_template"] = probe_summary_base(summary_path)
        result["issues"].extend(result["summary_template"].get("issues", []))
    else:
        result["issues"].append("缺少工时表人员名单.xlsx")

    for name in template_files:
        p = probe_template_file(template_dir / name)
        result["template_probes"].append(p)
        if p["issues"]:
            result["issues"].extend([f"{name}: {x}" for x in p["issues"]])

    if not month_info["consistent"]:
        result["issues"].append("月份识别不唯一或不一致")
    if any(not v for v in result["base_files"]["required"].values()):
        result["issues"].append("基础必需文件不齐")

    result["ready_for_fill"] = len(result["issues"]) == 0

    text = json.dumps(result, ensure_ascii=False, indent=2)
    if args.output:
        Path(args.output).expanduser().write_text(text, encoding="utf-8")
    print(text)


if __name__ == "__main__":
    main()
