"""
Excel 自动扫描分析脚本
扫描日报 Excel，输出结构化分析结果，供 AI 生成理解报告。
不包含任何业务逻辑 — 纯结构分析。
"""
 
import sys
import re
from pathlib import Path
from collections import defaultdict
import openpyxl
import json

# Windows 终端 UTF-8 兼容
if sys.platform == 'win32':
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass


# ── 工具函数 ───────────────────────────────────────────

def safe_str(val, max_len=120):
    if val is None:
        return ""
    s = str(val)
    return s[:max_len] + "…" if len(s) > max_len else s


def is_formula(val):
    return isinstance(val, str) and val.startswith("=")


def is_paste_marker(val):
    """检测「开始粘贴」「粘贴」等标记"""
    if val is None:
        return False
    s = str(val)
    markers = ["开始粘贴", "粘贴👇", "粘贴👉", "右侧开始粘贴"]
    return any(m in s for m in markers)


# ── 公式解析 ───────────────────────────────────────────

def extract_sheet_refs(formula: str) -> list[str]:
    """从公式中提取引用的 Sheet 名。e.g. =INDEX('门店目标达成(总)'!...) → ['门店目标达成(总)']"""
    refs = []
    i = 0
    while i < len(formula):
        if formula[i] == "'":
            j = formula.index("'", i + 1)
            refs.append(formula[i + 1 : j])
            i = j + 1
        elif formula[i] == "!":
            # 无引号的 sheet 引用，向前找
            start = i - 1
            while start >= 0 and formula[start] not in "()+-, =":
                start -= 1
            refs.append(formula[start + 1 : i])
            i += 1
        else:
            i += 1
    return refs


def parse_formula(formula: str) -> dict:
    """解析公式类型和引用"""
    if not is_formula(formula):
        return {"type": "value"}
    f = formula.upper()
    for ft in ["INDEX", "MATCH", "VLOOKUP", "SUM", "IF", "COUNTA", "XLOOKUP"]:
        if f.startswith(f"={ft}(") or f"{ft}(" in f[:20]:
            return {
                "type": ft,
                "sheet_refs": extract_sheet_refs(formula),
                "raw": formula,
            }
    # 本地运算
    if any(op in formula for op in ["+", "-", "*", "/"]) and not any(
        fn in f for fn in ["INDEX", "MATCH", "VLOOKUP", "SUM", "IF"]
    ):
        return {"type": "local_calc", "sheet_refs": [], "raw": formula}
    return {"type": "other", "sheet_refs": extract_sheet_refs(formula), "raw": formula}


# ── 列级公式映射 ────────────────────────────────────────

def _extract_range_columns(formula: str) -> set:
    """从公式中提取 !B:B 或 !A1:Z100 这样的列引用"""
    pattern = r'!(\$?[A-Z]{1,3})(?:\$?\d*)?(?::(\$?[A-Z]{1,3}))?'
    columns = set()
    for m in re.findall(pattern, formula, re.IGNORECASE):
        start_col = m[0].replace('$', '')
        columns.add(start_col)
        if m[1]:
            columns.add(m[1].replace('$', ''))
    return columns


def _analyze_formula_columns(ws) -> list[dict]:
    """按列聚合跨 Sheet 公式，输出列级数据流映射。"""
    col_formulas = defaultdict(list)

    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=False):
        for cell in row:
            if cell.value and is_formula(str(cell.value)):
                parsed = parse_formula(str(cell.value))
                refs = parsed.get("sheet_refs", [])
                if refs:
                    col_letter = cell.column_letter
                    col_formulas[col_letter].append({
                        "cell": cell.coordinate,
                        "row": cell.row,
                        "type": parsed["type"],
                        "refs": refs,
                        "raw": str(cell.value),
                    })

    if not col_formulas:
        return []

    result = []
    for col_letter in sorted(col_formulas.keys(), key=lambda c: (len(c), c)):
        formulas = col_formulas[col_letter]
        rows = sorted([f["row"] for f in formulas])

        row_range = str(rows[0]) if len(rows) == 1 else f"{rows[0]}-{rows[-1]}"

        source_sheets = set()
        source_columns = set()
        types = set()
        for f in formulas:
            types.add(f["type"])
            for ref in f["refs"]:
                source_sheets.add(ref)
            source_columns.update(_extract_range_columns(f["raw"]))

        # 取首、中、尾三个样本公式
        samples = []
        seen_raw = set()
        for idx in [0, len(formulas) // 2, len(formulas) - 1]:
            if 0 <= idx < len(formulas):
                f = formulas[idx]
                raw = f["raw"]
                if len(raw) > 400:
                    raw = raw[:400] + "…"
                if raw not in seen_raw:
                    seen_raw.add(raw)
                    samples.append({"cell": f["cell"], "raw": raw})

        result.append({
            "column": col_letter,
            "row_range": row_range,
            "formula_count": len(formulas),
            "formula_types": sorted(types),
            "source_sheets": sorted(source_sheets),
            "source_columns": sorted(source_columns),
            "samples": samples[:3],
        })

    return result


# ── Sheet 分类（公式链拓扑驱动，不依赖 Sheet 名称）───

def classify_sheets(wb: openpyxl.Workbook, formula_chain: list) -> dict:
    """
    纯靠公式链拓扑 + 粘贴标记推断分类，不硬编码任何 Sheet 名。

    ┌──────────┬──────────┬──────────┬──────────────┐
    │ 分类      │ 引用别人  │ 被别人引用 │ 粘贴标记     │
    ├──────────┼──────────┼──────────┼──────────────┤
    │ monitor  │ 多       │ 少/无    │ 通常无       │
    │ summary  │ 有       │ 有       │ 可能有/无    │
    │ source   │ 少/无    │ 有/无    │ 有 → 确定    │
    │ auxiliary│ 无       │ 无       │ 无           │
    └──────────┴──────────┴──────────┴──────────────┘
    """
    # 从 formula_chain 统计每个 Sheet 的引用关系
    refs_out = {}  # 这个 Sheet 引用了哪些其他 Sheet
    refs_in = {}   # 哪些其他 Sheet 引用了这个 Sheet
    for name in wb.sheetnames:
        refs_out[name] = set()
        refs_in[name] = set()
    for edge in formula_chain:
        frm, to = edge["from"], edge["to"]
        if frm in refs_in and to in refs_out:
            refs_out[to].add(frm)
            refs_in[frm].add(to)

    # 扫描粘贴标记和公式密度
    has_marker = {}
    formula_density = {}  # 公式数 / 总非空单元格
    for name in wb.sheetnames:
        ws = wb[name]
        formula_count = 0
        total_nonempty = 0
        marker_found = False
        for row in ws.iter_rows(min_row=1, max_row=min(20, ws.max_row), values_only=False):
            for c in row:
                if c.value is None:
                    continue
                total_nonempty += 1
                if is_formula(c.value):
                    formula_count += 1
                elif is_paste_marker(c.value):
                    marker_found = True
        has_marker[name] = marker_found
        formula_density[name] = formula_count / max(total_nonempty, 1)

    classification = {}
    for name in wb.sheetnames:
        out_count = len(refs_out[name])
        in_count = len(refs_in[name])
        marker = has_marker[name]
        fdens = formula_density[name]

        if marker:
            classification[name] = "source"
        elif out_count >= 2 and in_count == 0 and fdens > 0.3:
            classification[name] = "monitor"
        elif out_count > 0 and in_count > 0:
            classification[name] = "summary"
        elif out_count >= 2 and in_count == 0:
            classification[name] = "monitor"
        elif in_count > 0 and fdens < 0.3:
            classification[name] = "source"
        elif out_count == 0 and in_count == 0:
            classification[name] = "auxiliary"
        else:
            classification[name] = "source"

    return classification


# ── 主扫描函数 ─────────────────────────────────────────

def scan_excel(filepath: str) -> dict:
    """扫描 Excel 文件，返回完整结构分析"""
    wb = openpyxl.load_workbook(filepath, data_only=False)
    try:
            # 第一遍：快速扫公式引用 → 建链 → 分类
        raw_formulas = {}  # sheet_name → [{cell, type, refs}]
        for name in wb.sheetnames:
            ws = wb[name]
            raw_formulas[name] = []
            for row in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 200), values_only=False):
                for cell in row:
                    if cell.value and is_formula(str(cell.value)):
                        parsed = parse_formula(str(cell.value))
                        refs = parsed.get("sheet_refs", [])
                        if refs:
                            raw_formulas[name].append({
                                "cell": cell.coordinate,
                                "type": parsed["type"],
                                "refs": refs,
                            })

        # 建公式链（只保留每对 sheet 间的关系）
        edges = defaultdict(set)
        for name, flist in raw_formulas.items():
            for f in flist:
                for ref in f["refs"]:
                    if ref in wb.sheetnames:
                        edges[(ref, name)].add(f["type"])
        formula_chain = [
            {"from": frm, "to": to, "via": list(types)}
            for (frm, to), types in sorted(edges.items())
        ]

        classification = classify_sheets(wb, formula_chain)

        result = {
            "file": str(filepath),
            "sheet_count": len(wb.sheetnames),
            "sheets": {},
        }

        for name in wb.sheetnames:
            ws = wb[name]
            sheet_info = {
                "index": wb.sheetnames.index(name),
                "category": classification[name],
                "rows": ws.max_row,
                "cols": ws.max_column,
                "headers": [],
                "paste_regions": [],
                "formulas": [],
                "formula_columns": [],
                "broken_refs": [],
                "hardcoded_values": [],
                "issues": [],
            }

            # 扫描前 60 行找粘贴标记（先扫，不受表头检测 break 影响）
            for row_idx, row in enumerate(
                ws.iter_rows(min_row=1, max_row=min(60, ws.max_row), values_only=False), 1
            ):
                row_vals = [c.value for c in row]
                for col_idx, val in enumerate(row_vals):
                    if is_paste_marker(val):
                        sheet_info["paste_regions"].append({
                            "row": row_idx,
                            "col": col_idx + 1,
                            "marker": safe_str(val),
                        })

            # 单独扫描表头（前 3 行）
            for row_idx, row in enumerate(
                ws.iter_rows(min_row=1, max_row=min(3, ws.max_row), values_only=False), 1
            ):
                row_vals = [c.value for c in row]
                row_strs = [safe_str(v, 60) for v in row_vals]
                non_empty = [v for v in row_vals if v is not None]
                if len(non_empty) >= 3 and all(
                    isinstance(v, str) and not is_formula(v) for v in non_empty[:5] if v is not None
                ):
                    sheet_info["headers"].append({
                        "row": row_idx,
                        "values": row_strs,
                    })

            # 扫描全表公式和硬编码
            for row_idx, row in enumerate(ws.iter_rows(min_row=1, max_row=ws.max_row, values_only=False), 1):
                for col_idx, cell in enumerate(row):
                    val = cell.value
                    if val is None:
                        continue
                    if is_formula(str(val)):
                        parsed = parse_formula(str(val))
                        refs = parsed.get("sheet_refs", [])
                        # 检测断裂引用
                        if "#REF!" in str(val):
                            sheet_info["broken_refs"].append({
                                "cell": f"{cell.coordinate}",
                                "raw": safe_str(val, 200),
                            })
                        if refs:
                            sheet_info["formulas"].append({
                                "cell": f"{cell.coordinate}",
                                "type": parsed["type"],
                                "refs": refs,
                                "raw": safe_str(val),
                            })
                    elif isinstance(val, (int, float)):
                        # 检测可疑的硬编码（较大的整数，在非标题行）
                        if isinstance(val, int) and val > 100 and row_idx > 3:
                            neighbour_formulas = any(
                                is_formula(str(c.value))
                                for c in row
                                if c.value is not None and c.col_idx != col_idx
                            )
                            if neighbour_formulas:
                                sheet_info["hardcoded_values"].append({
                                    "cell": f"{cell.coordinate}",
                                    "value": val,
                                    "row": row_idx,
                                    "col": col_idx + 1,
                                })

            # 去重公式引用（同列公式通常模式相同，只保留代表性的）
            distinct_formulas = []
            seen = set()
            for f in sheet_info["formulas"]:
                key = f"{f['type']}|{','.join(f['refs'])}"
                if key not in seen:
                    seen.add(key)
                    distinct_formulas.append(f)
            sheet_info["formulas"] = distinct_formulas[:30]  # 限制数量（同列公式已聚合到 formula_columns）

            # 去重硬编码
            sheet_info["hardcoded_values"] = sheet_info["hardcoded_values"][:10]

            # 列级公式映射（完整扫描，不去重，不截断）
            sheet_info["formula_columns"] = _analyze_formula_columns(ws)

            result["sheets"][name] = sheet_info

    finally:
        wb.close()

    # ── 公式链（已在第一遍扫描时构建）──
    result["formula_chain"] = formula_chain

    # ── 汇总统计 ──
    result["summary"] = {
        "monitor_sheets": [n for n, i in result["sheets"].items() if i["category"] == "monitor"],
        "source_sheets": [n for n, i in result["sheets"].items() if i["category"] == "source"],
        "summary_sheets": [n for n, i in result["sheets"].items() if i["category"] == "summary"],
        "total_paste_regions": sum(len(s["paste_regions"]) for s in result["sheets"].values()),
        "total_issues": sum(len(s["issues"]) for s in result["sheets"].values()),
    }

    return result



# ── CLI ────────────────────────────────────────────────

if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python scan_excel.py <excel文件路径> [--json]")
        sys.exit(1)

    filepath = sys.argv[1]
    output_json = "--json" in sys.argv

    report = scan_excel(filepath)

    if output_json:
        print(json.dumps(report, ensure_ascii=False, indent=2))
    else:
        # 人类可读输出
        print(f"[扫描报告] Excel 扫描报告: {Path(filepath).name}")
        print(f"   Sheet 数: {report['sheet_count']}")
        print(f"\n── 分类 ──")
        print(f"   监控表({len(report['summary']['monitor_sheets'])}): {', '.join(report['summary']['monitor_sheets'])}")
        print(f"   汇总表({len(report['summary']['summary_sheets'])}): {', '.join(report['summary']['summary_sheets'])}")
        print(f"   数据源({len(report['summary']['source_sheets'])}): {', '.join(report['summary']['source_sheets'])}")
        print(f"\n── 粘贴区域 (共{report['summary']['total_paste_regions']}处) ──")
        for name, info in report["sheets"].items():
            for pr in info.get("paste_regions", []):
                print(f"   {name} @ 行{pr['row']}列{pr['col']}: {pr['marker']}")
        print(f"\n── 公式链 (共{len(report['formula_chain'])}条引用) ──")
        for fc in report["formula_chain"]:
            print(f"   {fc['from']} → {fc['to']}  via {', '.join(fc['via'])}")
        print(f"\n── 硬编码值提示 ──")
        for name, info in report["sheets"].items():
            for hv in info.get("hardcoded_values", []):
                print(f"   {name}!{hv['cell']} = {hv['value']} (同行有公式)")
