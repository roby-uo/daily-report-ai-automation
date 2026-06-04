"""
Excel 扫描结果验证器。
在 Phase 1（扫描）和 Phase 2（AI 分析）之间运行。
纯数据比对，不调 AI，不写文件。
"""

from dataclasses import dataclass, field


@dataclass
class VerificationIssue:
    check: str          # 检查项名称
    severity: str       # "error" | "warning" | "info"
    sheet: str          # 涉及的 Sheet 名（空字符串 = 全局）
    message: str        # 人类可读描述
    detail: str = ""    # 补充上下文


# ── 各项检查 ────────────────────────────────────────────

def _check_empty_sheets(scan_result: dict) -> list[VerificationIssue]:
    """检查空 Sheet（无数据行）"""
    issues = []
    for name, info in scan_result.get("sheets", {}).items():
        if info.get("rows", 0) == 0:
            issues.append(VerificationIssue(
                check="空Sheet",
                severity="error",
                sheet=name,
                message=f"Sheet \"{name}\" 无数据行",
                detail="可能是空白模板，建议从配置中排除",
            ))
    return issues


def _check_broken_refs(scan_result: dict) -> list[VerificationIssue]:
    """检查公式引用断裂（#REF!）"""
    issues = []
    for name, info in scan_result.get("sheets", {}).items():
        broken = info.get("broken_refs", [])
        if broken:
            cells = [b["cell"] for b in broken[:5]]
            more = f" 等 {len(broken)} 处" if len(broken) > 5 else ""
            issues.append(VerificationIssue(
                check="公式引用断裂",
                severity="error",
                sheet=name,
                message=f"Sheet \"{name}\" 有 {len(broken)} 处 #REF! 断裂引用",
                detail=f"涉及单元格: {', '.join(cells)}{more}。引用的 Sheet 可能已被删除，需修复 Excel。",
            ))
    return issues


def _check_source_without_marker(scan_result: dict) -> list[VerificationIssue]:
    """检查分类为 source 但没有粘贴标记的 Sheet"""
    issues = []
    for name, info in scan_result.get("sheets", {}).items():
        if info.get("category") != "source":
            continue
        if not info.get("paste_regions"):
            formula_count = len(info.get("formulas", []))
            formula_cols = len(info.get("formula_columns", []))
            issues.append(VerificationIssue(
                check="数据源缺粘贴标记",
                severity="warning",
                sheet=name,
                message=f"Sheet \"{name}\" 被分类为数据源，但未发现粘贴标记",
                detail=f"公式数: {formula_count}, 含公式列: {formula_cols}。"
                       f"可能粘贴标记文本不标准，或该 Sheet 实为监控/汇总表。",
            ))
    return issues


def _check_monitor_with_marker(scan_result: dict) -> list[VerificationIssue]:
    """检查分类为 monitor 但有粘贴标记的 Sheet（不寻常）"""
    issues = []
    for name, info in scan_result.get("sheets", {}).items():
        if info.get("category") != "monitor":
            continue
        markers = info.get("paste_regions", [])
        if markers:
            m_desc = ", ".join(f"行{m['row']}列{m['col']}" for m in markers)
            issues.append(VerificationIssue(
                check="监控表含粘贴标记",
                severity="warning",
                sheet=name,
                message=f"Sheet \"{name}\" 被分类为监控表，但存在粘贴标记",
                detail=f"粘贴标记位置: {m_desc}。该 Sheet 可能既是监控表也是数据源，请确认分类。",
            ))
    return issues


def _check_orphan_sheets(scan_result: dict) -> list[VerificationIssue]:
    """检查孤立 Sheet（无公式链连接）"""
    chain = scan_result.get("formula_chain", [])
    connected = set()
    for c in chain:
        connected.add(c["from"])
        connected.add(c["to"])

    issues = []
    for name, info in scan_result.get("sheets", {}).items():
        if info.get("category") == "auxiliary":
            continue
        if name not in connected:
            rows = info.get("rows", 0)
            issues.append(VerificationIssue(
                check="孤立Sheet",
                severity="warning",
                sheet=name,
                message=f"Sheet \"{name}\" ({info['category']}, {rows}行) 无公式连接到其他 Sheet",
                detail="没有被其他 Sheet 引用，也没有引用其他 Sheet。可能数据未被使用，或分类有误。",
            ))
    return issues


def _check_ambiguous_classification(scan_result: dict) -> list[VerificationIssue]:
    """检查分类边界模糊的 Sheet"""
    issues = []
    chain = scan_result.get("formula_chain", [])
    sheets = scan_result.get("sheets", {})

    for name, info in sheets.items():
        cat = info.get("category", "?")
        formulas = info.get("formulas", [])
        formula_cols = info.get("formula_columns", [])
        markers = info.get("paste_regions", [])

        # 计算公式密度
        total_cells = info.get("rows", 1) * info.get("cols", 1)
        total_formulas = sum(fc.get("formula_count", 0) for fc in formula_cols)
        density = total_formulas / max(total_cells, 1)

        # 边界情况 1：有粘贴标记 + 公式密度高（>0.05）→ 可能实为混合型
        if markers and density > 0.05 and cat == "source":
            issues.append(VerificationIssue(
                check="分类模糊",
                severity="warning",
                sheet=name,
                message=f"Sheet \"{name}\" 有粘贴标记但公式密度较高 ({density:.1%})",
                detail="该 Sheet 可能同时包含数据和公式，建议确认是否应作为 source 还是 monitor。",
            ))

        # 边界情况 2：无粘贴标记 + 无公式出 + 被其他 Sheet 引用 → 可能实为 source
        refs_in = sum(1 for c in chain if c["to"] == name)
        refs_out = sum(1 for c in chain if c["from"] == name)
        if not markers and refs_in > 0 and refs_out == 0 and cat not in ("source", "auxiliary"):
            issues.append(VerificationIssue(
                check="分类模糊",
                severity="warning",
                sheet=name,
                message=f"Sheet \"{name}\" 被 {refs_in} 个 Sheet 引用但无公式输出，当前分类为 {cat}",
                detail="该模式更接近数据源 Sheet，建议确认是否应改为 source。",
            ))

    return issues


def _check_unreferenced_source(scan_result: dict) -> list[VerificationIssue]:
    """检查未被任何 monitor/summary 引用的 source Sheet"""
    chain = scan_result.get("formula_chain", [])
    summary = scan_result.get("summary", {})
    sheets = scan_result.get("sheets", {})

    monitor_and_summary = set(summary.get("monitor_sheets", []) + summary.get("summary_sheets", []))

    # 收集被 monitor/summary 引用的 source
    referenced = set()
    for c in chain:
        if c["to"] in monitor_and_summary:
            referenced.add(c["from"])

    issues = []
    for name in summary.get("source_sheets", []):
        if name not in referenced:
            issues.append(VerificationIssue(
                check="未引用数据源",
                severity="info",
                sheet=name,
                message=f"数据源 Sheet \"{name}\" 未被任何监控表或汇总表引用",
                detail="该 Sheet 的数据可能没有用到。如果确实需要，检查公式是否正确引用了它。",
            ))
    return issues


# ── 主验证函数 ──────────────────────────────────────────

def verify_scan(scan_result: dict) -> list[VerificationIssue]:
    """运行全部 7 项检查，返回发现的问题列表"""
    all_checks = [
        _check_empty_sheets,
        _check_broken_refs,
        _check_source_without_marker,
        _check_monitor_with_marker,
        _check_orphan_sheets,
        _check_ambiguous_classification,
        _check_unreferenced_source,
    ]
    issues = []
    for check_fn in all_checks:
        issues.extend(check_fn(scan_result))
    return issues


# ── 终端展示 ────────────────────────────────────────────

_SEVERITY_ICONS = {
    "error": "[ERROR]",
    "warning": "[WARN]",
    "info": "[INFO]",
}

_SEVERITY_LABELS = {
    "error": "阻塞",
    "warning": "警告",
    "info": "提示",
}


def print_verification(issues: list[VerificationIssue]):
    """终端展示验证结果"""
    import shutil
    w = shutil.get_terminal_size().columns or 80
    print(f"\n{'='*w}")
    print(f"  扫描结果自动验证")
    print(f"{'='*w}")

    if not issues:
        print(f"\n  [通过] 全部通过 — 扫描数据健康，可以进入 AI 分析")
        return

    by_severity = {"error": [], "warning": [], "info": []}
    for iss in issues:
        by_severity[iss.severity].append(iss)

    for sev in ("error", "warning", "info"):
        items = by_severity[sev]
        if not items:
            continue
        print(f"\n  {_SEVERITY_ICONS[sev]} {_SEVERITY_LABELS[sev]} ({len(items)} 项):")
        for i, iss in enumerate(items, 1):
            sheet_tag = f"[{iss.sheet}] " if iss.sheet else ""
            print(f"     {i}. {sheet_tag}{iss.message}")
            if iss.detail:
                print(f"        {iss.detail}")

    errors = len(by_severity["error"])
    warnings = len(by_severity["warning"])
    infos = len(by_severity["info"])
    print(f"\n  ── 汇总: {errors} 阻塞, {warnings} 警告, {infos} 提示 ──")


