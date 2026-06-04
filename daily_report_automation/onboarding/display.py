"""
终端 UI 工具 — 纯 print/input，无项目依赖。
"""

import sys
import shutil

# Windows 终端 UTF-8 兼容
if sys.platform == 'win32':
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass


def term_width() -> int:
    return shutil.get_terminal_size().columns or 80


def print_banner(text: str):
    w = term_width()
    print()
    print("=" * w)
    print(f"  {text}")
    print("=" * w)
    print()


def print_section(title: str):
    w = term_width()
    print()
    print(f"── {title} ", "-" * max(w - len(title) - 5, 0))


def print_phase(phase: str, title: str):
    print(f"\n{'='*64}")
    print(f"  [{phase}] {title}")
    print(f"{'='*64}")


def print_classification_table(scan_result: dict):
    """用纯文本表格展示 Sheet 分类"""
    sheets = scan_result.get("sheets", {})
    summary = scan_result.get("summary", {})

    if not sheets:
        print("  (无 Sheet)")
        return

    # 分类图标（纯文本，Windows 兼容）
    icons = {
        "monitor": "[监控]",
        "source": "[数据源]",
        "summary": "[汇总]",
        "auxiliary": "[辅助]",
    }

    rows = []
    max_name = 20
    for name, info in sheets.items():
        cat = info.get("category", "?")
        marker_info = ""
        if info.get("paste_regions"):
            m = info["paste_regions"][0]
            marker_info = f"行{m['row']}列{m['col']}"
        formula_count = len(info.get("formulas", []))
        rows.append((name, cat, marker_info, formula_count, info.get("rows", 0)))
        max_name = max(max_name, len(name))

    # 表头
    header = f"  {'Sheet 名称':<{max_name}}   {'分类':<12} {'粘贴标记':<12} {'公式数':<8} {'行数'}"
    sep = f"  {'-'*max_name}  {'-'*12} {'-'*12} {'-'*8} {'-'*6}"

    print()
    print(header)
    print(sep)

    for name, cat, marker, fcnt, rows_num in rows:
        label = icons.get(cat, cat)
        print(f"  {name:<{max_name}}  {label:<12} {marker:<12} {fcnt:<8} {rows_num}")

    print(sep)

    # 汇总
    print(f"  共 {len(sheets)} 个 Sheet")
    print(f"  监控表: {', '.join(summary.get('monitor_sheets', [])) or '(无)'}")
    print(f"  数据源: {', '.join(summary.get('source_sheets', [])) or '(无)'}")
    print(f"  汇总表: {', '.join(summary.get('summary_sheets', [])) or '(无)'}")
    print(f"  粘贴区域: {summary.get('total_paste_regions', 0)} 处")
    print(f"  公式链: {len(scan_result.get('formula_chain', []))} 条")
    print()


def print_formula_chain(scan_result: dict):
    chain = scan_result.get("formula_chain", [])
    if not chain:
        print("  (无跨 Sheet 公式引用)")
        return
    print("\n  公式引用关系:")
    for c in chain:
        via = ', '.join(c.get('via', []))
        print(f"    {c['from']} ──({via})──▶ {c['to']}")


def print_issues(scan_result: dict):
    has_issue = False
    for name, info in scan_result.get("sheets", {}).items():
        hvs = info.get("hardcoded_values", [])
        if hvs:
            if not has_issue:
                print("\n  [!] 疑似硬编码值:")
                has_issue = True
            for hv in hvs:
                print(f"    {name}!{hv['cell']} = {hv['value']}")
    if not has_issue:
        print("  [OK] 未发现明显硬编码")


def print_report(md_text: str):
    """纯文本渲染 Markdown 报告（不引入 markdown 库）"""
    w = term_width()
    print()
    print("-" * w)
    for line in md_text.split("\n"):
        line = line.rstrip()
        if line.startswith("### "):
            print(f"\n{line}")
        elif line.startswith("## "):
            print(f"\n{'=' * w}")
            print(line)
            print(f"{'=' * w}")
        elif line.startswith("# "):
            print(f"\n{'=' * w}")
            print(line.upper())
            print(f"{'=' * w}")
        elif line.startswith("- "):
            print(f"  {line}")
        elif line.startswith("|"):
            print(line)
        else:
            print(line)
    print("-" * w)


def prompt_yes_no(question: str, default: bool = True) -> bool:
    hint = "(Y/n)" if default else "(y/N)"
    answer = input(f"  {question} {hint}: ").strip().lower()
    if not answer:
        return default
    return answer in ("y", "yes", "是", "确认")


def format_questions(text: str) -> str:
    """提取并格式化 AI 回复中的问题块"""
    import re
    m = re.search(r'<<<QUESTIONS>>>\s*(.*?)\s*<<<END_QUESTIONS>>>', text, re.DOTALL)
    if not m:
        return text  # 无问题块，返回原文

    questions_block = m.group(1).strip()

    w = term_width()
    header = f"\n{'='*w}\n  AI 待确认事项\n{'='*w}\n"
    footer = f"\n{'='*w}"

    # 渲染问题块
    lines = [header]
    for line in questions_block.split("\n"):
        line = line.rstrip()
        if line.startswith("[必答]") or line.startswith("[选答]"):
            lines.append(f"\n  {line}")
        elif line.strip().startswith(("a)", "b)", "c)", "d)")):
            lines.append(f"    {line.strip()}")
        elif line.strip().startswith("你的"):
            lines.append(f"    {line.strip()}")
        else:
            lines.append(f"  {line}")
    lines.append(footer)
    return "\n".join(lines)


def prompt_text(question: str) -> str:
    print(f"  {question}")
    lines = []
    print("  (输入完成按回车提交，留空跳过)")
    line = input("  > ").strip()
    if line:
        lines.append(line)
    return " ".join(lines)


# ── 问题块解析 + 逐题交互 ──────────────────────────────

def parse_questions_block(text: str) -> list[dict]:
    """从 AI 回复中解析 <<<QUESTIONS>>> 块，返回结构化问题列表。
    每个问题: {id, priority(blocking/optional), type(choice/fill), title, options, recommended}"""
    import re
    m = re.search(r'<<<QUESTIONS>>>\s*(.*?)\s*<<<END_QUESTIONS>>>', text, re.DOTALL)
    if not m:
        return []

    block = m.group(1)
    questions = []
    current = None

    for line in block.split("\n"):
        line = line.rstrip()
        if not line.strip():
            continue

        # 新问题开始: 必答 Q1. 或 选答 Q2.
        qm = re.match(r'\[(必答|选答)\]\s*Q(\d+)\.?\s*(.+)', line)
        if qm:
            if current:
                questions.append(current)
            icon = qm.group(1)
            current = {
                "id": f"Q{qm.group(2)}",
                "priority": "blocking" if icon == "必答" else "optional",
                "title": qm.group(3).strip(),
                "type": "choice",  # 默认选择题，遇到「你的输入」改为填空
                "options": [],
                "recommended": None,
            }
            continue

        if current is None:
            continue

        stripped = line.strip()

        # 选项行: a) xxx（推荐） / b) xxx
        opt_match = re.match(r'([a-d])\)\s*(.+)', stripped)
        if opt_match:
            letter = opt_match.group(1)
            text = opt_match.group(2).strip()
            is_rec = "（推荐）" in text or "(推荐)" in text
            text_clean = text.replace("（推荐）", "").replace("(推荐)", "").strip()
            current["options"].append({"letter": letter, "text": text_clean, "recommended": is_rec})
            if is_rec:
                current["recommended"] = letter
            continue

        # 填空题标记: 你的输入
        if "你的输入" in stripped:
            current["type"] = "fill"
            continue

        # 你的选择（忽略，这是提示行）
        if stripped.startswith("你的选择"):
            continue

        # 其他行当作问题补充描述
        if current["type"] == "fill" and not current.get("_desc"):
            current["_desc"] = stripped

    if current:
        questions.append(current)

    return questions


def interactive_questions(questions: list[dict]) -> str:
    """逐题交互，返回用户答案的汇总文本（可直接发给 AI）"""
    if not questions:
        return ""

    blocking = [q for q in questions if q["priority"] == "blocking"]
    optional = [q for q in questions if q["priority"] == "optional"]
    all_qs = blocking + optional

    print(f"\n  共 {len(all_qs)} 个问题（{len(blocking)} 个必答, {len(optional)} 个选答）")
    print(f"  选择: 输入选项字母即可（如 a）。填空: 直接输入内容。回车跳过。")
    print(f"  输入 ok 跳过剩余问题，进入自由对话。")

    answers = []

    for i, q in enumerate(all_qs):
        icon = "[必答]" if q["priority"] == "blocking" else "[选答]"
        tag = "必答" if q["priority"] == "blocking" else "选答"
        print(f"\n  ── {icon} {q['id']}/Q{len(all_qs)} [{tag}] ──")
        print(f"  {q['title']}")

        if q["type"] == "choice" and q["options"]:
            for opt in q["options"]:
                rec_mark = " ★推荐" if opt["recommended"] else ""
                print(f"    {opt['letter']}) {opt['text']}{rec_mark}")
            rec_hint = f"，回车选推荐" if q.get("recommended") else ""
            choice = input(f"  你的选择 [{', '.join(o['letter'] for o in q['options'])}{rec_hint}]: ").strip().lower()

            if choice == "ok":
                break
            if choice:
                # 匹配选项
                matched = None
                for opt in q["options"]:
                    if choice == opt["letter"] or choice in opt["text"]:
                        matched = opt
                        break
                if matched:
                    answers.append(f"{q['id']}: 选 {matched['letter']}) {matched['text']}")
                    print(f"  [OK] {matched['letter']}) {matched['text']}")
                else:
                    answers.append(f"{q['id']}: {choice}")
                    print(f"  [OK] {choice}")
            elif q.get("recommended"):
                # 回车选推荐
                rec_letter = q["recommended"]
                for opt in q["options"]:
                    if opt["letter"] == rec_letter:
                        answers.append(f"{q['id']}: 选 {opt['letter']}) {opt['text']}")
                        print(f"  [OK] {opt['letter']}) {opt['text']} (推荐)")
                        break
            else:
                print(f"  → 已跳过")

        elif q["type"] == "fill":
            desc = q.get("_desc", "")
            if desc:
                print(f"  {desc}")
            answer = input(f"  你的输入 [回车跳过]: ").strip()
            if answer == "ok":
                break
            if answer:
                answers.append(f"{q['id']}: {answer}")
                print(f"  [OK] {answer}")
            else:
                print(f"  → 已跳过")

    if not answers:
        return ""

    summary = "以下是我对各项问题的回答：\n" + "\n".join(answers)
    print(f"\n  [OK] 已回答 {len(answers)}/{len(all_qs)} 个问题")
    return summary
