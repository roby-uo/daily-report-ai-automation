"""
AI 入职培训 — 新面板日报管线接入。

用法:
  python onboard.py                                    # 扫描 training_incoming/
  python onboard.py "path/to/日报.xlsx"                  # CLI 模式
  python onboard.py "path/to/日报.xlsx" --name 面板名     # CLI 指定名称

输出:
  experiments/<面板名>/pipeline.json          (3 步管线)
  experiments/<面板名>/understanding_report.md
"""

import sys
import json
from pathlib import Path

# Windows 终端 UTF-8 兼容
if sys.platform == 'win32':
    try:
        sys.stdout.reconfigure(encoding='utf-8')
    except Exception:
        pass

PROJECT_ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(PROJECT_ROOT))

from framework.config import load_dotenv
load_dotenv()

from framework.scan_excel import scan_excel
from framework.agent import UniversalAgent
from onboarding.verify import verify_scan, print_verification
from onboarding.display import (
    print_banner,
    print_phase,
    print_classification_table,
    print_formula_chain,
    print_issues as print_hardcoded,
    prompt_yes_no,
)

TRAINING_DIR = PROJECT_ROOT / "training_incoming"

# ── 入职培训智能体系统提示 ──

from framework.prompts import assemble_prompt, ONBOARDING_SCENE

ONBOARDING_PROMPT = assemble_prompt(ONBOARDING_SCENE)


# ── 构建初始 Prompt ──

def build_prompt(scan_result: dict, panel_name: str, excel_path: str,
                 datasource_headers: str = "", verification_issues: list = None) -> str:
    """将扫描结果 + 验证问题 + 数据源表头转为初始 prompt"""
    sheets = scan_result.get("sheets", {})
    chain = scan_result.get("formula_chain", [])

    sheet_lines = []
    for name, info in sheets.items():
        cat = info.get("category", "?")
        markers = info.get("paste_regions", [])
        formulas = info.get("formulas", [])
        headers = info.get("headers", [])

        sheet_lines.append(f"### {name} ({cat}, {info['rows']}行×{info['cols']}列)")
        if headers:
            for h in headers[:2]:
                vals = [v for v in h.get("values", []) if v][:15]
                sheet_lines.append(f"  表头: {' | '.join(vals)}")
        if markers:
            for m in markers:
                sheet_lines.append(f"  粘贴标记: 行{m['row']}列{m['col']} → \"{m['marker']}\"")
        if formulas:
            for f in formulas[:8]:
                sheet_lines.append(f"  公式: {f['cell']} → {f['type']}({', '.join(f['refs'])})")

        formula_cols = info.get("formula_columns", [])
        if formula_cols:
            sheet_lines.append(f"  ── 列级公式映射（{len(formula_cols)} 列含跨Sheet公式）──")
            for fc in formula_cols:
                src_cols = f" → 源列: {', '.join(fc['source_columns'])}" if fc.get("source_columns") else ""
                sheet_lines.append(
                    f"  {fc['column']}列 (行{fc['row_range']}, 共{fc['formula_count']}条{' + '.join(fc['formula_types'])}) "
                    f"→ 源Sheet: {', '.join(fc['source_sheets'])}{src_cols}"
                )
                for s in fc.get("samples", [])[:2]:
                    sheet_lines.append(f"    例 {s['cell']}: {s['raw']}")
            sheet_lines.append("  ── 列级映射结束 ──")
        sheet_lines.append("")

    chain_lines = []
    for c in chain:
        chain_lines.append(f"  {c['from']} → {c['to']} (via {', '.join(c['via'])})")

    prompt = f"""请根据下方 Excel 结构扫描结果，填写 pipeline.json 模板中的配置项，并生成理解报告。

面板主题：{panel_name}
目标 Excel：{excel_path}

## Excel 结构扫描结果

{chr(10).join(sheet_lines)}

## 公式链（Sheet 间引用关系）

{chr(10).join(chain_lines) if chain_lines else '(无)'}"""

    if datasource_headers:
        prompt += f"""

## 数据源样表文件（表头预览，用于与监控面板交叉印证）

{datasource_headers}

请将数据源文件与监控面板中的数据源 Sheet 做匹配：对比表头字段、文件名关键词。数据源文件代表「每日会收到什么数据」，监控面板的数据源 Sheet 代表「数据需要贴到哪里」。"""

    if verification_issues:
        issue_lines = []
        for iss in verification_issues:
            sev = {"error": "❌阻塞", "warning": "⚠️警告", "info": "ℹ️提示"}.get(iss.severity, iss.severity)
            sheet_tag = f"[{iss.sheet}] " if iss.sheet else ""
            issue_lines.append(f"- {sev} {sheet_tag}{iss.message}")
            if iss.detail:
                issue_lines.append(f"  详情: {iss.detail}")
        prompt += f"""

## 自动验证发现的问题（请在对话中逐条与用户确认）

{chr(10).join(issue_lines)}

请在你的第一轮回复中，主动就上述验证发现的问题询问用户。例如：
- Sheet X 被分类为数据源但缺少粘贴标记 → 问用户是否应该改为 monitor
- #REF! 公式断裂 → 建议用户在 Excel 中修复"""

    prompt += f"""

请用自然语言先总结你的分析发现，然后输出完整的 pipeline.json 和理解报告。

pipeline.json 请保存到 experiments/{Path(excel_path).stem}/pipeline.json
understanding_report.md 请保存到 experiments/{Path(excel_path).stem}/understanding_report.md

注意：pipeline.json 中的 source_dir 填 experiments/{Path(excel_path).stem}/incoming/，excel_path 指向 experiments/{Path(excel_path).stem}/{Path(excel_path).name}"""

    return prompt


# ── 文件夹扫描 ──

def find_training_folders() -> list:
    """扫描 training_incoming/ 下的子文件夹"""
    if not TRAINING_DIR.exists():
        TRAINING_DIR.mkdir(parents=True, exist_ok=True)
        print(f"  已创建 {TRAINING_DIR}")
        print(f"   请在此目录下为每个面板创建子文件夹：")
        print(f"     {TRAINING_DIR.name}/<面板名>/")
        print(f"       放入监控面板 Excel 和数据源 CSV/Excel 文件即可。")
        print(f"       文件夹名自动作为面板名。")
        return []

    folders = []
    for subdir in sorted(TRAINING_DIR.iterdir()):
        if not subdir.is_dir() or subdir.name.startswith("."):
            continue
        panel_name = subdir.name
        existing_exp = (PROJECT_ROOT / "experiments" / panel_name).exists()
        folders.append((subdir, panel_name, existing_exp))
    return folders


def pick_dashboard_xlsx(folder: Path) -> Path | None:
    """在面板文件夹中找监控面板 Excel（扫描所有 .xlsx，含子目录）"""
    xlsx_files = [f for f in folder.rglob("*.xlsx")
                  if not f.name.startswith("~$")]
    if not xlsx_files:
        print(f"  ⚠ {folder.name}/ 中没有找到 .xlsx 文件")
        print(f"    请将监控面板 Excel 放入 {folder.name}/ 文件夹中。")
        return None
    if len(xlsx_files) == 1:
        return xlsx_files[0]

    print(f"\n  发现 {len(xlsx_files)} 个 Excel 文件：")
    for i, f in enumerate(xlsx_files, 1):
        rel = f.relative_to(folder)
        print(f"    {i}. {rel} ({f.stat().st_size / 1024:.0f} KB)")
    print(f"    {len(xlsx_files) + 1}. 以上都不是（跳过）")
    while True:
        choice = input(f"  哪个是数据监控面板？[1-{len(xlsx_files) + 1}]: ").strip()
        if not choice:
            print(f"    请输入数字 1-{len(xlsx_files) + 1} 来选择")
            continue
        try:
            idx = int(choice)
            if 1 <= idx <= len(xlsx_files):
                return xlsx_files[idx - 1]
            elif idx == len(xlsx_files) + 1:
                return None
        except ValueError:
            pass
        print(f"    请输入数字 1-{len(xlsx_files) + 1}")


def find_data_sources(folder: Path, exclude: Path = None) -> list[Path]:
    """在面板文件夹中找数据源文件（扫描所有 .csv/.xlsx，含子目录）。exclude 为要排除的监控面板 xlsx。"""
    files = []
    for f in sorted(folder.rglob("*")):
        if f.name.startswith("~$") or f.name.startswith("."):
            continue
        if f.suffix.lower() in (".csv", ".xlsx", ".xls"):
            if exclude and f.resolve() == exclude.resolve():
                continue
            files.append(f)
    return files


def peek_data_source_headers(files: list[Path]) -> str:
    """快速扫描数据源文件的表头"""
    if not files:
        return ""
    lines = []
    for f in files:
        lines.append(f"\n### 数据源: {f.name}")
        try:
            if f.suffix.lower() == ".csv":
                content = f.read_text(encoding="utf-8", errors="replace")
                for i, row in enumerate(content.split("\n")[:3]):
                    if row.strip():
                        lines.append(f"  行{i+1}: {row.strip()[:200]}")
            elif f.suffix.lower() in (".xlsx", ".xls"):
                import openpyxl
                wb = openpyxl.load_workbook(str(f), data_only=True)
                for sn in wb.sheetnames[:3]:
                    ws = wb[sn]
                    lines.append(f"  Sheet: {sn}")
                    for ri, row in enumerate(ws.iter_rows(min_row=1, max_row=min(3, ws.max_row), values_only=True), 1):
                        vals = [str(v)[:80] for v in row if v is not None]
                        if vals:
                            lines.append(f"    行{ri}: {' | '.join(vals[:15])}")
                wb.close()
        except Exception as e:
            lines.append(f"  (读取失败: {e})")
    return "\n".join(lines)


# ── 核心交互流程 ──

def onboarding_flow(excel_path: str, panel_name: str = None, datasource_headers: str = ""):
    """入职培训主流程"""
    if panel_name is None:
        panel_name = Path(excel_path).stem

    # Phase 1: 扫描 Excel 结构
    print_phase("1/4", f"扫描 Excel 结构 — {panel_name}")
    print(f"  文件: {excel_path}")

    try:
        scan_result = scan_excel(excel_path)
    except Exception as e:
        print(f"\n  ❌ 扫描失败: {e}")
        return

    print(f"  {scan_result['sheet_count']} 个 Sheet，"
          f"{scan_result['summary']['total_paste_regions']} 处粘贴区域，"
          f"{len(scan_result['formula_chain'])} 条公式链")

    print_classification_table(scan_result)
    print_formula_chain(scan_result)
    print_hardcoded(scan_result)

    # ── Phase 1.5: 用户选择要监控的面板表 ──
    print_phase("1.5/4", "选择监控面板表")
    print("  请选择你需要日报监控的面板表（以结果为导向，只分析相关的数据源）")
    print()

    sheets = scan_result.get("sheets", {})
    chain = scan_result.get("formula_chain", [])

    # 筛选出可能的监控表：公式密度高 或 有公式引用其他Sheet
    candidates = []
    for name, info in sheets.items():
        fcols = info.get("formula_columns", [])
        total_formulas = sum(fc.get("formula_count", 0) for fc in fcols)
        total_cells = max(info.get("rows", 1) * info.get("cols", 1), 1)
        formula_density = total_formulas / total_cells
        # 统计引用其他Sheet的数量
        refs_out = len([c for c in chain if c["from"] == name])
        # 候选：公式密度>5% 或 有引用其他Sheet
        if formula_density > 0.05 or refs_out > 0:
            candidates.append((name, info["rows"], info["cols"], formula_density, refs_out))

    # 按公式密度降序排列
    candidates.sort(key=lambda x: x[3], reverse=True)

    if not candidates:
        print("  未发现监控表候选（所有Sheet均无公式引用），将全部作为数据源分析。")
        selected_monitors = []
    else:
        print(f"  发现 {len(candidates)} 个可能的监控面板表：")
        print(f"  {'':>3} {'Sheet 名称':<30} {'行数':<8} {'公式密度':<10} {'引用数':<8}")
        print(f"  {'':>3} {'-'*30} {'-'*8} {'-'*10} {'-'*8}")
        for i, (name, rows, cols, fd, refs) in enumerate(candidates, 1):
            print(f"  {i:>2}. {name:<30} {rows:>4}行   {fd:>6.1%}     {refs:>4}个")

        print(f"\n  输入要监控的面板表编号（多选用逗号分隔，如 1,3,5）")
        print(f"  输入 a 选择全部，输入回车跳过（AI 将分析所有Sheet）")

        choice = input("  > ").strip()
        if not choice:
            selected_monitors = []  # 不筛选，全部传给AI
        elif choice.lower() == "a":
            selected_monitors = [c[0] for c in candidates]
        else:
            try:
                indices = [int(x.strip()) for x in choice.split(",") if x.strip()]
                selected_monitors = [candidates[i-1][0] for i in indices if 1 <= i <= len(candidates)]
            except (ValueError, IndexError):
                print("  输入格式有误，将全部作为候选分析")
                selected_monitors = []

    if selected_monitors:
        # 追溯依赖：找到选中监控表引用的所有数据源Sheet
        source_sheets = set()
        for edge in chain:
            if edge["to"] in selected_monitors:
                source_sheets.add(edge["from"])
        # 也加入被其他选中的Sheet引用的
        for edge in chain:
            if edge["from"] in selected_monitors and edge["to"] not in selected_monitors:
                source_sheets.add(edge["to"])

        # 未被引用的数据源：如果它的公式密度很低，也纳入（独立数据源）
        for name, info in sheets.items():
            if name in selected_monitors or name in source_sheets:
                continue
            fcols = info.get("formula_columns", [])
            total_f = sum(fc.get("formula_count", 0) for fc in fcols)
            total_c = max(info.get("rows", 1) * info.get("cols", 1), 1)
            if total_f / total_c < 0.05 and info.get("rows", 0) > 1:
                source_sheets.add(name)

        ignored = [n for n in sheets if n not in selected_monitors and n not in source_sheets]
        if ignored:
            print(f"\n  ✓ 将分析 {len(selected_monitors)} 个监控表 + {len(source_sheets)} 个关联数据源")
            print(f"  ✗ 忽略 {len(ignored)} 个无关 Sheet: {', '.join(ignored[:5])}{'...' if len(ignored)>5 else ''}")

        # 过滤 scan_result：只保留选中的Sheet
        relevant = set(selected_monitors) | source_sheets
        scan_result["sheets"] = {k: v for k, v in sheets.items() if k in relevant}
        scan_result["formula_chain"] = [c for c in chain if c["from"] in relevant and c["to"] in relevant]
        scan_result["summary"]["monitor_sheets"] = [n for n in scan_result["summary"]["monitor_sheets"] if n in relevant]
        scan_result["summary"]["source_sheets"] = [n for n in scan_result["summary"]["source_sheets"] if n in relevant]
        scan_result["summary"]["summary_sheets"] = [n for n in scan_result["summary"]["summary_sheets"] if n in relevant]

    # ── 扫描验证（自动运行，不交互）──
    issues = verify_scan(scan_result)
    print_verification(issues)

    # Phase 2: AI 分析
    print_phase("2/4", "AI 分析中…")
    agent = UniversalAgent(system_prompt=ONBOARDING_PROMPT)
    initial_prompt = build_prompt(scan_result, panel_name, excel_path,
                                  datasource_headers, issues)

    print("  正在调用 AI 分析 Excel 结构…")
    try:
        response = agent.chat(initial_prompt)
    except Exception as e:
        print(f"\n  AI 调用失败: {e}")
        print("  API 密钥配置可能有问题。请在项目目录中找到 .env 文件，")
        print("  用记事本打开，检查 DASHSCOPE_API_KEY 是否填写正确。")
        print("  如果不知道如何操作，请联系技术支持。")
        return
    print(f"\n{response}")

    # Phase 3: 多轮交互
    print_phase("3/4", "交互审核")
    print("  与 AI 对话，完善管线配置。最多 10 轮对话。")
    print("  输入补充意见继续对话，输入'确认'保存文件，输入'退出'取消。")
    print("  直接按回车无效，请输入具体内容。")

    round_num = 0
    while round_num < 10:
        round_num += 1
        print(f"\n  ── 第 {round_num} 轮 ──")
        try:
            feedback = input("\n  你 > ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\n  对话已中断")
            break

        if feedback.lower() in ("ok", "确认", "done", "完成", "可以", "好", "行", "是的", "对", "需要", "应用", "执行", "保存", "没问题", "同意"):
            print("  配置已确认，正在保存…")
            break
        if feedback.lower() in ("exit", "quit", "退出", "取消"):
            print("  已取消，不保存")
            return
        if not feedback:
            print("  请输入意见或指令（输入'确认'保存，输入'退出'取消）")
            continue

        print("  AI 思考中…")
        try:
            response = agent.chat(feedback)
            print(f"\n{response}")
        except Exception as e:
            print(f"  ⚠ API 调用失败: {e}")
            if input("  重试？(y/n): ").strip().lower() != "y":
                break

    # Phase 4: 保存输出
    print_phase("4/4", "保存配置")

    # 面板名 = Excel 文件名（不含扩展名）= 目录名
    panel_name = Path(excel_path).stem
    exp_dir = PROJECT_ROOT / "experiments" / panel_name
    incoming_dir = exp_dir / "incoming"
    pj_path = exp_dir / "pipeline.json"
    rp_path = exp_dir / "understanding_report.md"

    # ── 如果 AI 还没保存文件，要求它现在保存 ──
    if not pj_path.exists() or not rp_path.exists():
        missing = []
        if not pj_path.exists():
            missing.append(pj_path.name)
        if not rp_path.exists():
            missing.append("understanding_report.md")
        print(f"  ⚠ AI 尚未保存: {', '.join(missing)}，正在要求 AI 保存…")

        try:
            agent.chat(
                f"请立刻用 write_file 保存以下文件（必须严格按标准格式！）：\n"
                f"  - pipeline.json → {pj_path}\n"
                f"    （必须包含 name, version(2), steps(3步), error_handling 五个顶层字段）\n"
                f"    （paste_regions/source_sheets 必须在 steps[].config 内，不能放顶层！）\n"
                f"  - understanding_report.md → {rp_path}\n"
                f"不要做其他分析，直接调用 write_file 保存。"
            )
        except Exception:
            pass

    # ── 验证 pipeline.json（必需）──
    if not pj_path.exists():
        print(f"  ❌ 未能生成 pipeline.json，请重新运行")
        return

    # ── 导入校验函数 ──
    from framework.config import validate_pipeline
    from main import PLUGIN_REGISTRY

    # 校验 pipeline.json 格式（最多重试 3 次）
    for retry in range(3):
        try:
            pipeline_json = json.loads(pj_path.read_text(encoding="utf-8"))
        except Exception:
            print(f"  ❌ pipeline.json 格式错误，请重新运行")
            return

        issues = validate_pipeline(pipeline_json, set(PLUGIN_REGISTRY.keys()))
        if not issues:
            break  # 校验通过

        print(f"\n  ⚠ pipeline.json 存在问题:")
        for msg in issues:
            print(f"    - {msg}")
        if retry < 2:
            print(f"  正在要求 AI 修正（第 {retry+1}/2 次）…")
            try:
                agent.chat(
                    f"你生成的 pipeline.json 不符合标准格式！\n"
                    f"问题：{'; '.join(issues)}\n"
                    f"必须包含：name, version(2), steps(3步：step1_paste/excel_paster, "
                    f"step2_refresh_read/excel_refresh_reader, step3_analyze_send/ai_analysis_sender), "
                    f"error_handling。paste_regions、source_sheets 必须在 steps[].config 内！\n"
                    f"请立刻用 write_file 覆盖 {pj_path}，使用正确的格式。"
                )
            except Exception:
                pass
        else:
            print(f"  ❌ AI 重试 {retry+1} 次后仍未通过校验，请手动检查 pipeline.json")
            return

    if exp_dir.exists():
        if not prompt_yes_no(f"目录 {exp_dir} 已存在，是否覆盖？", default=False):
            print("  已取消")
            return

    exp_dir.mkdir(parents=True, exist_ok=True)
    incoming_dir.mkdir(exist_ok=True)

    # 复制监控面板 Excel 到实验目录
    import shutil
    dest_excel = exp_dir / Path(excel_path).name
    if not dest_excel.exists():
        shutil.copy2(excel_path, dest_excel)
        print(f"  ✓ 监控面板 → {dest_excel}")

    # 修正 pipeline.json 中的路径
    try:
        pipeline_json = json.loads(pj_path.read_text(encoding="utf-8"))
    except Exception:
        print(f"  ❌ pipeline.json 格式错误，请重新运行")
        return

    pipeline_json["excel_path"] = str(dest_excel)
    pipeline_json["name"] = f"{panel_name}日报"
    for step in pipeline_json.get("steps", []):
        cfg = step.get("config", {})
        if "excel_path" in cfg:
            cfg["excel_path"] = str(dest_excel)
        if step.get("plugin") == "excel_paster":
            cfg["source_dir"] = str(incoming_dir)

    with open(pj_path, "w", encoding="utf-8") as f:
        json.dump(pipeline_json, f, ensure_ascii=False, indent=2)
    print(f"  ✓ pipeline.json → {pj_path}")

    report_md = ""
    if rp_path.exists():
        report_md = rp_path.read_text(encoding="utf-8")
        print(f"  ✓ understanding_report.md → {rp_path}")
    else:
        print(f"  ⚠ understanding_report.md 未生成（不影响运行）")

    # 完成摘要
    print_banner(f"入职培训完成 — {panel_name}")

    if report_md:
        lines = report_md.split("\n")[:20]
        print("\n".join(lines))
        if len(report_md.split("\n")) > 20:
            print(f"\n  ... (共 {len(report_md.split(chr(10)))} 行)")

    print(f"""
  已生成以下文件:
    experiments/{panel_name}/
      ├── pipeline.json          ← 管线配置
      ├── understanding_report.md ← AI 理解报告
      ├── {Path(excel_path).name} ← 监控面板副本
      └── incoming/              ← 日常数据源投放目录

  下一步:
    1. 将每天的 CSV 数据源文件放入 incoming/ 文件夹
    2. 双击「工作流启动.bat」运行日报（或执行 python main.py）
""")


# ── 文件夹模式入口 ──

def run_training_mode():
    print_banner("AI 入职培训 — 文件夹模式")
    print(f"  扫描目录: {TRAINING_DIR}")

    folders = find_training_folders()
    if not folders:
        return

    skipped = []
    for folder, panel_name, exists in folders:
        print(f"\n{'='*64}")
        print(f"  面板文件夹: {folder.name}")
        print(f"  实验目录: {'已存在' if exists else '新面板'}")

        if exists:
            if not prompt_yes_no("实验目录已存在，是否重新培训？", default=False):
                print("  跳过")
                skipped.append(panel_name)
                continue

        xlsx_path = pick_dashboard_xlsx(folder)
        if not xlsx_path:
            skipped.append(panel_name)
            continue
        print(f"  ✓ 监控面板: {xlsx_path.name}")

        datasource_files = find_data_sources(folder, exclude=xlsx_path)
        if not datasource_files:
            print(f"  ⚠ 缺少数据源文件，跳过 {panel_name}")
            skipped.append(panel_name)
            continue
        print(f"  ✓ 数据源: {len(datasource_files)} 个文件")
        for sf in datasource_files:
            print(f"      - {sf.name}")

        datasource_headers = peek_data_source_headers(datasource_files)

        print()
        if not prompt_yes_no(f"开始 {panel_name} 入职培训？", default=True):
            skipped.append(panel_name)
            continue

        onboarding_flow(str(xlsx_path), panel_name, datasource_headers=datasource_headers)


# ── CLI 模式入口 ──

def run_cli_mode():
    excel_path = Path(sys.argv[1]).resolve()
    if not excel_path.exists():
        print(f"❌ 文件不存在: {excel_path}")
        sys.exit(1)

    panel_name = None
    if "--name" in sys.argv:
        idx = sys.argv.index("--name")
        if idx + 1 < len(sys.argv):
            panel_name = sys.argv[idx + 1]

    onboarding_flow(str(excel_path), panel_name)


def main():
    if len(sys.argv) >= 2 and not sys.argv[1].startswith("--"):
        run_cli_mode()
    else:
        run_training_mode()


if __name__ == "__main__":
    main()
