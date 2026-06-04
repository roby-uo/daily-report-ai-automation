"""
Chat BI — 自然语言查询面板数据。

用法:
  python chat.py <面板名>

Agent 回答关于面板 Excel 和 incoming/ 数据源的任何问题。
只读，不修改任何文件。
"""

import sys
import json
from pathlib import Path

if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
    except Exception:
        pass

PROJECT_ROOT = Path(__file__).resolve().parent
sys.path.insert(0, str(PROJECT_ROOT))

from framework.config import load_dotenv
load_dotenv()

from framework.agent import UniversalAgent
from framework.scan_excel import scan_excel

# ── Chat BI Agent 系统提示词 ──

from framework.prompts import assemble_prompt, CHAT_BI_SCENE

CHAT_BI_PROMPT = assemble_prompt(CHAT_BI_SCENE)


# ── 门禁 ──

def check_gate(panel_dir: Path) -> bool:
    """检查必需文件"""
    missing = []
    if not (panel_dir / "pipeline.json").exists():
        missing.append("pipeline.json")
    if not (panel_dir / "understanding_report.md").exists():
        missing.append("understanding_report.md")
    if missing:
        print(f"❌ 面板未完成入职培训，缺少: {', '.join(missing)}")
        print(f"   请先运行 python onboard.py 完成入职培训")
        return False
    return True


# ── 上下文注入 ──

def collect_context(panel_dir: Path, panel_name: str) -> str:
    """收集面板上下文注入到 system prompt"""
    parts = []

    # understanding_report.md 摘要
    ur_path = panel_dir / "understanding_report.md"
    if ur_path.exists():
        content = ur_path.read_text(encoding="utf-8")
        parts.append(f"## 面板知识（来自 understanding_report.md）\n{content[:2000]}")
        if len(content) > 2000:
            parts.append("...(截断)")

    # pipeline.json 数据源映射
    pj_path = panel_dir / "pipeline.json"
    if pj_path.exists():
        try:
            pj = json.loads(pj_path.read_text(encoding="utf-8"))
            for step in pj.get("steps", []):
                if step.get("plugin") == "excel_paster":
                    cfg = step.get("config", {})
                    sources = cfg.get("source_sheets", [])
                    patterns = cfg.get("patterns", {})
                    if sources:
                        parts.append(f"\n## 数据源 → Sheet 映射")
                        for s in sources:
                            rule = patterns.get(s, {})
                            match = rule.get("match", []) if isinstance(rule, dict) else rule
                            parts.append(f"  - {s}: 匹配文件 {match}")
                    break
        except Exception:
            pass

    # incoming/ 文件列表
    incoming_dir = panel_dir / "incoming"
    if incoming_dir.exists():
        files = [f for f in incoming_dir.iterdir()
                 if not f.name.startswith("~$") and not f.name.startswith(".")]
        if files:
            parts.append(f"\n## incoming/ 当前文件 ({len(files)} 个)")
            for f in sorted(files)[:20]:
                parts.append(f"  - {f.name}")

    # 监控面板 Excel 结构概览
    excel_files = list(panel_dir.glob("*.xlsx"))
    if excel_files:
        excel_path = excel_files[0]
        try:
            scan = scan_excel(str(excel_path))
            parts.append(f"\n## 监控面板结构")
            parts.append(f"  Sheet 数: {scan['sheet_count']}")
            for name, info in scan.get("sheets", {}).items():
                parts.append(f"  - {name} ({info['category']}, {info['rows']}行×{info['cols']}列)")
        except Exception:
            parts.append(f"\n## 监控面板\n  {excel_path.name}（结构扫描失败）")

    parts.append(f"\n## 面板信息\n- 面板名: {panel_name}\n- 数据文件: experiments/{panel_name}/ 下的 .xlsx 文件\n- 数据源目录: experiments/{panel_name}/incoming/")
    parts.append(f"\n调用 read_excel / read_file / scan_excel 时，请使用 panel=\"{panel_name}\" 参数，不要传完整路径。例如: read_excel(panel=\"{panel_name}\", sheet_name=\"运营总览By店\")")

    return "\n".join(parts)


# ── 主流程 ──

def chat(panel_name: str):
    """Chat BI 入口"""
    panel_dir = PROJECT_ROOT / "experiments" / panel_name

    if not panel_dir.exists():
        print(f"❌ 面板目录不存在: {panel_dir}")
        print(f"   可用面板:")
        exp_root = PROJECT_ROOT / "experiments"
        if exp_root.exists():
            for d in sorted(exp_root.iterdir()):
                if d.is_dir() and (d / "pipeline.json").exists():
                    print(f"     - {d.name}")
        return

    if not check_gate(panel_dir):
        return

    print("=" * 56)
    print(f"  数据分析师已就绪 — {panel_name}")
    print(f"  数据源: experiments/{panel_name}/监控面板.xlsx")
    for f in sorted((panel_dir / "incoming").glob("*")):
        if not f.name.startswith("~$") and not f.name.startswith("."):
            print(f"    - {f.name}")
            break
    print()
    print("  输入问题开始，输入 exit 退出。")
    print("=" * 56)

    # 收集上下文
    context = collect_context(panel_dir, panel_name)

    # 启动 Agent
    agent = UniversalAgent(system_prompt=CHAT_BI_PROMPT)
    initial_prompt = f"""## 当前面板上下文

{context}

请确认你已理解了面板结构。用一句话告诉用户你准备好了。"""

    try:
        response = agent.chat(initial_prompt)
        print(f"\n{response}")
    except Exception as e:
        print(f"\n  AI 启动失败: {e}")
        return

    # 对话循环
    while True:
        try:
            user_input = input("\n  你 > ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\n  已退出")
            break

        if user_input.lower() in ("exit", "quit", "退出", "取消", "q"):
            print("  已退出")
            break
        if not user_input:
            continue

        try:
            response = agent.chat(user_input)
            print(f"\n{response}")
        except Exception as e:
            print(f"  错误: {e}")
            if input("  重试？(y/n): ").strip().lower() != "y":
                break


def _scan_panels() -> list:
    """扫描所有已完成入职培训的面板"""
    exp_root = PROJECT_ROOT / "experiments"
    if not exp_root.exists():
        return []
    return [d.name for d in sorted(exp_root.iterdir())
            if d.is_dir() and (d / "pipeline.json").exists()]


def main():
    panels = _scan_panels()

    if not panels:
        print("没有已完成的面板。请先运行 python onboard.py 完成入职培训。")
        sys.exit(1)

    if len(sys.argv) >= 2:
        panel_name = sys.argv[1]
    elif len(panels) == 1:
        panel_name = panels[0]
    else:
        print("\n" + "=" * 40)
        print("  Chat BI — 选择面板")
        print("=" * 40)
        for i, p in enumerate(panels, 1):
            print(f"  {i}. {p}")
        while True:
            try:
                choice = input(f"\n  请选择 (1-{len(panels)}): ").strip()
                if not choice:
                    continue
                idx = int(choice)
                if 1 <= idx <= len(panels):
                    panel_name = panels[idx - 1]
                    break
            except ValueError:
                pass
            print(f"  请输入 1-{len(panels)}")

    chat(panel_name)


if __name__ == "__main__":
    main()
