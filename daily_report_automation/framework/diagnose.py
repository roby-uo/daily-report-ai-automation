"""
诊断修复智能体 — 定位日报管线故障根因并修复。

用法:
  python -m framework.diagnose <面板名>

流程:
  门禁检查 → 收集信息 → 智能诊断 → 修复确认 → 沙箱验证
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

_FRAMEWORK_DIR = Path(__file__).resolve().parent
PROJECT_ROOT = _FRAMEWORK_DIR.parent  # 上溯到 daily_report_automation/
sys.path.insert(0, str(PROJECT_ROOT))

from framework.config import load_dotenv
load_dotenv()

from framework.agent import UniversalAgent

# ── 诊断智能体系统提示 ──

from framework.prompts import assemble_prompt, DIAGNOSE_SCENE

DIAGNOSE_PROMPT = assemble_prompt(DIAGNOSE_SCENE)


# ── 门禁 ──

def check_gate(panel_dir: Path) -> tuple[Path | None, Path | None]:
    """检查必要文件是否存在。返回 (pipeline_path, understanding_path)。"""
    pj = panel_dir / "pipeline.json"
    ur = panel_dir / "understanding_report.md"

    missing = []
    if not pj.exists():
        missing.append("pipeline.json")
    if not ur.exists():
        missing.append("understanding_report.md")

    if missing:
        print(f"❌ 缺少必要文件: {', '.join(missing)}")
        print(f"   请先运行 python onboard.py 完成入职培训")
        return None, None

    return pj, ur


# ── 信息收集 ──

def collect_context(panel_dir: Path) -> str:
    """收集诊断所需的全部上下文信息"""
    parts = []

    # pipeline.json
    pj_path = panel_dir / "pipeline.json"
    if pj_path.exists():
        parts.append(f"## pipeline.json\n路径: {pj_path}\n内容见文件")
    else:
        parts.append("## pipeline.json\n⚠ 不存在")

    # understanding_report.md
    ur_path = panel_dir / "understanding_report.md"
    if ur_path.exists():
        content = ur_path.read_text(encoding="utf-8")
        parts.append(f"\n## understanding_report.md\n{content[:3000]}")
        if len(content) > 3000:
            parts.append("...(截断)")

    # 诊断包
    log_dir = panel_dir / "logs"
    if log_dir.exists():
        diag_files = sorted(log_dir.glob("diagnostic_package*.json"))
        if diag_files:
            latest = diag_files[-1]
            parts.append(f"\n## 诊断包\n{latest.read_text(encoding='utf-8')[:3000]}")

        # 最新 context
        ctx_files = sorted(log_dir.glob("*_context.json"))
        if ctx_files:
            latest_ctx = ctx_files[-1]
            parts.append(f"\n## 最新 context\n{latest_ctx.read_text(encoding='utf-8')[:3000]}")

    # incoming/ 文件列表
    incoming_dir = panel_dir / "incoming"
    if incoming_dir.exists():
        files = [f for f in incoming_dir.iterdir()
                 if not f.name.startswith("~$") and not f.name.startswith(".")]
        if files:
            parts.append(f"\n## incoming/ 文件列表 ({len(files)} 个)")
            for f in sorted(files)[:20]:
                parts.append(f"  - {f.name} ({f.stat().st_size / 1024:.0f} KB)")

    return "\n".join(parts)


# ── 主诊断流程 ──

def diagnose(panel_name: str):
    """诊断入口"""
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

    # 门禁
    pj_path, ur_path = check_gate(panel_dir)
    if not pj_path:
        return

    print("=" * 60)
    print(f"  诊断修复 — {panel_name}")
    print("=" * 60)

    # 收集上下文
    print("\n  正在收集诊断信息…")
    context_info = collect_context(panel_dir)
    print(f"  ✓ pipeline.json")
    if ur_path:
        print(f"  ✓ understanding_report.md")

    # 启动智能体
    print("\n  ── 智能诊断中 ──\n")

    agent = UniversalAgent(system_prompt=DIAGNOSE_PROMPT)

    initial_prompt = f"""请帮我诊断面板「{panel_name}」的日报管线问题。

## 面板信息
- 面板名: {panel_name}
- 目录: experiments/{panel_name}/
- pipeline.json: experiments/{panel_name}/pipeline.json
- understanding_report.md: experiments/{panel_name}/understanding_report.md
- 监控面板: experiments/{panel_name}/监控面板.xlsx
- incoming/: experiments/{panel_name}/incoming/

## 已收集的上下文

{context_info}

## 请开始诊断

按以下步骤进行：
1. 先读取 pipeline.json 和 understanding_report.md 了解当前配置
2. 如果有诊断包或 context 日志，分析失败点
3. 按 A/B/C 三条路径排查根因
4. 给出诊断报告和修复建议

先诊断，不要直接修改。确认根因后再问我是否修复。"""

    try:
        response = agent.chat(initial_prompt)
        print(f"\n{response}")
    except Exception as e:
        print(f"\n  诊断失败: {e}")
        print("  API 密钥配置可能有问题。")
        return

    # 修复对话循环
    print("\n  ── 修复确认 ──")
    print("  输入确认修复 / 补充信息 / exit 退出")

    while True:
        try:
            feedback = input("\n  你 > ").strip()
        except (EOFError, KeyboardInterrupt):
            print("\n  已退出")
            break

        if feedback.lower() in ("exit", "quit", "退出", "取消", "q"):
            print("  已退出")
            break
        if feedback.lower() in ("ok", "确认", "确认修复", "修复", "可以", "好", "行", "是的", "对", "需要", "应用", "执行", "y", "yes"):
            print("  即将修改配置文件，请确认…")
            confirm = input("  确认让 AI 修改 pipeline.json？(y/N): ").strip().lower()
            if confirm != "y":
                print("  已取消修改。")
                continue
            print("  AI 执行修复中…")
            try:
                response = agent.chat("用户已确认，请用 write_file 执行修复方案。修复完成后，提醒用户运行沙箱验证。")
                print(f"\n{response}")
                # 追加修复记录
                import json
                from datetime import datetime
                fix_record = {
                    "timestamp": datetime.now().isoformat(),
                    "panel": panel_name,
                    "scenario": "diagnose",
                }
                log_dir = panel_dir / "logs"
                log_dir.mkdir(exist_ok=True)
                with open(log_dir / "fixes.jsonl", "a", encoding="utf-8") as ff:
                    ff.write(json.dumps(fix_record, ensure_ascii=False) + "\n")
            except Exception as e:
                print(f"  [!] 修复执行失败: {e}")
            break
        if not feedback:
            print("  请输入指令")
            continue

        print("  AI 思考中…")
        try:
            response = agent.chat(feedback)
            print(f"\n{response}")
        except Exception as e:
            print(f"  ⚠ AI 调用失败: {e}")
            if input("  重试？(y/n): ").strip().lower() != "y":
                break


def main():
    if len(sys.argv) < 2:
        print("用法: python diagnose.py <面板名>")
        print("示例: python diagnose.py 电商运营")

        exp_root = PROJECT_ROOT / "experiments"
        if exp_root.exists():
            panels = [d.name for d in sorted(exp_root.iterdir())
                      if d.is_dir() and (d / "pipeline.json").exists()]
            if panels:
                print(f"\n可用面板:")
                for p in panels:
                    print(f"  - {p}")
            else:
                print("\n⚠ 没有已完成的面板，请先运行 python onboard.py")
        sys.exit(1)

    diagnose(sys.argv[1])


if __name__ == "__main__":
    main()
