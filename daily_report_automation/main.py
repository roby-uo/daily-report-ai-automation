"""
日报 AI 自动化 — 主入口
用法:
  python main.py                                     # 交互式：选择面板 → 沙箱预览 → 确认后正式运行
  python main.py <pipeline.json路径>                  # 指定面板，沙箱 → 确认 → 正式
  python main.py <pipeline.json路径> --live            # 跳过沙箱，直接正式运行（定时任务）

流程: 沙箱试跑（安全预览）→ 展示结果 → 用户确认 → 正式运行（发通知）
"""

import sys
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

from framework.engine import PipelineEngine
from framework.agent import UniversalAgent
from framework.config import load_pipeline, validate_pipeline
from framework.logger import setup_logger
from framework.sandbox import Sandbox

from plugins.excel_paster import ExcelPaster
from plugins.excel_refresh_reader import ExcelRefreshReader
from plugins.ai_analysis_sender import AIAnalysisSender

# ── 插件注册表（v2：3 插件）──

PLUGIN_REGISTRY = {
    "excel_paster": ExcelPaster,
    "excel_refresh_reader": ExcelRefreshReader,
    "ai_analysis_sender": AIAnalysisSender,
}


# ── 交互式选择 ──

def _scan_experiments() -> list:
    """扫描 experiments/ 下所有包含 pipeline.json 的目录，每目录 = 一个面板"""
    exp_root = PROJECT_ROOT / "experiments"
    if not exp_root.exists():
        return []
    results = []
    for subdir in sorted(exp_root.iterdir()):
        if not subdir.is_dir() or subdir.name.startswith("."):
            continue
        pj = subdir / "pipeline.json"
        if pj.exists():
            results.append((subdir.name, str(pj)))
    return results


def _pick_experiment() -> str:
    """交互式选择面板，返回 pipeline.json 路径"""
    experiments = _scan_experiments()

    if not experiments:
        print("=" * 56)
        print("  欢迎使用日报 AI 自动化系统！")
        print()
        print("  还没有任何已配置的面板。请按以下步骤开始：")
        print()
        print("  第一步：准备文件")
        print("    在 training_incoming/ 下创建面板文件夹，放入：")
        print("      - 监控面板 Excel 文件")
        print("      - 数据源样表文件（CSV）")
        print()
        print("  第二步：入职培训")
        print("    双击「AI入职培训.bat」启动培训流程")
        print()
        print("  第三步：日常运行")
        print("    培训完成后，每天将数据文件放入对应面板的 incoming/ 目录")
        print("    双击「工作流启动.bat」即可运行")
        print("=" * 56)
        sys.exit(1)

    print("\n" + "=" * 50)
    print("  日报 AI 自动化")
    print("=" * 50)

    if len(experiments) == 1:
        name, path = experiments[0]
        print(f"\n  面板: {name}")
        return path

    print(f"\n  发现 {len(experiments)} 个面板：")
    for i, (name, _) in enumerate(experiments, 1):
        print(f"    {i}. {name}")
    while True:
        try:
            choice = input(f"\n  请选择 (1-{len(experiments)}): ").strip()
            if not choice:
                continue
            idx = int(choice)
            if 1 <= idx <= len(experiments):
                return experiments[idx - 1][1]
        except ValueError:
            pass
        print(f"  请输入 1-{len(experiments)}")


# ── 管线执行 ──

def _build_plugins(pipeline: dict) -> dict:
    """从管线配置实例化插件"""
    plugins = {}
    for step in pipeline.get("steps", []):
        plugin_name = step.get("plugin", "")
        if plugin_name not in PLUGIN_REGISTRY:
            continue
        if plugin_name not in plugins:
            plugins[plugin_name] = PLUGIN_REGISTRY[plugin_name](step.get("config", {}))
    return plugins


def _setup_sandbox(pipeline: dict, pipeline_dir: Path) -> Sandbox | None:
    """创建沙箱，将各步骤 config 中的 excel_path 指向临时副本"""
    excel_path = pipeline.get("excel_path", "")
    if not excel_path:
        return None
    sandbox = Sandbox(
        original_excel=Path(excel_path),
        work_dir=pipeline_dir / "sandbox_work",
    )
    sandbox_copy = sandbox.setup()
    for step in pipeline.get("steps", []):
        cfg = step.get("config", {})
        if "excel_path" in cfg:
            cfg["excel_path"] = str(sandbox_copy)
    return sandbox


def run_pipeline(pipeline_path: str, sandbox_mode: bool) -> list:
    """执行管线，返回 StepResult 列表"""
    pipeline = load_pipeline(pipeline_path)
    pipeline_dir = Path(pipeline_path).parent

    # 门禁检查
    if not Path(pipeline.get("excel_path", "")).exists():
        print(f"\n  ❌ 监控面板不存在: {pipeline.get('excel_path', '')}")
        return []

    # 校验管线完整性
    issues = validate_pipeline(pipeline, set(PLUGIN_REGISTRY.keys()))
    if issues:
        print("\n  ⚠ 管线配置存在问题:")
        for msg in issues:
            print(f"    - {msg}")
        if sandbox_mode:
            answer = input("\n  是否继续？(y/N): ").strip().lower()
            if answer != "y":
                print("  已取消")
                return []
        else:
            print("  正式模式已取消，请先修复配置后重试")
            return []

    log_dir = pipeline_dir / "logs"
    logger = setup_logger(log_dir)
    mode_label = "沙箱" if sandbox_mode else "正式"
    logger.info(f"启动: {pipeline['name']} ({mode_label})")

    plugins = _build_plugins(pipeline)

    sandbox = None
    if sandbox_mode:
        sandbox = _setup_sandbox(pipeline, pipeline_dir)
        if sandbox:
            logger.info(f"沙箱副本: {sandbox.sandbox_excel}")

    engine = PipelineEngine(
        pipeline=pipeline,
        plugins=plugins,
        log_dir=log_dir,
        sandbox_mode=sandbox_mode,
    )

    try:
        results = engine.run()
    finally:
        if sandbox:
            sandbox.cleanup()

    if sandbox:
        print("\n" + sandbox.report())

    return results


# ── 交互模式：沙箱 → 确认 → 正式 ──

def _print_summary(results: list, pipeline_dir: Path):
    """展示沙箱运行摘要 — 三维度：粘贴结果 + AI 分析 + 飞书预览"""
    ok = sum(1 for r in results if r.status == "ok")
    skipped = sum(1 for r in results if r.status == "skipped")
    errors = sum(1 for r in results if r.status == "error")

    print(f"\n  运行结果: {ok} 成功, {skipped} 跳过, {errors} 失败")

    # 维度一：粘贴结果（每个 Sheet 匹配情况 + 未匹配文件）
    for r in results:
        if r.step_id == "step1_paste" and r.data:
            matched = r.data.get("matched_files", {})
            if matched:
                print(f"\n  ── 粘贴结果 ──")
                total = 0
                for sheet, files in matched.items():
                    print(f"    {sheet} ← {len(files)} 个文件: {', '.join(Path(f).name for f in files)}")
                    total += len(files)
                print(f"  共匹配 {len(matched)} 个 Sheet，{total} 个文件")
            unmatched = r.data.get("unmatched", [])
            if unmatched:
                print(f"\n  [!] 未匹配文件 ({len(unmatched)} 个):")
                for f in unmatched:
                    print(f"      - {Path(f).name}")

    # 错误展示
    if errors:
        print(f"\n  [!] 以下步骤出现问题:")
        for r in results:
            if r.status == "error":
                print(f"    - [{r.step_id}] {r.step_name}: {r.error}")
        print(f"\n  详细日志: {pipeline_dir / 'logs'}")

    # 维度二：AI 分析摘要
    for r in results:
        if r.step_id == "step3_analyze_send" and r.data:
            analysis = r.data.get("analysis", "")
            if analysis:
                print(f"\n  ── AI 分析摘要 ──")
                for line in analysis.split("\n"):
                    print(f"    {line}")

    # 维度三：飞书消息预览（简版）
    for r in results:
        if r.step_id == "step3_analyze_send":
            if r.status == "ok":
                title = "日报"
                for r2 in results:
                    if r2.step_id == "step1_paste" and r2.data:
                        matched = r2.data.get("matched_files", {})
                        if matched:
                            title = f"日报 ({len(matched)} 个数据源)"
                print(f"\n  ── 飞书消息 ──")
                print(f"  标题: {title}")
                print(f"  状态: {'[沙箱] 未发送' if r.meta.get('sandbox', True) else '已发送'}")

    print(f"\n  输入 open 打开沙箱副本 Excel 查看 / y 确认正式运行 / n 取消")


def _build_diagnostic_info(results: list) -> str:
    """从沙箱结果中提取关键信息供诊断智能体分析"""
    parts = []

    # 步骤状态
    for r in results:
        parts.append(f"{r.step_id}: {r.status}" + (f" — {r.error}" if r.error else ""))

    # 文件匹配结果
    for r in results:
        if r.step_id == "step1_paste" and r.data:
            matched = r.data.get("matched_files", {})
            unmatched = r.data.get("unmatched", [])
            if matched:
                parts.append("\n匹配结果:")
                for sheet, files in matched.items():
                    parts.append(f"  {sheet} ← {len(files)} 个文件")
            if unmatched:
                parts.append(f"未匹配: {len(unmatched)} 个文件")

    # 数据样本（每个 Sheet 前 3 行）
    for r in results:
        if r.step_id == "step2_refresh_read" and r.data:
            parts.append("\n数据样本:")
            for sheet_name, info in r.data.items():
                rows = info.get("data", [])
                parts.append(f"\n[{sheet_name}] ({len(rows)} 行)")
                for row in rows[:3]:
                    vals = [str(v)[:30] if v is not None else "-" for v in row[:8]]
                    parts.append(f"  {' | '.join(vals)}")

    return "\n".join(parts)


def _interactive_flow(pipeline_path: str):
    """沙箱试跑 → 确认 → 正式运行"""
    pipeline_dir = Path(pipeline_path).parent

    print("\n  ── 沙箱预览 ──")
    print("  正在安全试跑（操作临时副本，不发通知）…\n")

    results = run_pipeline(pipeline_path, sandbox_mode=True)
    if not results:
        return

    _print_summary(results, pipeline_dir)

    # ── 自动诊断 ──
    print("\n  ── 自动诊断中 ──")
    try:
        agent = UniversalAgent()
        diag_info = _build_diagnostic_info(results)
        diag_response = agent.chat(
            f"管线沙箱刚运行完，请检查以下结果，快速判断有无问题：\n\n{diag_info}\n\n"
            "请用 3-5 句话简要报告：① 数据粘贴是否正确 ② 数据有无明显异常 ③ 是否需要人工干预。"
        )
        print(f"\n{diag_response}")
    except Exception:
        print("  (诊断跳过)")

    errors = sum(1 for r in results if r.status == "error")
    has_unmatched = False
    for r in results:
        if r.step_id == "step1_paste" and r.data:
            unmatched = r.data.get("unmatched", [])
            if unmatched:
                has_unmatched = True
                break

    # ── 需要干预时给用户选择 ──
    needs_intervention = errors or has_unmatched
    if needs_intervention:
        print(f"\n  发现问题：{f'{errors} 个错误' if errors else ''}{' + ' if errors and has_unmatched else ''}{f'未匹配文件' if has_unmatched else ''}")
        answer = input("\n  要现在诊断修复吗？(y = Agent 诊断 / 回车跳过): ").strip().lower()

        if answer == "y":
            from framework.diagnose import DIAGNOSE_PROMPT
            diag_agent = UniversalAgent(system_prompt=DIAGNOSE_PROMPT)
            print("\n  ── Agent 诊断中 ──\n")

            # 收集诊断上下文
            log_dir = pipeline_dir / "logs"
            context_parts = []
            # 诊断包
            diag_file = log_dir / "diagnostic_package.json"
            if diag_file.exists():
                context_parts.append(f"诊断包:\n{diag_file.read_text(encoding='utf-8')[:3000]}")
            # context 导出
            ctx_files = sorted(log_dir.glob("*_context.json"))
            if ctx_files:
                context_parts.append(f"最新 context:\n{ctx_files[-1].read_text(encoding='utf-8')[:3000]}")

            try:
                diag_response = diag_agent.chat(
                    f"管线沙箱运行出现问题，请诊断面板 {pipeline_dir.parent.name}。\n"
                    f"pipeline.json 路径: {pipeline_path}\n\n"
                    f"{chr(10).join(context_parts)}"
                )
                print(f"\n{diag_response}")
            except Exception as e:
                print(f"  诊断失败: {e}")
                return

            # 修复对话
            print("\n  输入确认修复 / 补充信息 / 回车跳过")
            while True:
                try:
                    fb = input("\n  你 > ").strip()
                except (EOFError, KeyboardInterrupt):
                    break
                if fb.lower() in ("ok", "确认", "确认修复", "修复"):
                    confirm = input("  确认让 Agent 修改 pipeline.json？(y/N): ").strip().lower()
                    if confirm != "y":
                        continue
                    try:
                        resp = diag_agent.chat(
                            "用户已确认。请用 write_file 执行修复方案。"
                            "修复完成后提醒用户：输入 y 重新沙箱验证。"
                        )
                        print(f"\n{resp}")
                    except Exception as e:
                        print(f"  修复失败: {e}")
                    break
                if fb.lower() in ("exit", "quit", "退出", "取消", "q"):
                    break
                if not fb:
                    break
                try:
                    resp = diag_agent.chat(fb)
                    print(f"\n{resp}")
                except Exception as e:
                    print(f"  错误: {e}")
                    break

            # 修复后重新沙箱
            print("\n  重新沙箱验证…")
            results = run_pipeline(pipeline_path, sandbox_mode=True)
            if results:
                _print_summary(results, pipeline_dir)
            return  # 修完后回到选择

    print(f"\n  ── 确认正式运行 ──")
    print(f"  将操作真实文件并通过飞书发送通知。")
    answer = input("  确认正式运行？(y/N): ").strip().lower()
    if answer != "y":
        desc = input("  有什么需要调整的？描述后 Agent 帮你改，或回车跳过: ").strip()
        if desc:
            from framework.diagnose import DIAGNOSE_PROMPT
            adj_agent = UniversalAgent(system_prompt=DIAGNOSE_PROMPT)
            try:
                resp = adj_agent.chat(
                    f"用户对沙箱结果不满意：{desc}\n"
                    f"请根据描述修改 pipeline.json 配置。pipeline 路径: {pipeline_path}"
                )
                print(f"\n{resp}")
            except Exception:
                pass
        print("  已取消")
        return

    print("\n  正在正式运行…\n")
    results = run_pipeline(pipeline_path, sandbox_mode=False)

    ok = sum(1 for r in results if r.status == "ok")
    errors = sum(1 for r in results if r.status == "error")
    print(f"\n  正式结果: {ok} 成功, {errors} 失败")

    if errors:
        sys.exit(1)


# ── 主入口 ──

def main():
    if len(sys.argv) >= 2 and not sys.argv[1].startswith("--"):
        pipeline_path = sys.argv[1]
        live_mode = "--live" in sys.argv

        if live_mode:
            results = run_pipeline(pipeline_path, sandbox_mode=False)
            errors = sum(1 for r in results if r.status == "error")
            sys.exit(1 if errors else 0)
        else:
            _interactive_flow(pipeline_path)
    else:
        pipeline_path = _pick_experiment()
        _interactive_flow(pipeline_path)


if __name__ == "__main__":
    main()
