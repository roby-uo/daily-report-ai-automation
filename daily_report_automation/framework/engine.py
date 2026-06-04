"""管线引擎 — 按序执行管线步骤，处理重试/跳过/暂停逻辑。"""

import json
import time
import traceback
from datetime import datetime
from pathlib import Path
from typing import Any, Dict, List, Optional

from .plugin_base import BasePlugin, StepResult
from .logger import setup_logger


class PipelineEngine:
    def __init__(
        self,
        pipeline: Dict[str, Any],
        plugins: Dict[str, BasePlugin],
        log_dir: Path,
        sandbox_mode: bool = True,
    ):
        self.pipeline = pipeline
        self.plugins = plugins
        self.log_dir = log_dir
        self.logger = setup_logger(log_dir)
        self.sandbox_mode = sandbox_mode
        self.context: Dict[str, Any] = {
            "sandbox_mode": sandbox_mode,
            "pipeline_name": pipeline.get("name", "unnamed"),
        }
        self.results: List[StepResult] = []
        self.error_policy = pipeline.get("error_handling", {})

    def run(self) -> List[StepResult]:
        """执行全部管线步骤"""
        steps = self.pipeline.get("steps", [])
        self.logger.info(f"管线启动: {self.pipeline.get('name')} ({len(steps)} 步)")

        for step in steps:
            result = self._execute_step(step)
            self.results.append(result)
            if result.status == "error":
                self._handle_error(result)

        self._summarize()
        self._export_context()
        return self.results

    def _execute_step(self, step: Dict[str, Any]) -> StepResult:
        step_id = step["id"]
        step_name = step.get("name", step_id)
        plugin_name = step.get("plugin", "")
        config = step.get("config", {})

        plugin = self.plugins.get(plugin_name)
        if plugin is None:
            self.logger.warning(f"步骤 [{step_id}] 无对应插件，跳过")
            return StepResult(step_id, step_name, "skipped")

        self.logger.info(f"执行: [{step_id}] {step_name} ({plugin_name})")

        t_start = time.time()
        max_retries = self.error_policy.get("retry", {}).get("max_retries", 3)
        interval = self.error_policy.get("retry", {}).get("interval_seconds", 120)

        for attempt in range(max_retries + 1):
            try:
                if self.sandbox_mode:
                    result = plugin.dry_run(self.context)
                else:
                    result = plugin.run(self.context)

                if result.status != "error":
                    result.duration_ms = (time.time() - t_start) * 1000
                    if result.data:
                        self.context[step_id] = result.data
                        self.context[plugin_name] = result.data
                    self.logger.info(f"  完成: [{step_id}] status={result.status} ({result.duration_ms:.0f}ms)")
                    return result

                # 记录错误详情
                self.logger.error(f"  步骤错误: [{step_id}] {result.error}")

                # 跳过列表中的步骤出错不重试，直接返回
                skip_list = self.error_policy.get("skip_and_alert", [])
                if step_id in skip_list or plugin_name in skip_list:
                    result.duration_ms = (time.time() - t_start) * 1000
                    result.meta["pipeline_step_id"] = step_id
                    self.logger.warning(f"  跳过(不重试): [{step_id}] {result.error}")
                    return result

                if attempt < max_retries:
                    self.logger.info(f"  重试 {attempt+1}/{max_retries}，等待 {interval}s")
                    time.sleep(interval)
                    continue

                # 重试耗尽，保留原始错误信息
                sr = StepResult(step_id, step_name, "error",
                                error=result.error or "retries exhausted")
                sr.duration_ms = (time.time() - t_start) * 1000
                return sr

            except Exception as e:
                tb = traceback.format_exc()
                self.logger.error(f"  异常: [{step_id}] {e}\n{tb}")
                if attempt < max_retries:
                    time.sleep(interval)
                    continue
                sr = StepResult(step_id, step_name, "error", error=str(e))
                sr.duration_ms = (time.time() - t_start) * 1000
                return sr

        sr = StepResult(step_id, step_name, "error", error="unexpected: retry loop exhausted")
        sr.duration_ms = (time.time() - t_start) * 1000
        return sr

    def _handle_error(self, result: StepResult) -> None:
        """根据错误处理策略决定是否继续"""
        pause_list = self.error_policy.get("pause_and_notify", [])
        step_id = result.step_id
        self.logger.error(f"步骤 [{step_id}] 执行失败: {result.error}")

        # 写入诊断包
        self._write_diagnostic_package(result)

        # 同时检查 step_id（来自管线）和 plugin_name（来自插件自身）
        if step_id in pause_list or result.meta.get("pipeline_step_id", "") in pause_list:
            self.logger.error(f"  暂停执行，需人工介入")
            raise RuntimeError(f"管线暂停: [{step_id}] 失败 — {result.error}")

    def _write_diagnostic_package(self, error_result: StepResult) -> None:
        """写入诊断包 JSON 供 Agent 诊断时读取"""
        diagnostic = {
            "timestamp": datetime.now().isoformat(),
            "pipeline": self.context.get("pipeline_name", ""),
            "sandbox_mode": self.sandbox_mode,
            "error_step": error_result.step_id,
            "step_results": [
                {
                    "step_id": r.step_id,
                    "step_name": r.step_name,
                    "status": r.status,
                    "duration_ms": round(r.duration_ms, 1),
                    "error": r.error,
                }
                for r in self.results
            ],
        }
        try:
            path = self.log_dir / "diagnostic_package.json"
            path.write_text(json.dumps(diagnostic, ensure_ascii=False, indent=2), encoding="utf-8")
            self.logger.info(f"诊断包已生成: {path}")
        except OSError as e:
            self.logger.warning(f"诊断包写入失败: {e}")

    def _summarize(self) -> None:
        ok = sum(1 for r in self.results if r.status == "ok")
        skipped = sum(1 for r in self.results if r.status == "skipped")
        errors = sum(1 for r in self.results if r.status == "error")
        self.logger.info(f"管线结束: {ok} 成功, {skipped} 跳过, {errors} 失败")

    def _export_context(self) -> None:
        """将管线上下文和结果导出为 JSON，便于调试。"""
        export = {
            "pipeline": self.context.get("pipeline_name", ""),
            "sandbox_mode": self.sandbox_mode,
            "steps": [],
        }
        for r in self.results:
            export["steps"].append({
                "step_id": r.step_id,
                "step_name": r.step_name,
                "status": r.status,
                "duration_ms": round(r.duration_ms, 1),
                "error": r.error,
            })

        # 导出步骤数据（只导出可序列化的）
        for key, val in self.context.items():
            if key in ("sandbox_mode", "pipeline_name"):
                continue
            try:
                json.dumps(val, default=str)
                export.setdefault("context", {})[key] = val
            except (TypeError, ValueError):
                export.setdefault("context", {})[key] = f"<不可序列化: {type(val).__name__}>"

        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        path = self.log_dir / f"{ts}_context.json"
        try:
            path.write_text(json.dumps(export, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
            self.logger.info(f"调试导出: {path}")
        except OSError as e:
            self.logger.warning(f"调试导出失败: {e}")
