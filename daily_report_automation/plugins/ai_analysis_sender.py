"""AI 分析 + 飞书发送 — 调用 LLM 生成日报分析并通过飞书 Webhook 发送。不做环比对比。"""

import json
import os
import time
import hmac
import hashlib
import base64
import urllib.request
from typing import Any, Dict

from framework.plugin_base import BasePlugin, StepResult
from framework.llm_client import call_llm


class AIAnalysisSender(BasePlugin):
    plugin_name = "ai_analysis_sender"

    def run(self, context: Dict[str, Any]) -> StepResult:
        reader_data = context.get("step2_refresh_read") or context.get("excel_refresh_reader", {})
        if not reader_data:
            return StepResult(self.plugin_name, "AI 分析并发送", "skipped", error="无监控数据")

        model = self.config.get("model", "deepseek-v3")
        focus_metrics = self.config.get("focus_metrics", [])
        metrics_desc = ", ".join(focus_metrics) if focus_metrics else "关键指标"

        data_text = self._format_data(reader_data)

        system_prompt = self.config.get("system_prompt",
            "你是一个销售运营数据分析师。请根据提供的日报数据，生成简洁的日报分析摘要。"
        )

        user_prompt = f"""以下是最新的销售运营日报数据：

{data_text}

请按以下格式输出分析摘要（用 Markdown）：

### 📊 今日重点
- 选择 2-3 个最重要的指标，说明当前值和表现

### ⚠️ 异常提醒
- 如果有指标异常（为 0、偏离正常范围），单独列出。没有异常就说"无异常"

### 💡 明日建议
- 给 1-2 条可执行的运营建议

关注的核心指标：{metrics_desc}
"""

        try:
            response = call_llm(
                messages=[
                    {"role": "system", "content": system_prompt},
                    {"role": "user", "content": user_prompt},
                ],
                model=model,
                temperature=0.3,
                max_tokens=1500,
            )
            analysis = response["content"]
        except Exception as e:
            return StepResult(self.plugin_name, "AI 分析并发送", "error", error=f"AI 调用失败: {e}")

        try:
            title = self.config.get("title", "日报")
            webhook_url = self._get_webhook_url()
            card = self._build_card(title, analysis)
            self._send_card(webhook_url, card)
        except Exception as e:
            return StepResult(self.plugin_name, "AI 分析并发送", "error", error=f"飞书发送失败: {e}")

        return StepResult(
            self.plugin_name, "AI 分析并发送",
            "ok",
            data={"analysis": analysis, "sent": True},
            meta={"model": response.get("model", model)},
        )

    def dry_run(self, context: Dict[str, Any]) -> StepResult:
        """沙箱模式：不调 LLM，不发飞书"""
        preview = f"""
{'='*60}
[沙箱] AI 分析摘要预览（未调用 LLM，未发送飞书）
{'='*60}
标题: {self.config.get('title', '日报')}
{'='*60}
"""
        print(preview)
        return StepResult(
            self.plugin_name, "AI 分析并发送（沙箱）",
            "ok",
            data={"analysis": "[沙箱模式] AI 分析摘要预览 — 正式运行将调用 LLM 生成完整分析并发送飞书"},
        )

    def _format_data(self, data: Dict) -> str:
        lines = []
        for sheet_name, info in data.items():
            lines.append(f"## {sheet_name}")
            rows = info.get("data", [])
            if not rows:
                lines.append("(无数据)")
                continue
            for row in rows[:25]:
                line = " | ".join(str(v) if v is not None else "" for v in row)
                if line.strip(" |"):
                    lines.append(line)
            lines.append("")
        return "\n".join(lines)

    def _get_webhook_url(self) -> str:
        url_env = self.config.get("webhook_url_env", "FEISHU_WEBHOOK_URL")
        url = os.environ.get(url_env, "")
        if not url:
            raise RuntimeError(f"未设置环境变量 {url_env}")
        secret_env = self.config.get("signing_secret_env", "")
        if secret_env:
            secret = os.environ.get(secret_env, "")
            if secret:
                timestamp = str(int(time.time()))
                sign = self._sign(secret, timestamp)
                url = f"{url}&timestamp={timestamp}&sign={sign}"
        return url

    def _sign(self, secret: str, timestamp: str) -> str:
        string_to_sign = f"{timestamp}\n{secret}"
        hmac_code = hmac.new(
            secret.encode("utf-8"),
            string_to_sign.encode("utf-8"),
            digestmod=hashlib.sha256,
        ).digest()
        return base64.b64encode(hmac_code).decode("utf-8")

    def _build_card(self, title: str, analysis: str) -> dict:
        footer_text = "AI 自动生成 · 如有疑问请联系运营"
        elements = [
            {"tag": "markdown", "content": analysis},
            {"tag": "hr"},
            {"tag": "note", "elements": [{"tag": "plain_text", "content": footer_text}]},
        ]
        return {
            "msg_type": "interactive",
            "card": {
                "header": {
                    "title": {"tag": "plain_text", "content": title},
                    "template": "blue",
                },
                "elements": elements,
            },
        }

    def _send_card(self, url: str, card: dict) -> None:
        body = json.dumps(card, ensure_ascii=False).encode("utf-8")
        req = urllib.request.Request(
            url, data=body,
            headers={"Content-Type": "application/json; charset=utf-8"},
        )
        with urllib.request.urlopen(req, timeout=30) as resp:
            result = json.loads(resp.read().decode("utf-8"))
            code = result.get("code", -1)
            if code != 0:
                raise RuntimeError(f"飞书 API 错误: {result}")
