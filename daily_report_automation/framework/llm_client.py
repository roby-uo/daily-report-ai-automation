"""统一 LLM 客户端 — 所有 LLM 调用的唯一入口。"""

import json
import os
import urllib.request
from typing import List, Dict, Any

# 提供商配置
PROVIDERS = {
    "deepseek": {
        "endpoint": "https://api.deepseek.com/v1/chat/completions",
        "api_key_env": "DEEPSEEK_API_KEY",
        "default_model": "deepseek-chat",
    },
    "dashscope": {
        "endpoint": "https://dashscope.aliyuncs.com/compatible-mode/v1/chat/completions",
        "api_key_env": "DASHSCOPE_API_KEY",
        "default_model": "deepseek-v3",
    },
}


def detect_provider():
    """检测可用的 LLM 提供商：DeepSeek 直连 > 百炼兼容端点"""
    for name, cfg in PROVIDERS.items():
        if os.environ.get(cfg["api_key_env"], ""):
            return name, cfg
    raise RuntimeError("未设置 DEEPSEEK_API_KEY 或 DASHSCOPE_API_KEY")


def call_llm(
    messages: List[Dict[str, str]],
    model: str = None,
    temperature: float = 0.1,
    max_tokens: int = 4000,
    tools: List[Dict] = None,
) -> Dict[str, Any]:
    """
    调用 LLM API（OpenAI 兼容端点）。

    参数:
        messages: [{"role": "system"|"user"|"assistant"|"tool", "content": "..."}]
        model: 模型名（None = 自动选择）
        temperature: 温度
        max_tokens: 最大 token 数
        tools: OpenAI 格式的工具定义列表（可选）

    返回:
        {
            "content": str | None,       # 文本回复
            "tool_calls": list | None,   # 工具调用 [{id, name, arguments: {}}]
            "model": str,
            "usage": dict,
        }
    """
    provider_name, cfg = detect_provider()
    endpoint = cfg["endpoint"]
    model = model or cfg["default_model"]

    body = {
        "model": model,
        "messages": messages,
        "max_tokens": max_tokens,
        "temperature": temperature,
    }
    if tools:
        body["tools"] = tools
        body["tool_choice"] = "auto"

    raw = json.dumps(body).encode("utf-8")
    req = urllib.request.Request(
        endpoint, data=raw,
        headers={
            "Authorization": f"Bearer {os.environ[cfg['api_key_env']]}",
            "Content-Type": "application/json",
        },
    )

    with urllib.request.urlopen(req, timeout=180) as resp:
        result = json.loads(resp.read().decode("utf-8"))

    choice = result.get("choices", [{}])[0]
    message = choice.get("message", {})

    return {
        "content": message.get("content"),
        "tool_calls": message.get("tool_calls"),
        "model": result.get("model", model),
        "usage": result.get("usage", {}),
    }
