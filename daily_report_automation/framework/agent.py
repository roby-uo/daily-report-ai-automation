"""UniversalAgent — 项目通用智能体（ReAct 工具调用循环）。"""

import json
from typing import List, Dict, Any, Callable

from framework.llm_client import call_llm
from framework.tools import TOOL_DEFINITIONS, execute_tool

# 工具调用最大轮次（防止死循环）
MAX_TOOL_ROUNDS = 10

# 默认系统提示词
DEFAULT_SYSTEM_PROMPT = """你是一个日报自动化项目智能助手。你可以通过工具调用来完成以下操作：

- **read_file**: 读取项目中的任何文件（代码、配置、日志等）
- **write_file**: 写入或修改文件（配置文件、报告等）
- **read_excel**: 读取 Excel 文件的结构或数据
- **run_sandbox**: 沙箱模式执行管线以验证修复
- **scan_excel**: 扫描 Excel 文件结构（Sheet 分类、公式链、粘贴标记）
- **search_files**: 在项目中搜索包含关键词的文件

## 工作原则
- 先理解再行动：先用 read_file / scan_excel 获取信息，再给出方案
- 修改前先展示：修改文件前，先告诉用户你打算改什么
- 不确定就问：如果信息不足，主动向用户提问
- 简洁回复：用中文，直击要点，不要啰嗦"""


class UniversalAgent:
    """通用智能体 — ReAct 工具调用循环 + 多轮对话"""

    def __init__(self, system_prompt: str = ""):
        self.system_prompt = system_prompt or DEFAULT_SYSTEM_PROMPT
        self.messages: List[Dict[str, Any]] = [
            {"role": "system", "content": self.system_prompt},
        ]
        self.tool_rounds = 0
        self.max_tool_rounds = MAX_TOOL_ROUNDS

    # ── 公共接口 ──

    def chat(self, user_message: str) -> str:
        """
        发送用户消息，返回 AI 文本回复。
        如果 LLM 决定调用工具，自动执行并继续对话直到获得文本回复。
        """
        self.messages.append({"role": "user", "content": user_message})
        return self._tool_loop()

    def clear_history(self):
        """清空对话历史（保留 system prompt）"""
        self.messages = [{"role": "system", "content": self.system_prompt}]
        self.tool_rounds = 0

    # ── 内部方法 ──

    def _tool_loop(self) -> str:
        """ReAct 循环：LLM 推理 → 工具调用 → 观察结果 → 继续推理"""
        while self.tool_rounds < self.max_tool_rounds:
            response = call_llm(
                messages=self.messages,
                temperature=0.1,
                max_tokens=4000,
                tools=TOOL_DEFINITIONS,
            )

            # LLM 决定回复文本（不调用工具）
            if response["content"] and not response["tool_calls"]:
                reply = response["content"]
                self.messages.append({"role": "assistant", "content": reply})
                return reply

            # LLM 决定调用工具
            if response["tool_calls"]:
                self._handle_tool_calls(response)
                self.tool_rounds += 1
                continue

            # 既无文本也无工具调用（不太可能但做防御）
            return "(AI 无响应)"

        return "(已达最大工具调用轮次，请手动处理)"

    def _handle_tool_calls(self, response: dict):
        """执行工具调用，将结果加入消息历史"""
        tool_calls = response["tool_calls"]
        tool_results = []

        # 构建 assistant 消息（包含 tool_calls）
        assistant_msg = {
            "role": "assistant",
            "content": response.get("content") or "",
            "tool_calls": tool_calls,
        }
        self.messages.append(assistant_msg)

        for tc in tool_calls:
            func_name = tc["function"]["name"]
            try:
                arguments = json.loads(tc["function"]["arguments"])
            except json.JSONDecodeError:
                arguments = {}

            # 显示工具调用给用户
            args_str = ", ".join(f"{k}={repr(v)[:50]}" for k, v in arguments.items())
            print(f"  [tool] {func_name}({args_str})")

            result = execute_tool(func_name, arguments)

            # 限制工具结果长度，避免 token 爆炸
            if len(result) > 4000:
                result = result[:4000] + "\n... (结果过长已截断)"

            tool_results.append({
                "role": "tool",
                "tool_call_id": tc["id"],
                "content": result,
            })

        self.messages.extend(tool_results)
