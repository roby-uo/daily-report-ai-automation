"""插件基类 — 所有插件必须继承此类。"""

from abc import ABC, abstractmethod
from dataclasses import dataclass, field
from typing import Any, Dict, Optional


@dataclass
class StepResult:
    """每个管线步骤的执行结果"""
    step_id: str
    step_name: str
    status: str          # "ok" | "skipped" | "error"
    data: Any = None     # 输出数据，供下游步骤使用
    error: Optional[str] = None
    retries: int = 0
    duration_ms: float = 0.0   # 步骤执行耗时（毫秒）
    meta: Dict[str, Any] = field(default_factory=dict)


class BasePlugin(ABC):
    """所有插件的抽象基类"""

    plugin_name: str = "base"

    def __init__(self, config: Optional[Dict[str, Any]] = None):
        self.config = config or {}

    @abstractmethod
    def run(self, context: Dict[str, Any]) -> StepResult:
        """执行插件逻辑。context 是管线上下文，可在步骤间传递数据。"""
        ...

    def validate_config(self) -> bool:
        """子类可覆写，检查配置完整性"""
        return True

    def dry_run(self, context: Dict[str, Any]) -> StepResult:
        """沙箱模式下的空跑（默认等同于 run，子类可覆写以跳过副作用）"""
        return self.run(context)
