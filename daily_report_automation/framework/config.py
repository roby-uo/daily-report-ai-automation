"""配置加载 — 读取 pipeline.json、.env 和环境变量。"""

import json
import os
from pathlib import Path
from typing import Any, Dict


def load_dotenv(env_path: Path = None) -> None:
    """加载 .env 文件到 os.environ（不覆盖已有环境变量）"""
    if env_path is None:
        env_path = Path(__file__).resolve().parent.parent / ".env"
    if not env_path.exists():
        return
    with open(env_path, "r", encoding="utf-8") as f:
        for line in f:
            line = line.strip()
            if line and not line.startswith("#") and "=" in line:
                key, val = line.split("=", 1)
                key, val = key.strip(), val.strip()
                if key not in os.environ:
                    os.environ[key] = val


def load_pipeline(config_path: str) -> Dict[str, Any]:
    """加载管线配置 JSON 文件"""
    with open(config_path, "r", encoding="utf-8") as f:
        return json.load(f)


def get_env(key: str, default: str = "") -> str:
    """读取环境变量（支持 .env 文件）"""
    return os.environ.get(key, default)


def resolve_path(base_dir: Path, relative: str) -> Path:
    """将管线配置中的相对路径转为绝对路径"""
    p = Path(relative)
    if p.is_absolute():
        return p
    return (base_dir / p).resolve()


def validate_pipeline(pipeline: dict, known_plugins: set) -> list[str]:
    """校验管线 JSON 完整性，返回问题列表（空 = 通过）。"""
    issues = []

    # 顶层必填字段
    for field in ("name", "version", "excel_path"):
        if field not in pipeline:
            issues.append(f"缺少必填字段: {field}")

    if not pipeline.get("steps"):
        issues.append("steps 数组为空或缺失")
    else:
        required_step_keys = {"id", "plugin", "config"}
        for i, step in enumerate(pipeline["steps"]):
            sid = step.get("id", f"索引{i}")
            missing = required_step_keys - set(step.keys())
            if missing:
                issues.append(f"步骤 [{sid}] 缺少字段: {', '.join(sorted(missing))}")
            elif step["plugin"] not in known_plugins:
                issues.append(f"步骤 [{sid}] 未知插件: {step['plugin']}")

    # error_handling 结构检查
    eh = pipeline.get("error_handling", {})
    if not isinstance(eh, dict):
        issues.append("error_handling 应为字典")
    else:
        if "retry" in eh:
            r = eh["retry"]
            for k in ("max_retries", "interval_seconds"):
                if k not in r:
                    issues.append(f"error_handling.retry 缺少 {k}")

    return issues
