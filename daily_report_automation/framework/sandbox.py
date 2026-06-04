"""沙箱拦截器 — 拦截副作用操作（写文件、发群）。"""

import copy
import shutil
from pathlib import Path
from typing import Any, Dict, List


class Sandbox:
    """沙箱模式：用副本文件运行，拦截外部通知"""

    def __init__(self, original_excel: Path, work_dir: Path):
        self.original_excel = original_excel
        self.work_dir = Path(work_dir)
        self.work_dir.mkdir(parents=True, exist_ok=True)
        self.sandbox_excel: Path | None = None
        self.blocked_notifications: List[Dict[str, Any]] = []

    def setup(self) -> Path:
        """复制 Excel 到沙箱目录，返回沙箱中的路径（自动清理上次残留）"""
        if self.work_dir.exists():
            shutil.rmtree(self.work_dir)
        self.work_dir.mkdir(parents=True, exist_ok=True)
        dst = self.work_dir / self.original_excel.name
        shutil.copy2(self.original_excel, dst)
        self.sandbox_excel = dst
        return dst

    def intercept_notification(self, payload: Dict[str, Any]) -> None:
        """记录被拦截的通知（不发出去）"""
        self.blocked_notifications.append(copy.deepcopy(payload))

    def report(self) -> str:
        """输出沙箱运行摘要"""
        lines = [
            "",
            "=" * 50,
            "  沙箱运行摘要",
            "=" * 50,
            f"  工作文件: {self.original_excel.name}",
            f"           (从实验目录复制到沙箱临时目录)",
            f"  临时副本: {self.sandbox_excel}",
        ]
        if self.blocked_notifications:
            lines.append(f"  [已拦截] 已拦截 {len(self.blocked_notifications)} 条通知（未发送）")
        else:
            lines.append(f"  [已拦截] 通知已拦截（未发送）")
        lines.append("=" * 50)
        return "\n".join(lines)

    def cleanup(self) -> None:
        """删除沙箱临时目录"""
        if self.work_dir.exists():
            shutil.rmtree(self.work_dir)

    def __enter__(self):
        return self

    def __exit__(self, *args):
        self.cleanup()
        return False
