"""结构化日志 — 同时输出到终端和文件。"""

import logging
import sys
from datetime import datetime
from pathlib import Path


def setup_logger(log_dir: Path, name: str = "daily_report") -> logging.Logger:
    log_dir.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger(name)
    logger.setLevel(logging.DEBUG)

    # 文件 handler
    fh = logging.FileHandler(
        log_dir / f"{datetime.now().strftime('%Y%m%d_%H%M%S')}.log",
        encoding="utf-8",
    )
    fh.setLevel(logging.DEBUG)

    # 终端 handler
    ch = logging.StreamHandler(sys.stdout)
    ch.setLevel(logging.INFO)

    fmt = logging.Formatter(
        "%(asctime)s [%(levelname)s] %(message)s", datefmt="%H:%M:%S"
    )
    fh.setFormatter(fmt)
    ch.setFormatter(fmt)

    logger.addHandler(fh)
    logger.addHandler(ch)

    # 清理旧日志：保留最近 20 个
    cleanup_old_logs(log_dir, keep=20)

    return logger


def cleanup_old_logs(log_dir: Path, keep: int = 20):
    """保留最近 keep 个日志和 context 文件，删除更旧的。"""
    if not log_dir.exists():
        return
    for pattern in ("*.log", "*_context.json"):
        files = sorted(log_dir.glob(pattern))
        for old in files[:-keep]:
            try:
                old.unlink()
            except OSError:
                pass
