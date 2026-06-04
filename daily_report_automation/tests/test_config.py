"""测试 config.py — load_dotenv, load_pipeline, get_env, resolve_path。"""
import os
import json
import tempfile
from pathlib import Path
import pytest

# 确保项目路径可 import
import sys
PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from framework.config import load_dotenv, load_pipeline, get_env, resolve_path


class TestLoadDotenv:
    def test_loads_variables(self):
        with tempfile.NamedTemporaryFile(mode="w", suffix=".env", delete=False, encoding="utf-8") as f:
            f.write("TEST_VAR_A=hello\nTEST_VAR_B=world\n")
            env_path = Path(f.name)
        try:
            load_dotenv(env_path)
            assert os.environ.get("TEST_VAR_A") == "hello"
            assert os.environ.get("TEST_VAR_B") == "world"
        finally:
            env_path.unlink()

    def test_does_not_overwrite_existing(self):
        os.environ["TEST_OVERWRITE"] = "original"
        with tempfile.NamedTemporaryFile(mode="w", suffix=".env", delete=False, encoding="utf-8") as f:
            f.write("TEST_OVERWRITE=new_value\n")
            env_path = Path(f.name)
        try:
            load_dotenv(env_path)
            assert os.environ.get("TEST_OVERWRITE") == "original"
        finally:
            env_path.unlink()

    def test_skips_comments_and_empty(self):
        with tempfile.NamedTemporaryFile(mode="w", suffix=".env", delete=False, encoding="utf-8") as f:
            f.write("# 这是注释\n\nTEST_COMMENT_SKIP=yes\n")
            env_path = Path(f.name)
        try:
            load_dotenv(env_path)
            assert os.environ.get("TEST_COMMENT_SKIP") == "yes"
        finally:
            env_path.unlink()

    def test_nonexistent_file_does_not_raise(self):
        load_dotenv(Path("/nonexistent/.env"))
        # 不抛异常即通过


class TestLoadPipeline:
    def test_loads_valid_json(self):
        with tempfile.NamedTemporaryFile(mode="w", suffix=".json", delete=False, encoding="utf-8") as f:
            json.dump({"name": "test", "version": 1, "steps": []}, f)
            json_path = f.name
        try:
            pipeline = load_pipeline(json_path)
            assert pipeline["name"] == "test"
            assert pipeline["version"] == 1
            assert pipeline["steps"] == []
        finally:
            Path(json_path).unlink()


class TestGetEnv:
    def test_returns_value(self):
        os.environ["TEST_GETENV"] = "found"
        assert get_env("TEST_GETENV") == "found"

    def test_returns_default_for_missing(self):
        assert get_env("NONEXISTENT_VAR_12345", "fallback") == "fallback"


class TestResolvePath:
    def test_relative_path(self):
        base = Path("C:/base/dir") if sys.platform == "win32" else Path("/base/dir")
        resolved = resolve_path(base, "sub/file.txt")
        assert resolved.name == "file.txt"
        assert "sub" in str(resolved) and "file.txt" in str(resolved)

    def test_absolute_path_passes_through(self):
        base = Path("C:/base/dir") if sys.platform == "win32" else Path("/base/dir")
        abs_path = "C:/absolute/path.txt" if sys.platform == "win32" else "/absolute/path.txt"
        resolved = resolve_path(base, abs_path)
        assert resolved.is_absolute()
