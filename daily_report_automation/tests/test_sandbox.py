"""测试 sandbox.py — 沙箱复制、拦截通知、清理。"""
import sys
from pathlib import Path
import pytest

PROJECT_ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(PROJECT_ROOT))

from framework.sandbox import Sandbox


class TestSandbox:
    @pytest.fixture
    def temp_excel(self, tmp_path):
        """创建一个临时 Excel 文件用于测试"""
        xlsx = tmp_path / "test.xlsx"
        xlsx.write_text("fake excel content")
        return xlsx

    def test_setup_creates_copy(self, temp_excel, tmp_path):
        work_dir = tmp_path / "sandbox_test"
        sandbox = Sandbox(temp_excel, work_dir)
        copy_path = sandbox.setup()

        assert copy_path.exists()
        assert copy_path.name == "test.xlsx"
        assert copy_path.parent == work_dir
        assert copy_path.read_text() == "fake excel content"

    def test_intercept_notification(self, temp_excel, tmp_path):
        work_dir = tmp_path / "sandbox_test"
        sandbox = Sandbox(temp_excel, work_dir)

        sandbox.intercept_notification({"msg": "hello"})
        sandbox.intercept_notification({"msg": "world"})

        assert len(sandbox.blocked_notifications) == 2
        assert sandbox.blocked_notifications[0]["msg"] == "hello"

    def test_report_mentions_intercepted_count(self, temp_excel, tmp_path):
        work_dir = tmp_path / "sandbox_test"
        sandbox = Sandbox(temp_excel, work_dir)
        sandbox.sandbox_excel = temp_excel

        sandbox.intercept_notification({"msg": "test"})
        report = sandbox.report()

        assert "1 条通知" in report
        assert "已拦截" in report

    def test_cleanup_removes_copy(self, temp_excel, tmp_path):
        work_dir = tmp_path / "sandbox_test"
        sandbox = Sandbox(temp_excel, work_dir)
        copy_path = sandbox.setup()
        assert copy_path.exists()

        sandbox.cleanup()
        assert not copy_path.exists()
