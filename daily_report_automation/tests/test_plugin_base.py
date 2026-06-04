"""测试 plugin_base.py — StepResult dataclass + BasePlugin 基类行为。"""
import pytest
from framework.plugin_base import BasePlugin, StepResult


class TestStepResult:
    def test_defaults(self):
        r = StepResult("s1", "测试步骤", "ok")
        assert r.step_id == "s1"
        assert r.step_name == "测试步骤"
        assert r.status == "ok"
        assert r.data is None
        assert r.error is None
        assert r.retries == 0
        assert r.meta == {}

    def test_with_data(self):
        r = StepResult("s1", "测试", "ok", data={"key": "val"})
        assert r.data == {"key": "val"}

    def test_with_error(self):
        r = StepResult("s1", "测试", "error", error="something broke")
        assert r.status == "error"
        assert r.error == "something broke"

    def test_meta_is_isolated(self):
        r1 = StepResult("s1", "t1", "ok")
        r2 = StepResult("s2", "t2", "ok")
        r1.meta["x"] = 1
        assert "x" not in r2.meta


class TestBasePlugin:
    def test_default_config(self):
        p = _ConcretePlugin()
        assert p.config == {}

    def test_custom_config(self):
        p = _ConcretePlugin({"key": "val"})
        assert p.config == {"key": "val"}

    def test_validate_config_defaults_to_true(self):
        p = _ConcretePlugin()
        assert p.validate_config() is True

    def test_dry_run_equals_run_by_default(self):
        p = _ConcretePlugin()
        ctx = {}
        dry = p.dry_run(ctx)
        real = p.run(ctx)
        assert dry.status == real.status
        assert dry.step_id == real.step_id

    def test_run_must_return_step_result(self):
        p = _ConcretePlugin()
        result = p.run({})
        assert isinstance(result, StepResult)
        assert result.status == "ok"


class _ConcretePlugin(BasePlugin):
    """测试用具体插件——原样返回传入的第一个上下文键值对。"""
    plugin_name = "test_concrete"

    def run(self, context):
        items = list(context.items())
        first_key, first_val = items[0] if items else ("empty", None)
        return StepResult(
            self.plugin_name, "测试插件",
            "ok",
            data={first_key: first_val},
        )
