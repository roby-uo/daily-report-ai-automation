"""Agent 工具集 — UniversalAgent 可调用的所有工具。"""

import json
import sys
from pathlib import Path

import openpyxl

# 项目根目录（所有路径操作限制在此目录内）
PROJECT_ROOT = Path(__file__).resolve().parent.parent

# ── OpenAI 工具定义（供 LLM 理解工具能力）──

TOOL_DEFINITIONS = [
    {
        "type": "function",
        "function": {
            "name": "read_file",
            "description": "读取文件内容。查看配置、日志等。用 panel+filename 指定面板下的文件。",
            "parameters": {
                "type": "object",
                "properties": {
                    "panel": {"type": "string", "description": "面板名，自动定位 experiments/<面板名>/"},
                    "filename": {"type": "string", "description": "文件名（如 pipeline.json、understanding_report.md）"},
                    "path": {"type": "string", "description": "完整路径（仅当 panel+filename 不够时使用）"},
                    "max_lines": {"type": "integer", "description": "最大读取行数，默认 200"}
                },
                "required": [],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "write_file",
            "description": "写入或修改文件。用于修改 pipeline.json 配置、生成理解报告等。",
            "parameters": {
                "type": "object",
                "properties": {
                    "path": {"type": "string", "description": "相对于项目根目录的文件路径"},
                    "content": {"type": "string", "description": "要写入的完整内容"}
                },
                "required": ["path", "content"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "read_excel",
            "description": "读取 Excel 文件的结构或数据。用 panel 参数指定面板名即可，path 仅在不属于任何面板时使用。",
            "parameters": {
                "type": "object",
                "properties": {
                    "panel": {"type": "string", "description": "面板名（推荐使用，会自动找 experiments/<面板名>/ 下的 xlsx 文件）"},
                    "path": {"type": "string", "description": "Excel 文件路径（仅当 panel 无法定位时使用）"},
                    "sheet_name": {"type": "string", "description": "要读取的 Sheet 名（可选，不填返回所有 Sheet 名）"},
                    "cell_range": {"type": "string", "description": "读取范围，如 A1:Z50（可选，不填读前 10 行）"},
                    "data_only": {"type": "boolean", "description": "是否只读计算值（默认 true）"}
                },
                "required": [],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "run_sandbox",
            "description": "沙箱模式执行管线。用于验证修复后的配置是否正确。",
            "parameters": {
                "type": "object",
                "properties": {
                    "pipeline_path": {"type": "string", "description": "pipeline.json 的相对路径"}
                },
                "required": ["pipeline_path"],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "scan_excel",
            "description": "扫描 Excel 文件结构，返回 Sheet 分类、公式链、粘贴标记等。用 panel 参数指定面板名。",
            "parameters": {
                "type": "object",
                "properties": {
                    "panel": {"type": "string", "description": "面板名（推荐，自动找 experiments/<面板名>/ 下的 xlsx）"},
                    "path": {"type": "string", "description": "Excel 文件路径（仅当 panel 无法定位时使用）"}
                },
                "required": [],
            },
        },
    },
    {
        "type": "function",
        "function": {
            "name": "search_files",
            "description": "在项目中搜索包含指定关键词的文件。",
            "parameters": {
                "type": "object",
                "properties": {
                    "pattern": {"type": "string", "description": "搜索关键词"},
                    "file_pattern": {"type": "string", "description": "文件名匹配模式，如 *.py（可选）"}
                },
                "required": ["pattern"],
            },
        },
    },
]


# ── 工具实现 ──

def _safe_path(relpath: str) -> Path:
    """将相对路径转为项目内绝对路径"""
    p = (PROJECT_ROOT / relpath).resolve()
    if not str(p).startswith(str(PROJECT_ROOT)):
        raise ValueError(f"路径超出项目目录: {relpath}")
    return p


def read_file(path: str = "", max_lines: int = 200, panel: str = "", filename: str = "") -> str:
    """读取文件内容。panel+filename 自动定位 experiments/<面板名>/ 下的文件。"""
    # 优先用 panel+filename 定位
    if panel and filename and not path:
        path = f"experiments/{panel}/{filename}"
    try:
        p = _safe_path(path)
        if not p.exists():
            return f"错误: 文件不存在 — {path}"
        content = p.read_text(encoding="utf-8", errors="replace")
        lines = content.split("\n")
        if len(lines) > max_lines:
            content = "\n".join(lines[:max_lines])
            content += f"\n\n... (共 {len(lines)} 行，仅显示前 {max_lines} 行)"
        return content
    except Exception as e:
        return f"错误: {e}"


def write_file(path: str, content: str) -> str:
    """写入文件"""
    try:
        p = _safe_path(path)
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(content, encoding="utf-8")
        return f"已写入: {path} ({len(content)} 字符)"
    except Exception as e:
        return f"错误: {e}"


def read_excel(path: str = "", sheet_name: str = "", cell_range: str = "",
               data_only: bool = True, panel: str = "") -> str:
    """读取 Excel 结构或数据。panel 参数自动定位 experiments/<panel>/ 下的 xlsx。"""
    try:
        # 优先用 panel 参数定位文件
        if panel and not path:
            panel_dir = PROJECT_ROOT / "experiments" / panel
            if panel_dir.exists():
                xlsx_files = list(panel_dir.glob("*.xlsx"))
                if xlsx_files:
                    path = str(xlsx_files[0])

        if not path:
            return "错误: 请提供 panel 名或 path"

        # 路径解析
        p = PROJECT_ROOT / path
        if not p.exists():
            p = Path(path)
        if not p.exists():
            return f"错误: 文件不存在 — {path}"

        wb = openpyxl.load_workbook(str(p), data_only=data_only)
        try:
            # 不指定 sheet → 返回所有 Sheet 名 + 基本信息
            if not sheet_name:
                lines = [f"Excel: {path}"]
                lines.append(f"Sheet 数量: {len(wb.sheetnames)}")
                for sn in wb.sheetnames:
                    ws = wb[sn]
                    lines.append(f"  {sn}: {ws.max_row}行 × {ws.max_column}列")
                return "\n".join(lines)

            # 指定 sheet → 读取数据
            if sheet_name not in wb.sheetnames:
                return f"错误: Sheet '{sheet_name}' 不存在。可用: {', '.join(wb.sheetnames)}"

            ws = wb[sheet_name]
            if cell_range:
                min_col, min_row, max_col, max_row = openpyxl.utils.range_boundaries(cell_range)
                min_row = max(min_row, 1)
                min_col = max(min_col, 1)
                max_row = min(max_row, ws.max_row)
                max_col = min(max_col, ws.max_column)
            else:
                min_row, min_col = 1, 1
                max_row = min(10, ws.max_row)
                max_col = min(20, ws.max_column)

            lines = [f"Sheet: {sheet_name} ({ws.max_row}行 × {ws.max_column}列)"]
            lines.append(f"范围: {openpyxl.utils.get_column_letter(min_col)}{min_row}:{openpyxl.utils.get_column_letter(max_col)}{max_row}")
            for r in range(int(min_row), int(max_row) + 1):
                row_vals = []
                for c in range(int(min_col), int(max_col) + 1):
                    v = ws.cell(row=r, column=c).value
                    row_vals.append(str(v) if v is not None else "")
                lines.append(" | ".join(row_vals))
            return "\n".join(lines)
        finally:
            wb.close()
    except Exception as e:
        return f"错误: {e}"


def run_sandbox(pipeline_path: str) -> str:
    """沙箱执行管线并返回结果（Python API 调用，不依赖子进程）"""
    try:
        p = _safe_path(pipeline_path)
        if not p.exists():
            return f"错误: pipeline.json 不存在 — {pipeline_path}"

        from main import run_pipeline
        results = run_pipeline(str(p), sandbox_mode=True)
        if not results:
            return "沙箱执行失败（无步骤结果）"

        lines = []
        for r in results:
            icon = {"ok": "[OK]", "skipped": "[跳过]", "error": "[错误]"}.get(r.status, "[?]")
            lines.append(f"{icon} [{r.step_id}] {r.step_name} ({r.duration_ms:.0f}ms)")
            if r.error:
                lines.append(f"  错误: {r.error}")
        return "\n".join(lines)
    except Exception as e:
        return f"沙箱执行异常: {e}"


def scan_excel(path: str = "", panel: str = "") -> str:
    """调用 scan_excel.py 扫描 Excel 结构"""
    try:
        if panel and not path:
            panel_dir = PROJECT_ROOT / "experiments" / panel
            if panel_dir.exists():
                xlsx_files = list(panel_dir.glob("*.xlsx"))
                if xlsx_files:
                    path = str(xlsx_files[0])
        if not path:
            return "错误: 请提供 panel 名或 path"

        p = Path(path)
        if not p.is_absolute():
            p = PROJECT_ROOT / path
        if not p.exists():
            return f"错误: 文件不存在 — {path}"

        # 直接调用 scan_excel 模块
        sys.path.insert(0, str(PROJECT_ROOT))
        from framework.scan_excel import scan_excel as _scan
        result = _scan(str(p))

        sheets = result.get("sheets", {})
        chain = result.get("formula_chain", [])
        summary = result.get("summary", {})

        lines = [f"Excel: {path}"]
        lines.append(f"Sheet 数量: {result.get('sheet_count', 0)}")
        lines.append(f"粘贴区域: {summary.get('total_paste_regions', 0)} 处")
        lines.append(f"公式链: {len(chain)} 条")
        lines.append("")

        for name, info in sheets.items():
            cat = info.get("category", "?")
            markers = info.get("paste_regions", [])
            lines.append(f"## {name} — {cat} ({info.get('rows', 0)}行×{info.get('cols', 0)}列)")
            if markers:
                for m in markers:
                    lines.append(f"  粘贴标记: 行{m.get('row', '?')}列{m.get('col', '?')} → \"{m.get('marker', '')}\"")
            formula_cols = info.get("formula_columns", [])
            if formula_cols:
                for fc in formula_cols[:5]:
                    lines.append(f"  公式列: {fc.get('column', '?')} → 源Sheet: {', '.join(fc.get('source_sheets', []))}")
            lines.append("")

        if chain:
            lines.append("## 公式链")
            for c in chain[:10]:
                lines.append(f"  {c.get('from', '?')} → {c.get('to', '?')}")

        return "\n".join(lines)
    except Exception as e:
        return f"错误: {e}"


def search_files(pattern: str, file_pattern: str = "*") -> str:
    """在项目中搜索包含关键词的文件"""
    try:
        import fnmatch
        results = []
        search_dir = PROJECT_ROOT
        for f in search_dir.rglob(file_pattern):
            if f.is_file() and f.suffix in (".py", ".json", ".md", ".csv", ".txt", ".bat"):
                try:
                    content = f.read_text(encoding="utf-8", errors="replace")
                    if pattern.lower() in content.lower():
                        # 找到所有匹配行
                        matches = []
                        for i, line in enumerate(content.split("\n"), 1):
                            if pattern.lower() in line.lower():
                                matches.append(f"    {i}: {line.strip()[:120]}")
                                if len(matches) >= 5:
                                    break
                        rel = str(f.relative_to(PROJECT_ROOT))
                        results.append(f"{rel} ({len(matches)} 处匹配):")
                        results.extend(matches[:5])
                except Exception:
                    pass
                if len(results) > 50:
                    results.append("... (结果过多，已截断)")
                    break
        return "\n".join(results) if results else f"未找到包含 '{pattern}' 的文件"
    except Exception as e:
        return f"错误: {e}"


# ── 工具调度 ──

TOOL_MAP = {
    "read_file": read_file,
    "write_file": write_file,
    "read_excel": read_excel,
    "run_sandbox": run_sandbox,
    "scan_excel": scan_excel,
    "search_files": search_files,
}


def execute_tool(name: str, arguments: dict) -> str:
    """执行指定工具并返回结果字符串"""
    func = TOOL_MAP.get(name)
    if not func:
        return f"错误: 未知工具 — {name}"
    try:
        return func(**arguments)
    except TypeError as e:
        return f"错误: 工具参数不正确 — {e}"
