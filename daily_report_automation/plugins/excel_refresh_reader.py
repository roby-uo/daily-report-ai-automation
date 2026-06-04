"""Excel 刷新读取器 — win32com 刷新公式后 openpyxl 读取数值。保证先刷新再读，不会读到过期缓存。"""

import time
from pathlib import Path
from typing import Any, Dict

import pythoncom
import openpyxl

from framework.plugin_base import BasePlugin, StepResult


class ExcelRefreshReader(BasePlugin):
    plugin_name = "excel_refresh_reader"

    def run(self, context: Dict[str, Any]) -> StepResult:
        excel_path = str(Path(self.config["excel_path"]).resolve())
        timeout = self.config.get("timeout_seconds", 30)
        sheets_config = self.config.get("sheets_to_read", [])

        # ── 第一步：win32com 打开 → 刷新 → 保存 ──
        refresh_error = self._refresh_excel(excel_path, timeout)
        if refresh_error:
            return StepResult(self.plugin_name, "刷新公式并读取", "error", error=refresh_error)

        # ── 第二步：openpyxl data_only 读取 ──
        result_data = {}
        try:
            wb = openpyxl.load_workbook(excel_path, data_only=True)
            for cfg in sheets_config:
                name = cfg.get("sheet_name", cfg.get("name", ""))
                if name not in wb.sheetnames:
                    continue
                ws = wb[name]

                rng = cfg.get("range")
                if rng:
                    min_col, min_row, max_col, max_row = openpyxl.utils.range_boundaries(rng)
                    min_row = max(min_row, 1)
                    min_col = max(min_col, 1)
                    max_row = min(max_row, ws.max_row)
                    max_col = min(max_col, ws.max_column)
                else:
                    min_row, min_col = 1, 1
                    max_row, max_col = ws.max_row, ws.max_column

                rows = []
                for row in ws.iter_rows(
                    min_row=min_row, max_row=max_row,
                    min_col=min_col, max_col=max_col,
                    values_only=True,
                ):
                    rows.append(list(row))

                result_data[name] = {
                    "data": rows,
                    "row_count": len(rows),
                    "col_count": len(rows[0]) if rows else 0,
                }
            wb.close()
        except Exception as e:
            return StepResult(self.plugin_name, "刷新公式并读取", "error", error=f"读取失败: {e}")

        return StepResult(
            self.plugin_name, "刷新公式并读取",
            "ok",
            data=result_data,
        )

    def dry_run(self, context: Dict[str, Any]) -> StepResult:
        return self.run(context)

    def _refresh_excel(self, excel_path: str, timeout: int) -> str | None:
        """用 win32com 打开 Excel，触发公式重算并保存。返回错误信息或 None。"""
        pythoncom.CoInitialize()
        excel = None
        try:
            import win32com.client

            excel = win32com.client.Dispatch("Excel.Application")
            excel.Visible = False
            excel.DisplayAlerts = False
            excel.ScreenUpdating = False

            wb = excel.Workbooks.Open(excel_path)
            wb.RefreshAll()
            excel.CalculateUntilAsyncQueriesDone()

            waited = 0
            while waited < timeout:
                try:
                    excel.Calculate()
                    break
                except Exception:
                    time.sleep(2)
                    waited += 2

            wb.Save()
            wb.Close()
            return None
        except Exception as e:
            return str(e)
        finally:
            if excel:
                try:
                    excel.Quit()
                except Exception:
                    pass
            pythoncom.CoUninitialize()
