"""Excel 粘贴器 — 扫描 incoming/ → 表头匹配 → 写入 Excel 指定区域。保留公式列不被覆盖。"""

import csv
import fnmatch
from pathlib import Path
from typing import Any, Dict, List

import openpyxl
from openpyxl.cell.cell import MergedCell

from framework.plugin_base import BasePlugin, StepResult


class ExcelPaster(BasePlugin):
    plugin_name = "excel_paster"

    def run(self, context: Dict[str, Any]) -> StepResult:
        excel_path = Path(self.config["excel_path"])
        source_dir = Path(self.config.get("source_dir", ""))
        paste_regions = self.config.get("paste_regions", {})

        # ── 扫描 incoming/ ──
        incoming_files = self._scan_incoming(source_dir)
        if not incoming_files:
            return StepResult(self.plugin_name, "粘贴数据", "skipped", error="incoming/ 目录无文件")

        # ── 匹配文件到 Sheet ──
        matched = {}
        unmatched = list(incoming_files)

        if self.config.get("match_by_header", True) and unmatched:
            source_sheets = self.config.get("source_sheets", [])
            if source_sheets:
                source_headers = self._read_source_headers(str(excel_path), source_sheets)
                if source_headers:
                    file_headers = {}
                    for f in unmatched:
                        h = self._read_file_headers(f)
                        if h:
                            file_headers[str(f)] = h

                    min_sim = self.config.get("min_similarity", 0.4)
                    new_unmatched = []
                    for f in unmatched:
                        fh = file_headers.get(str(f))
                        if not fh:
                            new_unmatched.append(f)
                            continue
                        best_sheet, best_score = self._best_match(fh, source_headers)
                        if best_score >= min_sim:
                            matched.setdefault(best_sheet, []).append(f)
                        else:
                            new_unmatched.append(f)
                    unmatched = new_unmatched

        # 文件名 glob 回退
        patterns = self.config.get("patterns", {})
        if patterns and unmatched:
            still_unmatched = []
            for f in unmatched:
                found = False
                for key, rule in patterns.items():
                    globs = rule if isinstance(rule, list) else rule.get("match", [])
                    for pat in globs:
                        if fnmatch.fnmatch(f.name, pat):
                            matched.setdefault(key, []).append(f)
                            found = True
                            break
                    if found:
                        break
                if not found:
                    still_unmatched.append(f)
            unmatched = still_unmatched

        # 数据形态匹配回退（第三层：列数 + 列类型对比）
        if unmatched:
            source_sheets = self.config.get("source_sheets", [])
            if source_sheets:
                shape_scores = self._match_by_shape(unmatched, str(excel_path), source_sheets)
                for f in unmatched:
                    best_sheet, best_score = shape_scores.get(str(f), ("", 0))
                    if best_score >= 0.5 and best_sheet:
                        matched.setdefault(best_sheet, []).append(f)
                    else:
                        # 保留在 unmatched 中，后续 Agent 处理
                        pass
                unmatched = [f for f in unmatched if not any(
                    f in v for v in matched.values()
                )]

        if not matched:
            names = [f.name for f in unmatched]
            return StepResult(
                self.plugin_name, "粘贴数据",
                "error",
                data={"matched": {}, "unmatched": names},
                error=f"无法匹配文件: {', '.join(names)}" if names else "无匹配规则",
            )

        # ── 粘贴数据 ──
        wb = openpyxl.load_workbook(excel_path)
        try:
            for key, files in matched.items():
                rule = paste_regions.get(key)
                if not rule:
                    continue
                for src_file in files:
                    src_data = self._read_source(src_file)
                    if isinstance(rule, list):
                        for region in rule:
                            self._paste_region(wb, src_data, region)
                    else:
                        self._paste_region(wb, src_data, rule)

            wb.save(excel_path)
        finally:
            wb.close()

        return StepResult(
            self.plugin_name, "粘贴数据",
            "ok",
            data={
                "matched_files": {k: [str(f) for f in v] for k, v in matched.items()},
                "unmatched": [str(f) for f in unmatched],
                "sheets_updated": list(matched.keys()),
            },
        )

    def dry_run(self, context: Dict[str, Any]) -> StepResult:
        return self.run(context)

    # ── 文件扫描 ──

    def _scan_incoming(self, source_dir: Path) -> List[Path]:
        if not source_dir or not source_dir.exists():
            return []
        files = []
        for f in sorted(source_dir.iterdir()):
            if f.name.startswith("~$") or f.name.startswith("."):
                continue
            if f.suffix.lower() in (".csv", ".xlsx", ".xls"):
                files.append(f)
        return files

    # ── 表头匹配 ──

    def _read_source_headers(self, excel_path: str, sheets: List[str]) -> Dict[str, set]:
        wb = openpyxl.load_workbook(excel_path, data_only=True)
        headers = {}
        for name in sheets:
            if name not in wb.sheetnames:
                continue
            ws = wb[name]
            words = set()
            for row in ws.iter_rows(min_row=1, max_row=min(3, ws.max_row), values_only=True):
                for v in row:
                    if v is None:
                        continue
                    for token in str(v).replace("\n", " ").replace("\r", " ").split(" "):
                        token = token.strip("：:，,。.!！?？-—").lower()
                        if len(token) >= 2:
                            words.add(token)
            if words:
                headers[name] = words
        wb.close()
        return headers

    def _read_file_headers(self, filepath: Path) -> set:
        ext = filepath.suffix.lower()
        words = set()
        try:
            if ext == ".csv":
                with open(filepath, "r", encoding="utf-8-sig") as f:
                    reader = csv.reader(f)
                    for _ in range(3):
                        try:
                            row = next(reader)
                            for v in row:
                                for token in str(v).split(" "):
                                    token = token.strip("：:，,。.!！?？-—").lower()
                                    if len(token) >= 2:
                                        words.add(token)
                        except StopIteration:
                            break
            elif ext in (".xlsx", ".xls"):
                wb = openpyxl.load_workbook(filepath, data_only=True)
                ws = wb.active
                for row in ws.iter_rows(min_row=1, max_row=min(3, ws.max_row), values_only=True):
                    for v in row:
                        if v is None:
                            continue
                        for token in str(v).split(" "):
                            token = token.strip("：:，,。.!！?？-—").lower()
                            if len(token) >= 2:
                                words.add(token)
                wb.close()
        except Exception:
            pass
        return words

    def _best_match(self, file_words: set, source_headers: Dict[str, set]) -> tuple:
        best_sheet = ""
        best_score = 0.0
        for sheet_name, sw in source_headers.items():
            if not sw:
                continue
            overlap = len(file_words & sw)
            score = overlap / max(len(sw), 1)
            if score > best_score:
                best_score = score
                best_sheet = sheet_name
        return best_sheet, best_score

    # ── 数据读取 ──

    def _read_source(self, filepath: Path) -> List[List[Any]]:
        ext = filepath.suffix.lower()
        if ext == ".csv":
            with open(filepath, "r", encoding="utf-8-sig") as f:
                reader = csv.reader(f)
                return [list(row) for row in reader]
        elif ext in (".xlsx", ".xls"):
            wb = openpyxl.load_workbook(filepath, data_only=True)
            ws = wb.active
            data = [
                [cell.value for cell in row]
                for row in ws.iter_rows(min_row=1, max_row=ws.max_row)
            ]
            wb.close()
            return data
        else:
            raise ValueError(f"不支持的文件格式: {ext}")

    # ── 数据形态匹配（第三层回退）──

    def _match_by_shape(self, files: list, excel_path: str, sheets: list) -> dict:
        """比较源文件列数/列类型与目标 Sheet 的数据区域形态，返回 {文件路径: (最佳Sheet, 相似度)}"""
        import re
        scores = {}
        for f in files:
            try:
                src_data = self._read_source(f)
                if not src_data:
                    continue
                src_cols = len(src_data[0]) if src_data else 0
                src_col_types = self._infer_col_types(src_data)

                best_sheet = ""
                best_score = 0.0
                for sn in sheets:
                    try:
                        wb = openpyxl.load_workbook(excel_path, data_only=True)
                        if sn not in wb.sheetnames:
                            wb.close()
                            continue
                        ws = wb[sn]
                        tgt_data = [[cell.value for cell in row]
                                    for row in ws.iter_rows(min_row=1, max_row=min(3, ws.max_row))]
                        wb.close()
                        tgt_cols = len(tgt_data[0]) if tgt_data else 0
                        tgt_col_types = self._infer_col_types(tgt_data)

                        col_match = 1.0 - abs(src_cols - tgt_cols) / max(src_cols, tgt_cols, 1)
                        type_match = sum(1 for a, b in zip(src_col_types, tgt_col_types) if a == b) / max(len(src_col_types), 1)
                        score = col_match * 0.6 + type_match * 0.4
                        if score > best_score:
                            best_score = score
                            best_sheet = sn
                    except Exception:
                        pass
                scores[str(f)] = (best_sheet, round(best_score, 2))
            except Exception:
                pass
        return scores

    def _infer_col_types(self, data: list) -> list:
        """推断每列的数据类型：'number' / 'text' / 'date' / 'empty'"""
        if not data:
            return []
        col_count = max(len(row) for row in data)
        types = []
        for ci in range(col_count):
            values = [row[ci] for row in data if ci < len(row) and row[ci] is not None]
            if not values:
                types.append("empty")
                continue
            nums = sum(1 for v in values if isinstance(v, (int, float)))
            if nums / len(values) > 0.6:
                types.append("number")
            elif any(isinstance(v, str) and ("20" in v or "/" in v or "-" in v) for v in values[:2]):
                types.append("date")
            else:
                types.append("text")
        return types

    # ── 粘贴 ──

    def _paste_region(
        self,
        wb: openpyxl.Workbook,
        data: List[List[Any]],
        region: Dict[str, Any],
    ) -> None:
        sheet_name = region["sheet_name"]
        start_row = region.get("start_row", 1)
        start_col = region.get("start_col", 1)
        preserve_formula_cols = region.get("preserve_formula_cols", [])
        skip_header_rows = region.get("skip_header_rows", 0)
        clear_before = region.get("clear_before", False)

        ws = wb[sheet_name]

        if clear_before:
            for row in ws.iter_rows(
                min_row=start_row, max_row=ws.max_row,
                min_col=start_col, max_col=ws.max_column,
            ):
                for cell in row:
                    if isinstance(cell, MergedCell):
                        continue
                    if cell.column not in preserve_formula_cols:
                        cell.value = None

        for i, row_data in enumerate(data):
            if i < skip_header_rows:
                continue
            target_row = start_row + i - skip_header_rows
            for j, val in enumerate(row_data):
                target_col = start_col + j
                if target_col in preserve_formula_cols:
                    continue
                cell = ws.cell(row=target_row, column=target_col)
                if isinstance(cell, MergedCell):
                    continue
                cell.value = val
