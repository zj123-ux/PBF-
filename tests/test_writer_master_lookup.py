"""新增行维度「主数据清单兜底」测试（不碰 Excel/COM）。

背景（2026-12-05 乐华·电视 2026.12 月初版）：价格表是空表，没有任何同产品
既有行可复制 AE 产品型号 / AF 客户型号 / AG 产品型号状态；同工作簿的
「主数据清单」sheet 自带这些字段，作为兜底来源。
"""
from __future__ import annotations

import re
import sys
import types
import unittest
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
import _stubs  # noqa: F401

from engine.writer import FormWriter


def _col_index(addr: str) -> int:
    m = re.match(r"([A-Z]+)", addr)
    n = 0
    for ch in (m.group(1) if m else "A"):
        n = n * 26 + (ord(ch) - 64)
    return n


def _letter(n: int) -> str:
    s = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        s = chr(65 + rem) + s
    return s


def _split_addr(addr: str) -> tuple[int, int]:
    m = re.match(r"([A-Z]+)(\d+)", addr)
    return _col_index(m.group(1)), int(m.group(2))


class FakeRange:
    def __init__(self, sheet, addr: str) -> None:
        self.sheet = sheet
        self.addr = addr

    @property
    def Value2(self):
        if ":" not in self.addr:
            return self.sheet.cells.get(self.addr)
        start, end = self.addr.split(":")
        c1, r1 = _split_addr(start)
        c2, r2 = _split_addr(end)
        return tuple(
            tuple(self.sheet.cells.get(f"{_letter(c)}{r}")
                  for c in range(c1, c2 + 1))
            for r in range(r1, r2 + 1)
        )

    @Value2.setter
    def Value2(self, v):
        self.sheet.cells[self.addr] = v


class FakeSheet:
    def __init__(self, name: str, cells: dict,
                 workbook: "FakeWorkbook | None" = None) -> None:
        self.Name = name
        self.cells = dict(cells)
        self.workbook = workbook
        used = [_col_index(a) for a in self.cells]
        first, last = (min(used), max(used)) if used else (1, 1)
        rows = []
        for addr in self.cells:
            rows.append(int(re.search(r"\d+", addr).group()))
        r_first = min(rows) if rows else 1
        r_last = max(rows) if rows else 1
        self.UsedRange = types.SimpleNamespace(
            Row=r_first,
            Column=first,
            Rows=types.SimpleNamespace(Count=r_last - r_first + 1),
            Columns=types.SimpleNamespace(Count=last - first + 1),
        )

    @property
    def Parent(self):
        return self.workbook

    def Range(self, addr: str) -> FakeRange:
        return FakeRange(self, addr)


class FakeWorkbook:
    def __init__(self, sheets: list[FakeSheet]) -> None:
        self.Name = "fake.xlsx"
        self.Worksheets = sheets
        for s in sheets:
            s.workbook = self


class FakeEngine:
    def __init__(self, sheet: FakeSheet) -> None:
        self.sheet = sheet
        self.write_calls: list[dict] = []

    @staticmethod
    def _retry(fn, attempts=None, delay=None):
        return fn()

    def find_workbook(self, pattern):
        return types.SimpleNamespace(Name="fake.xlsx")

    def get_workbook(self, pattern, wait_sec=None):
        return types.SimpleNamespace(Name="fake.xlsx")

    def open_sheet(self, wb, name):
        return self.sheet

    def read(self, sheet, addr):
        return sheet.cells.get(addr)


PERIODS_7 = ["2026.11", "2026.12", "2027.01", "2027.02", "2027.03", "2027.04", "2027.05"]


def _block(start: str, name: str, name_row: int = 55, header_row: int = 56) -> dict:
    first = _col_index(start)
    cells: dict[str, object] = {}
    for i, period in enumerate(PERIODS_7):
        col = _letter(first + i)
        cells[f"{col}{name_row}"] = name
        cells[f"{col}{header_row}"] = period
    return cells


def _main_headers() -> dict:
    cells: dict = {}
    cells.update(_block("AH", "销售单价（含税）"))
    cells.update(_block("AO", "销量(出货口径)"))
    cells.update(_block("AV", "加权CT"))
    cells.update(_block("BC", "销售收入"))
    return cells


def _master_cells(rows: list[tuple]) -> dict:
    """主数据清单：表头在第 55 行（AA 组织 / AK 产品 / AM 产品型号 / AN 客户型号 / AO 状态）。"""
    cells: dict = {
        "AA55": "组织", "AC55": "区域", "AE55": "渠道", "AH55": "品牌",
        "AK55": "产品", "AL55": None, "AM55": "产品型号",
        "AN55": "客户型号", "AO55": "产品型号状态",
    }
    for i, (prod, model, cust, status) in enumerate(rows):
        r = 56 + i
        cells[f"AA{r}"] = "乐华智屏业务中心"
        cells[f"AK{r}"] = prod
        cells[f"AM{r}"] = model
        cells[f"AN{r}"] = cust
        cells[f"AO{r}"] = status
    return cells


CFG = {
    "workbook_pattern": "*",
    "sheet": "价格&销量&加权CT编制表_CBG专用",
    "layout": "measure_blocks",
    "header_row": 56,
    "measure_name_row": 55,
    "input_rows": [57, 60],
    "append_rows": True,
    "period_field": "期间",
    "key_columns": [
        {"column": "AA", "name": "组织"},
        {"column": "AB", "name": "渠道"},
        {"column": "AC", "name": "品牌"},
        {"column": "AD", "name": "产品"},
    ],
    "measures": {
        "销售单价": {"2026.11": "AH", "2026.12": "AI", "2027.01": "AJ",
                     "2027.02": "AK", "2027.03": "AL", "2027.04": "AM"},
        "销量": {"2026.11": "AN", "2026.12": "AO", "2027.01": "AP",
                 "2027.02": "AQ", "2027.03": "AR", "2027.04": "AS"},
        "加权CT": {"2026.11": "AT", "2026.12": "AU", "2027.01": "AV",
                   "2027.02": "AW", "2027.03": "AX", "2027.04": "AY"},
        "销售收入": {"2026.11": "AZ", "2026.12": "BA", "2027.01": "BB",
                     "2027.02": "BC", "2027.03": "BD", "2027.04": "BE"},
    },
    "measure_aliases": {
        "销售单价": ["销售单价（含税）"],
        "销量": ["销量(出货口径)"],
        "加权CT": ["加权CT"],
    },
    "new_row_copy": {
        "match_column": "AD",
        "columns": ["AE", "AF", "AG"],
        "master_lookup": {
            "sheet_pattern": "*主数据清单*",
            "match_headers": ["产品", "产品型号", "客户型号"],
            "header_map": {"AE": "产品型号", "AF": "客户型号", "AG": "产品型号状态"},
        },
    },
    "macros": {"save": "Plan_Save"},
}

ROW = {
    "组织": "乐华智屏业务中心", "渠道": "电商", "品牌": "ROWA", "产品": "65K86",
    "期间": "2026.12", "销售单价（含税）": 100, "销量(出货口径)": 5, "加权CT": 80,
}


def _build(main_extra: dict | None = None, master_rows: list[tuple] | None = None,
           master_name: str = "价格&销量&加权CT编制表_CBG专用_主数据清单",
           with_master: bool = True) -> FakeEngine:
    main_cells = _main_headers()
    main_cells.update(main_extra or {})
    main_sheet = FakeSheet("价格&销量&加权CT编制表_CBG专用", main_cells)
    sheets = [main_sheet]
    if with_master:
        sheets.append(FakeSheet(master_name, _master_cells(master_rows or [])))
    wb = FakeWorkbook(sheets)
    return FakeEngine(main_sheet)


class MasterLookupTests(unittest.TestCase):
    def test_empty_price_table_falls_back_to_master_data(self) -> None:
        # 12 月月初版：价格表一条数据行都没有 → 从主数据清单补齐 AE/AF/AG
        engine = _build(master_rows=[("65K86", "65K86-M", "32A30", "量产")])
        writer = FormWriter(engine, CFG)
        pf = writer.preflight([ROW])
        self.assertTrue(pf.ok, pf.skipped)
        self.assertEqual(pf.key_updates, {
            "AA57": "乐华智屏业务中心", "AB57": "电商", "AC57": "ROWA", "AD57": "65K86",
            "AE57": "65K86-M", "AF57": "32A30", "AG57": "量产",
        })
        self.assertEqual({r["cell"] for r in pf.matched_rows}, {"AI57", "AP57", "AW57"})

    def test_existing_row_copy_wins_over_master_data(self) -> None:
        # 既有行有同产品 → 优先复制既有行，而非主数据清单
        main_extra = {
            "AA57": "乐华智屏业务中心", "AB57": "连锁", "AC57": "ROWA", "AD57": "65K86",
            "AE57": "既有型号", "AF57": "既有客户型号", "AG57": "既有状态",
        }
        engine = _build(main_extra=main_extra,
                        master_rows=[("65K86", "主数据型号", "主数据客户型号", "主数据状态")])
        writer = FormWriter(engine, CFG)
        pf = writer.preflight([ROW])
        self.assertTrue(pf.ok, pf.skipped)
        self.assertEqual(pf.key_updates["AE58"], "既有型号")
        self.assertEqual(pf.key_updates["AF58"], "既有客户型号")
        self.assertEqual(pf.key_updates["AG58"], "既有状态")

    def test_master_product_missing_reports_skip_reason(self) -> None:
        engine = _build(master_rows=[("75K86", "75K86-M", "32A31", "量产")])
        writer = FormWriter(engine, CFG)
        pf = writer.preflight([ROW])
        self.assertFalse(pf.ok)
        self.assertEqual(pf.new_rows, [])
        reason = " ".join(pf.skipped)
        self.assertIn("无同产品行可复制维度", reason)
        self.assertIn("主数据清单兜底失败：主数据清单无产品 '65K86'", reason)

    def test_missing_master_sheet_reports_skip_reason(self) -> None:
        engine = _build(with_master=False)
        writer = FormWriter(engine, CFG)
        pf = writer.preflight([ROW])
        self.assertFalse(pf.ok)
        self.assertIn("找不到主数据表", " ".join(pf.skipped))

    def test_match_falls_back_to_model_column_and_casefold(self) -> None:
        # 产品列没有该值，但产品型号列有（且大小写不同）→ 命中
        engine = _build(master_rows=[("OTHER-SKU", "65k86", "32A30", "量产")])
        writer = FormWriter(engine, CFG)
        pf = writer.preflight([ROW])
        self.assertTrue(pf.ok, pf.skipped)
        self.assertEqual(pf.key_updates["AE57"], "65k86")
        self.assertEqual(pf.key_updates["AF57"], "32A30")
        self.assertEqual(pf.key_updates["AG57"], "量产")

    def test_master_row_with_empty_target_column_is_skipped(self) -> None:
        # AE/AF/AG 任一为空的清单行不能拿来用
        engine = _build(master_rows=[("65K86", "65K86-M", "", "量产")])
        writer = FormWriter(engine, CFG)
        pf = writer.preflight([ROW])
        self.assertFalse(pf.ok)
        self.assertIn("主数据清单无产品 '65K86'", " ".join(pf.skipped))

    def test_master_cache_reset_between_preflights(self) -> None:
        engine = _build(master_rows=[("65K86", "65K86-M", "32A30", "量产")])
        writer = FormWriter(engine, CFG)
        first = writer.preflight([ROW])
        # 第一次 preflight 读主数据后缓存；第二次 preflight 必须重置状态重新走流程
        second = writer.preflight([ROW])
        self.assertEqual(first.key_updates, second.key_updates)
        self.assertEqual(second.new_rows[0]["row"], 57)


if __name__ == "__main__":
    unittest.main()
