# -*- coding: utf-8 -*-
"""examples/sample.xlsx を生成する(sample.toml で抽出できる架空帳票)。

    python examples/make_sample.py

社内情報を一切含まない、説明用のダミー帳票です。
"""
from openpyxl import Workbook
from pathlib import Path
import datetime as dt


def build(ws, part_no, width):
    ws["A1"] = "発 行"; ws["B1"] = dt.datetime(2026, 4, 1)
    ws["A2"] = "品 番"; ws["B2"] = part_no
    ws["A4"] = "1.部品"
    ws["A5"] = "幅"; ws["C5"] = width
    ws["A6"] = "全長"; ws["C6"] = 120
    ws["A8"] = "2.検査"
    ws["A9"] = "試験時間"; ws["C9"] = 30


def main():
    wb = Workbook()
    build(wb.active, "SAMPLE-001", 8.5); wb.active.title = "SHEET_A"
    build(wb.create_sheet("SHEET_B"), "SAMPLE-002", 9.0)
    out = Path(__file__).with_name("sample.xlsx")
    wb.save(out)
    print(f"wrote {out}")


if __name__ == "__main__":
    main()
