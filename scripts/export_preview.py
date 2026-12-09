"""把关键工作表（会员企业）连同表头导出为 CSV，供不接受 Office 文件的评审直接看内容。

导出的是 xlsx 里读回来的真实值，不是生成脚本里的内存数据——所以这份 CSV 同时是「表能打开、值可读」的证据。
"""
from __future__ import annotations

import csv
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
XLSX = ROOT / "deliverables" / "data_field_inventory_2447.xlsx"
OUT = ROOT / "preview" / "member_enterprise.csv"
SHEET = "会员企业"


def main() -> int:
    wb = load_workbook(XLSX, data_only=True)
    ws = wb[SHEET]
    OUT.parent.mkdir(parents=True, exist_ok=True)
    rows = []
    for row in ws.iter_rows(min_row=1, max_row=ws.max_row, max_col=16, values_only=True):
        if row[2] is None and row[0] != "对象":
            continue
        out = []
        for v in row:
            if isinstance(v, float) and 0 <= v <= 1:
                out.append("%.2f%%" % (v * 100))
            else:
                out.append("" if v is None else str(v))
        rows.append(out)
    with OUT.open("w", encoding="utf-8-sig", newline="") as fh:
        csv.writer(fh).writerows(rows)
    print("已导出 %s：%d 行 × %d 列（含表头）" % (OUT.relative_to(ROOT), len(rows), len(rows[0])))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
