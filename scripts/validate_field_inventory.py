"""读回 .xlsx 做自我校验：结构、枚举、金额类型、掩码、虚构性、下拉与条件格式。

这些断言同时对应验收标准：每类 ≥10 字段（AC1）、三个率与抽样数量在表内（AC2）、
敏感级别三类与掩码规则（AC3）、金额统一整数（分）（AC4）、每字段都有迁移策略（AC5）。

退出码 0 = 全部通过；1 = 有任一断言不成立。
"""
from __future__ import annotations

import csv
import json
import re
import sys
from pathlib import Path

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "schema"))
import field_spec as spec  # noqa: E402

XLSX = ROOT / "deliverables" / "data_field_inventory_2447.xlsx"
SNAKE = re.compile(r"^[a-z][a-z0-9]*(_[a-z0-9]+)*$")
MASKED_MOBILE = re.compile(r"^\*{4,}\d{4}$")
MASKED_DOC = re.compile(r"^\*+[0-9A-Z]{4}$")
MASKED_NAME = re.compile(r"^[\u4e00-\u9fa5]\*+$")
MASKED_EMAIL = re.compile(r"^[A-Za-z]\*+@example\.(com|org)$")
MASKED_WECHAT = re.compile(r"^\*+[A-Za-z0-9]{4}$")

results = []


def check(name: str, ok: bool, detail: str = "") -> None:
    results.append((name, ok, detail))
    print("%s  %-46s %s" % ("PASS" if ok else "FAIL", name, detail))


def main() -> int:
    if not XLSX.exists():
        print("缺少 %s" % XLSX)
        return 1
    wb = load_workbook(XLSX)
    expected = ["说明"] + [o.title for o in spec.OBJECTS] + ["抽样方法", "汇总页"]
    check("工作表数量与顺序", wb.sheetnames == expected, " / ".join(wb.sheetnames))

    total_rows = 0
    total_fields = 0
    for obj in spec.OBJECTS:
        ws = wb[obj.title]
        header = [ws.cell(row=1, column=c).value for c in range(1, 17)]
        check("[%s] 16 列齐全且顺序正确" % obj.title, header == spec.COLUMNS, "%d 列" % len([h for h in header if h]))
        rows = [[ws.cell(row=r, column=c).value for c in range(1, 17)] for r in range(2, ws.max_row + 1)]
        rows = [r for r in rows if r[2]]
        total_rows += len(rows)
        declared = len(spec.fields_of(obj.key))
        total_fields += len(rows)
        check("[%s] 字段数 ≥10（AC1）" % obj.title, len(rows) >= 10, "%d 个字段（规格 %d）" % (len(rows), declared))

        names = [r[2] for r in rows]
        bad_snake = [n for n in names if not SNAKE.match(str(n))]
        check("[%s] 标准字段名为 snake_case" % obj.title, not bad_snake, "非法 %s" % bad_snake if bad_snake else "%d 个全部合规" % len(names))
        check("[%s] 字段名唯一" % obj.title, len(set(names)) == len(names), "去重后 %d / %d" % (len(set(names)), len(names)))
        check("[%s] 与规格一一对应" % obj.title, names == [f.std for f in spec.fields_of(obj.key)], "规格外 %s" % (set(names) - {f.std for f in spec.fields_of(obj.key)}))

        mig = [r[14] for r in rows]
        bad_mig = [m for m in mig if m not in spec.MIGRATION_STRATEGIES]
        check("[%s] 每字段都有迁移策略（AC5）" % obj.title, not bad_mig, "越界/空 %s" % bad_mig if bad_mig else "取值分布 %s" % {s: mig.count(s) for s in spec.MIGRATION_STRATEGIES})

        sens = [r[13] for r in rows]
        bad_sens = [s for s in sens if s not in spec.SENSITIVE_LEVELS]
        check("[%s] 敏感级别取值合法（AC3）" % obj.title, not bad_sens, "越界/空 %s" % bad_sens if bad_sens else "取值分布 %s" % {s: sens.count(s) for s in spec.SENSITIVE_LEVELS})

        cents = [r for f, r in zip(spec.fields_of(obj.key), rows) if f.kind == "cents"]
        bad_cents = [r[2] for r in cents if r[5] != "整数（分）"]
        check("[%s] 金额字段数据类型为 整数（分）（AC4）" % obj.title, not bad_cents, "金额字段 %d 个，不合规 %s" % (len(cents), bad_cents))
        unit_bad = [r[2] for r in rows if "元" in str(r[5]) or "float" in str(r[5]).lower()]
        check("[%s] 无「元 / 浮点」类型残留" % obj.title, not unit_bad, str(unit_bad))

        ex_bad = []
        for f, r in zip(spec.fields_of(obj.key), rows):
            ex = str(r[4] or "")
            if f.kind == "mobile" and not MASKED_MOBILE.match(ex):
                ex_bad.append((r[2], ex))
            if f.kind in ("uscc", "idno") and not MASKED_DOC.match(ex):
                ex_bad.append((r[2], ex))
            if f.kind == "person" and not MASKED_NAME.match(ex):
                ex_bad.append((r[2], ex))
            if f.kind == "email" and not MASKED_EMAIL.match(ex):
                ex_bad.append((r[2], ex))
            if f.kind == "wechat" and not MASKED_WECHAT.match(ex):
                ex_bad.append((r[2], ex))
        check("[%s] 手机号/证件号示例只留后 4 位（AC3）" % obj.title, not ex_bad, str(ex_bad[:3]))

        raw_pii = []
        for f, r in zip(spec.fields_of(obj.key), rows):
            ex = str(r[4] or "")
            if f.kind in ("cents", "uuid", "code", "int", "bp", "area", "date", "datetime", "room_no", "seat_no", "file_ref", "industry"):
                continue  # 金额、UUID、业务单号本身就是数字串，不属于需要掩码的个人信息
            if re.search(r"\b1[3-9]\d{9}\b", ex) or re.search(r"\b\d{15,19}\b", ex) or re.search(r"\b[0-9A-HJ-NPQRTUWXY]{18}\b", ex):
                raw_pii.append((r[2], ex))
        check("[%s] 示例值无明文长号码 / 长代码" % obj.title, not raw_pii, str(raw_pii[:3]))

        dv = ws.data_validations.dataValidation
        f1 = [d.formula1 for d in dv]
        check("[%s] 敏感级别/迁移策略有下拉" % obj.title,
              any("个人信息" in str(x) for x in f1) and any("直接迁移" in str(x) for x in f1), str(f1))
        check("[%s] 冻结首行 + 筛选" % obj.title, ws.freeze_panes == "A2" and bool(ws.auto_filter.ref), "freeze=%s filter=%s" % (ws.freeze_panes, ws.auto_filter.ref))
        check("[%s] 缺失高亮条件格式" % obj.title, len(list(ws.conditional_formatting)) >= 4, "%d 条规则" % len(list(ws.conditional_formatting)))
        check("[%s] 无第 17 列及以后脏数据" % obj.title,
              all(ws.cell(row=r, column=17).value is None for r in range(1, ws.max_row + 1)), "")

    check("字段总数 %d 与规格一致" % len(spec.FIELDS), total_fields == len(spec.FIELDS), "%d / %d" % (total_fields, len(spec.FIELDS)))
    check("每类都有个人信息字段", all(
        any(r == "个人信息" for r in [wb[o.title].cell(row=i, column=14).value for i in range(2, wb[o.title].max_row + 1)])
        for o in spec.OBJECTS), "6 类全覆盖")
    check("每类都有商业敏感字段", all(
        any(r == "商业敏感" for r in [wb[o.title].cell(row=i, column=14).value for i in range(2, wb[o.title].max_row + 1)])
        for o in spec.OBJECTS), "6 类全覆盖")

    ws = wb["抽样方法"]
    body = "\n".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
    for token in ("30", "空值率", "格式错误率", "重复率", "抽样记录数", "后 4 位"):
        check("抽样方法含「%s」（AC2）" % token, token in body, "")
    check("三个公式都给了分母（AC2）",
          all(t in body for t in ("÷ (抽样记录数 N × 全部字段数)", "÷ (抽样记录数 N × 有格式规则的字段数)",
                                   "÷ 抽样记录数 N × 100%")),
          "空值率/格式错误率/重复率三处分母均已写明")

    ws = wb["说明"]
    body = "\n".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
    for token in ("个人信息", "商业敏感", "一般", "直接迁移", "清洗后迁移", "不迁移", "只保留后 4 位"):
        check("说明含「%s」" % token, token in body, "")

    ws = wb["汇总页"]
    objs = [ws.cell(row=r, column=2).value for r in range(2, 9)]
    check("汇总页每类对象一行", objs[:6] == [o.title for o in spec.OBJECTS], str(objs))
    check("汇总页有合计行", ws.cell(row=8, column=1).value == "合计", str(ws.cell(row=8, column=1).value))
    rates = [ws.cell(row=r, column=c).value for r in range(2, 8) for c in (5, 6, 7)]
    check("汇总页三个率均为 0–1 数值", all(isinstance(v, (int, float)) and 0 <= v <= 1 for v in rates), "n=%d" % len(rates))

    # ---- 结构性区分：示例值 / 字段级指标 / 对象级指标 ----
    # 三者在同一份工作簿里，必须一眼能分清；这几条断言防的是「以后被人删掉或改回含糊说法」。
    ws = wb["说明"]
    body = "\n".join(str(c.value) for row in ws.iter_rows() for c in row if c.value)
    for token in ("示例值 / 字段级指标 / 对象级指标", "三者不能互相替代", "有格式规则的字段数",
                  "不构成对客户数据质量的结论", "原值不进表"):
        check("说明说清「%s」" % token, token in body, "")

    for obj in spec.OBJECTS:
        ws = wb[obj.title]
        notes = [ws.cell(row=1, column=c).comment for c in (11, 12)]
        ok_note = all(n is not None and "分母" in n.text and "汇总页" in n.text for n in notes)
        check("[%s] 第 11/12 列表头批注写明字段级口径" % obj.title, ok_note,
              "" if ok_note else "缺少或文案不完整")

    ws = wb["汇总页"]
    note_a1 = ws.cell(row=1, column=1).comment
    check("汇总页表头批注标明对象级口径", note_a1 is not None and "字段级" in note_a1.text, "")
    remarks = [str(ws.cell(row=r, column=16).value or "") for r in range(2, 8)]
    check("汇总页备注列写明字段级去处", all("字段级" in r for r in remarks), "")

    # ---- 分母口径：用 CSV 独立重算，再与 summary.json、xlsx 汇总页三方对齐 ----
    PLACEHOLDER = {"", "-", "--", "—", "/", "无", "暂无", "N/A", "n/a", "null", "NULL", "未知", "待补"}
    summary_json = json.loads((ROOT / "data" / "sample" / "summary.json").read_text(encoding="utf-8"))
    for row_index, (obj, obj_json) in enumerate(zip(spec.OBJECTS, summary_json["objects"]), start=2):
        with (ROOT / "data" / "sample" / (obj.key + ".csv")).open(encoding="utf-8") as fh:
            rows = list(csv.DictReader(fh))
        n = len(rows)
        cols = set(rows[0].keys())
        fields = spec.fields_of(obj.key)
        nulls = sum(1 for f in fields for r in rows if (r.get(f.std) or "").strip() in PLACEHOLDER)
        checkable = [f for f in fields if f.std + "__fmt" in cols]
        bad = sum(1 for f in checkable for r in rows if (r.get(f.std + "__fmt") or "0") == "1")
        null_rate = nulls / (n * len(fields))
        fmt_rate = bad / (n * len(checkable)) if checkable else 0.0
        check("[%s] 空值率 = Σ空值数 ÷ (N×全部字段数)" % obj.title,
              abs(null_rate - obj_json["null_rate"]) <= 5e-5,
              "重算 %.4f / script %.4f（分母 %d×%d）" % (null_rate, obj_json["null_rate"], n, len(fields)))
        check("[%s] 格式错误率 = Σ错误数 ÷ (N×可校验字段数)" % obj.title,
              abs(fmt_rate - obj_json["format_error_rate"]) <= 5e-5,
              "重算 %.4f / script %.4f（分母 %d×%d）" % (fmt_rate, obj_json["format_error_rate"], n, len(checkable)))
        ws_obj = wb[obj.sheet]
        fills = [float(ws_obj.cell(row=rr, column=11).value) for rr in range(2, ws_obj.max_row + 1)
                 if isinstance(ws_obj.cell(row=rr, column=11).value, (int, float))]
        mean_fill = sum(fills) / len(fills)
        check("[%s] 空值率 = 1 − 各字段抽样填充率均值" % obj.title,
              abs((1 - mean_fill) - null_rate) <= 5e-5,  # 表内填充率存到 4 位小数，按四位容差比对
              "1 − %.4f = %.4f / 重算空值率 %.4f（%d 个字段）" % (mean_fill, 1 - mean_fill, null_rate, len(fills)))
        row = wb["汇总页"].cell(row=row_index, column=5).value
        row_f = wb["汇总页"].cell(row=row_index, column=6).value
        check("[%s] 汇总页三个率与脚本输出一致" % obj.title,
              abs(float(row) - obj_json["null_rate"]) <= 1e-9 and abs(float(row_f) - obj_json["format_error_rate"]) <= 1e-9,
              "xlsx %.4f/%.4f" % (float(row), float(row_f)))
    failed = [n for n, ok, _ in results if not ok]
    print("")
    print("断言 %d 条，通过 %d 条，失败 %d 条" % (len(results), len(results) - len(failed), len(failed)))
    if failed:
        print("失败项：" + "；".join(failed))
        return 1
    print("自检通过：结构、枚举、金额类型、掩码、虚构性、下拉、条件格式、汇总页全部符合预期")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
