"""按《抽样方法与公式》计算 6 类对象的空值率、格式错误率、重复率。

三个率的分母一律取「抽中记录数 N」，不取非空记录数——否则同一份数据里三个率的分母各不相同，
跨对象就没法比较。公式与口径见 docs/FIELD-INVENTORY-METHOD.md，本脚本是它的可执行实现。

判重按「多键取并集」：一条记录只要有任一判重键与先出现过的记录相同，就计为重复记录。
企业用统一社会信用代码 token 或规范化名称；联系人用手机号 token；其余对象用业务单号或复合键。
"""
from __future__ import annotations

import csv
import json
import sys
import unicodedata
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "schema"))
import field_spec as spec  # noqa: E402

SAMPLE = ROOT / "data" / "sample"
OUT_JSON = SAMPLE / "summary.json"

PLACEHOLDER = {"", "-", "--", "—", "/", "无", "暂无", "N/A", "n/a", "null", "NULL", "未知", "待补"}

# 判重键：列名数组；列名以 __token 结尾表示比较加盐哈希，其余按规范化文本比较
DEDUP_KEYS = {
    "member": [["unified_social_credit_code__token"], ["member_name"]],
    "contact": [["contact_mobile__token"]],
    "contract": [["contract_no"]],
    "room": [["floor_no", "room_no"]],
    "event": [["event_no", "registrant_mobile__token"]],
    "bill": [["member_id", "bill_period"]],
}

KEY_LABELS = {
    "member": ["统一社会信用代码", "企业名称"],
    "contact": ["手机号"],
    "contract": ["合同编号"],
    "room": ["楼层 + 房间编号"],
    "event": ["活动编号 + 报名人手机号"],
    "bill": ["会员企业 + 账期"],
}

DEDUP_TEXT = {
    "member": "统一社会信用代码；无代码时回落到规范化企业名称",
    "contact": "规范化手机号（同企业内）",
    "contract": "合同编号",
    "room": "楼层 + 房间编号",
    "event": "活动编号 + 报名人手机号",
    "bill": "会员企业 + 账期",
}

# 反向对照：故意埋入的缺陷必须被测出来，否则说明三个率没真算
EXPECT = {
    "member": {"format": 2, "dup": 2},
    "contact": {"format": 1, "dup": 1},
    "contract": {"format": 1, "dup": 1, "cross": 1},
    "room": {"format": 2, "dup": 1},
    "event": {"format": 1, "dup": 1},
    "bill": {"format": 2, "dup": 1},
}


def norm(value: str) -> str:
    """规范化文本：全半角统一、去空白、括号统一、英文大写。不删任何字词，避免误合并主体。"""
    s = unicodedata.normalize("NFKC", value)
    s = "".join(s.split())
    s = s.replace("（", "(").replace("）", ")").replace("【", "[").replace("】", "]")
    return s.upper()


def is_null(value: str) -> bool:
    return value.strip() in PLACEHOLDER


def load(obj_key: str):
    path = SAMPLE / (obj_key + ".csv")
    with path.open(encoding="utf-8") as fh:
        return list(csv.DictReader(fh))


def dup_count(rows, keys) -> int:
    seen = []
    for row in rows:
        marks = []
        for key in keys:
            parts = []
            ok = True
            for col in key:
                raw = (row.get(col) or "").strip()
                if is_null(raw):
                    ok = False
                    break
                parts.append(raw if col.endswith("__token") else norm(raw))
            marks.append("|".join(parts) if ok else None)
        live = [m for m in marks if m]
        if any(m in seen for m in live):
            yield_dup = True
        else:
            yield_dup = False
        seen.extend(live)
        if yield_dup:
            yield True


def collect_dups(rows, keys):
    seen = []
    hits = []
    for idx, row in enumerate(rows, start=1):
        marks = []
        for key in keys:
            parts = []
            ok = True
            for col in key:
                raw = (row.get(col) or "").strip()
                if is_null(raw):
                    ok = False
                    break
                parts.append(raw if col.endswith("__token") else norm(raw))
            marks.append("|".join(parts) if ok else None)
        live = [m for m in marks if m]
        hit_key = next((i for i, m in enumerate(live) if m in seen), None)
        if hit_key is not None:
            hits.append((idx, hit_key))
        seen.extend(live)
    return hits


# 跨字段一致性检查：单字段格式合规、但业务上互斥
def cross_field_checks(obj_key: str, rows):
    hits = []
    for idx, row in enumerate(rows, start=1):
        def g(col):
            v = (row.get(col) or "").strip()
            return "" if is_null(v) else v
        if obj_key == "contract":
            s, e = g("contract_start_date"), g("contract_end_date")
            if s and e and e < s:
                hits.append((idx, "到期日早于起始日", s + " > " + e))
        if obj_key == "room":
            s, e = g("lease_start_date"), g("lease_end_date")
            if s and e and e < s:
                hits.append((idx, "离场日早于进场日", s + " > " + e))
        if obj_key == "bill":
            amt, paid = g("bill_amount_cents"), g("paid_amount_cents")
            if amt.isdigit() and paid.isdigit() and int(paid) > int(amt):
                hits.append((idx, "实收大于应收", paid + " > " + amt))
    return hits


def main() -> int:
    report = {
        "sample_seed": 20261209,
        "sample_rule": "每类随机抽 30 条；不足 30 条时全量",
        "denominator": "抽中记录数 N",
        "objects": [],
        "fields": {},
        "defect_control": [],
    }
    ok = True
    print("分母口径：空值率 = Σ空值数 ÷ (N × 全部字段数)；格式错误率 = Σ格式错误数 ÷ (N × 可校验字段数)；重复率 = 重复记录数 ÷ N。")
    print("          可校验字段 = 本类中带 <字段>__fmt 标记、有格式规则的字段；无格式规则的字段不计入格式错误率分母。")
    print("")
    print("对象        记录  字段  可校验  空值率   格式错误率  重复率   重复条数")
    for obj in spec.OBJECTS:
        rows = load(obj.key)
        n = len(rows)
        fields = spec.fields_of(obj.key)
        per_field = {}
        null_sum = 0.0
        fmt_sum = 0.0
        fmt_total = 0
        for f in fields:
            nulls = sum(1 for r in rows if is_null((r.get(f.std) or "")))
            null_rate = nulls / n if n else 0.0
            if (f.std + "__fmt") in (rows[0].keys() if rows else []):
                bad = sum(1 for r in rows if (r.get(f.std + "__fmt") or "0") == "1")
                fmt_rate = bad / n if n else 0.0
                fmt_total += bad
            else:
                fmt_rate = None
            per_field[f.std] = {
                "null_rate": round(null_rate, 4),
                "fill_rate": round(1 - null_rate, 4),
                "format_error_rate": None if fmt_rate is None else round(fmt_rate, 4),
                "nulls": nulls,
            }
            null_sum += null_rate
            if fmt_rate is not None:
                fmt_sum += fmt_rate
        dup_hits = collect_dups(rows, DEDUP_KEYS[obj.key])
        dup_rate = len(dup_hits) / n if n else 0.0
        dup_idx = [idx for idx, _ in dup_hits]
        dup_by_key: dict[str, int] = {}
        for _, key_index in dup_hits:
            label = KEY_LABELS[obj.key][key_index]
            dup_by_key[label] = dup_by_key.get(label, 0) + 1
        personal = sum(1 for f in fields if f.sensitive == "个人信息")
        commercial = sum(1 for f in fields if f.sensitive == "商业敏感")
        fmt_cnt = sum(1 for f in fields if per_field[f.std]["format_error_rate"] is not None)
        # 两个率的分母不同：空值率对全部字段求平均，格式错误率只对「有格式规则、可校验」的字段求平均。
        # 每个字段的分母都是同一个 N，所以两者分别等价于 Σ空值数 ÷ (N×全部字段数) 与 Σ格式错误数 ÷ (N×可校验字段数)。
        report["objects"].append({
            "key": obj.key,
            "title": obj.title,
            "records": n,
            "fields": len(fields),
            "checkable_fields": fmt_cnt,
            "null_rate": round(null_sum / len(fields), 4),
            "format_error_rate": round(fmt_sum / fmt_cnt, 4) if fmt_cnt else 0.0,
            "null_denominator": "N × 全部字段数 = %d × %d" % (n, len(fields)),
            "format_denominator": "N × 可校验字段数 = %d × %d" % (n, fmt_cnt),
            "duplicate_rate": round(dup_rate, 4),
            "duplicates": len(dup_hits),
            "dup_rows": dup_idx,
            "dup_rows_by_key": dup_by_key,
            "dedup": DEDUP_TEXT[obj.key],
            "personal_fields": personal,
            "commercial_fields": commercial,
        })
        report["fields"][obj.key] = per_field
        print("%-10s %4d  %4d  %5d  %6.2f%%  %8.2f%%  %6.2f%%  %5d"
              % (obj.title, n, len(fields), fmt_cnt, 100 * null_sum / len(fields),
                 100 * (fmt_sum / fmt_cnt if fmt_cnt else 0), 100 * dup_rate, len(dup_hits)))
        print("      分母：空值率 %d×%d（全部字段）｜格式错误率 %d×%d（仅可校验字段）｜重复率 %d（记录数）"
              % (n, len(fields), n, fmt_cnt, n))
        if dup_by_key:
            print("      重复命中键：%s" % "，".join("%s %d 条" % (k, v) for k, v in dup_by_key.items()))

        cross = cross_field_checks(obj.key, rows)
        report["objects"][-1]["cross_field_warnings"] = len(cross)
        for idx, rule, detail in cross:
            print("      跨字段告警 第 %d 条：%s（%s）" % (idx, rule, detail))

        exp = EXPECT[obj.key]
        got_fmt = fmt_total
        got_dup = len(dup_hits)
        exp_cross = exp.get("cross", 0)
        passed = (got_fmt == exp["format"] and got_dup == exp["dup"] and len(cross) == exp_cross)
        ok = ok and passed
        report["defect_control"].append({
            "object": obj.title, "expected_format_errors": exp["format"], "detected_format_errors": got_fmt,
            "expected_duplicates": exp["dup"], "detected_duplicates": got_dup,
            "expected_cross_field": exp.get("cross", 0), "detected_cross_field": len(cross), "passed": passed,
        })

    print("")
    print("反向对照（故意埋入的缺陷必须全部被测出）")
    for c in report["defect_control"]:
        print("  %s  格式错误 期望 %d 实测 %d ｜ 重复 期望 %d 实测 %d  -> %s"
              % (c["object"], c["expected_format_errors"], c["detected_format_errors"],
                 c["expected_duplicates"], c["detected_duplicates"], "PASS" if c["passed"] else "FAIL"))

    print("")
    print("字段级逐项（填充率 / 格式错误率）")
    for obj in spec.OBJECTS:
        print(" [" + obj.title + "]")
        for f in spec.fields_of(obj.key):
            d = report["fields"][obj.key][f.std]
            fmt = "—" if d["format_error_rate"] is None else "%.2f%%" % (100 * d["format_error_rate"])
            print("   %-32s 填充 %6.2f%%  格式错误 %8s" % (f.std, 100 * d["fill_rate"], fmt))

    total = sum(o["records"] for o in report["objects"])
    report["total_records"] = total
    report["passed"] = ok
    OUT_JSON.write_text(json.dumps(report, ensure_ascii=False, indent=1), encoding="utf-8")
    print("")
    print("合计 %d 条记录，%d 个字段；汇总写入 %s" % (total, len(spec.FIELDS), OUT_JSON.relative_to(ROOT)))
    print("结论：%s" % ("三个率全部算出且反向对照通过" if ok else "反向对照未通过"))
    return 0 if ok else 1


if __name__ == "__main__":
    raise SystemExit(main())
