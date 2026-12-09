"""生成 6 类对象的虚构抽样样本（每类 30 条），并模拟「掩码 + 加盐哈希 + 掩码前格式校验」。

为什么是三件套：
1. 盘点表与样本只允许出现掩码值（手机号、证件号只留后 4 位），掩码不可逆；
2. 掩码后无法再做格式校验，所以格式校验必须在掩码前完成，结果以 <字段>__fmt 标记随行带出；
3. 判重要用原始值的等价物，但原始值不能落盘，所以用加盐哈希 token（<字段>__token）比对；盐优先取环境变量
   SAMPLE_SALT，缺省用代码内的公开演示常量（仅对虚构样本安全），因此任何人不设环境变量也能逐字节复算出同一份样本。

本脚本只造虚构数据：企业名、人名、编号全部编造，不指向任何真实主体。
样本里故意埋了缺失、格式错误与重复记录，用来验证三个率确实能被算出来。
"""
from __future__ import annotations

import csv
import hashlib
import os
import random
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "schema"))
import field_spec as spec  # noqa: E402

DEMO_SALT = "sample-demo-salt-v1|20261209|field-inventory"  # 公开演示常量：只用于虚构样本，保证任何人可逐字节复算
SALT = os.environ.get("SAMPLE_SALT") or DEMO_SALT  # 真实数据必须用环境变量覆盖
N = 30
OUT = ROOT / "data" / "sample"

COMPANY_A = ["星垠", "澜渡", "砚川", "临枢", "南屿", "沐野", "青简", "知野", "叙川", "白鹭"]
COMPANY_B = ["科技服务", "咨询", "文化传播", "智能科技", "贸易", "设计", "供应链", "教育科技"]
SURNAME = ["陈", "林", "周", "吴", "郑", "许", "何", "施"]
GIVEN = ["子墨", "雨桐", "嘉禾", "若川", "知远", "静宜", "亦舟", "书宁"]
TEXT = ["三层东侧", "会员专场", "季度例行", "产业链对接", "新会员见面", "场地联合", "资源洽谈"]
INDUSTRY = ["L72", "I65", "M74", "F51", "C38", "R89"]

# 故意埋入的缺陷：(对象, 记录下标, 字段, 缺陷类型)
DEFECTS = [
    ("member", 4, "primary_contact_mobile", "missing"),
    ("member", 9, "primary_contact_mobile", "bad_format"),
    ("member", 14, "unified_social_credit_code", "bad_format"),
    ("member", 12, "unified_social_credit_code", "dup_pair"),
    ("member", 13, "unified_social_credit_code", "dup_pair"),
    ("member", 20, "member_name", "dup_pair"),
    ("member", 21, "member_name", "dup_pair"),
    ("member", 25, "registered_capital_cents", "missing"),
    ("contact", 3, "contact_email", "missing"),
    ("contact", 7, "contact_email", "bad_format"),
    ("contact", 5, "contact_mobile", "dup_pair"),
    ("contact", 6, "contact_mobile", "dup_pair"),
    ("contact", 10, "contact_mobile", "missing"),
    ("contract", 6, "contract_amount_cents", "bad_format"),
    ("contract", 9, "deposit_amount_cents", "missing"),
    ("contract", 17, "contract_no", "dup_pair"),
    ("contract", 18, "contract_no", "dup_pair"),
    ("contract", 2, "contract_end_date", "cross_field"),
    ("room", 2, "room_no", "dup_pair"),
    ("room", 3, "room_no", "dup_pair"),
    ("room", 7, "room_status", "bad_format"),
    ("room", 13, "area_sqm", "bad_format"),
    ("room", 19, "list_price_cents", "missing"),
    ("event", 4, "event_end_at", "missing"),
    ("event", 8, "registrant_mobile", "bad_format"),
    ("event", 10, "registrant_mobile", "dup_pair"),
    ("event", 11, "registrant_mobile", "dup_pair"),
    ("bill", 5, "bill_amount_cents", "bad_format"),
    ("bill", 8, "bill_period", "bad_format"),
    ("bill", 12, "member_id", "dup_pair"),
    ("bill", 13, "member_id", "dup_pair"),
    ("bill", 20, "paid_amount_cents", "missing"),
]

# 判重键字段：不允许随机缺失，否则重复率会被低估
KEY_FIELDS = {
    "member_name", "unified_social_credit_code", "contact_mobile",
    "contract_no", "floor_no", "room_no", "event_no", "registrant_mobile",
    "member_id", "bill_period",
}

# 判重用的 token 字段（只有这几类字段需要可比的等价物）
TOKEN_FIELDS = {
    "unified_social_credit_code",
    "contact_mobile",
    "registrant_mobile",
}

# 需要格式校验的 kind（与 scripts/sample_quality.py 的 RULES 保持一致）
FMT_KINDS = {"uscc", "mobile", "email", "idno", "date", "datetime", "enum", "cents", "bp", "int", "area", "uuid", "bool", "code", "level"}


def token(raw: str) -> str:
    return hashlib.sha256((SALT + raw).encode("utf-8")).hexdigest()[:16]


def mask_mobile(raw: str) -> str:
    return "*" * 8 + raw[-4:]


def mask_docno(raw: str) -> str:
    return "*" * (len(raw) - 4) + raw[-4:]


def mask_email(raw: str) -> str:
    local, _, domain = raw.partition("@")
    return local[0] + "*" * max(len(local) - 1, 3) + "@" + domain


def mask_name(raw: str) -> str:
    return raw[0] + "*" * (len(raw) - 1)


def mask_wechat(raw: str) -> str:
    return "*" * 6 + raw[-4:]


def gen_value(field, rnd: random.Random, idx: int) -> str:
    kind, std = field.kind, field.std
    if kind == "company":
        return COMPANY_A[idx % len(COMPANY_A)] + COMPANY_B[idx % len(COMPANY_B)] + "有限公司"
    if kind == "uscc":
        body = "".join(rnd.choice("0123456789ABCDEFGHJKLMNPQRTUWXY") for _ in range(14))
        return "91" + body + "%02d" % (idx % 97)
    if kind == "industry":
        return rnd.choice(INDUSTRY)
    if kind == "date":
        return "20%02d-%02d-%02d" % (25 + idx % 2, 1 + idx % 12, 1 + idx % 27)
    if kind == "enum":
        return rnd.choice(field.enum)
    if kind == "level":
        return "M%d" % (1 + idx % 5)
    if kind == "cents":
        return str(rnd.randrange(10, 90000) * 100)
    if kind == "bp":
        return "600"
    if kind == "int":
        return str(rnd.randrange(1, 60))
    if kind == "area":
        return "%.1f" % (30 + rnd.randrange(0, 900) / 10)
    if kind == "mobile":
        return "1" + rnd.choice(["35", "36", "38", "52", "86", "88"]) + "".join(rnd.choice("0123456789") for _ in range(8))
    if kind == "email":
        return rnd.choice(["chen", "lin", "zhou", "xu"]) + str(100 + idx) + "@example.com"
    if kind == "idno":
        return "".join(rnd.choice("0123456789") for _ in range(17)) + rnd.choice("0123456789X")
    if kind == "person":
        return rnd.choice(SURNAME) + rnd.choice(GIVEN)
    if kind == "wechat":
        return rnd.choice(["chenfang", "linzhi", "zhouyu", "xujia"]) + str(idx)
    if kind == "uuid":
        return "3f0c2a54-0000-4000-8000-%012d" % (idx + 1)
    if kind == "bool":
        return "是" if idx % 2 == 0 else "否"
    if kind == "datetime":
        return "20%02d-%02d-%02d %02d:%02d" % (25 + idx % 2, 1 + idx % 12, 1 + idx % 27, 9 + idx % 9, 5 * (idx % 12))
    if kind == "file_ref":
        return "OBJ-2026-%04d" % (idx + 1)
    if kind == "text":
        return rnd.choice(TEXT)
    if kind in ("code", "room_no", "seat_no"):
        return gen_code(std or kind, idx)
    raise SystemExit("未定义的取值形态: " + kind)


def gen_code(std: str, idx: int) -> str:
    tpl = {
        "contract_no": "HT-2026-%04d",
        "room_no": "R-3F-%03d",
        "seat_no": "S-3F-012-%02d",
        "event_no": "EV-2026-%03d",
        "registration_no": "RG-2026-%04d",
        "bill_no": "BL-202603-%04d",
        "payment_no": "PAY-20260410-%04d",

        "account_manager": "招商-%03d",
    }.get(std)
    if tpl:
        return tpl % (idx + 1)
    if std == "bill_period":
        return "2026-%02d" % (idx % 12 + 1)
    if std == "facility_flags":
        return "AC,MR"
    if std == "invoice_no":
        return "0" + "".join(str((idx * 7 + i) % 10) for i in range(8))
    return "C-%04d" % (idx + 1)


def masked(field, raw: str) -> str:
    if field.kind == "mobile":
        return mask_mobile(raw)
    if field.kind in ("uscc", "idno"):
        return mask_docno(raw)
    if field.kind == "email":
        return mask_email(raw)
    if field.kind == "person":
        return mask_name(raw)
    if field.kind == "wechat":
        return mask_wechat(raw)
    return raw


def main() -> int:
    rnd = random.Random(20261209)
    OUT.mkdir(parents=True, exist_ok=True)
    summary = {}
    for obj in spec.OBJECTS:
        fields = spec.fields_of(obj.key)
        rows = []
        for idx in range(N):
            row = {}
            for f in fields:
                hit = [d for d in DEFECTS if d[0] == obj.key and d[1] == idx and d[2] == f.std]
                kind = hit[0][3] if hit else None
                if kind == "missing":
                    row[f.std] = ""
                    row[f.std + "__fmt"] = "0"
                    continue
                # 判重键字段必须填满，否则键不成立、重复率会被低估
                fill_p = 1.0 if f.std in KEY_FIELDS else (0.97 if f.required else 0.73)
                if kind != "bad_format" and kind != "cross_field" and rnd.random() > fill_p:
                    row[f.std] = ""
                    row[f.std + "__fmt"] = "0"
                    continue
                if kind == "bad_format":
                    row[f.std] = masked(f, bad_value(f))
                    row[f.std + "__fmt"] = "1"
                    continue
                raw = gen_value(f, rnd, idx)
                row[f.std] = masked(f, raw)
                if f.std in TOKEN_FIELDS:
                    row[f.std + "__token"] = token(raw)
                if f.kind in FMT_KINDS:
                    row[f.std + "__fmt"] = "1" if is_bad(f.std, f.kind, raw, f) else "0"
            rows.append(row)

        # 造重复：把指定记录的关键字段改成与上一条相同
        pairs = {}
        for d in DEFECTS:
            if d[0] == obj.key and d[3] == "dup_pair":
                pairs.setdefault(d[2], []).append(d[1])
        for std_name, idxs in pairs.items():
            src = min(idxs)
            for other in idxs:
                if other == src:
                    continue
                if obj.key == "bill" and std_name == "member_id":
                    rows[other]["member_id"] = rows[src]["member_id"]
                    rows[other]["bill_period"] = rows[src]["bill_period"]
                elif obj.key == "event" and std_name == "registrant_mobile":
                    rows[other]["registrant_mobile"] = rows[src]["registrant_mobile"]
                    rows[other]["registrant_mobile__token"] = rows[src]["registrant_mobile__token"]
                    rows[other]["event_no"] = rows[src]["event_no"]
                elif std_name == "member_id":
                    rows[other]["member_id"] = rows[src]["member_id"]
                elif std_name == "member_name":
                    rows[other]["member_name"] = rows[src]["member_name"]
                elif std_name == "room_no":
                    rows[other]["room_no"] = rows[src]["room_no"]
                    rows[other]["floor_no"] = rows[src]["floor_no"]
                elif std_name == "contract_no":
                    rows[other]["contract_no"] = rows[src]["contract_no"]
                else:
                    rows[other][std_name] = rows[src][std_name]
                    if std_name in TOKEN_FIELDS:
                        rows[other][std_name + "__token"] = rows[src][std_name + "__token"]

        # 跨字段关系：正常记录保持「结束晚于开始」「实收不超过应收」，
        # 只给埋入的跨字段缺陷留出矛盾值（这类错误单字段格式校验发现不了）
        import datetime as _dt

        def shift(value: str, days: int) -> str:
            d = _dt.date.fromisoformat(value) + _dt.timedelta(days=days)
            return d.isoformat()

        for idx, row in enumerate(rows):
            if obj.key == "contract" and row.get("contract_start_date"):
                bad = any(d[0] == obj.key and d[1] == idx and d[3] == "cross_field" for d in DEFECTS)
                row["contract_end_date"] = "2000-01-01" if bad else shift(row["contract_start_date"], 365)
            if obj.key == "room" and row.get("lease_start_date"):
                row["lease_end_date"] = shift(row["lease_start_date"], 365)
            if obj.key == "bill":
                amt = row.get("bill_amount_cents") or ""
                paid = row.get("paid_amount_cents") or ""
                if amt.isdigit() and paid.isdigit():
                    row["paid_amount_cents"] = str(min(int(paid), int(amt)))

        cols = []
        for f in fields:
            cols.append(f.std)
            if f.kind in FMT_KINDS:
                cols.append(f.std + "__fmt")
            if f.std in TOKEN_FIELDS:
                cols.append(f.std + "__token")
        path = OUT / (obj.key + ".csv")
        with path.open("w", encoding="utf-8", newline="") as fh:
            w = csv.DictWriter(fh, fieldnames=cols)
            w.writeheader()
            for row in rows:
                w.writerow({c: row.get(c, "") for c in cols})
        summary[obj.key] = {"rows": len(rows), "cols": len(cols)}
    total = sum(v["rows"] for v in summary.values())
    print("样本生成完成：%d 类，%d 条记录" % (len(summary), total))
    for k, v in summary.items():
        print("  %-9s rows=%d cols=%d" % (k, v["rows"], v["cols"]))
    print("故意埋入缺陷 %d 处（含缺失、格式错误、重复对、跨字段矛盾）" % len(DEFECTS))
    print("判重盐来源：%s；缺省为代码内公开演示常量（虚构样本因此可逐字节复算），真实数据必须用环境变量覆盖" %
          ("环境变量 SAMPLE_SALT" if os.environ.get("SAMPLE_SALT") else "公开演示常量"))
    return 0


def bad_value(f):
    if f.std == "bill_period":
        return "2026年3月"
    table = {
        "mobile": "1380000000",
        "uscc": "91310000MA1FL2X7",
        "email": "lin@@example.com",
        "cents": "1,200,000.41",
        "enum": "临时占用",
        "area": "86.55",
        "date": "2026-13-45",
    }
    return table.get(f.kind, "BAD")


# 个别字段有比 kind 更窄的格式契约（例如账期必须是 YYYY-MM）
FIELD_RULES = {
    "bill_period": r"\d{4}-\d{2}",
    "contract_no": r"HT-\d{4}-\d{4}",
    "room_no": r"R-\d{1,2}F-\d{3}",
    "seat_no": r"S-\d{1,2}F-\d{3}-\d{2}",
    "invoice_no": r"0\d{8}",
}


def is_bad(std: str, kind: str, raw: str, f=None) -> bool:
    import re

    if std in FIELD_RULES:
        return not re.fullmatch(FIELD_RULES[std], raw)
    if kind == "uscc":
        return not re.fullmatch(r"[0-9A-HJ-NPQRTUWXY]{18}", raw)
    if kind == "mobile":
        return not re.fullmatch(r"1[3-9]\d{9}", raw)
    if kind == "email":
        return not re.fullmatch(r"[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", raw)
    if kind == "idno":
        return not re.fullmatch(r"\d{17}[\dX]", raw)
    if kind == "date":
        return not re.fullmatch(r"\d{4}-\d{2}-\d{2}", raw)
    if kind == "datetime":
        return not re.fullmatch(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}", raw)
    if kind == "enum":
        return raw not in (f.enum if f else ())
    if kind == "cents":
        return not re.fullmatch(r"\d+", raw)
    if kind == "bp":
        return not re.fullmatch(r"\d{1,4}", raw)
    if kind == "int":
        return not re.fullmatch(r"-?\d+", raw)
    if kind == "area":
        return not re.fullmatch(r"\d+\.\d", raw)
    if kind == "uuid":
        return not re.fullmatch(r"[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}", raw)
    if kind == "bool":
        return raw not in ("是", "否")
    if kind == "level":
        return not re.fullmatch(r"M[1-5]", raw)
    if kind == "code":
        return not re.fullmatch(r"[A-Za-z0-9\-\u4e00-\u9fa5,]{2,40}", raw)
    return False

if __name__ == "__main__":
    raise SystemExit(main())
