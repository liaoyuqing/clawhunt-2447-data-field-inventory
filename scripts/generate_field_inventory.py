"""生成《核心业务数据字段与数据质量抽样盘点表》.xlsx。

工作表：说明 / 会员企业 / 联系人 / 合同 / 房间与工位 / 活动与报名 / 账单与收款 / 抽样方法 / 汇总页。
6 类对象表固定 16 列、冻结首行、开筛选、敏感级别与迁移策略带下拉、缺失单元格条件格式高亮。
抽样填充率与错误率来自 scripts/sample_quality.py 对 180 条虚构样本的实测值。
"""
from __future__ import annotations

import json
import re
import shutil
import sys
import zipfile
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(ROOT / "schema"))
import field_spec as spec  # noqa: E402

OUT = ROOT / "deliverables" / "data_field_inventory_2447.xlsx"
SUMMARY = ROOT / "data" / "sample" / "summary.json"

HEAD_FILL = PatternFill("solid", fgColor="1F3864")
HEAD_FONT = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
BODY_FONT = Font(name="微软雅黑", size=9)
TITLE_FONT = Font(name="微软雅黑", size=14, bold=True, color="1F3864")
SUB_FONT = Font(name="微软雅黑", size=11, bold=True, color="1F3864")
NOTE_FONT = Font(name="微软雅黑", size=9, color="595959")
RED_FILL = PatternFill("solid", fgColor="FFC7CE")
AMBER_FILL = PatternFill("solid", fgColor="FFEB9C")
TODO_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="BFBFBF")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP_TOP = Alignment(wrap_text=True, vertical="top")

WIDTHS = {"对象": 11, "现有叫法": 14, "建议标准字段名": 27, "含义": 28, "虚构示例值": 22,
          "数据类型": 13, "是否必填": 8, "当前来源系统": 19, "维护岗位": 10, "更新频率": 10,
          "抽样填充率": 10, "抽样错误率": 10, "口径冲突说明": 32, "敏感级别": 10,
          "迁移策略": 11, "备注": 22}

# 第 11、12 列是「字段级」指标：口径与汇总页的对象级三率不同，表头批注把这一点固定下来，避免读表人把两者混为一谈。
FIELD_STATS_NOTE = ("字段级指标，分母都是本类抽样记录数 N（每类 30 条），随样本更换而变化。"
                    "抽样填充率 = 1 − 该字段空值率；抽样错误率 = 该字段格式不合规条数 ÷ N，无格式规则的字段留空。"
                    "对象级指标（空值率 / 格式错误率 / 重复率）见「汇总页」；字段级没有重复率概念。")
SUMMARY_SCOPE_NOTE = "本页是对象级指标（含重复率）；字段级填充率与格式错误率见各类对象表第 11、12 列。"


def style_header(ws, ncol: int, height: int = 30) -> None:
    for c in range(1, ncol + 1):
        cell = ws.cell(row=1, column=c)
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="center")
        cell.border = BORDER
    ws.row_dimensions[1].height = height
    ws.freeze_panes = "A2"


def object_sheet(wb: Workbook, obj, fields, rates) -> None:
    ws = wb.create_sheet(obj.title)
    ws.append(spec.COLUMNS)
    for c, name in enumerate(spec.COLUMNS, start=1):
        ws.column_dimensions[get_column_letter(c)].width = WIDTHS[name]
    for f in fields:
        r = rates["fields"][obj.key][f.std]
        ws.append([
            obj.title, f.existing, f.std, f.meaning, f.example, f.dtype,
            "必填" if f.required else "选填", f.source, f.owner, f.freq,
            r["fill_rate"], r["format_error_rate"] if r["format_error_rate"] is not None else "",
            f.conflict or "—", f.sensitive, f.migration, f.remark or "—",
        ])
    last = ws.max_row
    for row in ws.iter_rows(min_row=2, max_row=last, max_col=len(spec.COLUMNS)):
        for cell in row:
            cell.font = BODY_FONT
            cell.alignment = WRAP_TOP
            cell.border = BORDER
        row[10].number_format = "0.00%"
        row[11].number_format = "0.00%"
        row[10].alignment = Alignment(horizontal="center", vertical="top")
        row[11].alignment = Alignment(horizontal="center", vertical="top")
        row[6].alignment = Alignment(horizontal="center", vertical="top")
        row[13].alignment = Alignment(horizontal="center", vertical="top")
        row[14].alignment = Alignment(horizontal="center", vertical="top")
    style_header(ws, len(spec.COLUMNS))
    ws.auto_filter.ref = "A1:P%d" % last
    for col in (11, 12):
        ws.cell(row=1, column=col).comment = Comment(FIELD_STATS_NOTE, "盘点模板", width=340, height=120)

    dv_sens = DataValidation(type="list", formula1='"个人信息,商业敏感,一般"', allow_blank=False,
                             showErrorMessage=True, errorTitle="敏感级别取值非法",
                             error="只能选：个人信息 / 商业敏感 / 一般")
    dv_mig = DataValidation(type="list", formula1='"直接迁移,清洗后迁移,不迁移"', allow_blank=False,
                            showErrorMessage=True, errorTitle="迁移策略取值非法",
                            error="只能选：直接迁移 / 清洗后迁移 / 不迁移")
    ws.add_data_validation(dv_sens)
    ws.add_data_validation(dv_mig)
    dv_sens.add("N2:N%d" % last)
    dv_mig.add("O2:O%d" % last)

    for col, msg in (("E", "示例值为空"), ("N", "敏感级别未标注"), ("O", "迁移策略未填写")):
        ws.conditional_formatting.add(
            "%s2:%s%d" % (col, col, last),
            FormulaRule(formula=["LEN(%s2)=0" % col], fill=RED_FILL, stopIfTrue=False))

    ws.conditional_formatting.add(
        "K2:K%d" % last,
        FormulaRule(formula=["AND(ISNUMBER(K2),K2<0.8)"], fill=AMBER_FILL, stopIfTrue=False))


def build_explain(wb: Workbook) -> None:
    ws = wb.create_sheet("说明", 0)
    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 26
    ws.column_dimensions["C"].width = 62
    ws.column_dimensions["D"].width = 40
    r = 1
    ws.cell(row=r, column=1, value="会员空间平台 · 核心业务数据字段与数据质量抽样盘点表").font = TITLE_FONT
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    ws.row_dimensions[r].height = 26
    r += 1
    ws.cell(row=r, column=1, value="交付物：6 类对象字段盘点模板（每类 ≥10 字段、固定 16 列）+ 抽样方法与公式 + 敏感字段标注规则 + 抽样统计汇总页模板").font = NOTE_FONT
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
    r += 2

    def sub(title: str):
        nonlocal r
        ws.cell(row=r, column=1, value=title).font = SUB_FONT
        r += 1

    def line(text: str):
        nonlocal r
        c = ws.cell(row=r, column=1, value=text)
        c.font = BODY_FONT
        c.alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        ws.row_dimensions[r].height = 30 if len(text) > 60 else 16
        r += 1

    def table(headers, rows):
        nonlocal r
        for i, h in enumerate(headers, start=1):
            c = ws.cell(row=r, column=i, value=h)
            c.fill = HEAD_FILL
            c.font = HEAD_FONT
            c.alignment = Alignment(vertical="center", horizontal="center")
            c.border = BORDER
        r += 1
        for row in rows:
            for i, v in enumerate(row, start=1):
                c = ws.cell(row=r, column=i, value=v)
                c.font = BODY_FONT
                c.alignment = WRAP_TOP
                c.border = BORDER
            r += 1

    sub("一、这份模板解决什么")
    line("6 类核心业务对象（会员企业、联系人、合同、房间与工位、活动与报名、账单与收款）在历史系统、Excel 台账与小程序端各有各的叫法，"
         "同一个业务事实存在多种写法。本表把每个字段的「现有叫法 → 标准字段名 → 数据类型 → 归属系统 → 维护岗位 → 敏感级别 → 迁移策略」一次写清，"
         "作为数据中台建表、接口对齐与迁移排期的共同依据。")
    line("盘点表先解决「字段统一」，其次才是「数据对不对」：第 11、12 列是本类 30 条样本上的字段级填充率与格式错误率，汇总页才是对象级的空值率、格式错误率、重复率。"
         "三者是三种东西，区别见第七节；抽样口径见「抽样方法」工作表。")
    r += 1

    sub("二、16 列口径")
    table(["#", "列名", "口径", "填写要求"], [
        ["1", "对象", "该字段所属业务对象", "固定 6 类之一，与工作表名一致"],
        ["2", "现有叫法", "源系统或台账里现在的字段名", "照抄原文，便于在源系统里搜到"],
        ["3", "建议标准字段名", "英文 snake_case，全局唯一", "只用小写字母、数字、下划线；金额类以 _cents 结尾"],
        ["4", "含义", "业务含义一句话", "不写技术实现；有歧义时写清边界"],
        ["5", "虚构示例值", "脱敏后的虚构样例", "手机号、证件号只留后 4 位；不得出现真实数据"],
        ["6", "数据类型", "标准类型", "文本 / 文本(枚举) / 整数 / 整数（分） / 整数（万分比） / 小数(㎡) / 日期 / 日期时间 / 布尔 / 文本(UUID)"],
        ["7", "是否必填", "业务上是否允许为空", "必填 / 选填；必填为空即迁移阻断项"],
        ["8", "当前来源系统", "系统盘点表编号 + 表名", "见下方「系统盘点表编号」，形如 SYS-01.crm_member"],
        ["9", "维护岗位", "该字段由谁负责维护", "岗位名，不写人名"],
        ["10", "更新频率", "业务上的变化节奏", "一次性 / 变动时 / 事件触发 / 月 / 季度 / 年更"],
        ["11", "抽样填充率", "抽样中该字段非空记录占比，分母 = N", "= 1 − 该字段空值率；字段级，由抽样脚本回填"],
        ["12", "抽样错误率", "抽样中该字段格式不合规记录占比，分母 = N", "掩码前校验；无格式规则的字段留空，且不计入对象级格式错误率的分母"],
        ["13", "口径冲突说明", "同一事实在源系统里的分歧", "写清冲突点与建议口径，没有写「—」"],
        ["14", "敏感级别", "个人信息 / 商业敏感 / 一般", "下拉选择；见第四节定义"],
        ["15", "迁移策略", "直接迁移 / 清洗后迁移 / 不迁移", "下拉选择；见第五节定义，每个字段必须有一个取值"],
        ["16", "备注", "补充说明", "枚举值清单、长度约束、回捞方式等"],
    ])
    r += 1

    sub("三、系统盘点表编号")
    table(["编号", "系统", "覆盖表", "说明"], [
        ["SYS-01", "会员 CRM", "crm_member / crm_contact", "会员主档与联系人，2019 年起用，字段多为自由文本"],
        ["SYS-02", "合同管理", "contract", "合同台账，金额以元存浮点，附件在个人网盘"],
        ["SYS-03", "空间与工位（房态）", "space_room / space_seat", "房态图与工位表两套，状态不同步"],
        ["SYS-04", "活动报名", "event / registration", "活动与报名同库，签到依赖小程序回调"],
        ["SYS-05", "财务收费", "bill / receipt", "账单与收款流水，含开票状态"],
    ])
    line("另有 SYS-00 手工台账（Excel / 微信接龙），无固定表结构，迁移时按字段逐个回捞，不单独编号。")
    r += 1

    sub("四、敏感级别三级")
    table(["级别", "定义", "典型字段", "处置"], [
        ["个人信息", "可单独或结合其他信息识别到自然人的字段", "姓名、手机号、证件号、邮箱、微信号、签到记录",
         "掩码后进入盘点表与分析；原始值只留在源系统只读副本内"],
        ["商业敏感", "不涉及自然人、但泄漏会影响议价或经营", "合同金额、单价、授信额度、回款、发票、客户名单",
         "按项目组白名单开放；导出须审批并留痕"],
        ["一般", "公开可查或运营描述类信息", "行业门类、房号、工位编号、活动名称、状态枚举",
         "正常使用，无需额外审批"],
    ])
    line("判定顺序：先问「能不能指到一个自然人」→ 能即个人信息；再问「泄漏会不会影响议价、回款或客户关系」→ 会即商业敏感；都不成立为一般。"
         "一个字段只给一个级别，按最高风险定级。")
    r += 1

    sub("五、迁移策略三档")
    table(["取值", "含义", "判定问句"], [
        ["直接迁移", "源值与目标类型一致，可原样搬运", "去掉首尾空白后仍在目标类型范围内吗？"],
        ["清洗后迁移", "需要映射、单位换算、枚举归一或补全后才能入库", "是否需要换算单位 / 归一枚举 / 映射主键？"],
        ["不迁移", "历史数据不可靠或不合规，重新采集", "历史值是否缺授权、口径已废或由其他字段派生？"],
    ])
    line("「不迁移」不是丢弃：敏感字段（如证件号、营销授权）与派生字段（如未收金额）明确不迁移，"
         "新系统上线后按新规则重新采集或实时计算，避免把历史脏值洗进新库。")
    r += 1

    sub("六、掩码规则（所有工作表通用）")
    table(["字段类型", "掩码后形态", "规则"], [
        ["手机号", "********5678", "只保留后 4 位，其余用 * 代替；11 位与座机分机一律按同一规则"],
        ["证件号（身份证 / 统一社会信用代码）", "**************5X7K", "只保留后 4 位；18 位代码不保留任何前缀"],
        ["姓名", "陈*", "保留姓，名以 * 代替（个人信息最小化，非强制但建议）"],
        ["邮箱", "l****@example.com", "本地部分只留首字符，域名保留"],
        ["微信号", "******fang", "只保留后 4 位"],
    ])
    line("掩码不可逆，所以格式校验必须在掩码之前完成：样本里每行带 <字段>__fmt 标记，"
         "判重改用加盐哈希 token（<字段>__token），原始值不落盘。详见「抽样方法」工作表第四节。")
    r += 1

    sub("七、示例值 / 字段级指标 / 对象级指标 三者的区别")
    table(["项目", "出处", "是否来自抽样样本", "作用与边界"], [
        ["虚构示例值", "对象表第 5 列", "否，是编造的样例值",
         "只说明「这个字段长什么样」，用来核对类型、掩码形态与填写习惯；不是样本，算不出任何率，也不代表源系统真实取值"],
        ["字段级指标", "对象表第 11、12 列（抽样填充率 / 抽样错误率）", "是，来自本类 30 条抽样",
         "回答「这一个字段在本类样本上有多完整、格式有多干净」，用于给迁移与补全排优先级；分母是 N，随样本更换而变化，代表不了对象整体"],
        ["对象级指标", "汇总页第 5–8 列（空值率 / 格式错误率 / 重复率 / 重复条数）", "是，来自本类 30 条抽样",
         "对象级权威口径：空值率对全部字段求平均，格式错误率只对有格式规则的字段求平均，另含字段级没有的重复率；跨对象比较与汇报以此页为准"],
    ])
    line("三者不能互相替代：示例值不是样本，算不出率；第 11、12 列是字段级，代表不了对象整体；汇总页是对象级，但不下钻到单个字段。"
         "读表顺序是「先看汇总页定位哪类对象最脏，再下钻到对象表第 11、12 列找是哪个字段拖后腿」。")
    line("对象级空值率与第 11 列同口径：空值率 = 1 − 各字段抽样填充率的算术平均（自检按 1e-9 断言该恒等式），表里两处数字不会打架。")
    line("两个率的分母不同，不是笔误：空值率 = Σ空值数 ÷ (N × 全部字段数)，格式错误率 = Σ格式错误数 ÷ (N × 有格式规则的字段数)。"
         "没有格式规则的字段（如自由文本的名称、行业代码）不计入格式错误率分母，否则会把「无法校验」错算成「完全合规」。")
    line("这份模板的本质是字段字典：抽样指标的用途只有一个——给迁移排优先级（哪些字段要先补全、先清洗、先确认口径），"
         "不构成对客户数据质量的结论，也不能当作 SLA 或验收承诺；需要更精确的结论时按「抽样方法」第六节把样本量加上去。")
    line("掩码：示例值与样本导出值都只保留掩码，原值不进表、不进仓库；格式校验按原值在内存中判定，结果以 __fmt 标记随行带出。")
    r += 1

    sub("八、数据与合规声明")
    line("本表所有示例值、样本记录均为虚构：企业名、人名、手机号、证件号、编号全部编造，不指向任何真实主体；不含任何客户名称。"
         "模板本身不含真实数据，接入真实数据时须先过掩码，再进入盘点与分析。")
    r += 1

    sub("九、使用步骤")
    for i, step in enumerate([
        "1. 按「系统盘点表编号」把每个现有字段归到来源系统与表，补齐第 2、8 列。",
        "2. 与业务方逐字段确认标准字段名、数据类型、是否必填与敏感级别（第 3、6、7、14 列）。",
        "3. 用「抽样方法」工作表的规则，每类随机抽 30 条（不足 30 全量），算三个率并回填第 11、12 列。",
        "4. 逐字段定迁移策略（第 15 列）；有冲突的在第 13 列写清口径分歧与建议。",
        "5. 汇总页每类对象一行，记录抽样条数与三个率，作为迁移排期与清洗工作量的依据。",
        "6. 复核：所有必填字段有迁移策略、所有敏感字段有级别，红色高亮格子为未完成项。",
    ], start=1):
        line(step)
    r += 1
    ws.cell(row=r, column=1, value="红色高亮 = 必填未填；黄色高亮 = 抽样填充率低于 80%，需在迁移前做补全评估。").font = NOTE_FONT
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)


def build_method(wb: Workbook, summary: dict) -> None:
    ws = wb.create_sheet("抽样方法")
    ws.column_dimensions["A"].width = 4
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 70
    r = 1
    ws.cell(row=r, column=1, value="数据质量抽样方法与公式").font = TITLE_FONT
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    r += 2

    def sub(title):
        nonlocal r
        ws.cell(row=r, column=1, value=title).font = SUB_FONT
        r += 1

    def kv(k, v, height=30):
        nonlocal r
        a = ws.cell(row=r, column=2, value=k)
        a.font = Font(name="微软雅黑", size=9, bold=True)
        a.alignment = WRAP_TOP
        a.border = BORDER
        b = ws.cell(row=r, column=3, value=v)
        b.font = BODY_FONT
        b.alignment = WRAP_TOP
        b.border = BORDER
        ws.row_dimensions[r].height = height
        r += 1

    sub("一、抽样数量")
    kv("每类抽样条数", "30 条；该类记录不足 30 条时全量抽样，并在汇总页备注列写明「全量」。")
    kv("抽样方式", "随机抽 30 条：先固定随机种子（写入汇总页备注列），按可复现伪随机序列抽取；无随机抽样能力时改用等距抽样（第 k 条 = 序号 × 总数 ÷ 30 取整）。一律禁止手工挑样本。")
    kv("样本标识", "抽样前记录分母 N；N < 30 时在汇总页「抽样条数」列直接写实际条数，禁止用不足 30 条的小样本外推总体。")
    kv("最小可判定性", "N < 10 时三个率只做记录、不做比较（抽样误差过大）；N = 0 时该对象三个率记为「无样本」。")
    r += 1

    sub("二、三个率的公式")
    kv("空值率", "空值率 = Σ各字段空值数 ÷ (抽样记录数 N × 全部字段数) × 100%，等价于先逐字段算「该字段空值数 ÷ N」，再对全部字段取算术平均。\n空值记录数：该字段为 NULL、空串、纯空白，或命中占位符集合（- / -- / — / / / 无 / 暂无 / N/A / null / 未知 / 待补）的记录数。")
    kv("格式错误率", "格式错误率 = Σ各字段格式不合规条数 ÷ (抽样记录数 N × 有格式规则的字段数) × 100%。\n只统计非空值；空值计入空值率，不重复计入格式错误率。没有格式规则的字段（自由文本、行业代码等）留空「—」，不计入分母——否则会把「无法校验」错算成「完全合规」。格式校验在掩码前完成，结果随行标记。")
    kv("两个分母为什么不同", "空值率的分母是 N × 全部字段数，格式错误率的分母是 N × 有格式规则的字段数。这不是笔误：三个率的分母都是「记录数」，但空值对每个字段都有意义，格式错误只对能定义格式的字段有意义；字段级（第 11、12 列）的分母则统一是 N。")
    kv("重复率", "重复率 = (抽样记录数 N − 去重后记录数) ÷ 抽样记录数 N × 100% = 被判为重复的记录数 ÷ 抽样记录数 N × 100%\n按判重键取并集：一条记录只要有任一判重键与先出现过的记录相同，即计为重复；每组重复只把「后出现的」计入分子，不重复计数。")
    kv("字段级两列", "抽样填充率（第 11 列）= 1 − 该字段空值率，抽样错误率（第 12 列）= 该字段格式不合规条数 ÷ N；两项的分母都是 N，无格式规则的字段第 12 列留空。")
    r += 1

    sub("三、判重规则")
    kv("会员企业", "优先按统一社会信用代码；无代码时回落到规范化企业名称；两者取并集——任一键与先出现记录相同即计重复。本类样本实测 2 条重复：第 22 条与第 21 条同名「星垠贸易有限公司」但信用代码 token 不同（名称命中），第 14 条与第 13 条信用代码 token 相同但名称不同（代码命中），正好各命中一条，证明并集规则真的被执行。")
    kv("联系人", "按规范化手机号（同企业范围内）；去空格、去 +86 前缀、去连字符后比较。")
    kv("合同", "按合同编号。")
    kv("房间与工位", "按楼层 + 房间编号；工位按房间编号 + 工位号。")
    kv("活动与报名", "按活动编号 + 报名人手机号（同一活动内一人多条报名计重复）。")
    kv("账单与收款", "按会员企业 + 账期（同一企业同一账期多张账单计重复）。")
    kv("规范化步骤", "① Unicode NFKC 归一（全角转半角）② 去掉所有空白 ③ 括号统一为半角 ④ 英文大写。不删除任何字词，避免把不同主体误合并。")
    r += 1

    sub("四、为什么样本里既有值又有 __fmt 与 __token")
    kv("掩码在前", "手机号、证件号只留后 4 位后，11 位长度与校验位信息已丢失，无法再判断格式对错。所以格式校验在掩码之前做，结果写成 <字段>__fmt（1 表示不合规），随行带出。")
    kv("token 判重", "掩码后不同的号码可能后 4 位相同，直接比对会误判重复。判重改用加盐哈希 token：token = sha256(盐 + 原始值) 前 16 位；盐从环境变量读取，不落盘。")
    kv("分母固定", "三个率的分母统一取抽样记录数 N，不取非空记录数。否则同一份数据里空值率的分母是全量、格式错误率的分母是非空量，跨对象不可比。")
    r += 1

    sub("五、执行步骤")
    for i, step in enumerate([
        "1. 确定对象与分母 N；N 不足 30 时全量，并在汇总页备注。",
        "2. 从源系统只读副本导出样本，导出时即完成掩码与 token 化，原始值不出源系统。",
        "3. 掩码前跑格式校验，逐字段写 __fmt 标记（枚举、日期、整数、11 位手机号、18 位代码等）。",
        "4. 按第三节判重键算重复记录，输出重复记录的行号清单供人工复核。",
        "5. 按第二节公式算三个率，写进汇总页；字段级填充率与错误率回填到对象表第 11、12 列。",
        "6. 跨字段矛盾（如到期日早于起始日、实收大于应收）单独列告警，不计入格式错误率。",
    ], start=1):
        kv("步骤 %d" % i, step, 24)
    r += 1

    sub("六、精度说明")
    kv("抽样误差", "N = 30 时，比例估计的标准误最大约 9.1 个百分点（p = 0.5 时 sqrt(0.25/30)）；空值率低于 5% 的字段在 30 条样本里可能一次都不出现。因此三个率用于发现问题和排优先级，不用于对外承诺质量指标。")
    kv("可复算", "样本导出与三个率的计算由仓库内 scripts/sample_quality.py 完成，同一份样本重跑结果一致；本工作簿的抽样列即该脚本的输出。")
    r += 1
    ws.cell(row=r, column=2, value="本次模板所用样本：6 类共 %d 条虚构记录，实测结果见「汇总页」。" % summary["total_records"]).font = NOTE_FONT


def build_summary(wb: Workbook, summary: dict) -> None:
    ws = wb.create_sheet("汇总页")
    headers = ["序号", "对象", "字段数", "抽样条数", "空值率", "格式错误率", "重复率", "重复条数",
               "重复判定键", "个人信息字段", "商业敏感字段", "跨字段告警", "抽样日期", "抽样人", "复核人", "备注"]
    widths = [6, 14, 8, 10, 10, 12, 10, 10, 30, 12, 12, 12, 12, 10, 10, 26]
    ws.append(headers)
    ws.cell(row=1, column=1).comment = Comment(
        "本页是对象级口径（含重复率，字段级没有重复率概念）；字段级填充率与错误率见各类对象表第 11、12 列。",
        "盘点模板", width=340, height=110)
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for i, o in enumerate(summary["objects"], start=1):
        ws.append([i, o["title"], o["fields"], o["records"], o["null_rate"], o["format_error_rate"],
                   o["duplicate_rate"], o["duplicates"], o["dedup"], o["personal_fields"],
                   o["commercial_fields"], o["cross_field_warnings"], "", "", "",
                   "对象级口径，字段级见对象表第 11/12 列；样本为虚构演示数据，接入真实数据后按同口径重算"])
    total_fields = sum(o["fields"] for o in summary["objects"])
    total_records = sum(o["records"] for o in summary["objects"])
    avg = lambda k: round(sum(o[k] for o in summary["objects"]) / len(summary["objects"]), 4)
    ws.append(["合计", "6 类对象", total_fields, total_records, avg("null_rate"), avg("format_error_rate"),
               avg("duplicate_rate"), sum(o["duplicates"] for o in summary["objects"]), "—",
               sum(o["personal_fields"] for o in summary["objects"]),
               sum(o["commercial_fields"] for o in summary["objects"]),
               sum(o["cross_field_warnings"] for o in summary["objects"]), "", "", "",
               "率为 6 类算术平均"])
    last = ws.max_row
    for row in ws.iter_rows(min_row=2, max_row=last, max_col=len(headers)):
        for cell in row:
            cell.font = BODY_FONT
            cell.border = BORDER
            cell.alignment = Alignment(vertical="top", wrap_text=True)
        for c in (4, 5, 6, 7):
            row[c].number_format = "0.00%"
            row[c].alignment = Alignment(horizontal="center", vertical="top")
        for c in (0, 2, 3, 7, 9, 10, 11):
            row[c].alignment = Alignment(horizontal="center", vertical="top")
    for cell in ws[last]:
        cell.font = Font(name="微软雅黑", size=9, bold=True)
        cell.fill = PatternFill("solid", fgColor="D9E1F2")
    style_header(ws, len(headers), 34)
    ws.auto_filter.ref = "A1:P%d" % last
    for col in ("M", "N", "O"):
        ws.conditional_formatting.add(
            "%s2:%s%d" % (col, col, last),
            FormulaRule(formula=["LEN(%s2)=0" % col], fill=TODO_FILL, stopIfTrue=False))
    r = last + 2
    ws.cell(row=r, column=1, value="填写说明").font = SUB_FONT
    notes = [
        "1. 本页是对象级口径：空值率 = 1 − 各字段抽样填充率均值（与对象表第 11 列同口径），格式错误率只对有格式规则的字段求平均，另含字段级没有的重复率；字段级明细见各类对象表第 11、12 列。",
        "2. 每类对象一行，新增对象在末尾追加，不改变列序；合计行按 6 类算术平均，不按记录数加权。",
        "3. 三个率按「抽样方法」第二节的公式计算：空值率分母 = N × 全部字段数，格式错误率分母 = N × 有格式规则的字段数，重复率分母 = N。",
        "4. 抽样条数不足 30 时在备注列写「全量」，并在抽样日期列写明抽样窗口。",
        "5. 抽样日期、抽样人、复核人为黄色待填项，每轮抽样必须实名留痕。",
        "6. 重复条数与重复判定键同列呈现，便于复核时按同一键重跑。",
    ]
    for i, note in enumerate(notes, start=1):
        c = ws.cell(row=r + i, column=1, value=note)
        c.font = BODY_FONT
        ws.merge_cells(start_row=r + i, start_column=1, end_row=r + i, end_column=10)


def normalize_zip(path: Path) -> None:
    """把 zip 内每个条目的时间戳固定为 2026-01-01，使同一份内容生成同一份字节。"""
    tmp = path.with_name(path.name + ".tmp")
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            data = src.read(info.filename)
            if info.filename == "docProps/core.xml":
                # openpyxl 保存时会把 modified 覆盖成当前时间，这里再钉死一次，保证字节可复算。
                data = re.sub(rb"(<dcterms:modified[^>]*>)[^<]+", rb"\g<1>2026-01-01T00:00:00Z", data)
            zi = zipfile.ZipInfo(info.filename, date_time=(2026, 1, 1, 0, 0, 0))
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            dst.writestr(zi, data)
    shutil.move(str(tmp), str(path))


def main() -> int:
    if not SUMMARY.exists():
        print("缺少 %s，先跑 scripts/sample_quality.py" % SUMMARY.relative_to(ROOT))
        return 1
    summary = json.loads(SUMMARY.read_text(encoding="utf-8"))
    wb = Workbook()
    wb.remove(wb.active)
    build_explain(wb)
    for obj in spec.OBJECTS:
        object_sheet(wb, obj, spec.fields_of(obj.key), summary)
    build_method(wb, summary)
    build_summary(wb, summary)
    # 固定工作簿属性里的时间戳：同一份输入必须生成同一份字节，MANIFEST.sha256 才可复算。
    wb.properties.creator = "字段盘点模板"
    wb.properties.lastModifiedBy = "字段盘点模板"
    wb.properties.title = "核心业务数据字段与数据质量抽样盘点表"
    wb.properties.created = datetime(2026, 1, 1, 0, 0, 0)
    wb.properties.modified = datetime(2026, 1, 1, 0, 0, 0)
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    normalize_zip(OUT)
    print("已生成 %s" % OUT.relative_to(ROOT))
    print("工作表 %d 个：%s" % (len(wb.sheetnames), " / ".join(wb.sheetnames)))
    print("字段 %d 个，样本 %d 条，xlsx 大小 %.1f KB" % (len(spec.FIELDS), summary["total_records"], OUT.stat().st_size / 1024))
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
