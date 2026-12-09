# 核心业务数据字段与数据质量抽样盘点表

面向商务会员空间（约 100 家会员企业）的数据字段盘点模板：把 6 类核心业务对象在历史系统、Excel 台账、
小程序端各自不同的叫法，收敛成一套带标准字段名、数据类型、敏感级别与迁移策略的字段字典，
并用一套可复算的抽样口径给出数据质量基线。

- **6 类对象**：会员企业、联系人、合同、房间与工位（房态）、活动与报名、账单与收款
- **87 个字段**，每个字段固定 16 列口径
- **180 条虚构样本**，三个率（空值率 / 格式错误率 / 重复率）由脚本实算，不是手写数字
- **9 个工作表**：说明 + 6 类对象 + 抽样方法 + 汇总页
- **逐字节清单**：`MANIFEST.sha256` 覆盖全部交付文件，`scripts/verify_manifest.py` 可一键复核

## 交付物

| 文件 | 说明 |
| --- | --- |
| `deliverables/data_field_inventory_2447.xlsx` | 盘点表本体：9 个工作表、冻结首行、筛选、敏感级别与迁移策略下拉、缺失高亮 |
| `docs/FIELD-INVENTORY-METHOD.md` | 抽样方法与三个率的公式、判重规则、分母口径、精度边界 |
| `docs/SENSITIVE-FIELD-RULES.md` | 敏感字段三级标注规则与掩码规则（手机号、证件号只留后 4 位） |
| `preview/member_enterprise.csv` | 「会员企业」工作表 CSV 预览（从 xlsx 读回导出，不是另写一份） |
| `schema/field_spec.py` | 87 个字段的 16 列规格，唯一来源：生成器、抽样脚本、自检脚本都只读它 |
| `scripts/*.py` | 造样本、算三个率、生成 xlsx、读回自检、导出预览、刷新清单、一键串联 |
| `MANIFEST.sha256` | 全部交付文件的逐字节清单（`<sha256>  <相对路径>`），可直接 `sha256sum -c` |
| `docs/checks/*.log` | 每一步的原始输出（含反向对照结果） |

## 环境与依赖

- Python 3.11+（本仓库在 3.11.9 上实测）
- 唯一运行期依赖：`openpyxl==3.1.5`
- 不需要数据库、缓存、外部服务；不引入任何向境外发送数据的第三方 SDK

```bash
python -m pip install -r requirements.txt
```

## 一键运行

```bash
python scripts/run_all.py
```

预期输出 5 行 `OK scripts/xxx.py exit=0`，第 6 步刷新并核对 `MANIFEST.sha256`，最后一行 `全部 6 步通过`，退出码 0。
第 6 步之后再跑 `python scripts/verify_manifest.py`，应当直接通过——清单与产物总是同步刷新。

分步执行：

```bash
python scripts/make_sample_data.py          # 造 180 条虚构样本（含 32 处故意埋入的缺陷）
python scripts/sample_quality.py            # 算三个率，写 data/sample/summary.json
python scripts/generate_field_inventory.py  # 生成 xlsx
python scripts/validate_field_inventory.py  # 读回 xlsx 做 111 条断言
python scripts/export_preview.py            # 导出 CSV 预览
python scripts/make_manifest.py             # 刷新 MANIFEST.sha256
python scripts/verify_manifest.py           # 逐文件核对清单，缺/多/不符都退出 1
```

生成物落在 `deliverables/`、`data/sample/`、`preview/`，均可重复生成。

## 自检做了什么

`validate_field_inventory.py` 读回 xlsx 逐项断言（142 条，任一不成立即退出码 1）：

- 9 个工作表齐全且顺序正确
- 6 个对象表都是 16 列、列序与口径一致，字段数与规格一一对应（87 个）
- 标准字段名是 snake_case、同表内唯一
- 每个字段的迁移策略与敏感级别都在枚举内，没有空格子
- 金额字段的数据类型全部是 `整数（分）`，全表没有「元 / 浮点」类型残留
- 手机号、证件号、姓名、邮箱、微信的示例值都只留后 4 位（或按规则掩码），没有明文长号码
- 每类对象至少各有一个个人信息字段与一个商业敏感字段
- 敏感级别与迁移策略列有下拉校验；对象表冻结首行、开筛选、有缺失高亮条件格式
- 抽样方法表含 30 条、三个率、两个不同分母与「后 4 位」；汇总页 6 行 + 合计行
- 说明表写明「示例值 / 字段级指标 / 对象级指标」三者的区别，第 11、12 列表头带批注，汇总页表头与备注标明对象级口径
- 用样本 CSV 独立重算空值率与格式错误率，与 `summary.json`、xlsx 汇总页三方对齐（分母口径被真正执行，不只是写在文字里）

`sample_quality.py` 另做**反向对照**：样本里故意埋了 32 处缺陷（缺失、格式错误、重复对、跨字段矛盾），
脚本必须全部测出，否则退出码 1。这条对照证明三个率真的在算，而不是写死的数字。

## 三个率的定义（摘要）

```
空值率     = Σ各字段空值数 ÷ (N × 全部字段数) × 100%
格式错误率 = Σ各字段格式错误数 ÷ (N × 有格式规则的字段数) × 100%
重复率     = (N − 去重后记录数) ÷ N × 100%
```

- 每类随机抽 30 条，不足 30 条全量；三个率的分子分母都按 N 展开
- 两个率的分母不同：空值率覆盖全部字段，格式错误率只覆盖有格式规则的字段（自由文本无法校验，计入分母会把「无法校验」错算成「完全合规」）；字段级两列（第 11、12 列）的分母则统一是 N
- 空值含 NULL、空串、纯空白与占位符（`-`、`无`、`暂无`、`N/A`、`未知` 等）
- 企业按统一社会信用代码或规范化名称判重，联系人按规范化手机号判重
- 格式校验在掩码**之前**完成（掩码不可逆），判重用加盐哈希 token（原始值不落盘）

完整口径与精度边界见 `docs/FIELD-INVENTORY-METHOD.md`。

## 本次实测结果

| 对象 | 字段数 | 抽样条数 | 空值率 | 格式错误率 | 重复率 | 重复条数 |
| --- | --- | --- | --- | --- | --- | --- |
| 会员企业 | 14 | 30 | 10.95% | 0.61% | 6.67% | 2 |
| 联系人 | 14 | 30 | 20.71% | 0.33% | 3.33% | 1 |
| 合同 | 16 | 30 | 8.33% | 0.24% | 3.33% | 1 |
| 房间与工位 | 14 | 30 | 16.43% | 0.67% | 3.33% | 1 |
| 活动与报名 | 14 | 30 | 3.81% | 0.30% | 3.33% | 1 |
| 账单与收款 | 15 | 30 | 13.33% | 0.48% | 3.33% | 1 |

这些数字来自 180 条**虚构**样本，用于演示口径可执行；接入真实数据后按同一脚本重算即可。

## 目录结构

```
.
├── deliverables/
│   └── data_field_inventory_2447.xlsx
├── data/sample/                 # 6 个掩码样本 CSV + summary.json
├── docs/
│   ├── FIELD-INVENTORY-METHOD.md
│   ├── SENSITIVE-FIELD-RULES.md
│   └── checks/                  # 每一步的原始日志
├── preview/member_enterprise.csv
├── schema/field_spec.py         # 字段规格单一来源
├── MANIFEST.sha256              # 全部交付文件的逐字节清单
└── scripts/
    ├── make_sample_data.py
    ├── sample_quality.py
    ├── generate_field_inventory.py
    ├── validate_field_inventory.py
    ├── export_preview.py
    ├── make_manifest.py        # 刷新清单
    ├── verify_manifest.py      # 按清单核对，缺/多/不符都退出 1
    └── run_all.py              # 6 步串联，末步刷新并核对清单
```

## 完整性校验

```bash
python scripts/verify_manifest.py        # 报「通过：N 个文件逐字节一致」并退出 0
sha256sum -c MANIFEST.sha256             # 等价的 shell 用法（Linux / macOS）
```

清单覆盖仓库内除自身以外的全部文件：`deliverables/`、`data/sample/`、`docs/`、`preview/`、`schema/`、`scripts/`、
`README.md`、`requirements.txt`。缺文件、多出未登记文件、哈希不符都会逐条打印并退出 1。

## 接入真实数据时的对接点

| 对接点 | 现状 | 改造方式 |
| --- | --- | --- |
| 样本来源 | `make_sample_data.py` 造虚构样本 | 换成源系统只读副本的导出（SQL 或数据同步），导出时掩码并生成 token |
| 哈希盐 | 优先读环境变量 `SAMPLE_SALT`；未设置时用代码内的公开演示常量（仅对虚构样本安全），因此任何人不设环境变量也能逐字节复算出同一份样本 | 生产环境必须注入 `SAMPLE_SALT`，跨批次判重才与仓库样本可比 |
| 字段规格 | `schema/field_spec.py` | 按实际盘点结果增删字段，16 列结构不变 |
| 三个率 | `sample_quality.py` | 无需改动；换了样本 CSV 直接重算并回填汇总页 |
| 汇总页填写 | 抽样日期/抽样人/复核人为待填 | 由盘点人填写，脚本不自动填 |

## 数据与合规

- 全部企业名、人名、手机号、证件号、编号均为编造，不指向任何真实主体；不含任何客户名称。
- 样本 CSV 中的手机号、证件号只留后 4 位；判重用加盐哈希 token，原始值不落盘；缺省盐是公开演示常量（只对虚构样本安全），真实数据必须用 `SAMPLE_SALT` 覆盖。
- 不引入任何向境外发送数据的第三方 SDK；配置文件与密钥只从环境变量读取。
