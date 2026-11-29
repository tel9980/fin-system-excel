# -*- coding: utf-8 -*-
"""往原型里灌一套自洽的测试数据：期初余额 + 全年 23 张凭证 + 应收应付台账"""
import datetime as dt
from openpyxl import load_workbook
from openpyxl.styles import Font

SRC = "财务管理系统原型.xlsx"
DST = "财务管理系统示例.xlsx"

wb = load_workbook(SRC)
coa = wb["科目表"]
tb = wb["科目余额表"]
jv = wb["凭证分录"]
ar = wb["应收台账"]
ap = wb["应付台账"]
wo = wb["核销记录"]

COA_FIRST, COA_LAST = 5, 5 + 119
TB_FIRST = 5
JV_FIRST, JV_LAST = 7, 806

# ---------------------------------------------------------------- 期初余额
OPENING = {
    "1001": 20000, "1002": 780000,
    "1122": 400000, "1231": 20000,
    "1403": 150000, "1405": 350000,
    "1601": 1200000, "1602": 250000,
    "1701": 300000, "1702": 60000,
    "2202": 300000, "2221": 30000,
    "4001": 2000000, "4101": 100000, "4104": 440000,
}
code2row = {}
for r in range(COA_FIRST, COA_LAST + 1):
    c = coa.cell(row=r, column=1).value
    if c:
        code2row[str(c)] = r

tb_code2row = {}
for r in range(TB_FIRST, TB_FIRST + 64):
    v = tb.cell(row=r, column=1).value
    if isinstance(v, str) and v.startswith("=科目表!"):
        # 由科目表顺序推出编码
        pass
for idx, code in enumerate(code2row):
    tb_code2row[code] = TB_FIRST + idx

for code, amt in OPENING.items():
    tb.cell(row=tb_code2row[code], column=15, value=amt)

# ---------------------------------------------------------------- 凭证
D = dt.date
# (日期, 证号, 摘要, 科目, 借, 贷, 往来, 单据号, 核销号, 现金流项目)
V = [
    (D(2026, 1, 10), "记-001", "销售商品（客户乙）", "1122", 2260000, None, "客户乙", "INV-2026-001", None, None),
    (D(2026, 1, 10), "记-001", "销售商品（客户乙）", "5001", None, 2000000, None, None, None, None),
    (D(2026, 1, 10), "记-001", "销售商品（客户乙）", "2221", None, 260000, None, None, None, None, "增值税"),

    (D(2026, 1, 12), "记-002", "销售商品（客户丙）", "1122", 565000, None, "客户丙", "INV-2026-002", None, None),
    (D(2026, 1, 12), "记-002", "销售商品（客户丙）", "5001", None, 500000, None, None, None, None),
    (D(2026, 1, 12), "记-002", "销售商品（客户丙）", "2221", None, 65000, None, None, None, None, "增值税"),

    (D(2026, 1, 15), "记-003", "采购原材料（甲供应商）", "1403", 1200000, None, None, None, None, None),
    (D(2026, 1, 15), "记-003", "采购原材料进项税", "2221", 156000, None, None, None, None, None, "增值税"),
    (D(2026, 1, 15), "记-003", "采购原材料（甲供应商）", "2202", None, 1356000, "甲供应商", "PO-2026-001", None, None),

    (D(2026, 1, 25), "记-004", "计提本月工资", "5602", 300000, None, None, None, None, None),
    (D(2026, 1, 25), "记-004", "计提销售人员工资", "5601", 100000, None, None, None, None, None),
    (D(2026, 1, 25), "记-004", "计提本月工资", "2211", None, 400000, None, None, None, None),

    (D(2026, 2, 10), "记-005", "发放工资", "2211", 400000, None, None, None, None, None),
    (D(2026, 2, 10), "记-005", "发放工资", "1002", None, 400000, None, None, None,
     "支付给职工以及为职工支付的现金"),

    (D(2026, 3, 1), "记-006", "收客户乙货款", "1002", 2260000, None, None, None, None,
     "销售商品、提供劳务收到的现金"),
    (D(2026, 3, 1), "记-006", "收客户乙货款（核销）", "1122", None, 2260000, "客户乙", "INV-2026-001",
     "INV-2026-001", None),

    (D(2026, 3, 10), "记-007", "付甲供应商货款", "2202", 678000, None, "甲供应商", "PO-2026-001",
     "PO-2026-001", None),
    (D(2026, 3, 10), "记-007", "付甲供应商货款", "1002", None, 678000, None, None, None,
     "购买商品、接受劳务支付的现金"),

    (D(2026, 3, 20), "记-008", "收回上年应收款", "1002", 250000, None, None, None, None,
     "销售商品、提供劳务收到的现金"),
    (D(2026, 3, 20), "记-008", "收回上年应收款（核销）", "1122", None, 250000, "客户乙", "INV-2025-001",
     "INV-2025-001A", None),

    (D(2026, 4, 1), "记-009", "购入不需安装设备", "1601", 500000, None, None, None, None, None),
    (D(2026, 4, 1), "记-009", "设备进项税", "2221", 65000, None, None, None, None, None, "增值税"),
    (D(2026, 4, 1), "记-009", "购入设备付款", "1002", None, 565000, None, None, None,
     "购建固定资产、无形资产和其他长期资产支付的现金"),

    (D(2026, 4, 30), "记-010", "结转销售成本", "5401", 1400000, None, None, None, None, None),
    (D(2026, 4, 30), "记-010", "结转销售成本（材料）", "1403", None, 1050000, None, None, None, None),
    (D(2026, 4, 30), "记-010", "结转销售成本（商品）", "1405", None, 350000, None, None, None, None),

    (D(2026, 5, 31), "记-011", "计提固定资产折旧", "5602", 80000, None, None, None, None, None),
    (D(2026, 5, 31), "记-011", "计提销售用固定资产折旧", "5601", 20000, None, None, None, None, None),
    (D(2026, 5, 31), "记-011", "计提固定资产折旧", "1602", None, 100000, None, None, None, None),

    (D(2026, 5, 31), "记-012", "无形资产摊销", "5602", 30000, None, None, None, None, None),
    (D(2026, 5, 31), "记-012", "无形资产摊销", "1702", None, 30000, None, None, None, None),

    (D(2026, 6, 15), "记-013", "支付办公及差旅费", "5602", 60000, None, None, None, None, None),
    (D(2026, 6, 15), "记-013", "支付办公及差旅费", "1002", None, 60000, None, None, None,
     "支付其他与经营活动有关的现金"),

    (D(2026, 6, 20), "记-014", "支付运输及广告费", "5601", 40000, None, None, None, None, None),
    (D(2026, 6, 20), "记-014", "支付运输及广告费", "1002", None, 40000, None, None, None,
     "支付其他与经营活动有关的现金"),

    (D(2026, 7, 10), "记-015", "缴纳增值税", "2221", 100000, None, None, None, None, None, "增值税"),
    (D(2026, 7, 10), "记-015", "缴纳增值税", "1002", None, 100000, None, None, None,
     "支付的各项税费"),

    (D(2026, 9, 30), "记-016", "计提城建税及教育费附加", "5403", 20000, None, None, None, None, None),
    (D(2026, 9, 30), "记-016", "计提城建税及教育费附加", "2221", None, 20000, None, None, None, None, "城建税及教育费附加"),

    (D(2026, 10, 1), "记-017", "取得短期借款", "1002", 800000, None, None, None, None,
     "取得借款收到的现金"),
    (D(2026, 10, 1), "记-017", "取得短期借款", "2001", None, 800000, None, None, None, None),

    (D(2026, 11, 30), "记-018", "支付借款利息", "5603", 40000, None, None, None, None, None),
    (D(2026, 11, 30), "记-018", "支付借款利息", "1002", None, 40000, None, None, None,
     "分配股利、利润或偿付利息支付的现金"),

    (D(2026, 12, 20), "记-019", "按账龄组合计提坏账准备", "6702", 30000, None, None, None, None, None),
    (D(2026, 12, 20), "记-019", "按账龄组合计提坏账准备", "1231", None, 30000, None, None, None, None),

    (D(2026, 12, 25), "记-020", "计提当期所得税费用", "6801", 95000, None, None, None, None, None),
    (D(2026, 12, 25), "记-020", "计提当期所得税费用", "2221", None, 95000, None, None, None, None, "企业所得税"),

    (D(2026, 12, 26), "记-021", "提取法定盈余公积", "4104", 28500, None, None, None, None, None),
    (D(2026, 12, 26), "记-021", "提取法定盈余公积", "4101", None, 28500, None, None, None, None),

    (D(2026, 12, 27), "记-022", "宣告分配现金股利", "4104", 100000, None, None, None, None, None),
    (D(2026, 12, 27), "记-022", "宣告分配现金股利", "2232", None, 100000, None, None, None, None),

    (D(2026, 12, 28), "记-023", "支付现金股利", "2232", 100000, None, None, None, None, None),
    (D(2026, 12, 28), "记-023", "支付现金股利", "1002", None, 100000, None, None, None,
     "分配股利、利润或偿付利息支付的现金"),
]

for i, rec in enumerate(V):
    r = JV_FIRST + i
    date, vno, memo, code, debit, credit, partner, doc, woff, cf = rec[:10]
    tax = rec[10] if len(rec) > 10 else None
    jv.cell(row=r, column=1, value=date)
    jv.cell(row=r, column=2, value=vno)
    jv.cell(row=r, column=3, value=memo)
    jv.cell(row=r, column=4, value=code)
    if debit:
        jv.cell(row=r, column=6, value=debit)
    if credit:
        jv.cell(row=r, column=7, value=credit)
    if partner:
        jv.cell(row=r, column=8, value=partner)
    if doc:
        jv.cell(row=r, column=9, value=doc)
    if woff:
        jv.cell(row=r, column=10, value=woff)
    if cf:
        jv.cell(row=r, column=11, value=cf)
    jv.cell(row=r, column=14, value="已审核" if vno <= "记-018" else "未审核")
    if tax:
        jv.cell(row=r, column=15, value=tax)
    # P0-8 价税分离示例：按税种填不含税金额与税率，R 列自动校验
    if tax == "增值税" and (debit or credit):
        gross = debit or credit
        rate = 0.13 if ("销售" in memo or "设备" in memo) else 0.13
        if "设备进项" in memo:
            jv.cell(row=r, column=16, value=round(gross / 1.13, 2))
            jv.cell(row=r, column=17, value=rate)
        elif "进项税" in memo or "销项税" in memo or "增值税" in memo:
            pass  # 税额行本身不做价税分离
        else:
            jv.cell(row=r, column=16, value=round(gross / 1.13, 2))
            jv.cell(row=r, column=17, value=rate)

# ---------------------------------------------------------------- 台账
AR_ROWS = [
    ("INV-2025-001A", "客户乙", D(2025, 11, 20), 100000, "上年销售，本期收回（拆分1/2）"),
    ("INV-2025-001B", "客户乙", D(2025, 11, 20), 150000, "上年销售，本期收回（拆分2/2）"),
    ("INV-2025-002", "客户丙", D(2025, 12, 15), 150000, "上年销售，未收回"),
    ("INV-2026-001", "客户乙", D(2026, 1, 10), 2260000, "含税销售额，本期全额收回"),
    ("INV-2026-002", "客户丙", D(2026, 1, 12), 565000, "含税销售额，年末未收回"),
]
AP_ROWS = [
    ("PO-2025-001", "甲供应商", D(2025, 12, 1), 180000, "上年采购，未付"),
    ("PO-2025-002", "乙供应商", D(2025, 12, 20), 120000, "上年采购，未付"),
    ("PO-2026-001", "甲供应商", D(2026, 1, 15), 1356000, "含税采购额，已付 678,000"),
]
AR_TERM = {"INV-2025-001A": 30, "INV-2025-001B": 30, "INV-2025-002": 60, "INV-2026-001": 90, "INV-2026-002": 60}
for i, rec in enumerate(AR_ROWS):
    r = 5 + i
    ar.cell(row=r, column=1, value=rec[0])
    ar.cell(row=r, column=2, value=rec[1])
    ar.cell(row=r, column=3, value=rec[2])
    ar.cell(row=r, column=4, value=rec[3])
    ar.cell(row=r, column=9, value=AR_TERM.get(rec[0], 30))
    ar.cell(row=r, column=12, value=rec[4])
    ar.cell(row=r, column=13, value="否")  # A3 单项评估标记，默认否
AP_TERM = {"PO-2025-001": 60, "PO-2025-002": 30, "PO-2026-001": 60}
for i, rec in enumerate(AP_ROWS):
    r = 5 + i
    ap.cell(row=r, column=1, value=rec[0])
    ap.cell(row=r, column=2, value=rec[1])
    ap.cell(row=r, column=3, value=rec[2])
    ap.cell(row=r, column=4, value=rec[3])
    ap.cell(row=r, column=9, value=AP_TERM.get(rec[0], 30))
    ap.cell(row=r, column=12, value=rec[4])


# ---------------------------------------------------------------- 核销记录（多对多：记-006 一笔 2,260,000 核销 INV-2026-001）
# (核销单号, 日期, 类型, 资金单据号, 被核销单据号, 金额, 生成凭证字号)
WO_ROWS = [
    ("WO-2026-001", D(2026, 3, 1), "应收核销", "记-006", "INV-2026-001", 2260000, "记-006"),
    ("WO-2026-002", D(2026, 3, 10), "应付核销", "记-007", "PO-2026-001", 678000, "记-007"),
    ("WO-2026-003", D(2026, 3, 20), "应收核销", "记-008", "INV-2025-001A", 100000, "记-008"),
    ("WO-2026-004", D(2026, 3, 20), "应收核销", "记-008", "INV-2025-001B", 150000, "记-008"),
]
for i, rec in enumerate(WO_ROWS):
    r = 5 + i
    # 前 6 列写 A-F；第 7 个值（生成凭证字号）写到 H 列，G 列校验公式保持不动
    for c, v in enumerate(rec[:6], start=1):
        wo.cell(row=r, column=c, value=v)
    if len(rec) > 6:
        wo.cell(row=r, column=8, value=rec[6])

# ---------------------------------------------------------------- 合同配对（B5：C001 净额资产 / C002 净额负债）
ctp = wb["合同配对"]
for i, rec in enumerate([
    ("C001", "客户乙", 100000, 60000, "同一合同资产大于负债，净额列合同资产"),
    ("C002", "甲供应商", 80000, 130000, "同一合同负债大于资产，净额列合同负债"),
]):
    r = 5 + i
    # E 列净额、F 列列报方向为公式列，禁止覆盖；说明写到 G 列
    for c, v in enumerate(rec[:4], start=1):
        ctp.cell(row=r, column=c, value=v)
    ctp.cell(row=r, column=7, value=rec[4])

# ---------------------------------------------------------------- 往来汇总槽位（方向 + 客户/供应商两列并置）
sumsh = wb["往来汇总"]
PARTNER_SLOTS = [("应收", "客户乙", None), ("应收", "客户丙", None),
                 ("应付", None, "甲供应商"), ("应付", None, "乙供应商")]
for i, (d, cust, supp) in enumerate(PARTNER_SLOTS):
    sumsh.cell(row=5 + i, column=1, value=d)
    if cust:
        sumsh.cell(row=5 + i, column=2, value=cust)
    if supp:
        sumsh.cell(row=5 + i, column=3, value=supp)

# ---------------------------------------------------------------- 字典主数据（客户/供应商各 200 区）
dictsh = wb["字典"]
for i, name in enumerate(["客户乙", "客户丙"]):
    dictsh.cell(row=3 + i, column=4, value=name)
for i, name in enumerate(["甲供应商", "乙供应商"]):
    dictsh.cell(row=3 + i, column=7, value=name)

# ---------------------------------------------------------------- 税费台账期初未交
taxsh = wb["税费台账"]
TAX_OPEN = {"增值税": 20000, "企业所得税": 10000}
for r in range(5, 11):
    name = taxsh.cell(row=r, column=2).value
    if name in TAX_OPEN:
        taxsh.cell(row=r, column=3, value=TAX_OPEN[name])

# ---------------------------------------------------------------- 参数
flow = wb["使用流程"]
flow["C5"] = D(2026, 1, 1)
flow["C6"] = D(2026, 12, 31)
flow["C7"] = "=C6"
flow["C8"] = 5000
flow["C9"] = 795000
flow["C10"] = "2026-01"
flow["C11"] = "企业会计准则"
flow["C12"] = 800

# ---------------------------------------------------------------- O1 年度衔接表演示：抄录上年年末余额
bridge = wb["年度衔接表"]
bridge["C3"] = "2025"
bridge["E3"] = "2025_归档.xlsx"
# 抄录上年年末余额示例（与 O 列手工期初一致，差异 0）
bridge["C5"] = 20000
bridge["C6"] = 780000

# ---------------------------------------------------------------- O4 凭证附件索引演示
att = wb["凭证附件索引"]
for i, rec in enumerate([
    ("记-001", "发票", "INV-2025-001A", "FP-2025-0001", r"C:\凭证附件\2025\记-001.pdf", 100000),
    ("记-006", "银行回单", "HK-2026-001", "", r"C:\凭证附件\2026\记-006.pdf", 2260000),
    ("记-009", "发票", "PO-2026-001", "FP-2026-0099", r"C:\凭证附件\2026\记-009.pdf", 565000),
]):
    r = 5 + i
    for c, v in enumerate(rec, start=2):
        att.cell(row=r, column=c, value=v)

# ---------------------------------------------------------------- O5 银行流水对账演示
bank = wb["银行流水对账"]
for i, rec in enumerate([
    (D(2026, 3, 1), "收到客户乙货款", 0, 2260000, 2260000, "记-006"),
    (D(2026, 4, 1), "支付设备款", 565000, 0, 1695000, "记-009"),
]):
    r = 5 + i
    bank.cell(row=r, column=2, value=rec[0])
    bank.cell(row=r, column=3, value=rec[1])
    bank.cell(row=r, column=4, value=rec[2])
    bank.cell(row=r, column=5, value=rec[3])
    bank.cell(row=r, column=6, value=rec[4])
    bank.cell(row=r, column=7, value=rec[5])

# ---------------------------------------------------------------- O7 申报口径调整演示（留空即按账载）
# 示例无税会差异，E 列留空；需要时在此填调整数

wb.save(DST)
print("saved:", DST, "vouchers:", len(V))

# ============================================================ v7 高效台账演示数据
# 凭证生成器：一笔销售含税示例
cg = wb["凭证生成器"]
cg["C5"] = "销售含税"; cg["E5"] = "客户丙"; cg["G5"] = "INV-DEMO-001"
cg["C6"] = 100000; cg["E6"] = 0.13
cg["C7"] = "销售商品"; cg["E7"] = "销售客户丙（演示）"; cg["G7"] = dt.date(2026,5,20)
# 工资台账：一名员工两个月
pay = wb["工资台账"]
for i, (nm, mo, gross, si, hf, sp) in enumerate([
    ("张三", 1, 12000, 1200, 800, 1000),
    ("张三", 2, 12000, 1200, 800, 1000),
], start=17):
    for col, v in zip("ABCDEF", (nm, mo, gross, si, hf, sp)):
        pay[f"{col}{i}"] = v
# 固定资产卡片：一项资产
fa = wb["固定资产卡片"]
for col, v in zip("ABCDEFG", ("FA-001", "办公电脑", "电子设备", dt.date(2026,1,1), 12000, 0.05, 3)):
    fa[f"{col}5"] = v
# 发票台账：一张销项发票
inv = wb["发票台账"]
for col, v in zip("ABCDEFGHI", ("INV-DEMO-001", "销项", "本公司", "客户丙",
                                 dt.date(2026, 5, 20), 100000, 0.13, 13000, 113000)):
    inv[f"{col}5"] = v
inv["J5"] = "—"
# 报销台账：一张报销单
ex = wb["报销台账"]
for col, v in zip("ABCDEFGHI", ("EXP-001", dt.date(2026,6,1), "张三", "差旅费", 2000, "INV-EXP-001", "通过", dt.date(2026,6,5), "已付")):
    ex[f"{col}5"] = v
# 日记账：两笔
jr = wb["日记账"]
jr["B206"] = "1002"; jr["E206"] = 10000
jr["A5"], jr["B5"], jr["C5"], jr["D5"], jr["E5"] = dt.date(2026,1,10), "1002", "记-ZZ-001", "期初注资", 10000
jr["A6"], jr["B6"], jr["C6"], jr["D6"], jr["F6"] = dt.date(2026,1,15), "1002", "记-ZZ-002", "办公费", 500
# 纳税申报日历：一条
dc = wb["纳税申报日历"]
for col, v in zip("ABCDE", ("增值税", dt.date(2026,5,1), dt.date(2026,6,15), "已报", dt.date(2026,5,31))):
    dc[f"{col}5"] = v
wb.save(DST)
print("saved v7 demo data")


# ============================================================ v8 算账三表演示数据
# 存货台账：期初 500000＝账载 1403+1405；入库 1200000；出库成本 1400000＝营业成本借方；期末 300000
lg = wb["存货台账"]
for col, v in zip("ABCDEFGH", ("SP-001", "商品A（演示）", "件", 100, 500000, 240, 1200000, 280)):
    lg[f"{col}5"] = v

# 增值税测算：保留默认参数，仅填入上期留抵与进项转出为 0（默认已是 0）
vt = wb["增值税测算"]
vt["B10"] = 0
vt["B28"] = 0

# 资金预测13周：月工资 40000（演示 记-004 计提 400000 按年摊）、安全线 50000
fp = wb["资金预测13周"]
fp["D7"] = 40000
fp["D8"] = 50000

# 纳税申报日历：补一条窗口内的申报期限（2026-02-15），让资金预测的税费落到 W7
cal = wb["纳税申报日历"]
for r in range(5, 17):
    if cal.cell(r, 1).value in (None, ""):
        cal.cell(r, 1).value = "增值税"
        cal.cell(r, 2).value = dt.date(2026, 1, 1)
        cal.cell(r, 3).value = dt.date(2026, 2, 15)
        cal.cell(r, 4).value = "已报"
        break

# 期末结转助手：无形资产月摊销 2500（本年实际摊销见 记-012）
cw = wb["期末结转助手"]
cw["C9"] = 2500

# 银行余额调节表：账面 2107000；对账单 2100000 + 企业已收银行未收 7000 = 2107000
bg = wb["银行余额调节表"]
bg["B6"] = 2100000
bg["B7"] = 7000
bg["B8"] = 0
bg["B14"] = 0
bg["B15"] = 0
wb.save(DST)
print("saved v8 demo data")

# ---- v9 演示数据：项目辅助核算 + 发票认证 ----
pj = wb["项目辅助核算"]
pj["A5"], pj["B5"], pj["C5"] = "PRJ-01", "华东区项目", 2400000
pj["A6"], pj["B6"], pj["C6"] = "PRJ-02", "华南区项目", 600000
pj["A23"], pj["B23"], pj["D23"] = "记-001", "PRJ-01", 2260000
pj["A24"], pj["B24"], pj["D24"] = "记-002", "PRJ-02", 565000
inv = wb["发票台账"]
inv["J5"] = "—"   # 销项不需要认证
# 补齐发票，使销项税额与凭证 2221 销项分档一致（合计 325,000）
_rows = [
    ("INV-DEMO-002", "销项", "本公司", "客户乙", dt.date(2026, 6, 20), 1400000, 0.13, 182000, 1582000, "—"),
    ("INV-DEMO-003", "销项", "本公司", "客户乙", dt.date(2026, 9, 20), 1000000, 0.13, 130000, 1130000, "—"),
    ("INV-PUR-001", "进项", "甲供应商", "本公司", dt.date(2026, 5, 10), 500000, 0.13, 65000, 565000, "已认证"),
]
for i, row in enumerate(_rows):
    r = 6 + i
    for j, val in enumerate(row, start=1):
        inv.cell(r, j, val)
    inv.cell(r, 11, "2026-05" if row[0] == "INV-PUR-001" else None)
wb.save(DST)
print("saved v9 demo data")
