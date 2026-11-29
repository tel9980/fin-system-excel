# -*- coding: utf-8 -*-
"""
财务管理系统原型 v1 —— 凭证驱动、报表自动生成

链路：科目表 → 凭证分录 → 科目余额表 → 三大报表 + 应收应付台账 → 勾稽检查
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.formatting.rule import FormulaRule
from v7_tables import build_v7_tables
from v8_tables import build_v8_tables, build_v8b_tables, build_v8c_tables
from v9_tables import build_v9_tables
from datetime import date as _date

OUT = "财务管理系统原型.xlsx"

# B2/C2 期间快照常量（sheet 在「期间表」之后创建，公式可提前引用）
SNAP_HDR = 4
SNAP_FIRST = 5
SNAP_COA = 120
SNAP_PERIODS = 12
SNAP_BASE_FIRST = 5          # 基础期初（手工）区域 I5:I124，按科目顺序
SNAP_BASE_LAST = 124
SNAP_LAST = SNAP_FIRST + SNAP_COA * SNAP_PERIODS - 1   # 1444

# ---------------------------------------------------------------- 常量
NAVY = "1F3864"
F_TITLE = Font(name="微软雅黑", size=16, bold=True, color=NAVY)
F_SEC = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
F_HDR = Font(name="微软雅黑", size=9, bold=True, color="FFFFFF")
F_ITEM = Font(name="宋体", size=9)
F_SUM = Font(name="宋体", size=9, bold=True)
F_NOTE = Font(name="宋体", size=8, color="7F7F7F")
F_META = Font(name="宋体", size=9, color="404040")
F_WARN = Font(name="宋体", size=8, color="C00000")

FILL_HDR = PatternFill("solid", fgColor=NAVY)
FILL_SEC = PatternFill("solid", fgColor="D9E2F3")
FILL_INPUT = PatternFill("solid", fgColor="FFF2CC")
FILL_SUM = PatternFill("solid", fgColor="F2F2F2")
FILL_CALC = PatternFill("solid", fgColor="E2EFDA")
FILL_OK = PatternFill("solid", fgColor="E2EFDA")
FILL_NG = PatternFill("solid", fgColor="FCE4EC")

THIN = Side(style="thin", color="BFBFBF")
MED = Side(style="medium", color=NAVY)
B_ALL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_SUM = Border(left=THIN, right=THIN, top=MED, bottom=Side(style="double", color=NAVY))

NUM = '#,##0.00;[Red]-#,##0.00;0.00'
NUM0 = '#,##0;[Red]-#,##0;0'
QTY = '#,##0.00;[Red]-#,##0.00;"-"'

CENTER = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center")
LEFTW = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

# ---------------------------------------------------------------- 科目表数据
# (编码, 名称, 类别, 方向, 报表归属, 报表项目, 符号, 说明)
COA = [
    # ---- 资产
    ("1001", "库存现金", "资产", "借", "资产负债表", "货币资金", 1, "库存备用金"),
    ("1002", "银行存款", "资产", "借", "资产负债表", "货币资金", 1, "各银行账户合计"),
    ("1012", "其他货币资金", "资产", "借", "资产负债表", "货币资金", 1, "外埠存款、银行汇票存款等"),
    ("1101", "交易性金融资产", "资产", "借", "资产负债表", "交易性金融资产", 1, "以公允价值计量且变动计入当期损益"),
    ("1121", "应收票据", "资产", "借", "资产负债表", "应收票据", 1, "银行/商业承兑汇票"),
    ("1122", "应收账款", "资产", "借", "资产负债表", "应收账款", 1, "含应收销货款、提供劳务款"),
    ("1123", "预付账款", "资产", "借", "资产负债表", "预付款项", 1, "预付供应商款项"),
    ("1124", "合同资产", "资产", "借", "资产负债表", "合同资产", 1, "已履约但收款取决于其他条件"),
    ("1221", "其他应收款", "资产", "借", "资产负债表", "其他应收款", 1, "备用金、押金、代垫款等"),
    ("1231", "坏账准备", "资产", "贷", "资产负债表", "应收账款", -1, "备抵科目，以负数计入应收账款"),
    ("1403", "原材料", "资产", "借", "资产负债表", "存货", 1, "含主要材料、辅助材料"),
    ("1405", "库存商品", "资产", "借", "资产负债表", "存货", 1, "已完工验收入库的产品"),
    ("1471", "存货跌价准备", "资产", "贷", "资产负债表", "存货", -1, "备抵科目，以负数计入存货"),
    ("1501", "债权投资", "资产", "借", "资产负债表", "债权投资", 1, "以摊余成本计量的债券投资"),
    ("1511", "长期股权投资", "资产", "借", "资产负债表", "长期股权投资", 1, "对子公司、合营、联营企业投资"),
    ("1601", "固定资产", "资产", "借", "资产负债表", "固定资产", 1, "原值"),
    ("1602", "累计折旧", "资产", "贷", "资产负债表", "固定资产", -1, "备抵科目，以负数计入固定资产"),
    ("1604", "在建工程", "资产", "借", "资产负债表", "在建工程", 1, "尚未达到可使用状态"),
    ("1701", "无形资产", "资产", "借", "资产负债表", "无形资产", 1, "原值"),
    ("1702", "累计摊销", "资产", "贷", "资产负债表", "无形资产", -1, "备抵科目，以负数计入无形资产"),
    ("1801", "长期待摊费用", "资产", "借", "资产负债表", "长期待摊费用", 1, "摊销期一年以上的已付费用"),
    ("1811", "递延所得税资产", "资产", "借", "资产负债表", "递延所得税资产", 1, "可抵扣暂时性差异"),
    # ---- 负债
    ("2001", "短期借款", "负债", "贷", "资产负债表", "短期借款", 1, "期限一年以内"),
    ("2201", "应付票据", "负债", "贷", "资产负债表", "应付票据", 1, "银行/商业承兑汇票"),
    ("2202", "应付账款", "负债", "贷", "资产负债表", "应付账款", 1, "应付供应商货款及劳务款"),
    ("2203", "预收账款", "负债", "贷", "资产负债表", "预收款项", 1, "新收入准则施行前形成"),
    ("2205", "合同负债", "负债", "贷", "资产负债表", "合同负债", 1, "已收对价尚未转让商品的义务"),
    ("2211", "应付职工薪酬", "负债", "贷", "资产负债表", "应付职工薪酬", 1, "已计提未支付"),
    ("2221", "应交税费", "负债", "贷", "资产负债表", "应交税费", 1, "增值税、附加税费、所得税等"),
    ("2231", "应付利息", "负债", "贷", "资产负债表", "其他应付款", 1, "并入其他应付款列示"),
    ("2232", "应付股利", "负债", "贷", "资产负债表", "其他应付款", 1, "并入其他应付款列示"),
    ("2241", "其他应付款", "负债", "贷", "资产负债表", "其他应付款", 1, "押金、代收款等"),
    ("2401", "递延收益", "负债", "贷", "资产负债表", "递延收益", 1, "与资产/收益相关的政府补助"),
    ("2501", "长期借款", "负债", "贷", "资产负债表", "长期借款", 1, "期限超过一年"),
    ("2502", "应付债券", "负债", "贷", "资产负债表", "应付债券", 1, "含分类为负债的永续债"),
    ("2701", "长期应付款", "负债", "贷", "资产负债表", "长期应付款", 1, "融资租入、补偿贸易等"),
    ("2801", "预计负债", "负债", "贷", "资产负债表", "预计负债", 1, "对外担保、未决诉讼等"),
    ("2901", "递延所得税负债", "负债", "贷", "资产负债表", "递延所得税负债", 1, "应纳税暂时性差异"),
    # ---- 权益
    ("4001", "实收资本", "权益", "贷", "资产负债表", "实收资本（或股本）", 1, "已登记注册资本"),
    ("4002", "资本公积", "权益", "贷", "资产负债表", "资本公积", 1, "股本溢价及其他资本公积"),
    ("4003", "其他综合收益", "权益", "贷", "资产负债表", "其他综合收益", 1, "归属于母公司的税后净额"),
    ("4101", "盈余公积", "权益", "贷", "资产负债表", "盈余公积", 1, "法定+任意盈余公积"),
    ("4103", "本年利润", "权益", "贷", "资产负债表", "未分配利润", 1, "期末结转损益时使用"),
    ("4104", "利润分配", "权益", "贷", "资产负债表", "未分配利润", 1, "未分配利润、提取盈余公积、应付股利"),
    ("4201", "库存股", "权益", "借", "资产负债表", "减：库存股", -1, "回购本企业股份，以负数计入权益"),
    ("4301", "专项储备", "权益", "贷", "资产负债表", "专项储备", 1, "安全生产费等"),
    # ---- 损益
    ("5001", "主营业务收入", "损益", "贷", "利润表", "营业收入", 1, "销售商品、提供劳务收入"),
    ("5051", "其他业务收入", "损益", "贷", "利润表", "营业收入", 1, "销售材料、出租资产等"),
    ("5301", "研发费用", "损益", "借", "利润表", "研发费用", 1, "费用化研发支出"),
    ("5401", "主营业务成本", "损益", "借", "利润表", "营业成本", 1, "与主营收入配比的成本"),
    ("5402", "其他业务成本", "损益", "借", "利润表", "营业成本", 1, "与其他业务收入配比的成本"),
    ("5403", "税金及附加", "损益", "借", "利润表", "税金及附加", 1, "消费税、城建税、教育费附加等"),
    ("5601", "销售费用", "损益", "借", "利润表", "销售费用", 1, "含运输、广告、销售人员薪酬"),
    ("5602", "管理费用", "损益", "借", "利润表", "管理费用", 1, "含行政人员薪酬、折旧、办公费"),
    ("5603", "财务费用", "损益", "借", "利润表", "财务费用", 1, "利息支出-利息收入+汇兑损益"),
    ("6051", "其他收益", "损益", "贷", "利润表", "其他收益", 1, "与日常活动相关的政府补助"),
    ("6101", "公允价值变动损益", "损益", "贷", "利润表", "公允价值变动收益", 1, "损失以负数"),
    ("6111", "投资收益", "损益", "贷", "利润表", "投资收益", 1, "损失以负数"),
    ("6115", "资产处置损益", "损益", "贷", "利润表", "资产处置收益", 1, "损失以负数"),
    ("6301", "营业外收入", "损益", "贷", "利润表", "营业外收入", 1, "非日常活动利得"),
    ("6701", "资产减值损失", "损益", "借", "利润表", "资产减值损失", -1, "报表以负数列示"),
    ("6702", "信用减值损失", "损益", "借", "利润表", "信用减值损失", -1, "报表以负数列示"),
    ("6711", "营业外支出", "损益", "借", "利润表", "营业外支出", 1, "非日常活动损失"),
    ("6801", "所得税费用", "损益", "借", "利润表", "所得税费用", 1, "当期+递延所得税"),
    ("1125", "合同取得成本", "资产", "借", "资产负债表", "其他应收款", 1, "增量成本：预期能收回的佣金等"),
    ("1131", "应收股利", "资产", "借", "资产负债表", "其他应收款", 1, "宣告未发放的股利"),
    ("1132", "应收利息", "资产", "借", "资产负债表", "其他应收款", 1, "分期付息债券应收利息"),
    ("1401", "材料采购", "资产", "借", "资产负债表", "存货", 1, "计划成本法下的在途材料"),
    ("1408", "委托加工物资", "资产", "借", "资产负债表", "存货", 1, "委托外加工物资"),
    ("1502", "其他债权投资", "资产", "借", "资产负债表", "债权投资", 1, "FVOCI债务工具（暂并入债权投资）"),
    ("1503", "其他权益工具投资", "资产", "借", "资产负债表", "交易性金融资产", 1, "指定FVOCI的权益工具（暂并入交易性金融资产）"),
    ("1521", "投资性房地产", "资产", "借", "资产负债表", "固定资产", 1, "成本模式计量（暂并入固定资产）"),
    ("1531", "长期应收款", "资产", "借", "资产负债表", "长期应收款", 1, "融资租赁、分期收款销售"),
    ("1532", "未实现融资收益", "资产", "贷", "资产负债表", "长期应收款", -1, "长期应收款备抵"),
    ("1603", "固定资产减值准备", "资产", "贷", "资产负债表", "固定资产", -1, "备抵科目"),
    ("1605", "工程物资", "资产", "借", "资产负债表", "在建工程", 1, "为在建工程储备的物资"),
    ("1606", "固定资产清理", "资产", "借", "资产负债表", "固定资产", 1, "处置过程中转出的净值"),
    ("1703", "无形资产减值准备", "资产", "贷", "资产负债表", "无形资产", -1, "备抵科目"),
    ("2204", "合同负债（不含税）", "负债", "贷", "资产负债表", "合同负债", 1, "预收对价中不含增值税部分"),
    ("2221.01", "应交税费-销项税额", "负债", "贷", "资产负债表", "应交税费", 1, "销售产生的销项税额"),
    ("2221.02", "应交税费-进项税额", "负债", "借", "资产负债表", "应交税费", -1, "采购进项税额（借方）"),
    ("2221.03", "应交税费-已交税金", "负债", "借", "资产负债表", "应交税费", -1, "已缴税费（借方）"),
    ("2221.09", "应交税费-待转销项税额", "负债", "贷", "资产负债表", "其他应付款", 1, "合同负债对应的待转增值税（暂并入其他应付款）"),
    ("2221.11", "应交税费-应交城建税", "负债", "贷", "资产负债表", "应交税费", 1, "城建税及教育费附加"),
    ("2221.21", "应交税费-应交所得税", "负债", "贷", "资产负债表", "应交税费", 1, "企业所得税"),
    ("2221.31", "应交税费-应交印花税", "负债", "贷", "资产负债表", "应交税费", 1, "印花税等"),
    ("2242", "其他应付款-押金", "负债", "贷", "资产负债表", "其他应付款", 1, "收到押金"),
    ("2702", "未确认融资费用", "负债", "借", "资产负债表", "长期应付款", -1, "长期应付款备抵"),
    ("2802", "递延收益-政府补助", "负债", "贷", "资产负债表", "递延收益", 1, "与资产/收益相关的补助"),
    ("4004", "其他权益工具", "权益", "贷", "资产负债表", "实收资本（或股本）", 1, "永续债、优先股（暂并入实收资本）"),
    ("4104.01", "利润分配-提取盈余公积", "权益", "借", "资产负债表", "未分配利润", -1, "P0-6 结转凭证使用"),
    ("4104.02", "利润分配-应付股利", "权益", "借", "资产负债表", "未分配利润", -1, "P0-6 结转凭证使用"),
    ("6001", "主营业务收入-内销", "损益", "贷", "利润表", "营业收入", 1, "内销收入"),
    ("6002", "主营业务收入-外销", "损益", "贷", "利润表", "营业收入", 1, "出口销售收入"),
    ("6401", "主营业务成本-内销", "损益", "借", "利润表", "营业成本", 1, "内销成本"),
    ("6402", "主营业务成本-外销", "损益", "借", "利润表", "营业成本", 1, "外销成本"),
    ("6403", "税金及附加-城建税", "损益", "借", "利润表", "税金及附加", 1, "城建税及附加"),
    ("6601", "销售费用-运输费", "损益", "借", "利润表", "销售费用", 1, "运输、装卸"),
    ("6602", "销售费用-广告费", "损益", "借", "利润表", "销售费用", 1, "广告宣传"),
    ("6603", "管理费用-折旧", "损益", "借", "利润表", "管理费用", 1, "管理用固定资产折旧"),
    ("6604", "管理费用-摊销", "损益", "借", "利润表", "管理费用", 1, "管理用无形资产摊销"),
    ("6605", "管理费用-办公费", "损益", "借", "利润表", "管理费用", 1, "办公、差旅"),
    ("6606", "财务费用-利息支出", "损益", "借", "利润表", "财务费用", 1, "利息支出"),
    ("6607", "财务费用-利息收入", "损益", "贷", "利润表", "财务费用", -1, "利息收入冲减财务费用"),
    ("6703", "资产减值损失-存货", "损益", "借", "利润表", "资产减值损失", -1, "存货跌价"),
    ("6704", "资产减值损失-固定资产", "损益", "借", "利润表", "资产减值损失", -1, "固定资产减值"),
    ("6712", "营业外支出-捐赠", "损益", "借", "利润表", "营业外支出", 1, "公益性捐赠"),
    ("6802", "所得税费用-递延", "损益", "借", "利润表", "所得税费用", 1, "递延所得税费用"),
    ("6901", "以前年度损益调整", "损益", "贷", "利润表", "营业外收入", 1, "以前年度差错更正"),
    ("7011", "研发支出-费用化", "损益", "借", "利润表", "研发费用", 1, "费用化研发支出"),
    ("7012", "研发支出-资本化", "资产", "借", "资产负债表", "无形资产", 1, "满足资本化条件的研发"),
    ("7021", "合同履约成本", "资产", "借", "资产负债表", "存货", 1, "履行合同的增量成本"),
    ("7031", "合同资产减值准备", "资产", "贷", "资产负债表", "合同资产", -1, "合同资产备抵"),
    ("7041", "应收款项融资", "资产", "借", "资产负债表", "应收账款", 1, "FVOCI应收票据"),
    ("7051", "使用权资产", "资产", "借", "资产负债表", "固定资产", 1, "新租赁准则（暂并入固定资产）"),
    ("7052", "租赁负债", "负债", "贷", "资产负债表", "长期应付款", 1, "新租赁准则（暂并入长期应付款）"),
    ("7061", "预计负债-产品质量", "负债", "贷", "资产负债表", "预计负债", 1, "产品质量保证"),
    ("7071", "其他综合收益-公允价值", "权益", "贷", "资产负债表", "其他综合收益", 1, "FVOCI公允价值变动"),
    ("7081", "专项储备-安全生产费", "权益", "贷", "资产负债表", "专项储备", 1, "安全生产费"),
    ("7091", "库存股-回购", "权益", "借", "资产负债表", "减：库存股", -1, "回购股份"),
]

# 现金流项目（同时也是凭证分录 K 列的下拉选项）
CF_ITEMS = [
    ("经营-流入", "销售商品、提供劳务收到的现金", "借"),
    ("经营-流入", "收到的税费返还", "借"),
    ("经营-流入", "收到其他与经营活动有关的现金", "借"),
    ("经营-流出", "购买商品、接受劳务支付的现金", "贷"),
    ("经营-流出", "支付给职工以及为职工支付的现金", "贷"),
    ("经营-流出", "支付的各项税费", "贷"),
    ("经营-流出", "支付其他与经营活动有关的现金", "贷"),
    ("投资-流入", "收回投资收到的现金", "借"),
    ("投资-流入", "取得投资收益收到的现金", "借"),
    ("投资-流入", "处置固定资产、无形资产和其他长期资产收回的现金净额", "借"),
    ("投资-流入", "收到其他与投资活动有关的现金", "借"),
    ("投资-流出", "购建固定资产、无形资产和其他长期资产支付的现金", "贷"),
    ("投资-流出", "投资支付的现金", "贷"),
    ("投资-流出", "支付其他与投资活动有关的现金", "贷"),
    ("筹资-流入", "吸收投资收到的现金", "借"),
    ("筹资-流入", "取得借款收到的现金", "借"),
    ("筹资-流入", "收到其他与筹资活动有关的现金", "借"),
    ("筹资-流出", "偿还债务支付的现金", "贷"),
    ("筹资-流出", "分配股利、利润或偿付利息支付的现金", "贷"),
    ("筹资-流出", "支付其他与筹资活动有关的现金", "贷"),
    ("汇率", "汇率变动对现金的影响", "借"),
]

# ---------------------------------------------------------------- 布局参数
COA_HDR = 4
COA_FIRST = 5
COA_LAST = COA_FIRST + len(COA) - 1

JV_HDR = 6
JV_FIRST = 7
JV_ROWS = 800
JV_LAST = JV_FIRST + JV_ROWS - 1

# 核销记录（多对多核销，台账已核销金额的唯一取数源）
WO_HDR = 4
WO_FIRST = 5
WO_ROWS = 1000
WO_LAST = WO_FIRST + WO_ROWS - 1
WO_TOT = WO_LAST + 1

# 往来主数据容量（客户 / 供应商各 200）
PARTNER_ROWS = 200
PARTNER_LAST = 3 + PARTNER_ROWS - 1  # 字典 D/G 列末行 = 202

TB_HDR = 4
TB_FIRST = 5
TB_LAST = TB_FIRST + len(COA) - 1

# 资产负债表行号（与财会〔2019〕6 号一般企业格式一致）
BS_ROWS = {
    "货币资金": 8, "交易性金融资产": 9, "应收票据": 11, "应收账款": 12,
    "预付款项": 14, "其他应收款": 15, "存货": 16, "合同资产": 17,
    "债权投资": 23, "长期股权投资": 26, "固定资产": 29, "在建工程": 30,
    "无形资产": 32, "长期待摊费用": 35, "递延所得税资产": 36,
    "短期借款": 41, "应付票据": 44, "应付账款": 45, "预收款项": 46,
    "合同负债": 47, "应付职工薪酬": 48, "应交税费": 49, "其他应付款": 50,
    "长期借款": 55, "应付债券": 56, "长期应付款": 58, "预计负债": 59,
    "递延收益": 60, "递延所得税负债": 61,
    "实收资本（或股本）": 66, "资本公积": 68, "减：库存股": 69,
    "其他综合收益": 70, "专项储备": 71, "盈余公积": 72, "未分配利润": 73,
}

PL_ROWS = {
    "营业收入": 7, "营业成本": 8, "税金及附加": 9, "销售费用": 10,
    "管理费用": 11, "研发费用": 12, "财务费用": 13, "其他收益": 16,
    "投资收益": 17, "公允价值变动收益": 20, "信用减值损失": 21,
    "资产减值损失": 22, "资产处置收益": 23,
    "营业外收入": 25, "营业外支出": 26, "所得税费用": 28,
}

# 报表取数表里的项目清单
BS_ITEMS = list(BS_ROWS.keys())
PL_ITEMS = list(PL_ROWS.keys())


def setup_page(ws, cols, landscape=True):
    if landscape:
        ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.print_options.horizontalCentered = True
    for i, w in enumerate(cols, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def box(ws, r1, r2, c1, c2, border=B_ALL):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(row=r, column=c).border = border


def title_row(ws, text, ncol, sub=None):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(row=1, column=1, value=text)
    c.font, c.alignment = F_TITLE, CENTER
    ws.row_dimensions[1].height = 32
    if sub:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
        c = ws.cell(row=2, column=1, value=sub)
        c.font = F_WARN
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)


wb = Workbook()

# ================================================================ 1 使用流程
ws0 = wb.active
ws0.title = "使用流程"
setup_page(ws0, [6, 26, 20, 20, 20, 60], landscape=False)

title_row(ws0, "财务管理系统原型 · 使用流程", 6,
          "★ 黄色单元格＝需要你录入；绿色单元格＝公式自动生成（勿改）。先把本期参数填好，再录凭证，报表自动出来。")

FLOW = [
    ("h", "第一步：设置本期参数（只需改这里）"),
    ("p", "本期起始日", _date(2026, 1, 1), "凭证期间开始；账龄、上期划分都以它为准（真日期值）"),
    ("p", "本期截止日", _date(2026, 12, 31), "本期最后一天，也是报表日（真日期值）"),
    ("p", "账龄基准日", "=C6", "通常等于本期截止日；改它可做任意日期的账龄快照"),
    ("p", "受限货币资金", 0, "保证金、冻结存款等不能随时支取的金额（期初期末共用）"),
    ("p", "期初现金及现金等价物", 0, "现金流量表的期初数＝上期期末现金及等价物"),
    ("p", "账套启用期间", "2026-01", "改为 2026-02 等非首期，科目余额表期初自动承接「期间快照」上月期末；改回 2026-01 恢复手工期初"),
    ("p", "会计准则模式", "企业会计准则", "企业会计准则 / 小企业会计准则。小企业模式：坏账不计提（只在实际发生时核销计入营业外支出）、第13项坏账勾稽自动豁免、报表口径提示见「准则口径提示」表"),
    ("p", "凭证容量上限", 800, "凭证分录可录行数上限（默认800）。接近上限时凭证表顶部自动预警，提示归档换下一年文件"),
    ("p", "纳税人身份", "一般纳税人", "一般纳税人 / 小规模纳税人。影响发票台账进销项口径与申报口径桥接提示；政策参数按公告维护，不在此内置税率"),
    ("h", "第二步：维护科目表"),
    ("b", "科目表", "已内置 120 个科目（含税费明细与新准则常用科目），每个科目都绑定了报表项目、符号、现金流分类。新增科目时类别/方向/报表归属/报表项目/现金流分类必须一起填；带「.」的编码为二级科目，上级编码自动带出。"),
     ("b", "核销记录", "一笔收款/付款可核销多张单据：在「核销记录」表一行填一笔核销关系（类型、被核销单据号、核销金额）。应收/应付台账的已核销金额由该表多对多汇总；原凭证 J 列「核销单据号」保留作快捷核销。"),
    ("b", "报表项目", "必须与「报表取数」表里的项目名一字不差，否则报表取不到数——这是最常见的漏数原因。"),
    ("b", "符号", "资产、负债、权益、收入类填 +1；备抵科目（累计折旧、坏账准备、库存股）和「以负数列示」的损失类（信用减值损失、资产减值损失）填 -1。"),
    ("h", "第三步：录凭证"),
    ("b", "凭证分录", "一行一个分录行，同一凭证用同一个「凭证字号」。借方金额、贷方金额只填一边。"),
    ("b", "科目编码", "只能选末级科目，用下拉框选；填了非末级或错误编码，右侧会提示「科目不存在」。"),
    ("b", "往来单位", "涉及应收/应付/预收/预付的分录必须填，否则应收应付台账汇总不到这个客户。"),
    ("b", "单据号", "应收账款、应付账款的发生行填发票号/合同号，形成台账的「单据」；核销统一在「核销记录」表登记（详见下方新条目），凭证 J 列仅作快捷单对单核销。"),
     ("b", "往来单位主数据", "字典 D 列为客户（200 个）、G 列为供应商（200 个）；台账 B 列与往来汇总的客户/供应商两列均从对应区域下拉选取。"),
    ("b", "现金流项目", "只有现金、银行存款科目（1001/1002/1012）的分录才填，用来生成现金流量表。漏填会导致现金流量表与资产负债表货币资金对不上，勾稽检查会报出来。"),
    ("b", "税种", "应交税费（2221）的分录必须选税种，税费台账靠它分类汇总本期计提与已缴；漏选则税费台账与科目余额对不上。"),
    ("b", "审核", "制单人录完后，由第二人在「审核」列逐行勾选「已审核」，凭证表顶部实时显示「已审核 / 总行数」。已审核的凭证不应再修改。"),
     ("h", "第四步：看报表（先录凭证再看报表）"),
    ("b", "科目余额表", "自动汇总每个科目的期初、本期借贷发生、期末余额，并算出「本期净发生」——利润表就是从这一列取数。"),
    ("b", "资产负债表 / 利润表", "全部由「报表取数」表的 SUMPRODUCT 按报表项目汇总，无需手工填任何一个数。"),
    ("b", "现金流量表", "按凭证分录里的「现金流项目」汇总；末三行自动与资产负债表货币资金核对。"),
    ("b", "应收台账 / 应付台账", "一张单据一行，已核销金额由「核销记录」按单据号多对多汇总，未收/未付余额、账龄天数、账龄分档、逾期天数与逾期状态全部实时算出；「信用期」逐单可改，台账底部给出已逾期未结金额。"),
    ("b", "税费台账", "应交税费按税种拆分：期初未交手工填，本期计提/已缴纳由凭证 O 列「税种」自动归类。"),
    ("b", "勾稽检查", "自动校验，出现「✘」就按右侧提示排查；全绿才说明账实相符、报表可信。"),
    ("h", "第五步：期间、结账与归档（顺序纠错：在核对报表之后再结转锁账）"),
     ("b", "期间表", "每月一行，起始日/截止日与状态（未锁账/已结账/已锁账）。凭证按日期自动归属，锁账期间不应再录凭证。"),
     ("b", "期末结转凭证", "本系统采用「不结转也能出报表」口径：利润表净利润直接取损益类科目净发生，未分配利润＝4104 期初＋损益合计－提取盈余公积，因此日常无需录结转凭证。若需正式结转，按「凭证模板」中的记-024（损益转 4103 本年利润）/记-025（4103 转 4104 利润分配）两张模板录凭证；结转后损益合计归零、本年利润承接净利润，报表取数表逻辑不变。"),
    ("h", "系统中的三条硬规则"),
    ("b", "不做期末结转也能出报表", "未分配利润＝利润分配＋本年利润＋(损益类净发生)。没结转时第三项就是本期净利润；结转后第三项归零、本年利润顶上，两种状态下报表都平。"),
    ("b", "审核与制单分离", "本原型只做数据校验，不做权限。正式使用必须两人复核：制单人在凭证上签章，审核人核对原始凭证后放行，已审核凭证不得再改。"),
    ("b", "凭证号连续", "同一期间内凭证字号必须连续不重号；作废凭证保留号位并标注作废，不得删行——否则审计时无法证明凭证完整。"),
]

r = 4
for rec in FLOW:
    if rec[0] == "h":
        ws0.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        c = ws0.cell(row=r, column=1, value=rec[1])
        c.font, c.fill = F_SEC, FILL_SEC
        c.font = Font(name="微软雅黑", size=10, bold=True, color=NAVY)
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws0.row_dimensions[r].height = 24
        box(ws0, r, r, 1, 6)
        r += 1
    elif rec[0] == "p":
        ws0.cell(row=r, column=2, value=rec[1]).font = F_ITEM
        ws0.cell(row=r, column=2).alignment = LEFT
        c = ws0.cell(row=r, column=3, value=rec[2])
        c.font, c.fill, c.alignment = F_SUM, FILL_INPUT, RIGHT
        if isinstance(rec[2], (_date, str)) and (not isinstance(rec[2], str) or not rec[2].startswith("=")):
            c.number_format = "yyyy-mm-dd"
            c.alignment = CENTER
        else:
            c.number_format = NUM
        if rec[1] == "账龄基准日":
            c.fill = FILL_CALC
            c.number_format = "yyyy-mm-dd"
            c.alignment = CENTER
        elif rec[1] == "期初现金及现金等价物":
            c.number_format = NUM
        ws0.cell(row=r, column=6, value=rec[3]).font = F_NOTE
        ws0.cell(row=r, column=6).alignment = LEFTW
        ws0.row_dimensions[r].height = 18
        box(ws0, r, r, 1, 6)
        r += 1
    else:
        ws0.cell(row=r, column=2, value=rec[1]).font = Font(name="宋体", size=9, bold=True)
        ws0.cell(row=r, column=2).alignment = Alignment(horizontal="left", vertical="top", indent=1)
        ws0.merge_cells(start_row=r, start_column=3, end_row=r, end_column=6)
        c = ws0.cell(row=r, column=3, value=rec[2])
        c.font = Font(name="宋体", size=9)
        c.alignment = Alignment(horizontal="left", vertical="top", wrap_text=True, indent=1)
        n = max(1, (len(rec[2]) + 44) // 45)
        ws0.row_dimensions[r].height = 15 * n + 5
        box(ws0, r, r, 1, 6)
        r += 1

# 参数单元格位置（后面公式要引用）
P_START = "'使用流程'!$C$5"
P_END = "'使用流程'!$C$6"
P_AGING = "'使用流程'!$C$7"
P_RESTRICT = "'使用流程'!$C$8"
P_BEGCASH = "'使用流程'!$C$9"
P_START_PERIOD = "'使用流程'!$C$10"   # B2：账套启用期间，如 2026-01
P_STANDARD = "'使用流程'!$C$11"       # O2：会计准则模式（企业会计准则 / 小企业会计准则）
P_JV_CAP = "'使用流程'!$C$12"         # O3：凭证容量上限

# ================================================================ 2 科目表
ws1 = wb.create_sheet("科目表")
setup_page(ws1, [10, 22, 8, 8, 14, 26, 6, 40, 12, 12, 10], landscape=False)
title_row(ws1, "会计科目表（末级科目 → 报表项目映射）", 11,
          "★ 这张表是整套系统的中枢：凭证只能选这里的科目，报表只能按这里的「报表项目」汇总。改映射＝改报表取数口径。")

heads = ["科目编码", "科目名称", "类别", "方向", "报表归属", "报表项目", "符号", "说明 / 取数口径", "上级编码", "现金流分类", "是否末级"]
for i, h in enumerate(heads, start=1):
    c = ws1.cell(row=COA_HDR, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws1.row_dimensions[COA_HDR].height = 26

# P0-3 现金流分类（供间接法补充资料按科目筛选使用）
def cf_class(code, cat, item):
    c = str(code)
    if c in ("1001", "1002", "1012"):
        return "现金"
    if c.startswith("2221"):
        return "经营"
    if c.startswith(("1122", "1123", "1221", "1231", "1403", "1405", "1408", "1411",
                     "1471", "2202", "2203", "2205", "2211", "2241", "2242")):
        return "经营"
    if c.startswith(("1101", "1501", "1502", "1503", "1511", "1521", "1531", "1532",
                     "1601", "1602", "1603", "1604", "1605", "1606", "1701", "1702",
                     "1703", "1801", "1604", "7012", "7031")):
        return "投资"
    if c.startswith(("2001", "2501", "2502", "2701", "2702", "2801", "4001", "4002",
                     "4004", "4101", "4103", "4104", "4201", "4301")):
        return "筹资"
    if cat == "损益":
        return "经营"
    return "非现金"

child_codes = {c.split(".")[0] for (c, *_rest) in COA if "." in str(c)}
for idx, (code, name, cat, side, rpt, item, sign, note) in enumerate(COA):
    r = COA_FIRST + idx
    parent = str(code).split(".")[0] if "." in str(code) else ""
    leaf = "否" if str(code) in child_codes else "是"
    vals = [code, name, cat, side, rpt, item, sign, note,
            parent, cf_class(code, cat, item), leaf]
    for j, v in enumerate(vals, start=1):
        c = ws1.cell(row=r, column=j, value=v)
        c.font = F_SUM if j == 1 else F_ITEM
        c.alignment = CENTER if j in (1, 3, 4, 5, 7, 9, 10, 11) else LEFT
        c.border = B_ALL
    ws1.cell(row=r, column=7).number_format = "+0;-0;0"
    ws1.cell(row=r, column=8).font = F_NOTE

# 冻结
ws1.freeze_panes = f"A{COA_HDR + 1}"

# ================================================================ 3 凭证分录
ws2 = wb.create_sheet("凭证分录")
setup_page(ws2, [11, 11, 30, 10, 20, 14, 14, 16, 14, 14, 30, 10, 22, 10, 12, 16, 9, 18, 12, 18])
title_row(ws2, "记账凭证分录表", 20,
          "★ 一行一个分录；同一凭证用同一「凭证字号」。现金/银行分录必须填「现金流项目」，应收应付发生行必须填「单据号」，应交税费分录必须选「税种」。")

# 校验汇总条
ws2.cell(row=3, column=1, value="分录行数").font = F_NOTE
ws2.cell(row=3, column=2, value=f"=COUNTA($D${JV_FIRST}:$D${JV_LAST})").font = F_SUM
ws2.cell(row=3, column=2).alignment = CENTER
ws2.cell(row=3, column=4, value="借方合计").font = F_NOTE
c = ws2.cell(row=3, column=5, value=f"=SUM($F${JV_FIRST}:$F${JV_LAST})")
c.font, c.number_format, c.alignment = F_SUM, NUM, RIGHT
ws2.cell(row=3, column=6, value="贷方合计").font = F_NOTE
c = ws2.cell(row=3, column=7, value=f"=SUM($G${JV_FIRST}:$G${JV_LAST})")
c.font, c.number_format, c.alignment = F_SUM, NUM, RIGHT
ws2.cell(row=3, column=9, value="差额").font = F_NOTE
c = ws2.cell(row=3, column=10, value="=E3-G3")
c.font, c.number_format, c.alignment = F_SUM, NUM, RIGHT
c = ws2.cell(row=3, column=12, value='=IF(ABS(J3)<0.005,"✔ 借贷平衡","✘ 不平")')
c.font = F_SUM
c.alignment = CENTER
c = ws2.cell(row=3, column=13, value="审核进度")
c.font = F_NOTE
c.alignment = RIGHT
c = ws2.cell(row=3, column=14,
             value=f'=COUNTIF($N${JV_FIRST}:$N${JV_LAST},"已审核")&" / "&COUNTA($D${JV_FIRST}:$D${JV_LAST})')
c.font, c.alignment = F_SUM, CENTER
# O3：容量预警（当前行数 / 上限）
ws2.cell(row=3, column=16, value="容量").font = F_NOTE
ws2.cell(row=3, column=16).alignment = RIGHT
ws2.merge_cells(start_row=3, start_column=17, end_row=3, end_column=20)
c = ws2.cell(row=3, column=17,
             value=(f'=IF(COUNTA($D${JV_FIRST}:$D${JV_LAST})>={P_JV_CAP},'
                    f'"✘ 已满，请归档换文件",'
                    f'IF(COUNTA($D${JV_FIRST}:$D${JV_LAST})>={P_JV_CAP}*0.9,'
                    f'"⚠ 接近上限，准备归档","✔ 余 "&({P_JV_CAP}-COUNTA($D${JV_FIRST}:$D${JV_LAST}))&" 行"))'))
c.font, c.alignment = F_SUM, CENTER
box(ws2, 3, 3, 1, 20)

jheads = ["日期", "凭证字号", "摘要", "科目编码", "科目名称", "借方金额", "贷方金额",
          "往来单位", "单据号", "核销单据号", "现金流项目", "凭证校验", "提示", "审核", "税种",
          "不含税金额", "税率", "价税校验", "录入人", "录入时间"]
for i, h in enumerate(jheads, start=1):
    c = ws2.cell(row=JV_HDR, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws2.row_dimensions[JV_HDR].height = 28

coa_range = f"科目表!$A${COA_FIRST}:$A${COA_LAST}"
coa_full = f"科目表!$A${COA_FIRST}:$K${COA_LAST}"

for r in range(JV_FIRST, JV_LAST + 1):
    for c in range(1, 21):
        cell = ws2.cell(row=r, column=c)
        cell.border = B_ALL
        cell.font = F_ITEM
    ws2.cell(row=r, column=1).number_format = "yyyy-mm-dd"
    ws2.cell(row=r, column=1).alignment = CENTER
    ws2.cell(row=r, column=2).alignment = CENTER
    ws2.cell(row=r, column=3).alignment = LEFT
    ws2.cell(row=r, column=4).alignment = CENTER
    # 科目名称自动带出
    ws2.cell(row=r, column=5,
             value=f'=IF($D{r}="","",IFERROR(VLOOKUP($D{r},{coa_full},2,FALSE),"✘ 科目不存在"))').font = F_ITEM
    ws2.cell(row=r, column=5).alignment = LEFT
    ws2.cell(row=r, column=5).fill = FILL_CALC
    for c in (6, 7):
        ws2.cell(row=r, column=c).number_format = NUM
        ws2.cell(row=r, column=c).alignment = RIGHT
    for c in (6, 7):
        ws2.cell(row=r, column=c).fill = FILL_INPUT
    for c in (8, 9, 10, 11):
        ws2.cell(row=r, column=c).alignment = LEFT
        ws2.cell(row=r, column=c).fill = FILL_INPUT
    # 凭证校验（同一凭证字号借贷是否相等）
    ws2.cell(row=r, column=12,
             value=f'=IF($B{r}="","",IF(ABS(SUMIF($B${JV_FIRST}:$B${JV_LAST},$B{r},$F${JV_FIRST}:$F${JV_LAST})'
                   f'-SUMIF($B${JV_FIRST}:$B${JV_LAST},$B{r},$G${JV_FIRST}:$G${JV_LAST}))<0.005,"✔","✘"))').font = F_ITEM
    ws2.cell(row=r, column=12).alignment = CENTER
    ws2.cell(row=r, column=12).fill = FILL_CALC
    # 提示（A1 锁账 / A5 字号重复与日期不一致 / 原有借贷与必填校验）
    ws2.cell(row=r, column=13,
             value=(
                 f'=IF($A{r}="","",'
                 f'IF(COUNTIFS(期间表!$D$5:$D$16,"已锁账",期间表!$B$5:$B$16,"<="&$A{r},期间表!$C$5:$C$16,">="&$A{r})>0,'
                 f'"✘ 该期间已锁账，禁止录入或修改",'
                 f'IF($D{r}="","",'
                 f'IF(AND($B{r}<>"",COUNTIF($B${JV_FIRST}:$B${JV_LAST},$B{r})>COUNTIFS($B${JV_FIRST}:$B${JV_LAST},$B{r},$D${JV_FIRST}:$D${JV_LAST},"<>" )),'
                 f'"✘ 同一凭证字号存在空科目行",'
                 f'IF(AND($B{r}<>"",$D{r}<>"",COUNTIFS($B${JV_FIRST}:$B${JV_LAST},$B{r},$D${JV_FIRST}:$D${JV_LAST},$D{r})>1),'
                 f'"✘ 同凭证同科目重复（可能重复录入）",'
                 f'IF(AND($B{r}<>"",COUNTIFS($B${JV_FIRST}:$B${JV_LAST},$B{r},$A${JV_FIRST}:$A${JV_LAST},"<>"&$A{r})>0),'
                 f'"⚠ 同一凭证字号日期不一致",'
                 f'IF(AND($F{r}<>"",$G{r}<>""),"✘ 借贷只能填一边",'
                 f'IF(AND($F{r}="",$G{r}=""),"✘ 金额为空",'
                 f'IF(AND(LEFT($D{r},4)="1001",$K{r}=""),"⚠ 现金分录缺现金流项目",'
                 f'IF(AND(LEFT($D{r},4)="1002",$K{r}=""),"⚠ 银行分录缺现金流项目",'
                 f'IF(AND(OR(LEFT($D{r},4)="1122",LEFT($D{r},4)="2202"),$H{r}=""),"⚠ 应收应付缺往来单位",'
                 f'IF(AND(OR(LEFT($D{r},4)="1122",LEFT($D{r},4)="2202"),$F{r}<>"",$I{r}=""),"⚠ 应收应付发生行缺单据号",""))))))))))'
             )).font = F_WARN
    ws2.cell(row=r, column=13).alignment = LEFT
    ws2.cell(row=r, column=13).fill = FILL_CALC
    # 审核状态（手工选择，制单人之外的第二人勾选）
    c = ws2.cell(row=r, column=14)
    c.fill, c.alignment = FILL_INPUT, CENTER
    # 税种（2221 应交税费分录必填，供税费台账分类汇总）
    c = ws2.cell(row=r, column=15)
    c.fill, c.alignment = FILL_INPUT, CENTER
    # P0-8 价税分离：P 不含税金额（黄）/ Q 税率（黄）/ R 校验（公式）
    for cc in (16, 17):
        c = ws2.cell(row=r, column=cc)
        c.fill, c.alignment = FILL_INPUT, RIGHT
        c.number_format = NUM if cc == 16 else "0.00%"
    c = ws2.cell(row=r, column=18,
                 value=(f'=IF($D{r}="","",IF(OR($P{r}="",$Q{r}=""),"",'
                        f'IF(ABS(ROUND($P{r}*(1+$Q{r}),2)-($F{r}+$G{r}))<0.02,"✔","✘ 价税不平")))'))
    c.fill, c.alignment, c.font = FILL_CALC, CENTER, F_ITEM
    # P2-4 审计追踪：录入人/录入时间（手工填写，制单与审核分离）
    for cc in (19, 20):
        c = ws2.cell(row=r, column=cc)
        c.fill, c.alignment = FILL_INPUT, CENTER
    ws2.cell(row=r, column=20).number_format = "yyyy-mm-dd hh:mm"

ws2.freeze_panes = f"D{JV_HDR + 1}"

dv_code = DataValidation(type="list", formula1=f"={coa_range}", allow_blank=True,
                         showErrorMessage=True, errorTitle="科目无效",
                         error="请从「科目表」中选择末级科目编码")
ws2.add_data_validation(dv_code)
dv_code.add(f"D{JV_FIRST}:D{JV_LAST}")

# 现金流项目下拉：引用字典表
dv_cf = DataValidation(type="list", formula1="=字典!$B$3:$B$22", allow_blank=True,
                       showErrorMessage=False)
ws2.add_data_validation(dv_cf)
dv_cf.add(f"K{JV_FIRST}:K{JV_LAST}")

dv_audit = DataValidation(type="list", formula1='"未审核,已审核,已记账"', allow_blank=True,
                          showErrorMessage=False)
ws2.add_data_validation(dv_audit)
dv_audit.add(f"N{JV_FIRST}:N{JV_LAST}")

dv_tax = DataValidation(type="list", formula1="=字典!$F$3:$F$9", allow_blank=True,
                        showErrorMessage=False)
ws2.add_data_validation(dv_tax)
dv_tax.add(f"O{JV_FIRST}:O{JV_LAST}")

# ================================================================ 4 字典
ws3 = wb.create_sheet("字典")
setup_page(ws3, [4, 52, 12, 22, 22, 22, 22], landscape=False)
title_row(ws3, "下拉字典", 7)
for i, h in enumerate(["#", "现金流项目（凭证 K 列下拉）", "取数侧", "客户（D3:D202）",
                        "账龄分档边界（天）", "税种（凭证 O 列下拉）", "供应商（G3:G202）"], start=1):
    c = ws3.cell(row=2, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws3.row_dimensions[2].height = 26

for idx, (grp, name, side) in enumerate(CF_ITEMS):
    r = 3 + idx
    ws3.cell(row=r, column=1, value=idx + 1).font = F_ITEM
    ws3.cell(row=r, column=1).alignment = CENTER
    ws3.cell(row=r, column=2, value=name).font = F_ITEM
    ws3.cell(row=r, column=2).alignment = LEFT
    ws3.cell(row=r, column=3, value="借方" if side == "借" else "贷方").font = F_ITEM
    ws3.cell(row=r, column=3).alignment = CENTER
    box(ws3, r, r, 1, 7)

TAX_KINDS = ["增值税", "城建税及教育费附加", "企业所得税", "印花税", "个人所得税", "其他税费"]
for idx, t in enumerate(TAX_KINDS):
    r = 3 + idx
    c = ws3.cell(row=r, column=6, value=t)
    c.font, c.fill, c.alignment, c.border = F_ITEM, FILL_INPUT, LEFT, B_ALL

CUSTOMERS = ["客户乙", "客户丙"]
SUPPLIERS = ["甲供应商", "乙供应商"]
for idx, p in enumerate(CUSTOMERS):
    c = ws3.cell(row=3 + idx, column=4, value=p)
    c.font, c.fill, c.alignment, c.border = F_ITEM, FILL_INPUT, LEFT, B_ALL
for idx, p in enumerate(SUPPLIERS):
    c = ws3.cell(row=3 + idx, column=7, value=p)
    c.font, c.fill, c.alignment, c.border = F_ITEM, FILL_INPUT, LEFT, B_ALL
for r in range(3 + max(len(CUSTOMERS), len(SUPPLIERS)), PARTNER_LAST + 1):
    for col in (4, 7):
        c = ws3.cell(row=r, column=col)
        c.fill, c.border = FILL_INPUT, B_ALL

for idx, (lab, val) in enumerate([("0-30 天上限", 30), ("31-60 天上限", 60), ("61-90 天上限", 90), ("90 天以上", "无上限")]):
    r = 3 + idx
    c = ws3.cell(row=r, column=5, value=val)
    c.font, c.alignment = F_ITEM, CENTER
    c.border = B_ALL
    ws3.cell(row=r, column=5).fill = FILL_INPUT

# ================================================================ 5 科目余额表
ws4 = wb.create_sheet("科目余额表")
setup_page(ws4, [10, 20, 8, 6, 6, 22, 6, 15, 15, 15, 15, 15, 15, 12, 15])
title_row(ws4, "科目余额表（本期发生额与余额）", 15,
          "★ 期初余额 H 列：启用期间为 2026-01 时手工录入（黄色），否则自动承接「期间快照」上月期末（绿色）。本期借贷发生由凭证 SUMIFS 自动汇总；N 列现金流分类供间接法按经营/投资/筹资筛选。")

theads = ["科目编码", "科目名称", "类别", "方向", "报表归属", "报表项目", "符号",
          "期初余额", "本期借方发生", "本期贷方发生", "期末余额", "本期净发生",
          "损益贡献（贷正借负）", "现金流分类", "手工期初（首期录入）"]
for i, h in enumerate(theads, start=1):
    c = ws4.cell(row=TB_HDR, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws4.row_dimensions[TB_HDR].height = 30

for idx in range(len(COA)):
    r = TB_FIRST + idx
    src = COA_FIRST + idx
    ws4.cell(row=r, column=1, value=f"=科目表!$A{src}").font = F_SUM
    ws4.cell(row=r, column=1).alignment = CENTER
    for j, col in enumerate([2, 3, 4, 5, 6, 7], start=2):
        ws4.cell(row=r, column=j, value=f'=IFERROR(VLOOKUP($A{r},{coa_full},{col},FALSE),"")').font = F_ITEM
        ws4.cell(row=r, column=j).alignment = CENTER if j in (3, 4, 5, 7) else LEFT
    ws4.cell(row=r, column=2).font = F_ITEM
    # B2：首期取 O 列手工期初；非首期承接「期间快照」上月期末（空则回退 O 列）
    snap_base_row = SNAP_BASE_FIRST + idx
    # 期间表常量在后面定义（值固定为 5/16），此处用字面量避免前向引用
    prev_period = (f'IFERROR(INDEX(期间表!$A$5:$A$16,'
                   f'MAX(1,MATCH({P_START_PERIOD},期间表!$A$5:$A$16,0)-1)),"")')
    c = ws4.cell(row=r, column=8,
                 value=(f'=IF({P_START_PERIOD}="2026-01",$O{r},'
                        f'IF({prev_period}="",$O{r},'
                        f'IF(COUNTIFS(期间快照!$A${SNAP_FIRST}:$A${SNAP_LAST},$A{r},'
                        f'期间快照!$C${SNAP_FIRST}:$C${SNAP_LAST},{prev_period})>0,'
                        f'SUMIFS(期间快照!$D${SNAP_FIRST}:$D${SNAP_LAST},'
                        f'期间快照!$A${SNAP_FIRST}:$A${SNAP_LAST},$A{r},'
                        f'期间快照!$C${SNAP_FIRST}:$C${SNAP_LAST},{prev_period}),$O{r})))'))
    c.fill, c.number_format, c.alignment = FILL_CALC, NUM, RIGHT
    c = ws4.cell(row=r, column=15)
    c.fill, c.number_format, c.alignment = FILL_INPUT, NUM, RIGHT
    ws4.cell(row=r, column=9,
             value=f'=SUMIFS(凭证分录!$F${JV_FIRST}:$F${JV_LAST},凭证分录!$D${JV_FIRST}:$D${JV_LAST},$A{r})')
    ws4.cell(row=r, column=9).number_format = NUM
    ws4.cell(row=r, column=9).alignment = RIGHT
    ws4.cell(row=r, column=10,
             value=f'=SUMIFS(凭证分录!$G${JV_FIRST}:$G${JV_LAST},凭证分录!$D${JV_FIRST}:$D${JV_LAST},$A{r})')
    ws4.cell(row=r, column=10).number_format = NUM
    ws4.cell(row=r, column=10).alignment = RIGHT
    c = ws4.cell(row=r, column=11,
                 value=f'=IF($D{r}="借",$H{r}+$I{r}-$J{r},$H{r}+$J{r}-$I{r})')
    c.fill, c.number_format, c.alignment = FILL_CALC, NUM, RIGHT
    c = ws4.cell(row=r, column=12, value=f'=IF($D{r}="借",$I{r}-$J{r},$J{r}-$I{r})')
    c.fill, c.number_format, c.alignment = FILL_CALC, NUM, RIGHT
    # 损益贡献：贷方科目（收入类）+净发生，借方科目（成本费用类）−净发生；非损益科目为 0
    c = ws4.cell(row=r, column=13,
                 value=f'=IF($E{r}<>"利润表",0,IF($D{r}="贷",$L{r}-$L{r}+$L{r}*1,-$L{r}))')
    c = ws4.cell(row=r, column=13,
                 value=f'=IF($E{r}<>"利润表",0,IF($D{r}="贷",$L{r},-$L{r}))')
    c.fill, c.number_format, c.alignment = FILL_CALC, NUM, RIGHT
    # B3：现金流分类（科目表 J 列）落到余额表 N 列，供间接法按经营/投资/筹资筛选
    c = ws4.cell(row=r, column=14,
                 value=f'=IFERROR(VLOOKUP($A{r},科目表!$A$5:$K$124,10,FALSE),"")')
    c.fill, c.number_format, c.alignment = FILL_CALC, '@', CENTER
    for cc in range(1, 16):
        ws4.cell(row=r, column=cc).border = B_ALL

# 合计行
TOT = TB_LAST + 1
ws4.merge_cells(start_row=TOT, start_column=1, end_row=TOT, end_column=7)
c = ws4.cell(row=TOT, column=1, value="合计")
c.font, c.fill, c.alignment = F_SUM, FILL_SUM, CENTER
for col, rng in ((8, "H"), (9, "I"), (10, "J"), (11, "K"), (12, "L"), (13, "M")):
    c = ws4.cell(row=TOT, column=col, value=f"=SUM({rng}{TB_FIRST}:{rng}{TB_LAST})")
    c.font, c.fill, c.number_format, c.alignment = F_SUM, FILL_SUM, NUM, RIGHT
box(ws4, TOT, TOT, 1, 15, B_SUM)

ws4.freeze_panes = f"C{TB_HDR + 1}"

# ================================================================ 6 报表取数
ws5 = wb.create_sheet("报表取数")
setup_page(ws5, [16, 26, 18, 18, 18, 50])
title_row(ws5, "报表取数（科目 → 报表项目）", 6,
          "★ 全部为公式：按「报表归属＋报表项目」把科目余额加权求和。资产负债表取「期末余额」和「期初余额」，利润表取「本期净发生」。")

heads5 = ["报表归属", "报表项目", "期末取数", "期初取数", "本期损益净额", "取数说明"]
for i, h in enumerate(heads5, start=1):
    c = ws5.cell(row=4, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws5.row_dimensions[4].height = 26

tb_f = f"科目余额表!$F${TB_FIRST}:$F${TB_LAST}"
tb_g = f"科目余额表!$G${TB_FIRST}:$G${TB_LAST}"
tb_e = f"科目余额表!$E${TB_FIRST}:$E${TB_LAST}"
tb_k = f"科目余额表!$K${TB_FIRST}:$K${TB_LAST}"
tb_h = f"科目余额表!$H${TB_FIRST}:$H${TB_LAST}"
tb_l = f"科目余额表!$L${TB_FIRST}:$L${TB_LAST}"

map_fin, map_pl = {}, {}
r = 5
ws5.cell(row=r, column=1, value="资产负债表").font = Font(name="宋体", size=9, bold=True, color="C00000")
r += 1
for item in BS_ITEMS:
    ws5.cell(row=r, column=1, value="资产负债表").font = F_ITEM
    ws5.cell(row=r, column=1).alignment = CENTER
    ws5.cell(row=r, column=2, value=item).font = F_ITEM
    ws5.cell(row=r, column=2).alignment = LEFT
    ws5.cell(row=r, column=3,
             value=f'=SUMPRODUCT(({tb_e}="资产负债表")*({tb_f}=$B{r})*{tb_g}*{tb_k})')
    ws5.cell(row=r, column=4,
             value=f'=SUMPRODUCT(({tb_e}="资产负债表")*({tb_f}=$B{r})*{tb_g}*{tb_h})')
    for c_ in (3, 4):
        ws5.cell(row=r, column=c_).number_format = NUM
        ws5.cell(row=r, column=c_).alignment = RIGHT
        ws5.cell(row=r, column=c_).fill = FILL_CALC
    map_fin[item] = r
    ws5.cell(row=r, column=6, value="期末＝Σ(符号×期末余额)；期初＝Σ(符号×期初余额)").font = F_NOTE
    ws5.cell(row=r, column=6).alignment = LEFTW
    for cc in range(1, 7):
        ws5.cell(row=r, column=cc).border = B_ALL
    r += 1

r += 1
ws5.cell(row=r, column=1, value="利润表").font = Font(name="宋体", size=9, bold=True, color="C00000")
r += 1
for item in PL_ITEMS:
    ws5.cell(row=r, column=1, value="利润表").font = F_ITEM
    ws5.cell(row=r, column=1).alignment = CENTER
    ws5.cell(row=r, column=2, value=item).font = F_ITEM
    ws5.cell(row=r, column=2).alignment = LEFT
    ws5.cell(row=r, column=3).value = None
    ws5.cell(row=r, column=4).value = None
    ws5.cell(row=r, column=5,
             value=f'=SUMPRODUCT(({tb_e}="利润表")*({tb_f}=$B{r})*{tb_g}*{tb_l})')
    ws5.cell(row=r, column=5).number_format = NUM
    ws5.cell(row=r, column=5).alignment = RIGHT
    ws5.cell(row=r, column=5).fill = FILL_CALC
    map_pl[item] = r
    ws5.cell(row=r, column=6, value="本期净发生＝Σ(符号×按正常方向的借贷净额)").font = F_NOTE
    ws5.cell(row=r, column=6).alignment = LEFTW
    for cc in range(1, 7):
        ws5.cell(row=r, column=cc).border = B_ALL
    r += 1

PL_LAST_ROW = r - 1
# 损益合计（净利润的另一算法，用于未分配利润与勾稽）
r += 1
SUM_ROW = r
ws5.cell(row=r, column=1, value="利润表").font = F_ITEM
ws5.cell(row=r, column=1).alignment = CENTER
ws5.cell(row=r, column=2, value="★ 损益合计（全部损益类科目净发生之和）").font = F_SUM
ws5.cell(row=r, column=2).alignment = LEFT
first_pl = map_pl[PL_ITEMS[0]]
c = ws5.cell(row=r, column=5,
             value=f"=SUM(科目余额表!$M${TB_FIRST}:$M${TB_LAST})")
c.font, c.fill, c.number_format, c.alignment = F_SUM, FILL_SUM, NUM, RIGHT
ws5.cell(row=r, column=6, value="＝Σ符号×净发生；结转损益后应为 0，此时本年利润承接净利润").font = F_NOTE
ws5.cell(row=r, column=6).alignment = LEFTW
box(ws5, r, r, 1, 6)
NP_SUM = f"报表取数!$E${SUM_ROW}"

# ================================================================ 7 资产负债表
ws6 = wb.create_sheet("资产负债表")
setup_page(ws6, [34, 6, 18, 18, 14, 44])
title_row(ws6, "资产负债表", 6)

ws6.cell(row=2, column=1, value="编制单位：").font = F_META
ws6.merge_cells(start_row=2, start_column=2, end_row=2, end_column=3)
ws6.cell(row=2, column=2).border = Border(bottom=THIN)
c = ws6.cell(row=2, column=6, value="会企01表")
c.font, c.alignment = F_META, RIGHT
c = ws6.cell(row=3, column=1, value="编制日期：  年  月  日")
c.font = F_META
c = ws6.cell(row=3, column=6, value="单位：元")
c.font, c.alignment = F_META, RIGHT
c = ws6.cell(row=4, column=1,
             value="★ 全部数据来自「报表取数」，改凭证后本表自动更新；灰底双线行为公式合计。")
c.font = F_WARN

for i, h in enumerate(["项目", "行次", "期末余额", "期初余额", "变动额", "取数口径"], start=1):
    c = ws6.cell(row=6, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws6.row_dimensions[6].height = 26

BS_LAYOUT = [
    ("sec", "流动资产："),
    ("fin", "货币资金", 1, "库存现金＋银行存款＋其他货币资金"),
    ("fin", "交易性金融资产", 2, "1101"),
    ("fin", "应收票据", 3, "1121"),
    ("fin", "应收账款", 4, "1122 应收账款 − 1231 坏账准备"),
    ("fin", "预付款项", 5, "1123"),
    ("fin", "其他应收款", 6, "1221"),
    ("fin", "存货", 7, "原材料＋库存商品 − 存货跌价准备"),
    ("fin", "合同资产", 8, "1124"),
    ("sum", "流动资产合计", 9, "＝以上各项之和"),
    ("sec", "非流动资产："),
    ("fin", "债权投资", 10, "1501"),
    ("fin", "长期股权投资", 11, "1511"),
    ("fin", "固定资产", 12, "1601 − 1602 累计折旧"),
    ("fin", "在建工程", 13, "1604"),
    ("fin", "无形资产", 14, "1701 − 1702 累计摊销"),
    ("fin", "长期待摊费用", 15, "1801"),
    ("fin", "递延所得税资产", 16, "1811"),
    ("sum", "非流动资产合计", 17, "＝以上各项之和"),
    ("sum", "资产总计", 18, "＝流动资产合计＋非流动资产合计"),
    ("sec", "流动负债："),
    ("fin", "短期借款", 19, "2001"),
    ("fin", "应付票据", 20, "2201"),
    ("fin", "应付账款", 21, "2202"),
    ("fin", "预收款项", 22, "2203"),
    ("fin", "合同负债", 23, "2205"),
    ("fin", "应付职工薪酬", 24, "2211"),
    ("fin", "应交税费", 25, "2221"),
    ("fin", "其他应付款", 26, "2231＋2232＋2241"),
    ("sum", "流动负债合计", 27, "＝以上各项之和"),
    ("sec", "非流动负债："),
    ("fin", "长期借款", 28, "2501"),
    ("fin", "应付债券", 29, "2502"),
    ("fin", "长期应付款", 30, "2701"),
    ("fin", "预计负债", 31, "2801"),
    ("fin", "递延收益", 32, "2401"),
    ("fin", "递延所得税负债", 33, "2901"),
    ("sum", "非流动负债合计", 34, "＝以上各项之和"),
    ("sum", "负债合计", 35, "＝流动负债合计＋非流动负债合计"),
    ("sec", "所有者权益（或股东权益）："),
    ("fin", "实收资本（或股本）", 36, "4001"),
    ("fin", "资本公积", 37, "4002"),
    ("fin", "减：库存股", 38, "4201（以负数计入）"),
    ("fin", "其他综合收益", 39, "4003"),
    ("fin", "专项储备", 40, "4301"),
    ("fin", "盈余公积", 41, "4101"),
    ("fin", "未分配利润", 42, "4103＋4104＋损益合计（未结转时第三项即本期净利润）"),
    ("sum", "所有者权益合计", 43, "＝以上各项之和（库存股以负数计入）"),
    ("sum", "负债和所有者权益总计", 44, "＝负债合计＋所有者权益合计"),
]

ABS = {}   # 行号索引
r = 7
for rec in BS_LAYOUT:
    if rec[0] == "sec":
        ws6.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
        c = ws6.cell(row=r, column=1, value=rec[1])
        c.font = Font(name="宋体", size=9, bold=True, color=NAVY)
        c.fill = FILL_SEC
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for cc in range(1, 7):
            ws6.cell(row=r, column=cc).border = Border(bottom=THIN)
        ws6.row_dimensions[r].height = 20
        ABS[rec[1]] = r
        r += 1
        continue
    kind, label, seq, note = rec
    ws6.row_dimensions[r].height = 19
    c = ws6.cell(row=r, column=1, value=label)
    c.font = F_SUM if kind == "sum" else F_ITEM
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1 if kind == "fin" else 0)
    c = ws6.cell(row=r, column=2, value=seq)
    c.font = Font(name="宋体", size=9, color="808080")
    c.alignment = CENTER
    c = ws6.cell(row=r, column=6, value=note)
    c.font, c.alignment = F_NOTE, LEFTW
    for cc in (3, 4, 5):
        ws6.cell(row=r, column=cc).number_format = NUM
        ws6.cell(row=r, column=cc).alignment = RIGHT
    ABS[label] = r
    if kind == "sum":
        for cc in range(1, 7):
            ws6.cell(row=r, column=cc).fill = FILL_SUM
            ws6.cell(row=r, column=cc).border = B_SUM
    r += 1

# 取数公式
for item, row_ in BS_ROWS.items():
    trow = ABS[item]
    tr = map_fin[item]
    if item == "未分配利润":
        ws6.cell(row=trow, column=3, value=f"=报表取数!$C${tr}+{NP_SUM}")
        ws6.cell(row=trow, column=4, value=f"=报表取数!$D${tr}+0")
        ws6.cell(row=trow, column=6,
                 value="4103＋4104＋损益合计；期初＝期初未分配利润（期初无损益发生）")
    else:
        ws6.cell(row=trow, column=3, value=f"=报表取数!$C${tr}")
        ws6.cell(row=trow, column=4, value=f"=报表取数!$D${tr}")
    for cc in (3, 4):
        ws6.cell(row=trow, column=cc).fill = FILL_CALC
        ws6.cell(row=trow, column=cc).number_format = NUM
        ws6.cell(row=trow, column=cc).alignment = RIGHT

# 合计行公式
def rng3(labels):
    parts = []
    for lab in labels:
        rr_ = ABS[lab]
        parts.append(f"C{rr_}")
    return "+".join(parts)


CA = ["货币资金", "交易性金融资产", "应收票据", "应收账款", "预付款项", "其他应收款", "存货", "合同资产"]
NCA = ["债权投资", "长期股权投资", "固定资产", "在建工程", "无形资产", "长期待摊费用", "递延所得税资产"]
CL = ["短期借款", "应付票据", "应付账款", "预收款项", "合同负债", "应付职工薪酬", "应交税费", "其他应付款"]
NCL = ["长期借款", "应付债券", "长期应付款", "预计负债", "递延收益", "递延所得税负债"]
EQ = ["实收资本（或股本）", "资本公积", "减：库存股", "其他综合收益", "专项储备", "盈余公积", "未分配利润"]

SUMS = {
    "流动资产合计": CA,
    "非流动资产合计": NCA,
    "资产总计": ["流动资产合计", "非流动资产合计"],
    "流动负债合计": CL,
    "非流动负债合计": NCL,
    "负债合计": ["流动负债合计", "非流动负债合计"],
    "所有者权益合计": EQ,
    "负债和所有者权益总计": ["负债合计", "所有者权益合计"],
}
for sum_label, parts in SUMS.items():
    rr_ = ABS[sum_label]
    for col in ("C", "D", "E"):
        expr = "+".join(f"{col}{ABS[p]}" for p in parts)
        ws6.cell(row=rr_, column={"C": 3, "D": 4, "E": 5}[col], value=f"={expr}")
        ws6.cell(row=rr_, column={"C": 3, "D": 4, "E": 5}[col]).number_format = NUM
        ws6.cell(row=rr_, column={"C": 3, "D": 4, "E": 5}[col]).alignment = RIGHT

# 变动列（所有项目行）
for rec in BS_LAYOUT:
    if rec[0] == "sec":
        continue
    rr_ = ABS[rec[1]]
    ws6.cell(row=rr_, column=5,
             value=f'=IFERROR(C{rr_}-D{rr_},"")').number_format = NUM
    ws6.cell(row=rr_, column=5).alignment = RIGHT

ws6.freeze_panes = "A7"

# ================================================================ 8 利润表
ws7 = wb.create_sheet("利润表")
setup_page(ws7, [44, 6, 20, 56])
title_row(ws7, "利润表", 4)
ws7.cell(row=1, column=1).value = "利润表"
ws7.cell(row=1, column=1).font = F_TITLE
ws7.cell(row=2, column=1, value="编制单位：").font = F_META
ws7.merge_cells(start_row=2, start_column=2, end_row=2, end_column=3)
ws7.cell(row=2, column=2).border = Border(bottom=THIN)
c = ws7.cell(row=2, column=4, value="会企02表")
c.font, c.alignment = F_META, RIGHT
c = ws7.cell(row=3, column=1, value="会计期间：  年  月  至  年  月")
c.font = F_META
c = ws7.cell(row=3, column=4, value="单位：元")
c.font, c.alignment = F_META, RIGHT
c = ws7.cell(row=4, column=1,
             value="★ 本期金额＝「报表取数」的损益净发生；费用类以正数列示，损失类（信用减值、资产减值）以负数列示。")
c.font = F_WARN
c.alignment = Alignment(horizontal="left", vertical="center")

for i, h in enumerate(["项目", "行次", "本期金额", "计算关系 / 取数口径"], start=1):
    c = ws7.cell(row=6, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws7.row_dimensions[6].height = 26

PL_LAYOUT = [
    ("item", "一、营业收入", 1, "5001＋5051"),
    ("item", "减：营业成本", 2, "5401＋5402"),
    ("item", "　　税金及附加", 3, "5403"),
    ("item", "　　销售费用", 4, "5601"),
    ("item", "　　管理费用", 5, "5602"),
    ("item", "　　研发费用", 6, "5301"),
    ("item", "　　财务费用", 7, "5603（利息费用与利息收入未拆分，见附注）"),
    ("item", "加：其他收益", 8, "6051"),
    ("item", "　　投资收益（损失以“－”号填列）", 9, "6111"),
    ("item", "　　公允价值变动收益（损失以“－”号填列）", 10, "6101"),
    ("item", "　　信用减值损失（损失以“－”号填列）", 11, "6702，本身为负"),
    ("item", "　　资产减值损失（损失以“－”号填列）", 12, "6701，本身为负"),
    ("item", "　　资产处置收益（损失以“－”号填列）", 13, "6115"),
    ("sum", "二、营业利润（亏损以“－”号填列）", 14,
     "＝营业收入－营业成本－税金及附加－四项期间费用＋其他收益＋投资收益＋公允价值变动＋信用减值＋资产减值＋资产处置"),
    ("item", "加：营业外收入", 15, "6301"),
    ("item", "减：营业外支出", 16, "6711"),
    ("sum", "三、利润总额（亏损总额以“－”号填列）", 17, "＝营业利润＋营业外收入－营业外支出"),
    ("item", "减：所得税费用", 18, "6801"),
    ("sum", "四、净利润（净亏损以“－”号填列）", 19, "＝利润总额－所得税费用"),
]

APL = {}
r = 7
for kind, label, seq, note in PL_LAYOUT:
    ws7.row_dimensions[r].height = 19
    c = ws7.cell(row=r, column=1, value=label)
    c.font = F_SUM if kind == "sum" else F_ITEM
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1 if kind == "item" else 0)
    c = ws7.cell(row=r, column=2, value=seq)
    c.font = Font(name="宋体", size=9, color="808080")
    c.alignment = CENTER
    c = ws7.cell(row=r, column=4, value=note)
    c.font, c.alignment = F_NOTE, LEFTW
    c = ws7.cell(row=r, column=3)
    c.number_format, c.alignment = NUM, RIGHT
    if kind == "sum":
        for cc in range(1, 5):
            ws7.cell(row=r, column=cc).fill = FILL_SUM
            ws7.cell(row=r, column=cc).border = B_SUM
    APL[label] = r
    r += 1

PL_ITEM_LABELS = {
    "营业收入": "一、营业收入", "营业成本": "减：营业成本", "税金及附加": "　　税金及附加",
    "销售费用": "　　销售费用", "管理费用": "　　管理费用", "研发费用": "　　研发费用",
    "财务费用": "　　财务费用", "其他收益": "加：其他收益",
    "投资收益": "　　投资收益（损失以“－”号填列）",
    "公允价值变动收益": "　　公允价值变动收益（损失以“－”号填列）",
    "信用减值损失": "　　信用减值损失（损失以“－”号填列）",
    "资产减值损失": "　　资产减值损失（损失以“－”号填列）",
    "资产处置收益": "　　资产处置收益（损失以“－”号填列）",
    "营业外收入": "加：营业外收入", "营业外支出": "减：营业外支出",
    "所得税费用": "减：所得税费用",
}
for item, label in PL_ITEM_LABELS.items():
    rr_ = APL[label]
    ws7.cell(row=rr_, column=3, value=f"=报表取数!$E${map_pl[item]}")
    ws7.cell(row=rr_, column=3).fill = FILL_CALC
    ws7.cell(row=rr_, column=3).number_format = NUM
    ws7.cell(row=rr_, column=3).alignment = RIGHT

op = APL["二、营业利润（亏损以“－”号填列）"]
for col_ in (3,):
    ws7.cell(row=op, column=col_,
             value=(f"=C{APL['一、营业收入']}-C{APL['减：营业成本']}-C{APL['　　税金及附加']}"
                    f"-C{APL['　　销售费用']}-C{APL['　　管理费用']}-C{APL['　　研发费用']}-C{APL['　　财务费用']}"
                    f"+C{APL['加：其他收益']}+C{APL['　　投资收益（损失以“－”号填列）']}"
                    f"+C{APL['　　公允价值变动收益（损失以“－”号填列）']}"
                    f"+C{APL['　　信用减值损失（损失以“－”号填列）']}"
                    f"+C{APL['　　资产减值损失（损失以“－”号填列）']}"
                    f"+C{APL['　　资产处置收益（损失以“－”号填列）']}"))
ws7.cell(row=op, column=3).number_format = NUM
ws7.cell(row=op, column=3).alignment = RIGHT

tp = APL["三、利润总额（亏损总额以“－”号填列）"]
ws7.cell(row=tp, column=3,
         value=f"=C{op}+C{APL['加：营业外收入']}-C{APL['减：营业外支出']}")
ws7.cell(row=tp, column=3).number_format = NUM
ws7.cell(row=tp, column=3).alignment = RIGHT

np_ = APL["四、净利润（净亏损以“－”号填列）"]
ws7.cell(row=np_, column=3, value=f"=C{tp}-C{APL['减：所得税费用']}")
ws7.cell(row=np_, column=3).number_format = NUM
ws7.cell(row=np_, column=3).alignment = RIGHT

PL_NP_CELL = f"利润表!$C${np_}"
PL_OP_CELL = f"利润表!$C${op}"
PL_TP_CELL = f"利润表!$C${tp}"

ws7.freeze_panes = "A7"

# ================================================================ 9 现金流量表
ws8 = wb.create_sheet("现金流量表")
setup_page(ws8, [56, 6, 20, 52])
title_row(ws8, "现金流量表", 4)
ws8.cell(row=1, column=1).value = "现金流量表（直接法）"
ws8.cell(row=1, column=1).font = F_TITLE
ws8.cell(row=2, column=1, value="编制单位：").font = F_META
ws8.merge_cells(start_row=2, start_column=2, end_row=2, end_column=3)
ws8.cell(row=2, column=2).border = Border(bottom=THIN)
c = ws8.cell(row=2, column=4, value="会企03表")
c.font, c.alignment = F_META, RIGHT
c = ws8.cell(row=3, column=1, value="会计期间：  年  月  至  年  月")
c.font = F_META
c = ws8.cell(row=3, column=4, value="单位：元")
c.font, c.alignment = F_META, RIGHT
c = ws8.cell(row=4, column=1,
             value="★ 数据来自凭证分录「现金流项目」列：流入项目取借方发生，流出项目取贷方发生。末三行自动与资产负债表货币资金核对。")
c.font = F_WARN
c.alignment = Alignment(horizontal="left", vertical="center")

for i, h in enumerate(["项目", "行次", "本期金额", "取数口径"], start=1):
    c = ws8.cell(row=6, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws8.row_dimensions[6].height = 26

CF_LAYOUT = [
    ("sec", "一、经营活动产生的现金流量："),
    ("in", "销售商品、提供劳务收到的现金", 1),
    ("in", "收到的税费返还", 2),
    ("in", "收到其他与经营活动有关的现金", 3),
    ("sum", "经营活动现金流入小计", 4, ["销售商品、提供劳务收到的现金", "收到的税费返还", "收到其他与经营活动有关的现金"]),
    ("out", "购买商品、接受劳务支付的现金", 5),
    ("out", "支付给职工以及为职工支付的现金", 6),
    ("out", "支付的各项税费", 7),
    ("out", "支付其他与经营活动有关的现金", 8),
    ("sum", "经营活动现金流出小计", 9, ["购买商品、接受劳务支付的现金", "支付给职工以及为职工支付的现金", "支付的各项税费", "支付其他与经营活动有关的现金"]),
    ("net", "经营活动产生的现金流量净额", 10, ("经营活动现金流入小计", "经营活动现金流出小计")),
    ("sec", "二、投资活动产生的现金流量："),
    ("in", "收回投资收到的现金", 11),
    ("in", "取得投资收益收到的现金", 12),
    ("in", "处置固定资产、无形资产和其他长期资产收回的现金净额", 13),
    ("in", "收到其他与投资活动有关的现金", 14),
    ("sum", "投资活动现金流入小计", 15, ["收回投资收到的现金", "取得投资收益收到的现金",
                                     "处置固定资产、无形资产和其他长期资产收回的现金净额",
                                     "收到其他与投资活动有关的现金"]),
    ("out", "购建固定资产、无形资产和其他长期资产支付的现金", 16),
    ("out", "投资支付的现金", 17),
    ("out", "支付其他与投资活动有关的现金", 18),
    ("sum", "投资活动现金流出小计", 19, ["购建固定资产、无形资产和其他长期资产支付的现金",
                                     "投资支付的现金", "支付其他与投资活动有关的现金"]),
    ("net", "投资活动产生的现金流量净额", 20, ("投资活动现金流入小计", "投资活动现金流出小计")),
    ("sec", "三、筹资活动产生的现金流量："),
    ("in", "吸收投资收到的现金", 21),
    ("in", "取得借款收到的现金", 22),
    ("in", "收到其他与筹资活动有关的现金", 23),
    ("sum", "筹资活动现金流入小计", 24, ["吸收投资收到的现金", "取得借款收到的现金", "收到其他与筹资活动有关的现金"]),
    ("out", "偿还债务支付的现金", 25),
    ("out", "分配股利、利润或偿付利息支付的现金", 26),
    ("out", "支付其他与筹资活动有关的现金", 27),
    ("sum", "筹资活动现金流出小计", 28, ["偿还债务支付的现金", "分配股利、利润或偿付利息支付的现金",
                                     "支付其他与筹资活动有关的现金"]),
    ("net", "筹资活动产生的现金流量净额", 29, ("筹资活动现金流入小计", "筹资活动现金流出小计")),
    ("sec", "四、汇率变动及净增加额："),
    ("fx", "汇率变动对现金及现金等价物的影响", 30),
    ("sum", "五、现金及现金等价物净增加额", 31,
     ("经营活动产生的现金流量净额", "投资活动产生的现金流量净额", "筹资活动产生的现金流量净额", "汇率变动对现金及现金等价物的影响")),
    ("beg", "加：期初现金及现金等价物余额", 32),
    ("end", "六、期末现金及现金等价物余额", 33),
    ("sec", "补充资料（与资产负债表核对）："),
    ("link", "期末货币资金余额（取自资产负债表）", 34),
    ("restrict", "减：受限货币资金（保证金、冻结存款等）", 35),
    ("chk", "期末现金及现金等价物余额（补充资料）", 36),
]

ACF = {}
r = 7
for rec in CF_LAYOUT:
    kind = rec[0]
    if kind == "sec":
        ws8.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
        c = ws8.cell(row=r, column=1, value=rec[1])
        c.font = Font(name="宋体", size=9, bold=True, color=NAVY)
        c.fill = FILL_SEC
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for cc in range(1, 5):
            ws8.cell(row=r, column=cc).border = Border(bottom=THIN)
        ws8.row_dimensions[r].height = 20
        r += 1
        continue
    label, seq = rec[1], rec[2]
    ws8.row_dimensions[r].height = 19
    c = ws8.cell(row=r, column=1, value=label)
    c.font = F_SUM if kind in ("sum", "net", "end", "chk") else F_ITEM
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1 if kind in ("in", "out") else 0)
    c = ws8.cell(row=r, column=2, value=seq)
    c.font = Font(name="宋体", size=9, color="808080")
    c.alignment = CENTER
    c = ws8.cell(row=r, column=3)
    c.number_format, c.alignment = NUM, RIGHT
    if kind in ("sum", "net", "end", "chk"):
        for cc in range(1, 5):
            ws8.cell(row=r, column=cc).fill = FILL_SUM
            ws8.cell(row=r, column=cc).border = B_SUM
    ACF[label] = r
    r += 1

cf_f = f"凭证分录!$F${JV_FIRST}:$F${JV_LAST}"
cf_g = f"凭证分录!$G${JV_FIRST}:$G${JV_LAST}"
cf_k = f"凭证分录!$K${JV_FIRST}:$K${JV_LAST}"

for rec in CF_LAYOUT:
    if rec[0] in ("in",):
        rr_ = ACF[rec[1]]
        ws8.cell(row=rr_, column=3, value=f'=SUMIFS({cf_f},{cf_k},"{rec[1]}")')
        ws8.cell(row=rr_, column=3).fill = FILL_CALC
        ws8.cell(row=rr_, column=3).number_format = NUM
        ws8.cell(row=rr_, column=3).alignment = RIGHT
        ws8.cell(row=rr_, column=4, value="Σ借方发生（同现金流项目）").font = F_NOTE
    elif rec[0] == "out":
        rr_ = ACF[rec[1]]
        ws8.cell(row=rr_, column=3, value=f'=SUMIFS({cf_g},{cf_k},"{rec[1]}")')
        ws8.cell(row=rr_, column=3).fill = FILL_CALC
        ws8.cell(row=rr_, column=3).number_format = NUM
        ws8.cell(row=rr_, column=3).alignment = RIGHT
        ws8.cell(row=rr_, column=4, value="Σ贷方发生（同现金流项目）").font = F_NOTE
    elif rec[0] == "sum":
        rr_ = ACF[rec[1]]
        expr = "+".join(f"C{ACF[p]}" for p in rec[3])
        ws8.cell(row=rr_, column=3, value=f"={expr}")
        ws8.cell(row=rr_, column=3).number_format = NUM
        ws8.cell(row=rr_, column=3).alignment = RIGHT
        ws8.cell(row=rr_, column=4, value="＝以上各项之和").font = F_NOTE
    elif rec[0] == "net":
        rr_ = ACF[rec[1]]
        a, b = rec[3]
        ws8.cell(row=rr_, column=3, value=f"=C{ACF[a]}-C{ACF[b]}")
        ws8.cell(row=rr_, column=3).number_format = NUM
        ws8.cell(row=rr_, column=3).alignment = RIGHT
        ws8.cell(row=rr_, column=4, value="＝流入小计－流出小计").font = F_NOTE

fx_r = ACF["汇率变动对现金及现金等价物的影响"]
ws8.cell(row=fx_r, column=3,
         value=f'=SUMIFS({cf_f},{cf_k},"汇率变动对现金的影响")-SUMIFS({cf_g},{cf_k},"汇率变动对现金的影响")')
ws8.cell(row=fx_r, column=3).fill = FILL_CALC
ws8.cell(row=fx_r, column=3).number_format = NUM
ws8.cell(row=fx_r, column=3).alignment = RIGHT
ws8.cell(row=fx_r, column=4, value="借方－贷方（同现金流项目）").font = F_NOTE

beg_r = ACF["加：期初现金及现金等价物余额"]
c = ws8.cell(row=beg_r, column=3, value=f"={P_BEGCASH}")
c.fill, c.number_format, c.alignment = FILL_INPUT, NUM, RIGHT
ws8.cell(row=beg_r, column=4, value="手工录入＝上期期末现金及等价物（见「使用流程」参数）").font = F_NOTE

link_r = ACF["期末货币资金余额（取自资产负债表）"]
ws8.cell(row=link_r, column=3, value=f"=资产负债表!$C${ABS['货币资金']}")
ws8.cell(row=link_r, column=3).fill = FILL_CALC
ws8.cell(row=link_r, column=3).number_format = NUM
ws8.cell(row=link_r, column=3).alignment = RIGHT
ws8.cell(row=link_r, column=4, value="公式引用资产负债表「货币资金」期末数").font = F_NOTE

res_r = ACF["减：受限货币资金（保证金、冻结存款等）"]
c = ws8.cell(row=res_r, column=3, value=f"={P_RESTRICT}")
c.fill, c.number_format, c.alignment = FILL_INPUT, NUM, RIGHT
ws8.cell(row=res_r, column=4, value="手工录入（见「使用流程」参数）").font = F_NOTE

chk_r = ACF["期末现金及现金等价物余额（补充资料）"]
ws8.cell(row=chk_r, column=3, value=f"=C{link_r}-C{res_r}")
ws8.cell(row=chk_r, column=3).number_format = NUM
ws8.cell(row=chk_r, column=3).alignment = RIGHT
ws8.cell(row=chk_r, column=4, value="＝货币资金－受限资金；应与「六、」一致").font = F_NOTE

end_r = ACF["六、期末现金及现金等价物余额"]
net_r = ACF["五、现金及现金等价物净增加额"]
ws8.cell(row=end_r, column=3, value=f"=C{net_r}+C{beg_r}")
ws8.cell(row=end_r, column=3).number_format = NUM
ws8.cell(row=end_r, column=3).alignment = RIGHT
ws8.cell(row=end_r, column=4, value="＝净增加额＋期初余额").font = F_NOTE

ws8.freeze_panes = "A7"

# ================================================================ 10 应收台账
def build_ledger(ws, kind):
    """kind: 'ar' 应收 / 'ap' 应付"""
    is_ar = kind == "ar"
    subj = "1122" if is_ar else "2202"
    deb_col, cred_col = ("F", "G") if is_ar else ("G", "F")  # 发生时在借/贷方
    title = "应收台账（按单据核销）" if is_ar else "应付台账（按单据核销）"
    setup_page(ws, [15, 14, 12, 15, 15, 15, 10, 11, 10, 11, 12, 36, 14])
    title_row(ws, title, 14,
              "★ 一张单据一行。金额为发生额（应收＝销售/开票金额，应付＝采购/入库金额）；已核销由「核销记录」表按单据号多对多汇总，未核销余额与账龄实时更新。应收台账 M 列可把信用风险显著不同的单据标为「是」做单项评估，标记后该单据从账龄组合中剔除。")

    heads = ["单据号", "往来单位", "发生日期" if is_ar else "入账日期", "单据金额", "已核销金额",
             "未核销余额", "账龄天数", "账龄分档", "信用期(天)", "逾期天数", "逾期状态", "备注"]
    if is_ar:
        heads.append("单项评估标记")
    heads.append("合同号")
    for i, h in enumerate(heads, start=1):
        c = ws.cell(row=4, column=i, value=h)
        c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
    ws.row_dimensions[4].height = 28

    FIRST, ROWS = 5, 200
    LAST = FIRST + ROWS - 1
    # 已核销金额来自「核销记录」表（多对多），按类型＋被核销单据号汇总
    wo_f = f"核销记录!$F${WO_FIRST}:$F${WO_LAST}"
    wo_c = f"核销记录!$C${WO_FIRST}:$C${WO_LAST}"
    wo_e = f"核销记录!$E${WO_FIRST}:$E${WO_LAST}"
    wo_type = "应收核销" if is_ar else "应付核销"
    wo_type_extra = "预收冲应收" if is_ar else "预付冲应付"

    for r in range(FIRST, LAST + 1):
        for c_ in range(1, 15 if is_ar else 14):
            cell = ws.cell(row=r, column=c_)
            cell.border = B_ALL
            cell.font = F_ITEM
        for c_ in (1, 2, 3, 4, 9, 12, 14):
            ws.cell(row=r, column=c_).fill = FILL_INPUT
        if is_ar:
            ws.cell(row=r, column=13).fill = FILL_INPUT
            ws.cell(row=r, column=13).alignment = CENTER
        ws.cell(row=r, column=3).number_format = "yyyy-mm-dd"
        ws.cell(row=r, column=3).alignment = CENTER
        ws.cell(row=r, column=1).alignment = CENTER
        ws.cell(row=r, column=2).alignment = LEFT
        ws.cell(row=r, column=4).number_format = NUM
        ws.cell(row=r, column=4).alignment = RIGHT
        c = ws.cell(row=r, column=5,
                    value=f'=IF($A{r}="",0,SUMIFS({wo_f},{wo_c},"{wo_type}",{wo_e},$A{r})'
                          f'+SUMIFS({wo_f},{wo_c},"{wo_type_extra}",{wo_e},$A{r}))')
        c.fill, c.number_format, c.alignment = FILL_CALC, NUM, RIGHT
        c = ws.cell(row=r, column=6, value=f'=IF($A{r}="","",$D{r}-$E{r})')
        c.fill, c.number_format, c.alignment = FILL_CALC, NUM, RIGHT
        c = ws.cell(row=r, column=7,
                    value=f'=IF($A{r}="","",IF(ROUND($F{r},2)=0,"",{P_AGING}-$C{r}))')
        c.fill, c.number_format, c.alignment = FILL_CALC, NUM0, CENTER
        c = ws.cell(row=r, column=8,
                    value=(f'=IF($A{r}="","",IF(ROUND($F{r},2)=0,"已结清",'
                           f'IF($G{r}<=字典!$E$3,"0-30 天",'
                           f'IF($G{r}<=字典!$E$4,"31-60 天",'
                           f'IF($G{r}<=字典!$E$5,"61-90 天","90 天以上")))))'))
        c.fill, c.alignment = FILL_CALC, CENTER
        # 信用期（天）手工录入，默认 30
        c = ws.cell(row=r, column=9, value=30)
        c.number_format = NUM0
        c.alignment = CENTER
        # 逾期天数＝未结清时 账龄−信用期
        c = ws.cell(row=r, column=10,
                    value=f'=IF($A{r}="","",IF(ROUND($F{r},2)=0,"",MAX(0,$G{r}-$I{r})))')
        c.fill, c.number_format, c.alignment = FILL_CALC, NUM0, CENTER
        # 逾期状态
        c = ws.cell(row=r, column=11,
                    value=(f'=IF($A{r}="","",IF(ROUND($F{r},2)=0,"已结清",'
                           f'IF($J{r}<=0,"信用期内",'
                           f'IF($J{r}<=30,"逾期1-30 天",IF($J{r}<=90,"逾期31-90 天","逾期90 天以上")))))'))
        c.fill, c.alignment = FILL_CALC, CENTER
        ws.cell(row=r, column=12).alignment = LEFT

    ws.freeze_panes = "A5"

    # 合计行
    TOT = LAST + 1
    ws.merge_cells(start_row=TOT, start_column=1, end_row=TOT, end_column=3)
    c = ws.cell(row=TOT, column=1, value="合计")
    c.font, c.fill, c.alignment = F_SUM, FILL_SUM, CENTER
    for col, rng in ((4, "D"), (5, "E"), (6, "F")):
        c = ws.cell(row=TOT, column=col, value=f"=SUM({rng}{FIRST}:{rng}{LAST})")
        c.font, c.fill, c.number_format, c.alignment = F_SUM, FILL_SUM, NUM, RIGHT
    for col in (7, 8, 9, 10, 11, 12):
        ws.cell(row=TOT, column=col).fill = FILL_SUM
    box(ws, TOT, TOT, 1, 14, B_SUM)

    # 逾期小结（合计行下方一行）
    OR = TOT + 1
    ws.merge_cells(start_row=OR, start_column=1, end_row=OR, end_column=3)
    c = ws.cell(row=OR, column=1, value="其中：已逾期未结金额")
    c.font, c.alignment = F_ITEM, CENTER
    c = ws.cell(row=OR, column=4,
                value=f'=SUMIFS($F${FIRST}:$F${LAST},$J${FIRST}:$J${LAST},">0")')
    c.font, c.number_format, c.alignment = F_SUM, NUM, RIGHT
    c.fill = FILL_NG
    ws.merge_cells(start_row=OR, start_column=5, end_row=OR, end_column=14)
    c = ws.cell(row=OR, column=5,
                value="＝逾期天数>0 的单据未核销余额之和；逾期状态按信用期与账龄自动判定（黄列「信用期」可逐单修改）")
    c.font, c.alignment = F_NOTE, LEFTW
    box(ws, OR, OR, 1, 14)

    dv_partner = DataValidation(type="list",
                                formula1="=字典!$D$3:$D$202" if is_ar else "=字典!$G$3:$G$202",
                                allow_blank=True, showErrorMessage=False)
    ws.add_data_validation(dv_partner)

    

    if is_ar:

        dv_single = DataValidation(type="list", formula1='"否,是"', allow_blank=True, showErrorMessage=False)

        ws.add_data_validation(dv_single)

        dv_single.add("M$5:M$204")
    dv_partner.add(f"B{FIRST}:B{LAST}")
    return FIRST, LAST, TOT


ws9 = wb.create_sheet("应收台账")
AR_FIRST, AR_LAST, AR_TOT = build_ledger(ws9, "ar")

ws10 = wb.create_sheet("应付台账")
AP_FIRST, AP_LAST, AP_TOT = build_ledger(ws10, "ap")

# ================================================================ 10.5 核销记录（多对多）
ws_wo = wb.create_sheet("核销记录")
setup_page(ws_wo, [14, 13, 14, 16, 18, 14, 22, 16], landscape=False)
title_row(ws_wo, "核销记录（应收 / 应付多对多核销）", 8,
          "★ 一行一笔核销关系：一笔收款可核销多张发票；「类型」选应收核销/应付核销；被核销单据号指向应收/应付台账的单据号，核销金额累计不得超过单据金额。")

wo_heads = ["核销单号", "核销日期", "类型", "资金单据号（凭证字号）", "被核销单据号",
            "核销金额", "校验", "生成凭证字号"]
for i, h in enumerate(wo_heads, start=1):
    c = ws_wo.cell(row=WO_HDR, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws_wo.row_dimensions[WO_HDR].height = 28

for r in range(WO_FIRST, WO_LAST + 1):
    for cc in range(1, 9):
        c = ws_wo.cell(row=r, column=cc)
        c.font, c.border = F_ITEM, B_ALL
    for cc in (1, 2, 3, 4, 5, 6, 8):
        ws_wo.cell(row=r, column=cc).fill = FILL_INPUT
    ws_wo.cell(row=r, column=2).number_format = "yyyy-mm-dd"
    ws_wo.cell(row=r, column=2).alignment = CENTER
    ws_wo.cell(row=r, column=6).number_format = NUM
    ws_wo.cell(row=r, column=6).alignment = RIGHT
    # 校验：类型必填、金额为正、累计核销不超过被核销单据金额（单据不存在也提示）
    ws_wo.cell(row=r, column=7,
               value=(f'=IF($E{r}="","",'
                      f'IF($C{r}="","✘ 未选类型",'
                      f'IF($F{r}="","✘ 未填金额",'
                      f'IF($F{r}<=0,"✘ 金额须为正",'
                      f'IF(COUNTIF(应收台账!$A${AR_FIRST}:$A${AR_LAST},$E{r})+COUNTIF(应付台账!$A${AP_FIRST}:$A${AP_LAST},$E{r})=0,'
                      f'"✘ 单据号不存在",'
                      f'IF(SUMIFS($F${WO_FIRST}:$F${WO_LAST},$E${WO_FIRST}:$E${WO_LAST},$E{r})>'
                      f'IF(OR($C{r}="应付核销",$C{r}="预付冲应付"),'
                      f'SUMIFS(应付台账!$D${AP_FIRST}:$D${AP_LAST},应付台账!$A${AP_FIRST}:$A${AP_LAST},$E{r}),'
                      f'SUMIFS(应收台账!$D${AR_FIRST}:$D${AR_LAST},应收台账!$A${AR_FIRST}:$A${AR_LAST},$E{r})),'
                      f'"✘ 累计核销超单据金额","✔"))))))'))
    ws_wo.cell(row=r, column=7).fill = FILL_CALC
    ws_wo.cell(row=r, column=7).alignment = CENTER

dv_wo_type = DataValidation(type="list", formula1='"应收核销,应付核销,预收冲应收,预付冲应付"',
                            allow_blank=True, showErrorMessage=False)
ws_wo.add_data_validation(dv_wo_type)
dv_wo_type.add(f"C{WO_FIRST}:C{WO_LAST}")

# 合计行（只合计金额；校验列统计异常笔数）
c = ws_wo.cell(row=WO_TOT, column=1, value="合计")
c.font, c.fill, c.alignment = F_SUM, FILL_SUM, CENTER
c = ws_wo.cell(row=WO_TOT, column=6, value=f"=SUM(F{WO_FIRST}:F{WO_LAST})")
c.font, c.fill, c.number_format, c.alignment = F_SUM, FILL_SUM, NUM, RIGHT
c = ws_wo.cell(row=WO_TOT, column=7,
               value=f'=IF(COUNTIF($G${WO_FIRST}:$G${WO_LAST},"✘*")=0,"✔ 全部核销校验通过","✘ 有异常核销，逐行看校验列")')
c.font, c.fill, c.alignment = F_SUM, FILL_SUM, CENTER
box(ws_wo, WO_TOT, WO_TOT, 1, 8, B_SUM)

# ================================================================ 11 应收应付汇总
ws11 = wb.create_sheet("往来汇总")
setup_page(ws11, [10, 16, 16, 16, 16, 16, 16, 12, 12, 12, 12, 40])
title_row(ws11, "应收 / 应付汇总（按往来单位 + 账龄）", 12,
          "★ A 列选方向；应收填 B 列「客户」下拉、应付填 C 列「供应商」下拉（各 200 个），按方向自动取非空的一列作为往来单位；账龄按单据日期与「账龄基准日」的间隔分档，已结清单据不计入。")

heads11 = ["方向", "客户", "供应商", "期初未结", "本期新增", "本期核销", "期末未结",
           "0-30 天", "31-60 天", "61-90 天", "90 天以上", "说明"]
for i, h in enumerate(heads11, start=1):
    c = ws11.cell(row=4, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws11.row_dimensions[4].height = 28

ar_b = f"应收台账!$B${AR_FIRST}:$B${AR_LAST}"
ar_c = f"应收台账!$C${AR_FIRST}:$C${AR_LAST}"
ar_d = f"应收台账!$D${AR_FIRST}:$D${AR_LAST}"
ar_e = f"应收台账!$E${AR_FIRST}:$E${AR_LAST}"
ar_f = f"应收台账!$F${AR_FIRST}:$F${AR_LAST}"
ar_h = f"应收台账!$H${AR_FIRST}:$H${AR_LAST}"

ap_b = f"应付台账!$B${AP_FIRST}:$B${AP_LAST}"
ap_c = f"应付台账!$C${AP_FIRST}:$C${AP_LAST}"
ap_d = f"应付台账!$D${AP_FIRST}:$D${AP_LAST}"
ap_e = f"应付台账!$E${AP_FIRST}:$E${AP_LAST}"
ap_f = f"应付台账!$F${AP_FIRST}:$F${AP_LAST}"
ap_h = f"应付台账!$H${AP_FIRST}:$H${AP_LAST}"

# 往来汇总行：方向 + 客户/供应商两列并置（各 200 行下拉），按 A 列方向取非空列
PARTNER_SLOTS = 24
SLOT_ROWS = []

for i in range(PARTNER_SLOTS):
    r = 5 + i
    SLOT_ROWS.append(r)
    for cc in (1, 2, 3):
        c = ws11.cell(row=r, column=cc)
        c.font, c.fill, c.border = F_ITEM, FILL_INPUT, B_ALL
    ws11.cell(row=r, column=1).alignment = CENTER
    ws11.cell(row=r, column=2).alignment = LEFT
    ws11.cell(row=r, column=3).alignment = LEFT
    # 按方向取往来单位：应收取 B 列客户，应付取 C 列供应商
    N = f'IF($A{r}="应收",$B{r},$C{r})'
    def s_if(ar_rng, ap_rng, extra=""):
        # extra 中 @D@ = 台账日期列，@H@ = 台账账龄分档列；按应收/应付分支替换为各自台账的列
        ar_extra = extra.replace("@D@", ar_c).replace("@H@", ar_h)
        ap_extra = extra.replace("@D@", ap_c).replace("@H@", ap_h)
        ar_expr = f'SUMIFS({ar_rng},{ar_b},{N}{ar_extra})'
        ap_expr = f'SUMIFS({ap_rng},{ap_b},{N}{ap_extra})'
        return f'=IF({N}="",0,IF($A{r}="应收",{ar_expr},{ap_expr}))'
    # 期初未结（本期起始日之前发生、至今未核销）
    ws11.cell(row=r, column=4, value=s_if(ar_f, ap_f, f',@D@,"<"&{P_START}'))
    # 本期新增
    ws11.cell(row=r, column=5, value=s_if(ar_d, ap_d, f',@D@,">="&{P_START},@D@,"<="&{P_END}'))
    # 本期核销
    ws11.cell(row=r, column=6, value=s_if(ar_e, ap_e, f',@D@,">="&{P_START},@D@,"<="&{P_END}'))
    # 期末未结
    ws11.cell(row=r, column=7, value=s_if(ar_f, ap_f))
    # 四个账龄桶
    for k, bucket in enumerate(["0-30 天", "31-60 天", "61-90 天", "90 天以上"]):
        ws11.cell(row=r, column=8 + k, value=s_if(ar_f, ap_f, f',@H@,"{bucket}"'))
    for cc in range(4, 12):
        c = ws11.cell(row=r, column=cc)
        c.number_format, c.alignment, c.fill, c.border = NUM, RIGHT, FILL_CALC, B_ALL

dv_dir = DataValidation(type="list", formula1='"应收,应付"', allow_blank=True, showErrorMessage=False)
ws11.add_data_validation(dv_dir)
dv_dir.add(f"A5:A{SLOT_ROWS[-1]}")
dv_cust = DataValidation(type="list", formula1="=字典!$D$3:$D$202", allow_blank=True, showErrorMessage=False)
ws11.add_data_validation(dv_cust)
dv_cust.add(f"B5:B{SLOT_ROWS[-1]}")
dv_supp = DataValidation(type="list", formula1="=字典!$G$3:$G$202", allow_blank=True, showErrorMessage=False)
ws11.add_data_validation(dv_supp)
dv_supp.add(f"C5:C{SLOT_ROWS[-1]}")

TOT11 = SLOT_ROWS[-1] + 1
ws11.merge_cells(start_row=TOT11, start_column=1, end_row=TOT11, end_column=3)
c = ws11.cell(row=TOT11, column=1, value="合计")
c.font, c.fill, c.alignment = F_SUM, FILL_SUM, CENTER
for col in range(4, 12):
    L = get_column_letter(col)
    c = ws11.cell(row=TOT11, column=col, value=f"=SUM({L}5:{L}{TOT11 - 1})")
    c.font, c.fill, c.number_format, c.alignment = F_SUM, FILL_SUM, NUM, RIGHT
box(ws11, TOT11, TOT11, 1, 12, B_SUM)

# 核对区：台账合计 vs 科目余额
r = TOT11 + 2
ws11.merge_cells(start_row=r, start_column=1, end_row=r, end_column=12)
c = ws11.cell(row=r, column=1, value="台账与科目余额核对")
c.font, c.fill = F_SEC, FILL_SEC
c.font = Font(name="微软雅黑", size=10, bold=True, color=NAVY)
c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
r += 1
CHECK11 = [
    ("应收账款科目余额（1122）", f"=SUMIFS(科目余额表!$K${TB_FIRST}:$K${TB_LAST},科目余额表!$A${TB_FIRST}:$A${TB_LAST},\"1122\")"),
    ("应收台账未核销合计", f"=应收台账!$F${AR_TOT}"),
    ("差额（应为 0）", f"=B{r + 1}-B{r + 2}"),
    ("应付账款科目余额（2202）", f"=SUMIFS(科目余额表!$K${TB_FIRST}:$K${TB_LAST},科目余额表!$A${TB_FIRST}:$A${TB_LAST},\"2202\")"),
    ("应付台账未核销合计", f"=应付台账!$F${AP_TOT}"),
    ("差额（应为 0）", f"=B{r + 4}-B{r + 5}"),
]

CHK11_START = r
for i, (lab, formula) in enumerate(CHECK11):
    ws11.cell(row=r, column=1, value=lab).font = F_ITEM
    ws11.cell(row=r, column=1).alignment = LEFT
    c = ws11.cell(row=r, column=2, value=formula)
    c.font, c.number_format, c.alignment = F_SUM, NUM, RIGHT
    c.fill = FILL_CALC
    box(ws11, r, r, 1, 12)
    r += 1

# 修正差额公式（相互引用需在行号确定后写）
ws11.cell(row=CHK11_START + 2, column=2,
          value=f"=B{CHK11_START}-B{CHK11_START + 1}").font = F_SUM
ws11.cell(row=CHK11_START + 2, column=2).number_format = NUM
ws11.cell(row=CHK11_START + 2, column=2).alignment = RIGHT
ws11.cell(row=CHK11_START + 2, column=2).fill = FILL_CALC
ws11.cell(row=CHK11_START + 5, column=2,
          value=f"=B{CHK11_START + 3}-B{CHK11_START + 4}").font = F_SUM
ws11.cell(row=CHK11_START + 5, column=2).number_format = NUM
ws11.cell(row=CHK11_START + 5, column=2).alignment = RIGHT
ws11.cell(row=CHK11_START + 5, column=2).fill = FILL_CALC

# 修正 CHK11 前三项（原公式里的 B{...} 行引用写成了行号变量，重写一次）
for i, (lab, formula) in enumerate(CHECK11[:5]):
    if i in (2,):
        continue
    c = ws11.cell(row=CHK11_START + i, column=2)
    if i == 0:
        c.value = f"=SUMIFS(科目余额表!$K${TB_FIRST}:$K${TB_LAST},科目余额表!$A${TB_FIRST}:$A${TB_LAST},\"1122\")"
    elif i == 1:
        c.value = f"=应收台账!$F${AR_TOT}"
    elif i == 3:
        c.value = f"=SUMIFS(科目余额表!$K${TB_FIRST}:$K${TB_LAST},科目余额表!$A${TB_FIRST}:$A${TB_LAST},\"2202\")"
    elif i == 4:
        c.value = f"=应付台账!$F${AP_TOT}"

AR_BS_ROW = ABS["应收账款"]
AP_BS_ROW = ABS["应付账款"]

# ================================================================ 12 税费台账
ws_tax = wb.create_sheet("税费台账")
setup_page(ws_tax, [6, 24, 18, 18, 18, 18, 46])
title_row(ws_tax, "税费台账（按税种）", 7,
          "★ 期初未交手工录入（黄）；本期计提取「应交税费」贷方发生、本期已缴取借方发生，均按凭证 O 列「税种」归类；期末未交合计应与科目余额表 2221 一致。")

tax_heads = ["#", "税种", "期初未交", "本期计提", "本期已缴", "期末未交", "取数与口径说明"]
for i, h in enumerate(tax_heads, start=1):
    c = ws_tax.cell(row=4, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws_tax.row_dimensions[4].height = 28

cf_o = f"凭证分录!$O${JV_FIRST}:$O${JV_LAST}"
cf_f2 = f"凭证分录!$F${JV_FIRST}:$F${JV_LAST}"
cf_g2 = f"凭证分录!$G${JV_FIRST}:$G${JV_LAST}"
cf_d2 = f"凭证分录!$D${JV_FIRST}:$D${JV_LAST}"
cf_a2 = f"凭证分录!$A${JV_FIRST}:$A${JV_LAST}"

TAX_NOTES = {
    "增值税": "销项税额−进项税额；小规模纳税人按征收率，不设进项抵扣",
    "城建税及教育费附加": "以实际缴纳的增值税、消费税为计税依据",
    "企业所得税": "按应纳税所得额×适用税率，季度预缴、年度汇算清缴",
    "印花税": "按应税凭证金额×比例税率，或按件定额",
    "个人所得税": "工资薪金代扣代缴，经营所得按年计算",
    "其他税费": "房产税、土地使用税、车船税、环保税等",
}
tax_first = 5
for i, t in enumerate(TAX_KINDS):
    r = tax_first + i
    ws_tax.cell(row=r, column=1, value=i + 1).font = F_ITEM
    ws_tax.cell(row=r, column=1).alignment = CENTER
    ws_tax.cell(row=r, column=2, value=t).font = F_ITEM
    ws_tax.cell(row=r, column=2).alignment = LEFT
    c = ws_tax.cell(row=r, column=3)
    c.fill, c.number_format, c.alignment = FILL_INPUT, NUM, RIGHT
    # 本期计提＝应交税费贷方发生（按税种）
    c = ws_tax.cell(row=r, column=4,
                    value=(f'=SUMPRODUCT((LEFT({cf_d2},4)="2221")*({cf_o}=$B{r})*({cf_g2})*'
                           f'({cf_a2}>={P_START})*({cf_a2}<={P_END}))'))
    c.fill, c.number_format, c.alignment = FILL_CALC, NUM, RIGHT
    # 本期已缴＝应交税费借方发生（按税种）
    c = ws_tax.cell(row=r, column=5,
                    value=(f'=SUMPRODUCT((LEFT({cf_d2},4)="2221")*({cf_o}=$B{r})*({cf_f2})*'
                           f'({cf_a2}>={P_START})*({cf_a2}<={P_END}))'))
    c.fill, c.number_format, c.alignment = FILL_CALC, NUM, RIGHT
    c = ws_tax.cell(row=r, column=6, value=f"=$C{r}+$D{r}-$E{r}")
    c.fill, c.number_format, c.alignment = FILL_CALC, NUM, RIGHT
    c = ws_tax.cell(row=r, column=7, value=TAX_NOTES.get(t, ""))
    c.font, c.alignment = F_NOTE, LEFTW
    for cc in range(1, 8):
        ws_tax.cell(row=r, column=cc).border = B_ALL

TAX_TOT = tax_first + len(TAX_KINDS)
ws_tax.merge_cells(start_row=TAX_TOT, start_column=1, end_row=TAX_TOT, end_column=2)
c = ws_tax.cell(row=TAX_TOT, column=1, value="合计")
c.font, c.fill, c.alignment = F_SUM, FILL_SUM, CENTER
for col in ("C", "D", "E", "F"):
    c = ws_tax.cell(row=TAX_TOT, column={"C": 3, "D": 4, "E": 5, "F": 6}[col],
                    value=f"=SUM({col}{tax_first}:{col}{TAX_TOT - 1})")
    c.font, c.fill, c.number_format, c.alignment = F_SUM, FILL_SUM, NUM, RIGHT
box(ws_tax, TAX_TOT, TAX_TOT, 1, 7, B_SUM)

# 与科目余额表核对
r = TAX_TOT + 2
ws_tax.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
c = ws_tax.cell(row=r, column=1, value="与科目余额表核对")
c.font = Font(name="微软雅黑", size=10, bold=True, color=NAVY)
c.fill, c.alignment = FILL_SEC, Alignment(horizontal="left", vertical="center", indent=1)
r += 1
TAX_CHK = [
    ("应交税费科目（2221）期末余额",
     f'=SUMIFS(科目余额表!$K${TB_FIRST}:$K${TB_LAST},科目余额表!$A${TB_FIRST}:$A${TB_LAST},"2221")'),
    ("税费台账期末未交合计", f"=$F${TAX_TOT}"),
    ("差额（应为 0）", None),
]
TAX_CHK_START = r
for i, (lab, formula) in enumerate(TAX_CHK):
    ws_tax.cell(row=r, column=1, value=lab).font = F_ITEM
    ws_tax.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    ws_tax.cell(row=r, column=2).alignment = LEFT
    c = ws_tax.cell(row=r, column=3, value=formula)
    c.font, c.number_format, c.alignment = F_SUM, NUM, RIGHT
    c.fill = FILL_CALC
    box(ws_tax, r, r, 1, 7)
    r += 1
c = ws_tax.cell(row=TAX_CHK_START + 2, column=3,
                value=f"=C{TAX_CHK_START}-C{TAX_CHK_START + 1}")
c.font, c.number_format, c.alignment = F_SUM, NUM, RIGHT
c.fill = FILL_CALC

# 备注：未选税种的提示
r = TAX_CHK_START + 4
ws_tax.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
c = ws_tax.cell(row=r, column=1,
                value=("未归类金额提示：本表只统计 O 列已选税种的分录。若有 2221 分录未选税种，"
                       "差额列会报出来——补选税种即可对上。"))
c.font, c.alignment = F_NOTE, LEFTW
ws_tax.row_dimensions[r].height = 30

# ================================================================ 12.4 坏账准备计算（P0-4）
BAD_DEBT_RATES = [("0-30 天", 0.01), ("31-60 天", 0.05), ("61-90 天", 0.20),
                  ("90 天以上", 0.50), ("单项评估", 0.80)]
BD_HDR, BD_FIRST = 4, 5
BD_LAST = BD_FIRST + len(BAD_DEBT_RATES) - 1  # 9
ws_bd = wb.create_sheet("坏账准备计算")
setup_page(ws_bd, [16, 16, 16, 18, 14, 46], landscape=False)
title_row(ws_bd, "坏账准备计算（账龄组合 + 单项评估）", 6,
          "★ 账龄分档准备率可改（黄）。组合计提＝各账龄未核销余额×准备率；单项评估针对信用风险显著不同的客户。两者取 MAX 不叠加。小企业会计准则模式下不计提、只在实际发生时核销。测算差额仅作风险提示，不强制入账；账实勾稽以 1231 变动与信用减值损失一致为准。")

bheads = ["项目", "未核销余额", "准备率", "应计提准备", "口径", "说明"]
for i, h in enumerate(bheads, start=1):
    c = ws_bd.cell(row=BD_HDR, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws_bd.row_dimensions[BD_HDR].height = 26

# 账龄列在应收台账 G/H/I/J/K（G 账龄天数，H 分档，J 逾期天数，K 逾期状态）——实际 12 列见 build_ledger：
# A 单据号/B 客户/C 日期/D 单据金额/E 已核销/F 未核销/G 账龄天数/H 分档/I 信用期/J 逾期天数/K 状态/L 备注
for i, (label, rate) in enumerate(BAD_DEBT_RATES):
    r = BD_FIRST + i
    ws_bd.cell(row=r, column=1, value=label).font = F_ITEM
    ws_bd.cell(row=r, column=1).alignment = LEFT
    # 未核销余额按分档汇总（用台账 H 列分档）
    if label != "单项评估":
        ws_bd.cell(row=r, column=2,
                   value=f'=SUMIFS(应收台账!$F${AR_FIRST}:$F${AR_LAST},应收台账!$H${AR_FIRST}:$H${AR_LAST},$A{r},应收台账!$M${AR_FIRST}:$M${AR_LAST},"否")')
    else:
        ws_bd.cell(row=r, column=2,
                   value=f'=SUMIF(应收台账!$M${AR_FIRST}:$M${AR_LAST},"是",应收台账!$F${AR_FIRST}:$F${AR_LAST})')
    ws_bd.cell(row=r, column=2).number_format = NUM
    ws_bd.cell(row=r, column=2).alignment = RIGHT
    ws_bd.cell(row=r, column=2).fill = FILL_CALC
    c = ws_bd.cell(row=r, column=3, value=rate)
    c.fill, c.number_format, c.alignment = FILL_INPUT, "0.00%", RIGHT
    c = ws_bd.cell(row=r, column=4, value=f"=$B{r}*$C{r}")
    c.fill, c.number_format, c.alignment = FILL_CALC, NUM, RIGHT
    ws_bd.cell(row=r, column=5, value="组合" if label != "单项评估" else "单项").font = F_ITEM
    ws_bd.cell(row=r, column=5).alignment = CENTER
    ws_bd.cell(row=r, column=6, value="按账龄分档应计；单项评估针对信用风险显著不同的客户（准备率默认 80%，可改）。").font = F_NOTE
    ws_bd.cell(row=r, column=6).alignment = LEFTW
    for cc in range(1, 7):
        ws_bd.cell(row=r, column=cc).border = B_ALL

BD_TOT = BD_LAST + 1
ws_bd.merge_cells(start_row=BD_TOT, start_column=1, end_row=BD_TOT, end_column=3)
ws_bd.cell(row=BD_TOT, column=1, value="应计提坏账准备（两组取 MAX）").font = F_SUM
c = ws_bd.cell(row=BD_TOT, column=4,
               value=f'=IF({P_STANDARD}="小企业会计准则",0,MAX(SUM($D${BD_FIRST}:$D${BD_LAST-1}),$D${BD_LAST}))')
c.font, c.fill, c.number_format, c.alignment = F_SUM, FILL_SUM, NUM, RIGHT
box(ws_bd, BD_TOT, BD_TOT, 1, 6, B_SUM)

# 与 1231 坏账准备余额核对
r = BD_TOT + 2
ws_bd.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws_bd.cell(row=r, column=1, value="与科目余额表 1231 坏账准备核对")
c.font = Font(name="微软雅黑", size=10, bold=True, color=NAVY)
c.fill, c.alignment = FILL_SEC, Alignment(horizontal="left", vertical="center", indent=1)
for i, (label, formula) in enumerate([
    ("科目余额表 1231 期末余额", f'=SUMIFS(科目余额表!$K${TB_FIRST}:$K${TB_LAST},科目余额表!$A${TB_FIRST}:$A${TB_LAST},"1231")'),
    ("坏账准备计算表应计提", f'=IF({P_STANDARD}="小企业会计准则",$B{r+1},$D${BD_TOT})'),
    ("差额", f"=$B{r+1}-$B{r+2}"),
]):
    rr = r + 1 + i
    ws_bd.cell(row=rr, column=1, value=label).font = F_ITEM
    c = ws_bd.cell(row=rr, column=2, value=formula)
    c.number_format, c.alignment, c.fill = NUM, RIGHT, FILL_CALC
    ws_bd.merge_cells(start_row=rr, start_column=3, end_row=rr, end_column=6)
    box(ws_bd, rr, rr, 1, 6)
BD_CHK_ROW = r + 3

# ================================================================ 12.5 期间表（P0-5）
PERIODS = 12
PERIOD_HDR, PERIOD_FIRST = 4, 5
PERIOD_LAST = PERIOD_FIRST + PERIODS - 1  # 16
ws_per = wb.create_sheet("期间表")
setup_page(ws_per, [10, 14, 14, 12, 18, 18, 14, 40], landscape=False)
title_row(ws_per, "会计期间表（P0-5）", 8,
          "★ 每月一行。填好起始日与截止日、选择期间状态，凭证按日期自动归属；期末结转凭证生成后，本期净利润与期末现金由报表带入。锁账期间不应再录/改凭证。")

ph = ["期间", "起始日", "截止日", "状态", "本期净利润", "期末现金余额", "凭证笔数", "说明"]
for i, h in enumerate(ph, start=1):
    c = ws_per.cell(row=PERIOD_HDR, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws_per.row_dimensions[PERIOD_HDR].height = 26

import datetime as _dt
for i in range(PERIODS):
    r = PERIOD_FIRST + i
    m = i + 1
    y = 2026
    start = _dt.date(y, m, 1)
    end = _dt.date(y + (m == 12), (m % 12) + 1, 1) - _dt.timedelta(days=1)
    ws_per.cell(row=r, column=1, value=f"{y}-{m:02d}").font = F_SUM
    for col, val in ((2, start), (3, end)):
        c = ws_per.cell(row=r, column=col, value=val)
        c.number_format = "yyyy-mm-dd"; c.alignment = CENTER; c.fill = FILL_INPUT
    ws_per.cell(row=r, column=7,
                value=f'=COUNTIFS(凭证分录!$A${JV_FIRST}:$A${JV_LAST},">="&$B{r},'
                      f'凭证分录!$A${JV_FIRST}:$A${JV_LAST},"<="&$C{r},'
                      f'凭证分录!$D${JV_FIRST}:$D${JV_LAST},"<>" )')
    for col in (7,):
        ws_per.cell(row=r, column=col).fill = FILL_CALC
    # 期末行（12 月）自动取当前报表数；其余期间留空待按月快照
    if m == 12:
        ws_per.cell(row=r, column=5, value="=利润表!$C$25")
        ws_per.cell(row=r, column=6, value=f"=现金流量表!$C${ACF['六、期末现金及现金等价物余额']}")
    for col in (5, 6):
        ws_per.cell(row=r, column=col).fill = FILL_CALC
        ws_per.cell(row=r, column=col).number_format = NUM
    c = ws_per.cell(row=r, column=4, value="未锁账")
    c.fill, c.alignment = FILL_INPUT, CENTER
    ws_per.cell(row=r, column=8, value="锁账后禁止修改本期凭证；净利润/期末现金由报表取数。").font = F_NOTE
    for cc in range(1, 9):
        ws_per.cell(row=r, column=cc).border = B_ALL

dv_period = DataValidation(type="list", formula1='"未锁账,已结账,已锁账"', allow_blank=True, showErrorMessage=False)
ws_per.add_data_validation(dv_period)
dv_period.add(f"D{PERIOD_FIRST}:D{PERIOD_LAST}")

PERIOD_B2 = f"期间表!$B${PERIOD_FIRST}:$B${PERIOD_LAST}"
PERIOD_C2 = f"期间表!$C${PERIOD_FIRST}:$C${PERIOD_LAST}"
PERIOD_S2 = f"期间表!$D${PERIOD_FIRST}:$D${PERIOD_LAST}"

# ================================================================ 12.5b 期间快照（B2/C2）
ws_snap = wb.create_sheet("期间快照")
setup_page(ws_snap, [12, 24, 14, 18, 18, 36, 16, 16, 16])
title_row(ws_snap, "期间快照（120 科目 × 12 期）", 9,
          "★ D 列期末余额、E 列期末现金、G/H/I 收入/净利/经营净额均为黄格，可手工抄录或导入；科目余额表 H 列在启用期间非首期时自动承接上月 D 列期末。")
snap_heads = ["科目编码", "科目名称", "会计期间", "期末余额", "期末现金", "说明", "营业收入", "净利润", "经营净额"]
for i, h in enumerate(snap_heads, start=1):
    c = ws_snap.cell(row=SNAP_HDR, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
for idx, (code, name, *_rest) in enumerate(COA):
    base_r = SNAP_BASE_FIRST + idx
    ws_snap.cell(row=base_r, column=1, value=code).font = F_ITEM
    ws_snap.cell(row=base_r, column=2, value=name).font = F_ITEM
    ws_snap.cell(row=base_r, column=3, value="期初").font = F_NOTE
    c = ws_snap.cell(row=base_r, column=4, value=f"=科目余额表!$O${TB_FIRST + idx}")
    c.fill, c.number_format, c.alignment = FILL_CALC, NUM, RIGHT
    c = ws_snap.cell(row=base_r, column=5, value=0)
    c.fill, c.number_format, c.alignment = FILL_INPUT, NUM, RIGHT
    ws_snap.cell(row=base_r, column=6, value="账套启用期间前的手工期初（首期由科目余额表 H 列抄录至此）").font = F_NOTE
    for cc in range(1, 10):
        ws_snap.cell(row=base_r, column=cc).border = B_ALL
    for pi in range(1, SNAP_PERIODS + 1):
        r = SNAP_FIRST + (pi - 1) * SNAP_COA + idx
        ws_snap.cell(row=r, column=1, value=code).font = F_ITEM
        ws_snap.cell(row=r, column=2, value=name).font = F_ITEM
        ws_snap.cell(row=r, column=3, value=f"2026-{pi:02d}").font = F_NOTE
        c = ws_snap.cell(row=r, column=4)
        c.fill, c.number_format, c.alignment = FILL_INPUT, NUM, RIGHT
        for cc, note in ((5, "期末现金"), (7, "营业收入"), (8, "净利润"), (9, "经营净额")):
            c = ws_snap.cell(row=r, column=cc)
            c.fill, c.number_format, c.alignment = FILL_INPUT, NUM, RIGHT
        ws_snap.cell(row=r, column=6, value="各期期末科目余额；可手工抄录或由账面导入").font = F_NOTE
        for cc in range(1, 10):
            ws_snap.cell(row=r, column=cc).border = B_ALL
ws_snap.freeze_panes = "A5"
ws_snap.auto_filter.ref = f"A{SNAP_HDR}:I{SNAP_LAST}"

# ================================================================ 12.6 间接法补充资料（P1-1）
def tb_bal(name, col="K"):
    """按科目名称取余额列（H=期初 / K=期末 / L=本期净发生），返回不含 '=' 的 SUMIFS 片段"""
    return f'SUMIFS(科目余额表!${col}${TB_FIRST}:${col}${TB_LAST},科目余额表!$B${TB_FIRST}:$B${TB_LAST},"{name}")'

def tb_code(code, col="K"):
    """按科目编码取余额列，返回不含 '=' 的 SUMIFS 片段"""
    return f'SUMIFS(科目余额表!${col}${TB_FIRST}:${col}${TB_LAST},科目余额表!$A${TB_FIRST}:$A${TB_LAST},"{code}")'

def tb_class(code, col="K"):
    """B3：按科目编码 + 科目余额表 N 列现金流分类="经营" 取余额（改科目表 J 列即可影响间接法）"""
    return (f'SUMIFS(科目余额表!${col}${TB_FIRST}:${col}${TB_LAST},'
            f'科目余额表!$A${TB_FIRST}:$A${TB_LAST},"{code}",'
            f'科目余额表!$N${TB_FIRST}:$N${TB_LAST},"经营")')

def tb_prefix(code, col="K"):
    """按编码前 4 位前缀取余额（兼容 2221.01/.02/.21 等子科目）"""
    return (f'SUMPRODUCT((LEFT(科目余额表!$A${TB_FIRST}:$A${TB_LAST},4)="{code}")'
            f'*科目余额表!${col}${TB_FIRST}:${col}${TB_LAST})')

EQUIP_VAT = ('SUMIFS(凭证分录!$F$7:$F$806,凭证分录!$D$7:$D$806,"2221",'
             '凭证分录!$C$7:$C$806,"*设备进项*")')

CF_SUP_ROWS = [
    ("净利润", f"={PL_NP_CELL}"),
    ("加：资产减值准备", f'=-(报表取数!$E${map_pl["信用减值损失"]}+报表取数!$E${map_pl["资产减值损失"]})'),
    ("固定资产折旧、油气资产折耗、生产性生物资产折旧", f"={tb_code('1602')}-{tb_code('1602','H')}"),
    ("无形资产摊销", f"={tb_code('1702')}-{tb_code('1702','H')}"),
    ("长期待摊费用摊销", f"={tb_code('1801','H')}-{tb_code('1801')}"),
    ("处置固定资产、无形资产和其他长期资产的损失", 0),
    ("固定资产报废损失", 0),
    ("公允价值变动损失", f"=-报表取数!$E${map_pl['公允价值变动收益']}"),
    ("财务费用", f"=报表取数!$E${map_pl['财务费用']}"),
    ("投资损失", 0),
    ("递延所得税资产减少", f"={tb_code('1811','H')}-{tb_code('1811')}"),
    ("递延所得税负债增加", f"={tb_code('2901')}-{tb_code('2901','H')}"),
    ("存货的减少", f"=-({tb_code('1403')}-{tb_code('1403','H')}"
                f"+{tb_code('1405')}-{tb_code('1405','H')})"),
    ("经营性应收项目的减少", f"=-({tb_class('1122')}-{tb_class('1122','H')}"
                f"+{tb_class('1121')}-{tb_class('1121','H')}"
                f"+{tb_class('1123')}-{tb_class('1123','H')}"
                f"+{tb_class('1221')}-{tb_class('1221','H')})"),
    ("经营性应付项目的增加", f"=({tb_class('2202')}-{tb_class('2202','H')}"
                f"+{tb_prefix('2221')}-{tb_prefix('2221','H')}"
                f"+{tb_class('2211')}-{tb_class('2211','H')}"
                f"+{EQUIP_VAT})"),
]
ws_cfs = wb.create_sheet("间接法补充资料")
setup_page(ws_cfs, [8, 46, 20, 48], landscape=False)
title_row(ws_cfs, "现金流量表补充资料（间接法）", 4,
          "★ 将净利润调节为经营活动现金流量。调节项按 CAS 31 第十六条列示；经营性应收/应付按科目现金流分类筛选，避免把投资性往来算入。")

for i, h in enumerate(["行次", "项目", "金额", "取数说明"], start=1):
    c = ws_cfs.cell(row=4, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws_cfs.row_dimensions[4].height = 26
for i, (label, formula) in enumerate(CF_SUP_ROWS, start=1):
    r = 4 + i
    ws_cfs.cell(row=r, column=1, value=i).font = F_ITEM
    ws_cfs.cell(row=r, column=1).alignment = CENTER
    ws_cfs.cell(row=r, column=2, value=label).font = F_ITEM
    ws_cfs.cell(row=r, column=2).alignment = LEFT
    c = ws_cfs.cell(row=r, column=3, value=formula)
    c.number_format, c.alignment, c.fill = NUM, RIGHT, FILL_CALC
    ws_cfs.cell(row=r, column=4, value="按科目余额表/报表取数自动计算").font = F_NOTE
    ws_cfs.cell(row=r, column=4).alignment = LEFTW
    for cc in range(1, 5):
        ws_cfs.cell(row=r, column=cc).border = B_ALL
r_last = 4 + len(CF_SUP_ROWS)
c = ws_cfs.cell(row=r_last + 1, column=2, value="经营活动产生的现金流量净额（间接法）")
c.font = F_SUM
c = ws_cfs.cell(row=r_last + 1, column=3, value=f"=SUM($C$5:$C${r_last})")
c.font, c.number_format, c.fill, c.alignment = F_SUM, NUM, FILL_SUM, RIGHT
box(ws_cfs, r_last + 1, r_last + 1, 1, 4, B_SUM)
c = ws_cfs.cell(row=r_last + 3, column=2, value="经营活动现金流量净额（直接法，取自现金流量表）")
c.font = F_ITEM
c = ws_cfs.cell(row=r_last + 3, column=3,
                value=f"=现金流量表!$C${ACF['经营活动产生的现金流量净额']}")
c.number_format, c.fill, c.alignment = NUM, FILL_CALC, RIGHT
c = ws_cfs.cell(row=r_last + 4, column=2, value="差异（应为 0）")
c.font = F_SUM
c = ws_cfs.cell(row=r_last + 4, column=3, value=f"=C{r_last+1}-C{r_last+3}")
c.font, c.number_format, c.alignment = F_SUM, NUM, RIGHT
CF_SUP_CHK = r_last + 4

# ================================================================ 12.7 凭证模板（P0-7）
TEMPLATES = [
    ("销售商品（含税）", "借 1122 应收账款 / 贷 5001 主营业务收入 + 贷 2221.01 销项"),
    ("现销商品", "借 1002 银行存款 / 贷 5001 + 贷 2221.01"),
    ("采购原材料（含税）", "借 1403 原材料 + 借 2221.02 进项 / 贷 2202 应付账款"),
    ("现购原材料", "借 1403 + 借 2221.02 / 贷 1002"),
    ("计提工资", "借 5602 管理费用 / 贷 2211 应付职工薪酬"),
    ("发放工资", "借 2211 / 贷 1002"),
    ("收到客户回款", "借 1002 / 贷 1122（同时登记核销记录）"),
    ("支付供应商货款", "借 2202 / 贷 1002（同时登记核销记录）"),
    ("购买固定资产", "借 1601 + 借 2221.02 / 贷 1002（现金流分类＝投资活动）"),
    ("计提折旧", "借 5602 / 贷 1602"),
    ("无形资产摊销", "借 5602 / 贷 1702"),
    ("支付各项税费", "借 2221.03 已交 / 贷 1002"),
    ("计提城建税及附加", "借 5403 税金及附加 / 贷 2221.11"),
    ("计提所得税", "借 6801 / 贷 2221.21"),
    ("取得银行借款", "借 1002 / 贷 2001"),
    ("支付利息", "借 5603 财务费用 / 贷 1002"),
    ("计提坏账准备", "借 6702 信用减值损失 / 贷 1231"),
    ("提取盈余公积", "借 4104.01 / 贷 4101"),
    ("宣告分配股利", "借 4104.02 / 贷 2232 应付股利"),
    ("结转损益（可选）", "借各收入类/贷 4103；借 4103/贷各费用类；年末借 4103/贷 4104"),
]
ws_tp = wb.create_sheet("凭证模板")
setup_page(ws_tp, [8, 30, 76, 34], landscape=False)
title_row(ws_tp, "常用凭证模板（P0-7）", 4,
          "★ 20 条高频分录模板，供手工录凭证时参照；「CSV 导入」按凭证分录表列序整理即可批量粘贴。结转损益默认无需录入（报表已按净发生取数）。")
for i, h in enumerate(["#", "模板名称", "分录结构（借/贷）", "备注"], start=1):
    c = ws_tp.cell(row=4, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
for i, (name, struct) in enumerate(TEMPLATES, start=1):
    r = 4 + i
    ws_tp.cell(row=r, column=1, value=i).font = F_ITEM
    ws_tp.cell(row=r, column=1).alignment = CENTER
    ws_tp.cell(row=r, column=2, value=name).font = F_ITEM
    ws_tp.cell(row=r, column=2).alignment = LEFT
    ws_tp.cell(row=r, column=3, value=struct).font = F_NOTE
    ws_tp.cell(row=r, column=3).alignment = LEFTW
    ws_tp.cell(row=r, column=4, value="参照录入；税种/现金流分类按实际选").font = F_NOTE
    for cc in range(1, 5):
        ws_tp.cell(row=r, column=cc).border = B_ALL
r = 4 + len(TEMPLATES) + 2
ws_tp.merge_cells(start_row=r, start_column=1, end_row=r, end_column=4)
c = ws_tp.cell(row=r, column=1,
               value="CSV 导入：按 凭证分录 表 A～R 列顺序整理（日期/凭证字号/摘要/科目编码/科目名称/借方/贷方/往来/单据号/核销号/现金流项目/校验/提示/审核/税种/不含税金额/税率/价税校验），从 A7 起粘贴；E/L/M/R 列为公式不要覆盖。")
c.font, c.fill, c.alignment = F_NOTE, FILL_SEC, Alignment(horizontal="left", vertical="center", wrap_text=True)
ws_tp.row_dimensions[r].height = 42

# ================================================================ 12.8 所有者权益变动表（P1-2）
ws_eq = wb.create_sheet("所有者权益变动表")
setup_page(ws_eq, [26, 14, 14, 14, 14, 14, 14, 14], landscape=True)
title_row(ws_eq, "所有者权益变动表", 4,
          "★ 本期金额按科目余额表与报表取数自动填列；上期列留空（无上年明细时）。")
eq_heads = ["项目", "实收资本", "资本公积", "减：库存股", "其他综合收益", "盈余公积", "未分配利润", "所有者权益合计"]
for i, h in enumerate(eq_heads, start=1):
    c = ws_eq.cell(row=4, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
eq_rows = [
    ("一、上年年末余额", [f"=报表取数!$D${map_fin['实收资本（或股本）']}", f"=报表取数!$D${map_fin['资本公积']}", f"=报表取数!$D${map_fin['减：库存股']}", f"=报表取数!$D${map_fin['其他综合收益']}", f"=报表取数!$D${map_fin['盈余公积']}", f"=报表取数!$D${map_fin['未分配利润']}"]),
    ("二、本年年初余额", None),
    ("三、本年增减变动金额", None),
    ("（一）净利润", [None, None, None, None, None, f"=利润表!$C$25"]),
    ("（二）直接计入所有者权益的利得和损失", None),
    ("（三）所有者投入和减少资本", None),
    ("（四）利润分配", [None, None, None, None, f"=报表取数!$C${map_fin['盈余公积']}-报表取数!$D${map_fin['盈余公积']}", f'=-(报表取数!$C${map_fin["盈余公积"]}-报表取数!$D${map_fin["盈余公积"]})-SUMIFS(凭证分录!$G${JV_FIRST}:$G${JV_LAST},凭证分录!$D${JV_FIRST}:$D${JV_LAST},"2232")']),
    ("（五）所有者权益内部结转", None),
    ("四、本年年末余额", [f"=报表取数!$C${map_fin['实收资本（或股本）']}", f"=报表取数!$C${map_fin['资本公积']}", f"=报表取数!$C${map_fin['减：库存股']}", f"=报表取数!$C${map_fin['其他综合收益']}", f"=报表取数!$C${map_fin['盈余公积']}", f"=报表取数!$C${map_fin['未分配利润']}"]),
]
for i, (label, vals) in enumerate(eq_rows):
    r = 5 + i
    ws_eq.cell(row=r, column=1, value=label).font = F_SUM if not label.startswith("（") else F_ITEM
    if vals:
        for j, v in enumerate(vals, start=2):
            c = ws_eq.cell(row=r, column=j, value=v)
            c.number_format, c.alignment, c.fill = NUM, RIGHT, FILL_CALC
    if label == "二、本年年初余额":
        for j in range(2, 9):
            ws_eq.cell(row=r, column=j, value=f"={chr(64+j)}5").number_format = NUM
    if label == "三、本年增减变动金额":
        for j in range(2, 9):
            ws_eq.cell(row=r, column=j, value=f"={chr(64+j)}13-{chr(64+j)}6").number_format = NUM
    if label == "四、本年年末余额":
        for j in range(2, 9):
            ws_eq.cell(row=r, column=j).font = F_SUM
            ws_eq.cell(row=r, column=j).fill = FILL_SUM
    c = ws_eq.cell(row=r, column=8, value=f"=SUM(B{r}:G{r})")
    c.number_format, c.alignment, c.fill = NUM, RIGHT, FILL_CALC
    for cc in range(1, 9):
        ws_eq.cell(row=r, column=cc).border = B_ALL

# ================================================================ 12.9 主要财务指标（P1-4）
ws_ind = wb.create_sheet("主要财务指标")
setup_page(ws_ind, [6, 26, 12, 16, 16, 14, 50], landscape=True)
title_row(ws_ind, "主要财务指标分析表（P1-4）", 7,
          "★ 全部由三大报表数据自动计算；比率保留两位小数，成长类需要上期数时手工补充。")
for i, h in enumerate(["#", "指标", "类别", "本期", "上期", "变动", "计算公式 / 说明"], start=1):
    c = ws_ind.cell(row=4, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
# 百分比类指标白名单；倍数/次/元类（流动比率、周转率、权益乘数等）用 0.00
IND_PCT_NAMES = {
    "资产负债率", "毛利率", "营业利润率", "销售净利率", "期间费用率",
    "净资产收益率（ROE）", "总资产报酬率（ROA）", "成本费用利润率",
    "营业收入增长率", "营业利润增长率", "净利润增长率",
    "总资产增长率", "所有者权益增长率", "资本性支出比率", "销售收现比",
}
def _ind_fmt(name):
    return "0.00%" if name in IND_PCT_NAMES else "0.00"

ind_rows = [
    ("一、偿债能力", "", "", "", ""),
    ("流动比率", "偿债", f'=IFERROR(资产负债表!$C${ABS["流动资产合计"]}/资产负债表!$C${ABS["流动负债合计"]},"")', f'=IFERROR(资产负债表!$D${ABS["流动资产合计"]}/资产负债表!$D${ABS["流动负债合计"]},"")', "流动资产÷流动负债"),
    ("速动比率", "偿债", f'=IFERROR((资产负债表!$C${ABS["流动资产合计"]}-资产负债表!$C${ABS["存货"]})/资产负债表!$C${ABS["流动负债合计"]},"")', "", "（流动资产－存货）÷流动负债"),
    ("现金比率", "偿债", f'=IFERROR((资产负债表!$C${ABS["货币资金"]}+资产负债表!$C${ABS["交易性金融资产"]})/资产负债表!$C${ABS["流动负债合计"]},"")', "", "（货币资金＋交易性金融资产）÷流动负债"),
    ("资产负债率", "偿债", f'=IFERROR(资产负债表!$C${ABS["负债合计"]}/资产负债表!$C${ABS["资产总计"]},"")', f'=IFERROR(资产负债表!$D${ABS["负债合计"]}/资产负债表!$D${ABS["资产总计"]},"")', "负债合计÷资产总计"),
    ("产权比率", "偿债", f'=IFERROR(资产负债表!$C${ABS["负债合计"]}/资产负债表!$C${ABS["所有者权益合计"]},"")', "", "负债合计÷所有者权益合计"),
    ("权益乘数", "偿债", f'=IFERROR(资产负债表!$C${ABS["资产总计"]}/资产负债表!$C${ABS["所有者权益合计"]},"")', "", "资产总计÷所有者权益合计"),
    ("利息保障倍数", "偿债", f'=IFERROR(IF(利润表!$C$13=0,"",(利润表!$C$23+利润表!$C$13)/利润表!$C$13),"")', "", "（利润总额＋利息费用）÷利息费用"),
    ("营运资金（元）", "偿债", f'=IFERROR(资产负债表!$C${ABS["流动资产合计"]}-资产负债表!$C${ABS["流动负债合计"]},"")', "", "流动资产－流动负债"),
    ("二、营运能力", "", "", "", ""),
    ("应收账款周转率（次）", "营运", f'=IFERROR(利润表!$C$7/((资产负债表!$C${ABS["应收账款"]}+资产负债表!$D${ABS["应收账款"]})/2),"")', "", "营业收入÷平均应收账款"),
    ("存货周转率（次）", "营运", f'=IFERROR(利润表!$C$8/((资产负债表!$C${ABS["存货"]}+资产负债表!$D${ABS["存货"]})/2),"")', "", "营业成本÷平均存货"),
    ("流动资产周转率（次）", "营运", f'=IFERROR(利润表!$C$7/((资产负债表!$C${ABS["流动资产合计"]}+资产负债表!$D${ABS["流动资产合计"]})/2),"")', "", "营业收入÷平均流动资产"),
    ("总资产周转率（次）", "营运", f'=IFERROR(利润表!$C$7/((资产负债表!$C${ABS["资产总计"]}+资产负债表!$D${ABS["资产总计"]})/2),"")', "", "营业收入÷平均资产总额"),
    ("固定资产周转率（次）", "营运", f'=IFERROR(利润表!$C$7/((资产负债表!$C${ABS["固定资产"]}+资产负债表!$D${ABS["固定资产"]})/2),"")', "", "营业收入÷平均固定资产"),
    ("三、盈利能力", "", "", "", ""),
    ("毛利率", "盈利", f'=IFERROR((利润表!$C$7-利润表!$C$8)/利润表!$C$7,"")', "", "（营业收入－营业成本）÷营业收入"),
    ("营业利润率", "盈利", f'=IFERROR(利润表!$C$20/利润表!$C$7,"")', "", "营业利润÷营业收入"),
    ("销售净利率", "盈利", f'=IFERROR(利润表!$C$25/利润表!$C$7,"")', "", "净利润÷营业收入"),
    ("期间费用率", "盈利", f'=IFERROR((利润表!$C$10+利润表!$C$11+利润表!$C$12+利润表!$C$13)/利润表!$C$7,"")', "", "（销售＋管理＋研发＋财务费用）÷营业收入"),
    ("净资产收益率（ROE）", "盈利", f'=IFERROR(利润表!$C$25/((资产负债表!$C${ABS["所有者权益合计"]}+资产负债表!$D${ABS["所有者权益合计"]})/2),"")', "", "净利润÷平均所有者权益"),
    ("总资产报酬率（ROA）", "盈利", f'=IFERROR(利润表!$C$25/((资产负债表!$C${ABS["资产总计"]}+资产负债表!$D${ABS["资产总计"]})/2),"")', "", "净利润÷平均资产总额"),
    ("成本费用利润率", "盈利", f'=IFERROR(利润表!$C$23/(利润表!$C$8+利润表!$C$9+利润表!$C$10+利润表!$C$11+利润表!$C$12+利润表!$C$13),"")', "", "利润总额÷成本费用总额"),
    ("四、成长能力", "", "", "", ""),
    ("营业收入增长率", "成长", f'=IFERROR((利润表!$C$7-期间快照!$G${SNAP_FIRST})/ABS(期间快照!$G${SNAP_FIRST}),"")', "", "(本期营业收入－上期)÷上期；上期取期间快照"),
    ("营业利润增长率", "成长", f'=IFERROR((利润表!$C$20-期间快照!$H${SNAP_FIRST})/ABS(期间快照!$H${SNAP_FIRST}),"")', "", "(本期营业利润－上期)÷上期"),
    ("净利润增长率", "成长", f'=IFERROR((利润表!$C$25-期间快照!$H${SNAP_FIRST})/ABS(期间快照!$H${SNAP_FIRST}),"")', "", "(本期净利润－上期)÷上期"),
    ("总资产增长率", "成长", f'=IFERROR((资产负债表!$C${ABS["资产总计"]}-资产负债表!$D${ABS["资产总计"]})/资产负债表!$D${ABS["资产总计"]},"")', "", "(期末资产总额－期初)÷期初资产总额"),
    ("所有者权益增长率", "成长", f'=IFERROR((资产负债表!$C${ABS["所有者权益合计"]}-资产负债表!$D${ABS["所有者权益合计"]})/资产负债表!$D${ABS["所有者权益合计"]},"")', "", "(期末所有者权益－期初)÷期初所有者权益"),
    ("五、现金流量质量", "", "", "", ""),
    ("销售收现比", "现金质量", f'=IFERROR(现金流量表!$C${ACF["销售商品、提供劳务收到的现金"]}/利润表!$C$7,"")', "", "销售收现÷营业收入"),
    ("盈利现金比率", "现金质量", f'=IFERROR(现金流量表!$C${ACF["经营活动产生的现金流量净额"]}/利润表!$C$25,"")', "", "经营净额÷净利润"),
    ("经营现金流动负债比", "现金质量", f'=IFERROR(现金流量表!$C${ACF["经营活动产生的现金流量净额"]}/资产负债表!$C${ABS["流动负债合计"]},"")', "", "经营净额÷流动负债"),
    ("现金流量利息保障倍数", "现金质量", f'=IFERROR(IF(利润表!$C$13=0,"",(现金流量表!$C${ACF["经营活动产生的现金流量净额"]}+利润表!$C$13+利润表!$C$24)/利润表!$C$13),"")', "", "(经营净现金流＋利息费用＋所得税)÷利息费用"),
    ("资本性支出比率", "现金质量", f'=IFERROR(现金流量表!$C${ACF["购建固定资产、无形资产和其他长期资产支付的现金"]}/现金流量表!$C${ACF["经营活动产生的现金流量净额"]},"")', "", "购建长期资产支付的现金÷经营活动净额"),
]
_ind_no = 0
for i, (name, cat, cur, prev, note) in enumerate(ind_rows, start=1):
    r = 4 + i
    if cat == "" and name.startswith(("一、", "二、", "三、", "四、", "五、")):
        ws_ind.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
        c = ws_ind.cell(row=r, column=1, value=name)
        c.font, c.fill = F_SEC, FILL_SEC
        continue
    _ind_no += 1
    ws_ind.cell(row=r, column=1, value=_ind_no).alignment = CENTER
    ws_ind.cell(row=r, column=2, value=name).font = F_ITEM
    ws_ind.cell(row=r, column=3, value=cat).font = F_ITEM
    ws_ind.cell(row=r, column=3).alignment = CENTER
    c = ws_ind.cell(row=r, column=4, value=cur)
    c.number_format = _ind_fmt(name)
    c.alignment, c.fill = RIGHT, FILL_CALC
    if prev:
        c = ws_ind.cell(row=r, column=5, value=prev)
        c.number_format = _ind_fmt(name)
        c.alignment, c.fill = RIGHT, FILL_CALC
    ws_ind.cell(row=r, column=6, value=f'=IFERROR(IF(ISNUMBER($E{r}),$D{r}-$E{r},""),"")')
    ws_ind.cell(row=r, column=6).number_format = _ind_fmt(name)
    ws_ind.cell(row=r, column=6).alignment = RIGHT
    ws_ind.cell(row=r, column=7, value=note).font = F_NOTE
    for cc in range(1, 8):
        ws_ind.cell(row=r, column=cc).border = B_ALL

# ================================================================ 12.9a 合同配对表（B5）
CTP_HDR, CTP_FIRST, CTP_ROWS = 4, 5, 50
CTP_LAST = CTP_FIRST + CTP_ROWS - 1
CTP_TOT = CTP_LAST + 1
ws_ctp = wb.create_sheet("合同配对")
setup_page(ws_ctp, [16, 24, 18, 18, 18, 16, 46])
title_row(ws_ctp, "合同资产 / 合同负债配对表（B5）", 7,
          "★ 每个合同一行；合同资产、合同负债按合同号录入（黄格）。净额＝资产－负债，正数列入合同资产、负数列入合同负债。依据财会〔2021〕32号，同一合同下净额列示。")
ctp_heads = ["合同号", "客户 / 供应商", "合同资产（不含税）", "合同负债（不含税）",
             "净额（资产－负债）", "列报方向", "说明"]
for i, h in enumerate(ctp_heads, start=1):
    c = ws_ctp.cell(row=CTP_HDR, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
for r in range(CTP_FIRST, CTP_LAST + 1):
    for cc in range(1, 8):
        ws_ctp.cell(row=r, column=cc).border = B_ALL
        ws_ctp.cell(row=r, column=cc).font = F_ITEM
    for cc in (1, 2, 3, 4, 7):
        ws_ctp.cell(row=r, column=cc).fill = FILL_INPUT
    for cc in (3, 4, 5):
        ws_ctp.cell(row=r, column=cc).number_format = NUM
        ws_ctp.cell(row=r, column=cc).alignment = RIGHT
    ws_ctp.cell(row=r, column=5,
                value=f'=IF($A{r}="","",$C{r}-$D{r})')
    ws_ctp.cell(row=r, column=5).fill = FILL_CALC
    ws_ctp.cell(row=r, column=6,
                value=f'=IF($A{r}="","",IF($E{r}>0,"合同资产","合同负债"))')
    ws_ctp.cell(row=r, column=6).fill = FILL_CALC
    ws_ctp.cell(row=r, column=6).alignment = CENTER
c = ws_ctp.cell(row=CTP_TOT, column=1, value="合计")
c.font, c.fill = F_SUM, FILL_SUM
for col in (3, 4, 5):
    L = chr(64 + col)
    c = ws_ctp.cell(row=CTP_TOT, column=col, value=f"=SUM({L}{CTP_FIRST}:{L}{CTP_LAST})")
    c.font, c.fill, c.number_format, c.alignment = F_SUM, FILL_SUM, NUM, RIGHT
box(ws_ctp, CTP_TOT, CTP_TOT, 1, 7, B_SUM)
ws_ctp.freeze_panes = "A5"

# ================================================================ 12.9b 合同资产/负债净额列示（P1-3）
ws_ct = wb.create_sheet("合同净额列示")
setup_page(ws_ct, [26, 18, 18, 18, 46], landscape=False)
title_row(ws_ct, "合同资产 / 合同负债净额列示（P1-3）", 5,
          "★ 依据财会〔2021〕32号：预收款的增值税部分不确认为合同负债；同一合同下的合同资产与合同负债按净额列示。第7行取「合同配对」表按合同号汇总的净额，未录入配对明细时回退全公司口径。")
ct_heads = ["项目", "期末金额", "期初金额", "列报口径", "说明"]
for i, h in enumerate(ct_heads, start=1):
    c = ws_ct.cell(row=4, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ct_rows = [
    ("合同资产（1124 借方余额）", f"=报表取数!$C${map_fin['合同资产']}", f"=报表取数!$D${map_fin['合同资产']}", "资产", "无条件收款权应列入应收账款，不进合同资产"),
    ("合同负债（2205 不含税）", f"=报表取数!$C${map_fin['合同负债']}", f"=报表取数!$D${map_fin['合同负债']}", "负债", "增值税部分计入待转销项税额，不在合同负债"),
    ("同一合同净额（资产－负债）", f"=IF(SUM(合同配对!$C${CTP_FIRST}:$C${CTP_LAST})+SUM(合同配对!$D${CTP_FIRST}:$D${CTP_LAST})=0,B5-B6,合同配对!$E${CTP_TOT})", "=C5-C6", "净额列示", "正数列入合同资产，负数列入合同负债；按合同号配对，取合同配对表合计"),
    ("预收款项（旧准则，2203）", f"=报表取数!$C${map_fin['预收款项']}", f"=报表取数!$D${map_fin['预收款项']}", "负债", "新收入准则施行前形成的预收款"),
]
for i, (label, cur, prev, kou, note) in enumerate(ct_rows, start=1):
    r = 4 + i
    ws_ct.cell(row=r, column=1, value=label).font = F_ITEM
    for col, v in ((2, cur), (3, prev)):
        c = ws_ct.cell(row=r, column=col, value=v)
        c.number_format, c.alignment, c.fill = NUM, RIGHT, FILL_CALC
    ws_ct.cell(row=r, column=4, value=kou).font = F_ITEM
    ws_ct.cell(row=r, column=5, value=note).font = F_NOTE
    for cc in range(1, 6):
        ws_ct.cell(row=r, column=cc).border = B_ALL

# ================================================================ 12.10 期间对比（P1-6）
ws_cmp = wb.create_sheet("期间对比")
setup_page(ws_cmp, [28, 18, 18, 14, 50], landscape=False)
title_row(ws_cmp, "期间对比表（P1-6）", 5,
          "★ 将本期数与上期数并排对比；上期列请从上一期报表复制数值（黄格）。")
for i, h in enumerate(["项目", "本期", "上期", "变动", "说明"], start=1):
    c = ws_cmp.cell(row=4, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
cmp_rows = [
    ("营业收入", f"=利润表!$C$7"),
    ("营业利润", f"=利润表!$C$20"),
    ("利润总额", f"=利润表!$C$23"),
    ("净利润", f"=利润表!$C$25"),
    ("经营活动现金流量净额", f"=现金流量表!$C${ACF['经营活动产生的现金流量净额']}"),
    ("资产总计", f"=资产负债表!$C${ABS['资产总计']}"),
    ("负债合计", f"=资产负债表!$C${ABS['负债合计']}"),
    ("所有者权益合计", f"=资产负债表!$C${ABS['所有者权益合计']}"),
]
for i, (label, formula) in enumerate(cmp_rows, start=1):
    r = 4 + i
    ws_cmp.cell(row=r, column=1, value=label).font = F_ITEM
    c = ws_cmp.cell(row=r, column=2, value=formula)
    c.number_format, c.alignment, c.fill = NUM, RIGHT, FILL_CALC
    c = ws_cmp.cell(row=r, column=3)
    c.fill, c.number_format, c.alignment = FILL_INPUT, NUM, RIGHT
    ws_cmp.cell(row=r, column=4, value=f'=IFERROR(IF(ISNUMBER($C{r}),$B{r}-$C{r},""),"")')
    ws_cmp.cell(row=r, column=4).number_format = NUM
    ws_cmp.cell(row=r, column=5, value="上期数请手工填入（黄格）").font = F_NOTE
    for cc in range(1, 6):
        ws_cmp.cell(row=r, column=cc).border = B_ALL

# ================================================================ 13 勾稽检查
ws12 = wb.create_sheet("勾稽检查")
setup_page(ws12, [6, 46, 18, 18, 16, 40])
title_row(ws12, "报表勾稽关系自检", 6,
          "★ 全部为公式，录完凭证自动判定；出现「✘」按右侧提示排查。全部通过才说明账、表、台账三者一致。")

for i, h in enumerate(["#", "检查项", "左方金额", "右方金额", "差额", "结论 / 排查提示"], start=1):
    c = ws12.cell(row=4, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws12.row_dimensions[4].height = 28

TB_K_SUM = f"科目余额表!$K${TOT}"
TB_I_SUM = f"科目余额表!$I${TOT}"
TB_J_SUM = f"科目余额表!$J${TOT}"

CHECKS = [
    ("凭证借贷平衡：Σ借方发生 ＝ Σ贷方发生",
     f"={TB_I_SUM}", f"={TB_J_SUM}",
     "差一行借贷不等，多为金额填错边或漏填"),
    ("科目余额表借贷总额平衡（Σ借方余额 ＝ Σ贷方余额）",
     f'=SUMPRODUCT((科目余额表!$D${TB_FIRST}:$D${TB_LAST}="借")*科目余额表!$K${TB_FIRST}:$K${TB_LAST})',
     f'=SUMPRODUCT((科目余额表!$D${TB_FIRST}:$D${TB_LAST}="贷")*科目余额表!$K${TB_FIRST}:$K${TB_LAST})',
     "说明存在单边凭证或科目方向定义错误"),
    ("资产负债表平衡：资产总计 ＝ 负债和所有者权益总计",
     f"=资产负债表!$C${ABS['资产总计']}", f"=资产负债表!$C${ABS['负债和所有者权益总计']}",
     "先看未分配利润是否含本期损益；再查科目「报表项目」映射是否有误"),
    ("资产负债表期初平衡",
     f"=资产负债表!$D${ABS['资产总计']}", f"=资产负债表!$D${ABS['负债和所有者权益总计']}",
     "期初余额本身不平，需核对上年结转数"),
    ("现金流量表期末余额 ＝ 货币资金 － 受限资金",
     f"=现金流量表!$C${ACF['六、期末现金及现金等价物余额']}",
     f"=现金流量表!$C${ACF['期末现金及现金等价物余额（补充资料）']}",
     "差在现金流项目漏填：检查所有 1001/1002 分录的 K 列"),
    ("现金净增加额 ＝ 期末现金 － 期初现金",
     f"=现金流量表!$C${ACF['五、现金及现金等价物净增加额']}",
     f"=现金流量表!$C${ACF['六、期末现金及现金等价物余额']}-现金流量表!$C${ACF['加：期初现金及现金等价物余额']}",
     "期初现金参数与上期期末不一致，或汇率项目未全额标注"),
    ("利润表净利润 ＝ 损益类科目净发生合计",
     f"={PL_NP_CELL}", f"={NP_SUM}",
     "有损益类科目的「报表项目」漏配或配到了别处"),
    ("未分配利润勾稽：期末 ＝ 期初 ＋ 净利润 － 提取盈余公积 － 分配股利",
     f"=资产负债表!$C${ABS['未分配利润']}", f"=资产负债表!$D${ABS['未分配利润']}+{PL_NP_CELL}"
     f"+SUMIFS(科目余额表!$L${TB_FIRST}:$L${TB_LAST},科目余额表!$A${TB_FIRST}:$A${TB_LAST},\"4104\")",
     "利润分配科目（4104）的借贷方向填反，或漏记提取/分配"),
    ("应收账款净值 ＋ 坏账准备 ＝ 应收台账未核销合计",
     f"=资产负债表!$C${AR_BS_ROW}+SUMIFS(科目余额表!$K${TB_FIRST}:$K${TB_LAST},科目余额表!$A${TB_FIRST}:$A${TB_LAST},\"1231\")",
     f"=应收台账!$F${AR_TOT}",
     "有应收分录未填单据号，或收款行未填核销单据号"),
    ("应付账款 ＝ 应付台账未核销合计",
     f"=资产负债表!$C${AP_BS_ROW}", f"=应付台账!$F${AP_TOT}",
     "有应付分录未填单据号，或付款行未填核销单据号"),
    ("应交税费 ＝ 税费台账期末未交合计",
     f"=资产负债表!$C${ABS['应交税费']}", f"=税费台账!$F${TAX_TOT}",
     "有 2221 分录未选「税种」，或税种归类与期初未交录入不一致"),
     ("核销记录合计 ＝ 两台账已核销合计（多对多核销完整性）",
      f"=SUM(核销记录!$F${WO_FIRST}:$F${WO_LAST})",
      f"=应收台账!$E${AR_TOT}+应付台账!$E${AP_TOT}",
      "有核销记录未登记、核销金额与台账已核销不符；或核销记录类型填错（应收/应付）"),
     ("坏账准备：1231 本期变动 ＝ 本期信用减值损失（小企业模式自动豁免）",
      f'=IF({P_STANDARD}="小企业会计准则",SUMIFS(科目余额表!$L${TB_FIRST}:$L${TB_LAST},科目余额表!$A${TB_FIRST}:$A${TB_LAST},"6702"),SUMIFS(科目余额表!$K${TB_FIRST}:$K${TB_LAST},科目余额表!$A${TB_FIRST}:$A${TB_LAST},"1231")-SUMIFS(科目余额表!$H${TB_FIRST}:$H${TB_LAST},科目余额表!$A${TB_FIRST}:$A${TB_LAST},"1231"))',
      f'=SUMIFS(科目余额表!$L${TB_FIRST}:$L${TB_LAST},科目余额表!$A${TB_FIRST}:$A${TB_LAST},"6702")',
      "企业会计准则下坏账计提须与信用减值一致；小企业会计准则不计提坏账，本项自动豁免，实际发生时直接核销计入营业外支出"),
     ("间接法经营活动净额 ＝ 直接法经营活动净额",
      f"=间接法补充资料!$C${CF_SUP_CHK-3}",
      f"=间接法补充资料!$C${CF_SUP_CHK-1}",
      "间接法调节项取数口径与直接法不一致；检查现金流分类列设置"),
     ("价税分离校验：凭证 R 列无「✘」",
      f'=COUNTIF(凭证分录!$R${JV_FIRST}:$R${JV_LAST},"✘*")',
      "0", "有分录的不含税金额×（1+税率）与借贷合计不一致，检查 P/Q 列"),
     ("S2-7 行级校验：凭证提示列 M 无「✘」",
      f'=COUNTIF(凭证分录!$M${JV_FIRST}:$M${JV_LAST},"✘*")',
      "0", "有凭证行触发锁账/重复/科目/往来等硬校验，逐行看 M 列提示"),
     ("S2-7 行级校验：核销记录 G 列无「✘」",
      f'=COUNTIF(核销记录!$G${WO_FIRST}:$G${WO_LAST},"✘*")',
      "0", "有核销行超单据金额或单据号不存在，逐行看 G 列校验"),
     ("S2-7 行级校验：银行流水对账 H 列无「✘」",
      f'=COUNTIF(银行流水对账!$H$5:$H$404,"✘*")',
      "0", "有银行流水未能按凭证号+日期匹配，逐行看 H 列"),
     ("S2-7 行级校验：凭证附件索引 H 列无「✘」",
      f'=COUNTIF(凭证附件索引!$H$5:$H$504,"✘*")',
      "0", "有附件记录的凭证号在凭证表中不存在，逐行看 H 列"),
     ("V7 凭证生成器：借贷平衡（录入后）",
      '=IF(COUNTA(凭证生成器!$C$5:$C$7)=0,0,IF(ABS(凭证生成器!$D$14-凭证生成器!$E$14)<0.005,0,1))',
      "0", "凭证生成器借贷不平，检查业务类型/金额/税率"),
     ("V7 工资台账：应发合计＝实发＋代扣社保公积金＋个税（录入后）",
      '=IF(COUNTA(工资台账!$A$17:$A$66)=0,0,ABS(工资台账!$C$67-工资台账!$P$67-工资台账!$D$67-工资台账!$E$67-工资台账!$O$67))',
      "0", "工资台账 C67≠P67+D67+E67+O67，检查累计预扣参数或公式被改"),
     ("V7 固定资产卡片：净值合计＝原值合计－累计折旧合计（录入后）",
      '=IF(COUNTA(固定资产卡片!$A$5:$A$54)=0,0,ABS(SUM(固定资产卡片!$E$5:$E$54)-固定资产卡片!$J$55-固定资产卡片!$K$55))',
      "0", "固定资产卡片 E55≠J55+K55，检查折旧公式"),
     ("V7 发票台账：校验列无「✘」",
      '=COUNTIF(发票台账!$M$5:$M$204,"✘*")',
      "0", "发票台账有缺金额/税额异常行，逐行看 M 列"),
     ("V7 报销台账：校验列无「✘」",
      '=COUNTIF(报销台账!$J$5:$J$204,"✘*")',
      "0", "报销台账有缺金额/缺发票号行，逐行看 J 列"),
     ("V7 日记账：校验列无「✘」",
      '=COUNTIF(日记账!$H$5:$H$204,"✘*")',
      "0", "日记账有收支均为 0 的行，逐行看 H 列"),
     ("V7 纳税申报日历：无逾期未报（录入后）",
      '=COUNTIF(纳税申报日历!$F$5:$F$16,"✘*")',
      "0", "有申报期限已过仍未报的税种，逐行看 F 列"),
     ("V8 存货台账：期初金额合计＝账载存货期初（录入后）",
      f'=IF(COUNTA(存货台账!$A$5:$A$104)=0,0,ABS(存货台账!$E$105-SUMPRODUCT((科目余额表!$E${TB_FIRST}:$E${TB_LAST}="资产负债表")*(科目余额表!$F${TB_FIRST}:$F${TB_LAST}="存货")*科目余额表!$G${TB_FIRST}:$G${TB_LAST}*科目余额表!$H${TB_FIRST}:$H${TB_LAST})))',
      "0", "存货台账期初金额与账载存货类期初不一致，检查是否漏录物料或期初金额抄错"),
     ("V8 存货台账：期末金额合计＝账载存货期末（录入后）",
      f'=IF(COUNTA(存货台账!$A$5:$A$104)=0,0,ABS(存货台账!$L$105-SUMPRODUCT((科目余额表!$E${TB_FIRST}:$E${TB_LAST}="资产负债表")*(科目余额表!$F${TB_FIRST}:$F${TB_LAST}="存货")*科目余额表!$G${TB_FIRST}:$G${TB_LAST}*科目余额表!$K${TB_FIRST}:$K${TB_LAST})))',
      "0", "台账期末金额与账载存货期末不一致，检查出库成本或入库金额是否漏记"),
     ("V8 存货台账：出库成本合计＝营业成本本期借方（录入后）",
      f'=IF(COUNTA(存货台账!$A$5:$A$104)=0,0,ABS(存货台账!$J$105-SUMPRODUCT((科目余额表!$E${TB_FIRST}:$E${TB_LAST}="利润表")*(科目余额表!$F${TB_FIRST}:$F${TB_LAST}="营业成本")*科目余额表!$I${TB_FIRST}:$I${TB_LAST})))',
      "0", "出库成本合计与营业成本借方发生不一致，检查成本结转凭证是否按台账金额入账"),
     ("V8 存货台账：校验列无「✘」",
      '=COUNTIF(存货台账!$M$5:$M$104,"✘*")',
      "0", "有物料期末数量或金额为负，检查出库数量/金额是否超出期初+入库"),
     ("V8 银行余额调节表：调节后两侧相等（未填对账单余额自动豁免）",
      '=IF(COUNTA(银行余额调节表!$B$6)=0,0,ABS(银行余额调节表!$B$9-银行余额调节表!$B$16))',
      "0", "调节后银行侧与企业侧不等，检查四类未达账项是否漏填或凭证漏记"),
     ("V8 发票台账：发票号无重号",
      '=SUMPRODUCT((发票台账!$A$5:$A$204<>"")*(COUNTIF(发票台账!$A$5:$A$204,发票台账!$A$5:$A$204)>1))',
      "0", "有重复发票号，检查是否重复登记或跨月重录"),
     ("T16 结转助手：利润表净利润 = 损益类净发生",
      '=利润表!$C$25',
      '=报表取数!$E$61',
      "两个口径算出的利润不一致，先查是否有损益类科目漏映射报表项目"),
     ("T16 结转助手：结转步骤无金额冲突",
      '=COUNTIF(期末结转助手!$F$14:$F$18,"✘*")',
      "0", "有计提步骤「应处理≠已处理」且账上已有金额，逐行看「期末结转助手」F 列"),
     ("T15 资金预测：回款规划覆盖全部应收未核销",
      '=ROUND(资金预测13周!$D$43,2)',
      '=ROUND(资金预测13周!$D$14*资金预测13周!$D$9+资金预测13周!$D$15*资金预测13周!$D$9+资金预测13周!$D$16*资金预测13周!$D$9+资金预测13周!$D$17*资金预测13周!$D$10,2)',
      "两边不等说明回款分档漏了某一档（账龄分档名称与台账不一致）"),
     ("T15 资金预测：付款规划覆盖全部应付未核销",
      '=ROUND(资金预测13周!$G$43,2)',
      '=ROUND(资金预测13周!$D$19+资金预测13周!$D$20+资金预测13周!$D$21+资金预测13周!$D$22,2)',
      "两边不等说明付款分档漏了某一档，逾期款可能被漏排"),
     ("T15 资金预测：期末现金 = 期初 + 净流量合计",
      '=ROUND(资金预测13周!$N$42,2)',
      '=ROUND(资金预测13周!$D$6+资金预测13周!$M$43,2)',
      "滚动公式断了，检查 N 列是否每行都＝上一行 + 本周净流量"),
     ("T15 资金预测：每周净流量 = 流入 − 流出",
      '=SUMPRODUCT(--(ABS(资金预测13周!$M$30:$M$42-(资金预测13周!$F$30:$F$42-资金预测13周!$L$30:$L$42))>0.005))',
      "0", "有周的净流量不等于流入减流出，检查 M 列公式是否被改"),
     ("T17 凭证规则：生成草稿校验列无「✘」",
      '=COUNTIF(凭证规则生成器!$H$28:$H$127,"✘*")',
      "0", "某条规则缺借方或贷方科目，逐行看「凭证规则生成器」H 列"),
     ("T18 披露：应收账龄合计 = 台账未核销（组合部分）",
      '=ROUND(应收账龄披露!$B$9,2)',
      '=ROUND(SUMIF(应收台账!$M$5:$M$204,"否",应收台账!$F$5:$F$204),2)',
      "账龄披露取「坏账准备计算」B5:B8，只含组合部分；差额说明台账有行未进账龄"),
     ("T18 披露：损失准备变动期末 = 1231 期末余额",
      '=ROUND(损失准备变动!$B$8,2)',
      '=ROUND(SUMIFS(科目余额表!$K$5:$K$124,科目余额表!$A$5:$A$124,"1231"),2)',
      "1231 除计提/转回外还有别的发生，逐笔查 1231 的凭证"),
     ("T18 披露：固定资产原值期末 = 1601 账面期末",
      '=ROUND(固定资产变动!$B$8,2)',
      '=ROUND(SUMIFS(科目余额表!$K$5:$K$124,科目余额表!$A$5:$A$124,"1601"),2)',
      "卡片与账载不一致，先看「固定资产变动」B17 差额"),
     ("T19 发票自检：无重复发票号",
      '=N(发票检查!$B$9)',
      "0", "同一发票号登记多次，去「发票台账」按发票号排序核对"),
     ("T20 项目辅助：分配金额未超过凭证发生额",
      '=IF(ROUND(项目辅助核算!$B$128,2)<-0.005,1,0)',
      "0", "分配明细 D 列合计大于本期借方合计，查是否重复登记"),
]

r = 5
for i, (label, left, right, hint) in enumerate(CHECKS, start=1):
    ws12.row_dimensions[r].height = 26
    c = ws12.cell(row=r, column=1, value=i)
    c.font = Font(name="宋体", size=9, bold=True, color="FFFFFF")
    c.fill = FILL_HDR
    c.alignment = CENTER
    c = ws12.cell(row=r, column=2, value=label)
    c.font = F_ITEM
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    for col, formula in ((3, left), (4, right)):
        c = ws12.cell(row=r, column=col, value=formula)
        c.font, c.number_format, c.alignment = F_ITEM, NUM, RIGHT
    c = ws12.cell(row=r, column=5, value=f"=C{r}-D{r}")
    c.font, c.number_format, c.alignment = F_SUM, NUM, RIGHT
    c = ws12.cell(row=r, column=6,
                  value=f'=IF(ABS($E{r})<0.005,"✔ 平衡","✘ 差 "&TEXT($E{r},"#,##0.00"))')
    c.font, c.alignment = F_SUM, CENTER
    for cc in range(1, 7):
        ws12.cell(row=r, column=cc).border = B_ALL
    r += 1

CHK_LAST = r - 1
# 汇总条
r += 1
ws12.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws12.cell(row=r, column=1,
              value=f'=IF(COUNTIF($F$5:$F${CHK_LAST},"✔*")={len(CHECKS)},'
                    f'"✔ 全部 {len(CHECKS)} 项勾稽通过，报表可取用","✘ 有勾稽未通过，逐项看右侧提示")')
c.font = Font(name="微软雅黑", size=11, bold=True)
c.alignment = CENTER
c.fill = FILL_OK
ws12.row_dimensions[r].height = 28
box(ws12, r, r, 1, 6, B_SUM)

# 提示列着色（条件格式替代：直接写死底色，用公式判断不便，改为静态说明）
r += 2
ws12.merge_cells(start_row=r, start_column=1, end_row=r, end_column=6)
c = ws12.cell(row=r, column=1,
              value="说明：本表只做平衡性校验，不替代审计程序。原始凭证、审批单、合同仍需按档案管理制度留存，凭证审核与制单必须分离。")
c.font = F_NOTE
c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
ws12.row_dimensions[r].height = 32

# ---------------------------------------------------------------- B1 视图增强：条件格式 / 筛选 / 冻结
def apply_view_helpers(wb):
    """B1：给关键录入/校验表加条件格式、自动筛选与冻结窗格。不改任何取数公式。"""
    red_fill = PatternFill("solid", fgColor="FCE4EC")
    red_font = Font(name="宋体", size=9, color="9C0006")
    yel_fill = PatternFill("solid", fgColor="FFF2CC")
    yel_font = Font(name="宋体", size=9, color="9C6500")
    grn_fill = PatternFill("solid", fgColor="E2EFDA")
    grn_font = Font(name="宋体", size=9, color="006100")

    def add_cf(ws, rng, col_letter, first_row):
        # ✘ 红底 / ⚠ 黄底
        ws.conditional_formatting.add(
            rng, FormulaRule(formula=[f'ISNUMBER(SEARCH("✘",{col_letter}{first_row}))'],
                             fill=red_fill, font=red_font))
        ws.conditional_formatting.add(
            rng, FormulaRule(formula=[f'ISNUMBER(SEARCH("⚠",{col_letter}{first_row}))'],
                             fill=yel_fill, font=yel_font))

    # 凭证分录：校验列 L / 提示列 M / 价税校验 R
    jv = wb["凭证分录"]
    for col in ("L", "M", "R"):
        add_cf(jv, f"{col}7:{col}806", col, 7)
    # 勾稽检查：结论列 F，✔ 绿 / ✘ 红
    chk = wb["勾稽检查"]
    chk.conditional_formatting.add(
        "F5:F48", FormulaRule(formula=['ISNUMBER(SEARCH("✔",F5))'], fill=grn_fill, font=grn_font))
    chk.conditional_formatting.add(
        "F5:F48", FormulaRule(formula=['ISNUMBER(SEARCH("✘",F5))'], fill=red_fill, font=red_font))

    # 自动筛选
    for sheet, ref in (
        ("凭证分录", "A6:T806"),
        ("应收台账", "A4:N204"),
        ("应付台账", "A4:N204"),
        ("核销记录", "A4:H1004"),
        ("科目表", "A4:K124"),
        ("科目余额表", "A4:M125"),
        ("年度衔接表", f"A{AB_HDR}:F{AB_LAST}"),
        ("凭证附件索引", f"A{ATT_HDR}:H{ATT_LAST}"),
        ("银行流水对账", f"A{BK_HDR}:I{BK_LAST}"),
    ):
        wb[sheet].auto_filter.ref = ref

    # 冻结窗格
    for sheet, cell in (
        ("核销记录", "A5"), ("往来汇总", "A5"), ("税费台账", "A5"),
        ("期间表", "A5"), ("间接法补充资料", "A5"),
        ("准则口径提示", "A5"), ("月末结账清单", "A5"), ("申报口径桥接", "B5"),
    ):
        wb[sheet].freeze_panes = cell


# ================================================================ C4/C5 归档说明与原生图表
ws_flow = wb["使用流程"]
_r = ws_flow.max_row + 2
ws_flow.cell(row=_r, column=1, value="C4 归档规则").font = F_SEC
ws_flow.cell(row=_r + 1, column=1, value="月末锁账后，将工作簿另存为 YYYY-MM_归档.xlsx 并设为只读；归档件仅用于追溯，不再录入。此纯 Excel 方案不提供字段级审计日志（属 C3/SQLite 边界）。").font = F_NOTE

from openpyxl.chart import LineChart, PieChart, BarChart, RadarChart, Reference

# 收入/利润/经营现金三项趋势（期间快照 G/H/I）
ws_trend = wb.create_sheet("图表_经营趋势")
setup_page(ws_trend, [14, 18, 18, 18])
title_row(ws_trend, "经营趋势（期间快照）", 4, "收入 / 净利润 / 经营净额 三项趋势；上期数在「期间快照」G/H/I 列抄录。")
for j, h in enumerate(["期间", "营业收入", "净利润", "经营净额"], start=1):
    c = ws_trend.cell(row=4, column=j, value=h)
    c.font, c.fill, c.border = F_HDR, FILL_HDR, B_ALL
for i in range(12):
    r = 5 + i
    sr = SNAP_FIRST + i * SNAP_COA
    for j, f in enumerate([f"=期间快照!$C${sr}", f"=期间快照!$G${sr}", f"=期间快照!$H${sr}", f"=期间快照!$I${sr}"], start=1):
        c = ws_trend.cell(row=r, column=j, value=f)
        c.number_format = NUM if j > 1 else "General"

ch = LineChart(); ch.title = "收入 / 净利润 / 经营净额趋势"
ch.y_axis.title = "金额（元）"; ch.x_axis.title = "会计期间"
ch.add_data(Reference(ws_trend, min_col=2, max_col=4, min_row=4, max_row=16), titles_from_data=True)
ch.set_categories(Reference(ws_trend, min_col=1, min_row=5, max_row=16))
ch.height, ch.width = 9, 20
ws_trend.add_chart(ch, "F4")

# 资产负债结构饼图
ws_pie = wb.create_sheet("图表_资产负债结构")
setup_page(ws_pie, [20, 18])
title_row(ws_pie, "资产负债结构", 2, "取资产负债表主要科目期末数。")
ws_pie["A4"], ws_pie["B4"] = "项目", "期末金额"
for i, key in enumerate(["流动资产合计", "非流动资产合计", "流动负债合计", "非流动负债合计", "所有者权益合计"], start=5):
    ws_pie.cell(row=i, column=1, value=key)
    c = ws_pie.cell(row=i, column=2, value=f"=资产负债表!$C${ABS[key]}")
    c.number_format = NUM
pie = PieChart(); pie.title = "资产负债结构（期末）"
pie.add_data(Reference(ws_pie, min_col=2, min_row=4, max_row=9), titles_from_data=True)
pie.set_categories(Reference(ws_pie, min_col=1, min_row=5, max_row=9))
pie.height, pie.width = 9, 14
ws_pie.add_chart(pie, "D4")

# 应收账龄柱状图
ws_age = wb.create_sheet("图表_应收账龄")
setup_page(ws_age, [18, 18])
title_row(ws_age, "应收账龄分布", 2, "取坏账准备计算表的账龄分档余额。")
for i in range(5):
    r = 5 + i
    ws_age.cell(row=r, column=1, value=f"=坏账准备计算!$A${BD_FIRST + i}")
    c = ws_age.cell(row=r, column=2, value=f"=坏账准备计算!$B${BD_FIRST + i}")
    c.number_format = NUM
ws_age["A4"], ws_age["B4"] = "账龄分档", "未核销余额"
bar = BarChart(); bar.title = "应收账龄分布"; bar.y_axis.title = "未核销余额"
bar.add_data(Reference(ws_age, min_col=2, min_row=4, max_row=9), titles_from_data=True)
bar.set_categories(Reference(ws_age, min_col=1, min_row=5, max_row=9))
bar.height, bar.width = 9, 14
ws_age.add_chart(bar, "D4")

# 指标雷达图
ws_radar = wb.create_sheet("图表_指标雷达")
ws_radar["A4"], ws_radar["B4"] = "指标", "本期值"
_radar_names = ["流动比率", "速动比率", "现金比率", "毛利率", "净资产收益率（ROE）", "销售收现比"]
for i, name in enumerate(_radar_names, start=5):
    ws_radar.cell(row=i, column=1, value=name)
    # P0-1/S0-2：整列引用收窄到实际数据区并包 IFERROR，避免 6 个 INDEX/MATCH 扫全列
    ws_radar.cell(row=i, column=2,
                  value=f'=IFERROR(INDEX(主要财务指标!$D$6:$D$39,MATCH(A{i},主要财务指标!$B$6:$B$39,0)),"")')
radar = RadarChart(); radar.title = "关键财务指标（本期，混合量纲仅示意）"
radar.add_data(Reference(ws_radar, min_col=2, min_row=4, max_row=10), titles_from_data=True)
radar.set_categories(Reference(ws_radar, min_col=1, min_row=5, max_row=10))
radar.height, radar.width = 10, 14
ws_radar.add_chart(radar, "D4")

# ================================================================ O1–O7 小公司一人财务增强
from openpyxl.worksheet.datavalidation import DataValidation as _DV

# ---------------- O1 年度衔接表（每年一文件 + 期初承接） ----------------
ws_bridge = wb.create_sheet("年度衔接表")
AB_HDR, AB_FIRST = 4, 5
AB_LAST = AB_FIRST + len(COA) - 1  # 124
setup_page(ws_bridge, [12, 22, 18, 18, 16, 52], landscape=False)
title_row(ws_bridge, "年度衔接表（跨年期初承接）", 6,
          "★ 年初使用：打开上年归档文件「期间快照」，把 12 月期末余额复制粘贴到本表 C 列（黄）→ 再把 D 列复制、选择性粘贴为值到「科目余额表」O 列 → E 列差异应全部为 0。纯 Excel 不建跨文件链接，避免链接断裂；每年一个文件是本系统的既定口径。")

# 顶部参数行（title_row 已合并第 2 行，参数改放第 3 行）
ws_bridge.cell(row=3, column=2, value="上年度").font = F_NOTE
c = ws_bridge.cell(row=3, column=3, value="2025")
c.fill, c.font, c.alignment = FILL_INPUT, F_SUM, RIGHT
ws_bridge.cell(row=3, column=4, value="上年度归档文件").font = F_NOTE
c = ws_bridge.cell(row=3, column=5, value="2025_归档.xlsx")
c.fill, c.font, c.alignment = FILL_INPUT, F_SUM, RIGHT

for i, h in enumerate(["科目编码", "科目名称", "上年年末余额（手工抄录）", "本年度期初（＝上年期末）", "差异（与科目余额表O列）", "说明"], start=1):
    c = ws_bridge.cell(row=AB_HDR, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
ws_bridge.row_dimensions[AB_HDR].height = 30

for i, (code, name, *_rest) in enumerate(COA):
    r = AB_FIRST + i
    ws_bridge.cell(row=r, column=1, value=code).font = F_ITEM
    ws_bridge.cell(row=r, column=2, value=name).font = F_ITEM
    c = ws_bridge.cell(row=r, column=3)
    c.fill, c.number_format, c.alignment = FILL_INPUT, NUM, RIGHT
    c = ws_bridge.cell(row=r, column=4, value=f"=$C{r}")
    c.fill, c.number_format, c.alignment = FILL_CALC, NUM, RIGHT
    c = ws_bridge.cell(row=r, column=5,
                       value=f'=IF($C{r}="","⚠ 待抄录",$D{r}-科目余额表!$O${TB_FIRST+i})')
    c.fill, c.number_format, c.alignment = FILL_CALC, NUM, RIGHT
    ws_bridge.cell(row=r, column=6, value="差异应为 0；非 0 说明上年期末未正确承接").font = F_NOTE
    ws_bridge.cell(row=r, column=6).alignment = LEFTW
    for cc in range(1, 7):
        ws_bridge.cell(row=r, column=cc).border = B_ALL
ws_bridge.freeze_panes = "A5"
ws_bridge.auto_filter.ref = f"A{AB_HDR}:F{AB_LAST}"

# ---------------- O2 准则口径提示表 ----------------
ws_std = wb.create_sheet("准则口径提示")
STD_ROWS = [
    ("坏账准备", "期末按账龄组合/单项评估计提 1231，计入 6702 信用减值损失", "不计提；实际发生时直接核销并计入营业外支出",
     "坏账准备计算表第10行在小企业模式下置 0；勾稽第13项自动豁免", "小企业会计准则第十条 / CAS22"),
    ("报表格式", "财会〔2019〕6 号一般企业财务报表格式（会企01/02/03表）", "小企业会计准则附表格式，科目与列示项目更少",
     "当前报表仍按一般企业格式输出；小企业主体如需报送，请按主管部门要求另行调整", "财会〔2019〕6 号 / 小企业会计准则"),
    ("研发费用", "研究阶段费用化、开发阶段符合条件资本化，单列研发费用", "研发费用不单列资本化，通常全部费用化计入管理费用",
     "科目表 5301 研发费用映射 PL『研发费用』；小企业模式如无该科目可留空", "CAS6 / 小企业会计准则"),
    ("政府补助", "区分与资产相关/与收益相关，可选择总额法或净额法", "政府补助一般计入营业外收入或递延收益，口径较简",
     "本系统 6051 其他收益映射 PL『其他收益』；小企业模式可改走营业外收入", "CAS16 / 小企业会计准则"),
    ("借款费用", "符合资本化条件的借款费用资本化，其余费用化", "借款费用一般于发生时计入财务费用",
     "本系统按凭证现金流项目与科目映射自动归集，资本化需手工确认", "CAS17 / 小企业会计准则"),
    ("所得税", "资产负债表债务法，确认递延所得税资产/负债", "应付税款法，不确认递延所得税",
     "1811/2901 科目在小企业模式下通常不用；间接法相关行留空即可", "CAS18 / 小企业会计准则"),
]
setup_page(ws_std, [18, 46, 46, 50, 28], landscape=False)
title_row(ws_std, "会计准则口径提示（模式开关见 使用流程 C11）", 5,
          "★ 本表是口径对照与操作提示，不自动改写凭证。切换「使用流程 C11」仅影响坏账计提与对应勾稽；其余事项需按所选准则人工判断。")
for i, h in enumerate(["事项", "企业会计准则口径", "小企业会计准则口径", "当前模式下的系统动作", "依据"], start=1):
    c = ws_std.cell(row=4, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
for i, row in enumerate(STD_ROWS, start=5):
    for j, v in enumerate(row, start=1):
        c = ws_std.cell(row=i, column=j, value=v)
        c.font = F_ITEM if j <= 3 else F_NOTE
        c.alignment = LEFTW
        c.border = B_ALL
    ws_std.row_dimensions[i].height = 52
ws_std.cell(row=12, column=1, value="当前会计准则模式").font = F_SUM
c = ws_std.cell(row=12, column=2, value=f"={P_STANDARD}")
c.font, c.fill, c.alignment = F_SUM, FILL_CALC, LEFT
ws_std.freeze_panes = "A5"

# ---------------- O4 凭证附件/单据索引表 ----------------
ws_att = wb.create_sheet("凭证附件索引")
ATT_HDR, ATT_FIRST = 4, 5
ATT_ROWS = 500
ATT_LAST = ATT_FIRST + ATT_ROWS - 1
setup_page(ws_att, [8, 14, 16, 20, 22, 46, 16, 22], landscape=False)
title_row(ws_att, "凭证附件 / 原始单据索引", 8,
          "★ 一张凭证一行（或一附件一行）。路径填本机/网盘绝对路径；核对列自动检查凭证字号是否存在于凭证分录。")
for i, h in enumerate(["#", "凭证字号", "附件类型", "单据号", "发票号码", "附件路径（本地/网盘）", "金额", "核对"], start=1):
    c = ws_att.cell(row=ATT_HDR, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
dv_att = _DV(type="list", formula1='"发票,合同,银行回单,出入库单,工资表,费用单据,其他"', allow_blank=True, showErrorMessage=False)
ws_att.add_data_validation(dv_att)
dv_att.add(f"C{ATT_FIRST}:C{ATT_LAST}")
for rr in range(ATT_FIRST, ATT_LAST + 1):
    c = ws_att.cell(row=rr, column=1, value=rr - ATT_FIRST + 1)
    c.font, c.alignment = F_ITEM, CENTER
    for cc in (2, 3, 4, 5, 6, 7):
        c = ws_att.cell(row=rr, column=cc)
        c.fill, c.alignment = FILL_INPUT, (RIGHT if cc == 7 else LEFT)
        if cc == 7:
            c.number_format = NUM
    c = ws_att.cell(row=rr, column=8,
                    value=(f'=IF($B{rr}="","",IF(COUNTIF(凭证分录!$B${JV_FIRST}:$B${JV_LAST},$B{rr})=0,'
                           f'"✘ 凭证号不存在","✔ 已对应凭证"))'))
    c.font, c.alignment = F_SUM, CENTER
    for cc in range(1, 9):
        ws_att.cell(row=rr, column=cc).border = B_ALL
ATT_TOT = ATT_LAST + 1
ws_att.merge_cells(start_row=ATT_TOT, start_column=1, end_row=ATT_TOT, end_column=6)
ws_att.cell(row=ATT_TOT, column=1, value="索引统计").font = F_SUM
c = ws_att.cell(row=ATT_TOT, column=7, value=f"=COUNTIF($H${ATT_FIRST}:$H${ATT_LAST},\"✔*\")")
c.font, c.number_format, c.alignment = F_SUM, NUM, RIGHT
c = ws_att.cell(row=ATT_TOT, column=8,
                value=f'=IF($G{ATT_TOT}=0,"⚠ 尚未登记附件","✔ 已登记 "&$G{ATT_TOT}&" 条")')
c.font, c.alignment = F_SUM, CENTER
box(ws_att, ATT_TOT, ATT_TOT, 1, 8, B_SUM)
ws_att.freeze_panes = "A5"
ws_att.auto_filter.ref = f"A{ATT_HDR}:H{ATT_LAST}"

# ---------------- O5 银行流水对账表 ----------------
ws_bank = wb.create_sheet("银行流水对账")
BK_HDR, BK_FIRST = 4, 5
BK_ROWS = 400
BK_LAST = BK_FIRST + BK_ROWS - 1
setup_page(ws_bank, [14, 18, 30, 16, 16, 16, 16, 22, 30], landscape=False)
title_row(ws_bank, "银行流水导入与对账", 9,
          "★ 从网银导出流水后，把日期/摘要/收支金额复制到 B～E 列（黄）；G 列填对应凭证字号，H 列自动核对。未匹配项即未达账项，需查明后补记凭证。")
for i, h in enumerate(["序号", "交易日期", "摘要", "付出金额", "收入金额", "流水余额", "对应凭证字号", "匹配状态", "说明"], start=1):
    c = ws_bank.cell(row=BK_HDR, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
for rr in range(BK_FIRST, BK_LAST + 1):
    ws_bank.cell(row=rr, column=1, value=rr - BK_FIRST + 1).alignment = CENTER
    for cc in (2, 3, 4, 5, 6, 7, 9):
        c = ws_bank.cell(row=rr, column=cc)
        c.fill, c.alignment = FILL_INPUT, (RIGHT if cc in (4, 5, 6) else LEFT)
        if cc in (4, 5, 6):
            c.number_format = NUM
        if cc == 2:
            c.number_format = "yyyy-mm-dd"
    c = ws_bank.cell(row=rr, column=8,
                     value=(f'=IF($B{rr}="","",IF($G{rr}="","⚠ 未匹配凭证",'
                            f'IF(COUNTIFS(凭证分录!$B${JV_FIRST}:$B${JV_LAST},$G{rr},'
                            f'凭证分录!$A${JV_FIRST}:$A${JV_LAST},$B{rr})>0,"✔ 已匹配","✘ 凭证号/日期不符")))'))
    c.font, c.alignment = F_SUM, CENTER
    for cc in range(1, 10):
        ws_bank.cell(row=rr, column=cc).border = B_ALL
BK_TOT = BK_LAST + 1
ws_bank.merge_cells(start_row=BK_TOT, start_column=1, end_row=BK_TOT, end_column=3)
ws_bank.cell(row=BK_TOT, column=1, value="对账汇总").font = F_SUM
for cc, col in ((4, "D"), (5, "E")):
    c = ws_bank.cell(row=BK_TOT, column=cc, value=f"=SUM({col}{BK_FIRST}:{col}{BK_LAST})")
    c.font, c.fill, c.number_format, c.alignment = F_SUM, FILL_SUM, NUM, RIGHT
c = ws_bank.cell(row=BK_TOT, column=8,
                 value=(f'=IF(COUNTA($B${BK_FIRST}:$B${BK_LAST})=0,"⚠ 尚未导入流水",'
                        f'IF(COUNTIF($H${BK_FIRST}:$H${BK_LAST},"✘*")>0,"✘ 有不符，逐笔查",'
                        f'IF(COUNTIF($H${BK_FIRST}:$H${BK_LAST},"⚠*")>0,"⚠ 有未达账项","✔ 已全部匹配")))'))
c.font, c.alignment = F_SUM, CENTER
box(ws_bank, BK_TOT, BK_TOT, 1, 9, B_SUM)
ws_bank.freeze_panes = "C5"
ws_bank.auto_filter.ref = f"A{BK_HDR}:I{BK_LAST}"

# ---------------- O6 月末一键结账清单（E0-1 逐月真校验，覆盖全部 44 项勾稽） ----------------
ws_close = wb.create_sheet("月末结账清单")
setup_page(ws_close, [12, 11, 13, 13, 13, 13, 16, 16, 44], landscape=False)
title_row(ws_close, "月末一键结账清单（逐月自动体检，44 项勾稽总闸门）", 9,
          "★ 每月一行：B–F 列按当月日期逐月统计（不再是 12 个月同一条）；G 列是全账 44 项勾稽总闸门。全部满足后执行：锁账 → 另存 YYYY-MM_归档.xlsx → 只读保存。本清单不代替审批。")
for i, h in enumerate(["会计期间", "凭证笔数", "借贷差额", "凭证✘", "核销✘", "银行未达✘", "全账勾稽(38项)", "结账状态", "操作提示"], start=1):
    c = ws_close.cell(row=4, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
CHK_LAST_ROW_FOR_CLOSE = 48   # v9：勾稽检查 44 项，行 5–48
for i in range(12):
    r = 5 + i
    ws_close.cell(row=r, column=1, value=f"2026-{i+1:02d}").font = F_ITEM
    ws_close.cell(row=r, column=1).alignment = CENTER
    b = f"DATE(2026,{i+1},1)"
    e = f"DATE(2026,{i+1}+1,1)-1"
    # B 当月凭证笔数
    c = ws_close.cell(row=r, column=2,
                      value=f'=COUNTIFS(凭证分录!$A${JV_FIRST}:$A${JV_LAST},">="&{b},凭证分录!$A${JV_FIRST}:$A${JV_LAST},"<="&{e},凭证分录!$D${JV_FIRST}:$D${JV_LAST},"<>")')
    c.font, c.number_format, c.alignment = F_ITEM, NUM0, CENTER
    # C 当月借贷差额
    c = ws_close.cell(row=r, column=3,
                      value=(f'=SUMIFS(凭证分录!$F${JV_FIRST}:$F${JV_LAST},凭证分录!$A${JV_FIRST}:$A${JV_LAST},">="&{b},凭证分录!$A${JV_FIRST}:$A${JV_LAST},"<="&{e})'
                             f'-SUMIFS(凭证分录!$G${JV_FIRST}:$G${JV_LAST},凭证分录!$A${JV_FIRST}:$A${JV_LAST},">="&{b},凭证分录!$A${JV_FIRST}:$A${JV_LAST},"<="&{e})'))
    c.font, c.number_format, c.alignment = F_ITEM, NUM, RIGHT
    # D 当月凭证校验/提示列 ✘（逐月，不再全簿一条）
    c = ws_close.cell(row=r, column=4,
                      value=f'=COUNTIFS(凭证分录!$A${JV_FIRST}:$A${JV_LAST},">="&{b},凭证分录!$A${JV_FIRST}:$A${JV_LAST},"<="&{e},凭证分录!$M${JV_FIRST}:$M${JV_LAST},"✘*")')
    c.font, c.number_format, c.alignment = F_ITEM, NUM0, CENTER
    # E 当月核销 ✘
    c = ws_close.cell(row=r, column=5,
                      value=f'=COUNTIFS(核销记录!$B${WO_FIRST}:$B${WO_LAST},">="&{b},核销记录!$B${WO_FIRST}:$B${WO_LAST},"<="&{e},核销记录!$G${WO_FIRST}:$G${WO_LAST},"✘*")')
    c.font, c.number_format, c.alignment = F_ITEM, NUM0, CENTER
    # F 当月银行流水未匹配 ✘
    c = ws_close.cell(row=r, column=6,
                      value=f'=COUNTIFS(银行流水对账!$B${BK_FIRST}:$B${BK_LAST},">="&{b},银行流水对账!$B${BK_FIRST}:$B${BK_LAST},"<="&{e},银行流水对账!$H${BK_FIRST}:$H${BK_LAST},"✘*")')
    c.font, c.number_format, c.alignment = F_ITEM, NUM0, CENTER
    # G 全账 44 项勾稽总闸门（诚实标注为全账口径，不做假逐月）
    c = ws_close.cell(row=r, column=7,
                      value=f'=IF(COUNTIF(勾稽检查!$F$5:$F${CHK_LAST_ROW_FOR_CLOSE},"✔*")=44,"✔ 44/44 全通过","✘ "&(44-COUNTIF(勾稽检查!$F$5:$F${CHK_LAST_ROW_FOR_CLOSE},"✔*"))&" 项未过")')
    c.font, c.alignment = F_SUM, CENTER
    # H 结账状态：当月具体项 + 全账勾稽同时满足
    c = ws_close.cell(row=r, column=8,
                      value=(f'=IF(AND(ABS($C{r})<0.005,$D{r}=0,$E{r}=0,$F{r}=0,'
                             f'ISNUMBER(SEARCH("✔",$G{r}))),"✔ 可结账","✘ 先排查")'))
    c.font, c.alignment = F_SUM, CENTER
    ws_close.cell(row=r, column=9,
                  value="借贷不平/凭证✘→查录入；核销✘→补核销记录；银行未达✘→查对账；勾稽未过→看勾稽检查。全绿后设『已锁账』并归档。").font = F_NOTE
    ws_close.cell(row=r, column=9).alignment = LEFTW
    ws_close.row_dimensions[r].height = 30
    for cc in range(1, 10):
        ws_close.cell(row=r, column=cc).border = B_ALL
ws_close.freeze_panes = "A5"
ws_close.auto_filter.ref = "A4:I16"

# ---------------- O7 税费申报口径桥接表 ----------------
ws_decl = wb.create_sheet("申报口径桥接")
DC_HDR, DC_FIRST = 4, 5
DC_TOT = DC_FIRST + len(TAX_KINDS)
setup_page(ws_decl, [22, 18, 18, 18, 20, 18, 18, 44], landscape=False)
title_row(ws_decl, "税费台账 → 申报口径桥接", 8,
          "★ 本表只做账载数与申报口径的桥接提示，不生成申报表。E 列填税会/口径调整（黄，如免税收入、不得抵扣进项、预缴税款），F 列自动算申报参考数。")
for i, h in enumerate(["税种", "台账期末未交", "账载本期计提", "账载本期已缴", "申报口径调整（手工）", "申报参考应纳", "差异（申报−账载）", "填报提示"], start=1):
    c = ws_decl.cell(row=DC_HDR, column=i, value=h)
    c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
DECL_NOTES = {
    "增值税": "销项−进项−留抵；小规模按征收率。注意进项转出、免抵退",
    "城建税及教育费附加": "以实际缴纳增值税为计税依据，与账载计提口径核对",
    "企业所得税": "会计利润±纳税调整×税率；季度预缴、年度汇算",
    "印花税": "按应税凭证金额或件数，注意零申报也要报",
    "个人所得税": "工资薪金代扣代缴，按累计预扣法",
    "其他税费": "按各税种申报表口径逐项核对",
}
for i, t in enumerate(TAX_KINDS):
    r = DC_FIRST + i
    tr = tax_first + i
    ws_decl.cell(row=r, column=1, value=t).font = F_ITEM
    for cc, src in ((2, f"=税费台账!$F${tr}"), (3, f"=税费台账!$D${tr}"), (4, f"=税费台账!$E${tr}")):
        c = ws_decl.cell(row=r, column=cc, value=src)
        c.font, c.number_format, c.alignment = F_ITEM, NUM, RIGHT
    c = ws_decl.cell(row=r, column=5)
    c.fill, c.number_format, c.alignment = FILL_INPUT, NUM, RIGHT
    c = ws_decl.cell(row=r, column=6, value=f"=$C{r}+$E{r}")
    c.fill, c.number_format, c.alignment = FILL_CALC, NUM, RIGHT
    c = ws_decl.cell(row=r, column=7, value=f"=$F{r}-$C{r}")
    c.fill, c.number_format, c.alignment = FILL_CALC, NUM, RIGHT
    ws_decl.cell(row=r, column=8, value=DECL_NOTES.get(t, "")).font = F_NOTE
    ws_decl.cell(row=r, column=8).alignment = LEFTW
    for cc in range(1, 9):
        ws_decl.cell(row=r, column=cc).border = B_ALL
ws_decl.merge_cells(start_row=DC_TOT, start_column=1, end_row=DC_TOT, end_column=4)
ws_decl.cell(row=DC_TOT, column=1, value="合计").font = F_SUM
for cc in (5, 6, 7):
    L = chr(64 + cc)
    c = ws_decl.cell(row=DC_TOT, column=cc, value=f"=SUM({L}{DC_FIRST}:{L}{DC_TOT-1})")
    c.font, c.fill, c.number_format, c.alignment = F_SUM, FILL_SUM, NUM, RIGHT
box(ws_decl, DC_TOT, DC_TOT, 1, 8, B_SUM)
ws_decl.freeze_panes = "B5"


# ---------------------------------------------------------------- S1-3 数据校验增强
def apply_extra_dv(wb):
    def dec(ws, rng, op, formula, title, msg):
        dv = DataValidation(type="decimal", operator=op, formula1=str(formula),
                            allow_blank=True, showErrorMessage=True,
                            errorStyle="stop", errorTitle=title, error=msg)
        ws.add_data_validation(dv); dv.add(rng)
    def dt(ws, rng, title, msg):
        dv = DataValidation(type="date", operator="between",
                            formula1="DATE(1900,1,1)", formula2="DATE(2200,12,31)",
                            allow_blank=True, showErrorMessage=True,
                            errorStyle="stop", errorTitle=title, error=msg)
        ws.add_data_validation(dv); dv.add(rng)
    jv = wb["凭证分录"]
    dec(jv, f"F{JV_FIRST}:G{JV_LAST}", "greaterThanOrEqual", 0, "金额无效", "金额须为非负数")
    dec(jv, f"P{JV_FIRST}:P{JV_LAST}", "greaterThanOrEqual", 0, "不含税金额无效", "不含税金额须为非负数")
    dec(jv, f"Q{JV_FIRST}:Q{JV_LAST}", "between", 0, "税率无效", "税率须在 0–1 之间（如 13% 填 0.13）")
    # between 需要 formula2，单独补一个
    dv_rate = DataValidation(type="decimal", operator="between", formula1="0", formula2="1",
                             allow_blank=True, showErrorMessage=True, errorStyle="stop",
                             errorTitle="税率无效", error="税率须在 0–1 之间（13% 填 0.13）")
    jv.add_data_validation(dv_rate); dv_rate.add(f"Q{JV_FIRST}:Q{JV_LAST}")
    dt(jv, f"A{JV_FIRST}:A{JV_LAST}", "日期无效", "请填写有效日期")
    wo = wb["核销记录"]
    dec(wo, f"F{WO_FIRST}:F{WO_LAST}", "greaterThan", 0, "核销金额无效", "核销金额须大于 0")
    for sh, rng in (("应收台账", f"D5:D204"), ("应付台账", f"D5:D204")):
        dec(wb[sh], rng, "greaterThanOrEqual", 0, "单据金额无效", "单据金额须为非负数")
        dt(wb[sh], f"C5:C204", "日期无效", "请填写有效日期")
    dec(wb["年度衔接表"], "C5:C124", "greaterThanOrEqual", 0, "上年余额无效", "余额须为非负数")
    dec(wb["申报口径桥接"], "E5:E10", "greaterThanOrEqual", 0, "调整额无效", "调整须为非负数")
    dt(wb["期间表"], "B5:C16", "日期无效", "请填写有效的起止日期")
    dt(wb["银行流水对账"], "B5:B404", "日期无效", "请填写有效日期")
    dec(wb["坏账准备计算"], "C5:C9", "between", 0, "准备率无效", "准备率须在 0–1 之间")
    dv_pr = DataValidation(type="decimal", operator="between", formula1="0", formula2="1",
                           allow_blank=True, showErrorMessage=True, errorStyle="stop",
                           errorTitle="准备率无效", error="准备率须在 0–1 之间（1% 填 0.01）")
    wb["坏账准备计算"].add_data_validation(dv_pr); dv_pr.add("C5:C9")

# ---------------------------------------------------------------- v6 第一期：保护 / 标签配色 / 导航仪表盘 / 冻结打印 / 日常任务
from openpyxl.worksheet.protection import SheetProtection
from openpyxl.styles import Protection

def apply_phase_one(wb):
    nav_groups = [
        ("① 录入", ["使用流程", "科目表", "凭证分录", "字典", "凭证生成器", "工资台账", "固定资产卡片", "发票台账", "报销台账", "存货台账", "增值税测算"]),
        ("② 往来", ["应收台账", "应付台账", "核销记录", "往来汇总", "合同配对", "合同净额列示", "往来对账单", "催款清单"]),
        ("③ 对账", ["凭证附件索引", "银行流水对账", "税费台账", "申报口径桥接", "银行余额调节表", "凭证规则生成器", "发票检查"]),
        ("④ 结账", ["期间表", "期间快照", "月末结账清单", "期末结转助手", "年度衔接表", "日记账", "预算执行", "纳税申报日历"]),
        ("⑤ 报表", ["科目余额表", "报表取数", "资产负债表", "利润表", "现金流量表", "所有者权益变动表", "主要财务指标", "间接法补充资料", "期间对比", "资金预测13周", "应收账龄披露", "损失准备变动", "固定资产变动", "项目辅助核算"]),
        ("⑥ 检查", ["勾稽检查", "准则口径提示", "凭证模板", "坏账准备计算", "图表_经营趋势", "图表_资产负债结构", "图表_应收账龄", "图表_指标雷达"]),
        ("⑦ 说明", ["日常任务清单"]),
    ]
    all_named = [s for _, ss in nav_groups for s in ss]
    missing = [s for s in all_named if s not in wb.sheetnames and s != "日常任务清单"]
    extra = [s for s in wb.sheetnames if s not in all_named]
    if missing or extra:
        raise RuntimeError(f"导航映射不全: missing={missing}, extra={extra}")

    # C0-1 导航仪表盘（置首位）
    dash = wb.create_sheet("导航仪表盘", 0)
    dash.sheet_properties.tabColor = "C00000"
    setup_page(dash, [16, 18, 18, 18, 18, 42], landscape=False)
    title_row(dash, "财务管理系统 · 导航仪表盘", 6,
              "★ 先看状态灯，再点表名跳转。录入→往来→对账→结账→报表→检查，按顺序操作。黄格=可录入，绿格=公式勿改。")
    dash["A3"], dash["B3"] = "总状态灯", "=勾稽检查!A50"
    dash["A3"].font, dash["B3"].font = F_SUM, F_SUM
    dash.merge_cells("B3:F3")
    dash["B3"].fill = FILL_OK
    dash["A4"], dash["B4"] = "容量状态", "=凭证分录!Q3"
    dash["A4"].font, dash["B4"].font = F_SUM, F_SUM
    dash.merge_cells("B4:F4")
    dash["A5"], dash["B5"] = "当前期间", "=使用流程!C5"
    dash["A5"].font, dash["B5"].font = F_SUM, F_SUM
    dash.merge_cells("B5:F5")
    dash["B5"].number_format = "yyyy-mm-dd"
    dash["A6"], dash["B6"] = "结账状态", '=IF(COUNTIF(月末结账清单!$H$5:$H$16,"✔*")=12,"✔ 12 期均可结账","✘ 有月份未就绪")'
    dash["A6"].font, dash["B6"].font = F_SUM, F_SUM
    dash.merge_cells("B6:F6")
    rr = 8
    for gname, sheets in nav_groups:
        dash.merge_cells(start_row=rr, start_column=1, end_row=rr, end_column=6)
        c = dash.cell(row=rr, column=1, value=gname)
        c.font, c.fill = F_SEC, FILL_SEC
        box(dash, rr, rr, 1, 6)
        rr += 1
        for j, s in enumerate(sheets):
            cc = 1 + (j % 3) * 2
            row = rr + j // 3
            link_formula = "#" + s + "!A1"
            c = dash.cell(row=row, column=cc, value=f'=HYPERLINK("{link_formula}","{s}")')
            c.font = Font(name="微软雅黑", size=10, color="0563C1", underline="single")
            box(dash, row, row, cc, cc + 1)
        rr += (len(sheets) + 2) // 3 + 1
    dash.freeze_panes = "A8"
    dash.sheet_view.showGridLines = False
    wb.active = 0

    # C0-2 六组标签配色
    colors = ["ED7D31", "FFC000", "5B9BD5", "70AD47", "4472C4", "A5A5A5", "7030A0"]
    for (gname, sheets), color in zip(nav_groups, colors):
        for s in sheets:
            if s in wb.sheetnames:
                wb[s].sheet_properties.tabColor = color

    # E1-3 冻结补齐 + 打印区域
    print_area = {
        "资产负债表": "A1:F55", "利润表": "A1:D25", "现金流量表": "A1:D47",
        "勾稽检查": "A1:F50", "期末结转助手": "A1:I35", "资金预测13周": "A1:P43",
        "凭证规则生成器": "A1:H132", "应收账龄披露": "A1:F17", "损失准备变动": "A1:C13",
        "固定资产变动": "A1:C26", "发票检查": "A1:D17", "项目辅助核算": "A1:F131", "月末结账清单": "A1:I16", "主要财务指标": "A1:G39",
        "存货台账": "A1:M105", "增值税测算": "A1:D53", "银行余额调节表": "A1:D22",
        "期间对比": "A1:H12", "凭证模板": "A1:H24", "准则口径提示": "A1:E12",
        "申报口径桥接": "A1:H12", "年度衔接表": "A1:F124",
    }
    for s, a in print_area.items():
        wb[s].print_area = a
        wb[s].page_setup.orientation = "landscape"
    for s in ("勾稽检查", "主要财务指标", "期间对比", "凭证模板", "报表取数",
              "图表_经营趋势", "图表_资产负债结构", "图表_应收账龄", "图表_指标雷达"):
        if wb[s].freeze_panes is None:
            wb[s].freeze_panes = "A5"

    # S0-1 工作表保护：按显式输入区白名单解锁；公式格 locked+hidden
    from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries
    INPUT_RANGES = {
        "使用流程": ["C5:C13"],
        "科目表": ["A5:K124"],
        "凭证规则生成器": ["A5:F24"],
        "项目辅助核算": ["A5:C19", "A23:B122", "D23:D122"],
        "凭证分录": ["A7:D806", "F7:K806", "N7:Q806", "S7:T806"],
        "字典": ["B3:G202"],
        "科目余额表": ["O5:O124"],
        "应收台账": ["A5:D204", "I5:I204", "L5:N204"],
        "应付台账": ["A5:D204", "I5:I204", "L5:N204"],
        "核销记录": ["A5:F1004", "H5:H1004"],
        "往来汇总": ["A5:C28"],
        "税费台账": ["C5:C10"],
        "坏账准备计算": ["C5:C9"],
        "期间表": ["B5:D16", "H5:H16"],
        "期间快照": ["E5:I1444", "D125:D1444"],
        "凭证模板": ["A5:H24"],
        "合同配对": ["A5:D54", "G5:G54"],
        "期间对比": ["D5:E12"],
        "年度衔接表": ["B3:E3", "C5:C124"],
        "凭证附件索引": ["A5:G504"],
        "银行流水对账": ["A5:G404"],
        "申报口径桥接": ["E5:E10"],
        "日常任务清单": ["D5:D22"],
        "凭证生成器": ["C5:C7", "E5:E7", "G5:G7"],
        "工资台账": ["A17:F66", "C5:C10", "E6:G12"],
        "固定资产卡片": ["A5:G54", "L5:M54"],
        "发票台账": ["A5:G204", "J5:L204"],
        "报销台账": ["A5:I204"],
        "日记账": ["A5:F204", "E206"],
        "预算执行": ["C5:N12"],
        "往来对账单": ["B4"],
        "催款清单": ["H5:K104"],
        "纳税申报日历": ["A5:E16", "G5:G16"],
        "存货台账": ["A5:H104"],
        "增值税测算": ["B7:B11", "B28"],
        "银行余额调节表": ["B6:B8", "B14:B15"],
        "期末结转助手": ["C6:C10"],
        "资金预测13周": ["D7:D10", "E30:E42", "K30:K42"],
    }
    def in_ranges(ws_title, row, col):
        for rng in INPUT_RANGES.get(ws_title, []):
            c1, r1, c2, r2 = range_boundaries(rng)
            if r1 <= row <= r2 and c1 <= col <= c2:
                return True
        return False
    # C0-3 每个分页顶部「⌂ 返回主页」按钮
    def add_home_links(wb, only=None):
        """除首页外每张表顶部放一个返回导航仪表盘的超链接，位置按该表布局自动避让。"""
        from openpyxl.utils import column_index_from_string
        chosen = {}
        for ws in wb.worksheets:
            if ws.title == "导航仪表盘":
                continue
            if only and ws.title not in only:
                continue
            covered = set()
            for m in ws.merged_cells.ranges:
                if m.min_row <= 3:
                    for rr in range(m.min_row, min(m.max_row, 3) + 1):
                        for cc in range(m.min_col, m.max_col + 1):
                            covered.add((rr, cc))
            pmax = 0
            if ws.print_area:
                ref = str(ws.print_area)
                if "!" in ref:
                    ref = ref.split("!", 1)[1]
                end = ref.replace("'", "").split(",")[-1].split(":")[-1]
                letters = "".join(ch for ch in end if ch.isalpha())
                if letters:
                    try:
                        pmax = column_index_from_string(letters)
                    except Exception:
                        pmax = 0
            def free(r, c):
                return (r, c) not in covered and ws.cell(r, c).value in (None, "")
            pick = None
            if pmax:                      # 有打印区域的表：放到区域右侧，避免打印出按钮
                for r in (3, 2, 4):
                    if free(r, pmax + 1):
                        pick = (r, pmax + 1)
                        break
            def effw(c):                  # 列宽（字符数），未设置按默认 8.43
                w = ws.column_dimensions[get_column_letter(c)].width
                return w if w else 8.43
            if pick is None:              # 其余：标题下方最左侧、且列宽够放按钮的空位
                cand = [(r, c) for r in (3, 2)
                        for c in range(1, ws.max_column + 1) if free(r, c)]
                if cand:
                    wide = [q for q in cand if effw(q[1]) >= 11]
                    pick = wide[0] if wide else max(cand, key=lambda q: effw(q[1]))
            if pick is None:
                for r in (3, 2):
                    for c in range(ws.max_column + 1, ws.max_column + 4):
                        if free(r, c):
                            pick = (r, c)
                            break
                    if pick:
                        break
            if not pick:
                continue
            r, c = pick
            cell = ws.cell(r, c, value='=HYPERLINK("#导航仪表盘!A1","\u2190 返回主页")')
            cell.font = Font(name="微软雅黑", size=9, bold=True, color="1F4E79")
            cell.fill = PatternFill("solid", fgColor="DDEBF7")
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = Border(left=Side(style="thin", color="8EA9DB"),
                                 right=Side(style="thin", color="8EA9DB"),
                                 top=Side(style="thin", color="8EA9DB"),
                                 bottom=Side(style="thin", color="8EA9DB"))
            chosen[(ws.title, cell.coordinate)] = True
        return chosen
    HOME_CELLS = add_home_links(wb)

    for ws in wb.worksheets:
        if ws.title in ("导航仪表盘",):
            continue
        for row in ws.iter_rows():
            for cell in row:
                if (ws.title, cell.coordinate) in HOME_CELLS:
                    cell.protection = Protection(locked=False, hidden=False)
                    continue
                is_formula = isinstance(cell.value, str) and cell.value.startswith("=")
                editable = (not is_formula) and in_ranges(ws.title, cell.row, cell.column)
                cell.protection = Protection(locked=not editable, hidden=is_formula)
        ws.protection.sheet = True
        ws.protection.selectLockedCells = False
        ws.protection.selectUnlockedCells = False
        ws.protection.autoFilter = False
        ws.protection.sort = False
        ws.protection.formatCells = False

    # E1-4 日常任务清单
    todo = wb.create_sheet("日常任务清单")
    setup_page(todo, [10, 22, 12, 12, 12, 12, 52], landscape=False)
    title_row(todo, "一人财务 · 日常任务清单", 7,
              "★ 按日/周/月三区块，结合导航仪表盘状态灯使用。此表为操作提示，不替代会计判断与审批。")
    for i, h in enumerate(["频率", "任务", "责任", "状态", "期限", "关联表", "说明"], start=1):
        c = todo.cell(row=4, column=i, value=h)
        c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
    tasks = [
        ("每日", "凭证录入与附件登记", "制单人", "待办", "当日", "凭证分录/凭证附件索引", "原始单据同步登记路径与发票号"),
        ("每日", "现金/银行流水勾对", "制单人", "待办", "当日", "银行流水对账", "按凭证号+日期双条件匹配"),
        ("每周", "应收应付逾期检查", "制单人", "待办", "每周五", "应收台账/应付台账", "90 天以上重点催办"),
        ("每周", "核销记录补登", "制单人", "待办", "每周五", "核销记录", "已收款/付款及时登记核销关系"),
        ("每月", "期间表状态更新", "财务负责人", "待办", "月末", "期间表", "核对完成后锁账"),
        ("每月", "税费台账与申报桥接", "财务负责人", "待办", "申报期", "税费台账/申报口径桥接", "账载与申报差异填 E 列"),
        ("每月", "月末一键结账体检", "财务负责人", "待办", "月末", "月末结账清单", "全部 ✔ 后归档"),
        ("每月", "勾稽检查 44 项", "财务负责人", "待办", "月末", "勾稽检查", "任一 ✘ 先排查再结账"),
        ("每月", "存货出库与成本结转", "制单人", "待办", "月末", "存货台账", "填出入库后按建议凭证结转，跌价准备同步结转"),
        ("每月", "银行存款余额调节", "制单人", "待办", "月末", "银行余额调节表", "四类未达账项填完，两侧必须相等"),
        ("每月", "报税前增值税测算", "财务负责人", "待办", "申报期", "增值税测算", "销项分档、进项认证、附加税费，与申报表核对"),
        ("每月", "凭证生成器出分录建议", "制单人", "待办", "月中", "凭证生成器", "选业务类型填金额，复制建议到凭证分录"),
        ("每月", "工资个税累计预扣", "财务负责人", "待办", "发薪前", "工资台账", "维护累计专项扣除与级距参数"),
        ("每月", "固定资产折旧计提", "制单人", "待办", "月末", "固定资产卡片", "核对月折旧额与费用科目"),
        ("每月", "进销项发票认证", "制单人", "待办", "月末", "发票台账", "勾选认证状态与抵扣所属期"),
        ("每月", "报销单据登记", "制单人", "待办", "随时", "报销台账", "审批+支付后才生成凭证"),
        ("每年", "年度衔接（上年→本年）", "财务负责人", "待办", "年初", "年度衔接表", "上年期末抄录为本年期初"),
        ("每年", "准则模式复核", "财务负责人", "待办", "年初", "使用流程/准则口径提示", "确认企业/小企业会计准则口径"),
    ]
    for i, rec in enumerate(tasks, start=5):
        for j, v in enumerate(rec, start=1):
            c = todo.cell(row=i, column=j, value=v)
            c.font = F_ITEM
            c.border = B_ALL
            c.alignment = CENTER if j in (1, 3, 4, 5) else LEFT
            if j == 4:
                c.fill = FILL_INPUT
    todo.freeze_panes = "A5"
    todo.auto_filter.ref = f"A4:G{4+len(tasks)}"

    # C1-3 README：明确原型/示例用法（不改名主文件，避免打断既有引用）
    rm = wb.create_sheet("README")
    rm.sheet_properties.tabColor = "7030A0"
    setup_page(rm, [18, 90], landscape=False)
    title_row(rm, "使用说明 / README", 2,
              "本工作簿是「财务管理系统」Excel 原型。请先看导航仪表盘，再按录入→往来→对账→结账→报表→检查顺序操作。")
    readme_rows = [
        ("文件用途", "财务管理系统原型.xlsx＝空白模板（正式使用请复制后填写）；财务管理系统示例.xlsx＝含 53 行演示凭证，仅用于学习，勿在示例上正式记账。"),
        ("开始使用", "1) 使用流程 C5:C12 设参数（期间、启用期间、准则模式、容量）；2) 科目表核对科目；3) 凭证分录逐行录入；4) 核销记录登记收付款核销关系。"),
        ("图表说明", "4 张图表为示意：雷达图混合量纲仅供观察；趋势图引用期间快照，使用前请在快照 E/G/H/I 列抄录各期数据。"),
        ("准则口径", "C11 切换企业/小企业会计准则。小企业模式仅自动调整坏账计提与第 13 项勾稽；报表格式与科目差异见「准则口径提示」表，需人工判断。"),
        ("年度衔接", "每年一文件。年末把 12 月期末余额抄到「年度衔接表」C 列，再把 D 列选择性粘贴为值到科目余额表 O 列；E 列差异应为 0。"),
        ("结账归档", "月末先看「月末结账清单」12 期状态，全绿后在期间表设『已锁账』，另存 YYYY-MM_归档.xlsx 并设只读。"),
        ("工作表保护", "保护已启用：仅黄色输入格可编辑，绿色公式格已锁定并隐藏公式。如需调整结构，请在副本上取消保护。"),
        ("容量上限", "凭证分录默认 800 行，顶部实时显示余量；接近上限时请先归档再换下一年文件。上限可在 C12 调整。"),
        ("v7 高效台账", "凭证生成器/工资台账/固定资产卡片/发票台账/报销台账/日记账/预算执行/往来对账单/催款清单/纳税申报日历共 10 张表：只算数+出凭证建议，不直接写凭证。"),
        ("v8 资金预测13周", "T15：把应收未核销按账龄折算回款、应付未核销按期摊付款、工资与费用按月摊到周、税费按申报期限所在周，滚出 13 周的现金余额与缺口。P 列第一个「✘ 缺口」就是你要提前安排钱的那一周；K 列黄格填设备款/还款本金这类一次性支出。"),
        ("v8 期末结转助手", "T16：7 步结转体检（成本/折旧/摊销/附加/所得税 + 结转损益 + 年末结转），左侧算「应处理」、右侧取账上「已处理」，差额为 0 才算做完；顺序校验防颠倒。★ 本表不生成结转凭证：利润表按损益净发生取数，账内结转会把它对冲成 0，跨年走「年度衔接表」。"),
        ("v8 算账三表", "存货台账（月末一次加权平均成本结转）/增值税测算（销项分档+进项认证+附加税费）/银行余额调节表（四类未达账项）：三张都是底稿，只算数不写凭证；勾稽由 26 项扩至 32 项。"),
        ("v9 收尾四张", "凭证规则生成器（流水摘要命中关键词 → 出借贷草稿，仍由你手录凭证）/ 应收账龄披露、损失准备变动、固定资产变动（年审附注底稿）/ 发票自检（未认证进项、重复发票号，不判认证期限）/ 项目辅助核算（凭证字号+项目+金额的旁路分配，不改凭证 20 列）。勾稽 38→44 项。"),
        ("导航", "每张表顶部都有「← 返回主页」按钮，点一下回到导航仪表盘；按钮不进打印区，不影响出表。"),
        ("边界", "本系统不做多账套、跨文件实时链接、字段级审计日志、实时银行接口与自动申报。详见 v5–v9 各版优化方案说明。"),
    ]
    rr = 4
    for k, v in readme_rows:
        rm.cell(row=rr, column=1, value=k).font = F_SUM
        c = rm.cell(row=rr, column=2, value=v)
        c.font = F_ITEM
        c.alignment = LEFTW
        rm.cell(row=rr, column=1).border = B_ALL
        c.border = B_ALL
        rm.row_dimensions[rr].height = 34
        rr += 1
    rm.freeze_panes = "A4"
    add_home_links(wb, only=("日常任务清单", "README"))


build_v7_tables(wb, {
    "P_START": P_START, "P_END": P_END,
    "TB_FIRST": TB_FIRST, "TB_LAST": TB_LAST,
    "JV_FIRST": JV_FIRST, "JV_LAST": JV_LAST,
})
build_v8_tables(wb, {
    "P_START": P_START, "P_END": P_END,
    "TB_FIRST": TB_FIRST, "TB_LAST": TB_LAST,
    "JV_FIRST": JV_FIRST, "JV_LAST": JV_LAST,
})
build_v8b_tables(wb, {
    "P_START": P_START, "P_END": P_END,
    "TB_FIRST": TB_FIRST, "TB_LAST": TB_LAST,
    "JV_FIRST": JV_FIRST, "JV_LAST": JV_LAST,
})
build_v8c_tables(wb, {
    "P_START": P_START, "P_END": P_END,
    "TB_FIRST": TB_FIRST, "TB_LAST": TB_LAST,
    "JV_FIRST": JV_FIRST, "JV_LAST": JV_LAST,
})
build_v9_tables(wb, {
    "P_START": P_START, "P_END": P_END,
    "TB_FIRST": TB_FIRST, "TB_LAST": TB_LAST,
    "JV_FIRST": JV_FIRST, "JV_LAST": JV_LAST,
})
apply_view_helpers(wb)
apply_extra_dv(wb)
apply_phase_one(wb)

# ---------------------------------------------------------------- 收尾
wb.properties.title = "财务管理系统原型（凭证驱动）"
wb.properties.subject = "凭证录入 / 多对多核销 / 应收应付 / 三大报表 / 一人财务台账 / 44 项勾稽 / 资金预测"
wb.properties.creator = "财务管理系统原型"
wb.properties.description = "以记账凭证为唯一数据源，自动生成科目余额表、三大报表与应收应付账龄"

wb.save(OUT)
print("saved:", OUT)
print("sheets:", wb.sheetnames)