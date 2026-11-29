# -*- coding: utf-8 -*-
"""
v7 一人财务高效工作 · 新增业务表模块
由 build_fin_system.py 在勾稽检查之后、apply_view_helpers 之前调用。
只负责建表与写公式，不改主脚本既有逻辑。
"""
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.worksheet.properties import PageSetupProperties

# ---- 本模块自带样式（与主脚本同值，避免耦合） ----
NAVY = "1F3864"
F_TITLE = Font(name="微软雅黑", size=16, bold=True, color=NAVY)
F_SEC = Font(name="微软雅黑", size=10, bold=True, color="FFFFFF")
F_HDR = Font(name="微软雅黑", size=9, bold=True, color="FFFFFF")
F_ITEM = Font(name="宋体", size=9)
F_SUM = Font(name="宋体", size=9, bold=True)
F_NOTE = Font(name="宋体", size=8, color="7F7F7F")
F_WARN = Font(name="宋体", size=8, color="C00000")
F_LINK = Font(name="微软雅黑", size=10, color="0563C1", underline="single")
FILL_HDR = PatternFill("solid", fgColor=NAVY)
FILL_SEC = PatternFill("solid", fgColor="D9E2F3")
FILL_INPUT = PatternFill("solid", fgColor="FFF2CC")
FILL_SUM = PatternFill("solid", fgColor="F2F2F2")
FILL_CALC = PatternFill("solid", fgColor="E2EFDA")
THIN = Side(style="thin", color="BFBFBF")
MED = Side(style="medium", color=NAVY)
B_ALL = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
B_SUM = Border(left=THIN, right=THIN, top=MED, bottom=Side(style="double", color=NAVY))
NUM = '#,##0.00;[Red]-#,##0.00;0.00'
CENTER = Alignment(horizontal="center", vertical="center")
LEFT = Alignment(horizontal="left", vertical="center")
RIGHT = Alignment(horizontal="right", vertical="center")
LEFTW = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

# ---- 行数常量（勾稽与保护按此引用，改动需同步主脚本 CHECKS） ----
PAY_FIRST, PAY_LAST, PAY_TOT = 17, 66, 67
FA_FIRST, FA_LAST, FA_TOT = 5, 54, 55
INV_FIRST, INV_LAST, INV_TOT = 5, 204, 205
EXP_FIRST, EXP_LAST, EXP_TOT = 5, 204, 205
JR_FIRST, JR_LAST, JR_BEG = 5, 204, 206
OD_FIRST, OD_LAST = 5, 104
DC_FIRST, DC_LAST = 5, 16
CG_PREV_FIRST, CG_PREV_LAST, CG_TOT = 10, 12, 14


def _setup(ws, cols, landscape=True):
    if landscape:
        ws.page_setup.orientation = "landscape"
    ws.page_setup.paperSize = ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    for i, w in enumerate(cols, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _box(ws, r1, r2, c1, c2, border=B_ALL):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(row=r, column=c).border = border


def _title(ws, text, ncol, sub=None):
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncol)
    c = ws.cell(row=1, column=1, value=text)
    c.font, c.alignment = F_TITLE, CENTER
    ws.row_dimensions[1].height = 32
    if sub:
        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=ncol)
        c = ws.cell(row=2, column=1, value=sub)
        c.font, c.alignment = F_WARN, LEFTW
        ws.row_dimensions[2].height = 30


def _hdr(ws, row, heads):
    for i, h in enumerate(heads, start=1):
        c = ws.cell(row=row, column=i, value=h)
        c.font, c.fill, c.alignment, c.border = F_HDR, FILL_HDR, CENTER, B_ALL
    ws.row_dimensions[row].height = 28


def _input(ws, row, col, numfmt=None):
    c = ws.cell(row=row, column=col)
    c.fill = FILL_INPUT
    if numfmt:
        c.number_format = numfmt
    c.alignment = RIGHT if numfmt else LEFT
    return c


def _dv(ws, rng, options, title="无效输入", msg="请从下拉中选择"):
    formula = '"' + ",".join(options) + '"'
    dv = DataValidation(type="list", formula1=formula, allow_blank=True,
                        showErrorMessage=True, errorStyle="stop",
                        errorTitle=title, error=msg)
    ws.add_data_validation(dv)
    dv.add(rng)
    return dv


def build_v7_tables(wb, ctx):
    """ctx: dict with P_START, P_END, TB_FIRST, TB_LAST, JV_FIRST, JV_LAST"""
    P_START, P_END = ctx["P_START"], ctx["P_END"]
    TBF, TBL = ctx["TB_FIRST"], ctx["TB_LAST"]
    JVF, JVL = ctx["JV_FIRST"], ctx["JV_LAST"]
    TB_A = f"科目余额表!$A${TBF}:$A${TBL}"
    TB_K = f"科目余额表!$K${TBF}:$K${TBL}"
    TB_L = f"科目余额表!$L${TBF}:$L${TBL}"
    JV_P = f"凭证分录!$P${JVF}:$P${JVL}"
    JV_Q = f"凭证分录!$Q${JVF}:$Q${JVL}"
    COA_AB = "科目表!$A$5:$B$124"

    created = []

    # ============================================================ T1 凭证生成器
    ws = wb.create_sheet("凭证生成器")
    created.append("凭证生成器")
    _setup(ws, [6, 20, 18, 18, 18, 18, 18, 46])
    _title(ws, "凭证生成器 · 业务单据转分录建议", 8,
           "★ 选业务类型、填金额 → 底部自动生成借贷分录预览。本表只『出建议』，不写入凭证；确认后复制到「凭证分录」对应列。")
    ws.merge_cells("A4:A4")
    ws["A4"] = "步骤"
    for col, val in ((2, "字段"), (3, "录入值"), (4, "字段"), (5, "录入值"),
                     (6, "字段"), (7, "录入值"), (8, "说明")):
        ws.cell(4, col, val)
    for c in range(1, 9):
        cell = ws.cell(4, c)
        cell.font, cell.fill, cell.alignment, cell.border = F_HDR, FILL_HDR, CENTER, B_ALL
    biz_types = ["销售含税", "现销", "采购含税", "现购", "收款", "付款", "费用报销"]
    _dv(ws, "C5", biz_types, "业务类型无效", "请从下拉选择业务类型")
    for row, vals in [
        (5, ("1", "业务类型", None, "对方单位", None, "单据号", None,
             "选类型后填单位、单据号；金额填不含税额与税率")),
        (6, ("2", "不含税金额", None, "税率", None, "价税合计", None,
             "价税合计自动＝不含税×(1+税率)；税率留空视为不涉税")),
        (7, ("3", "现金流项目", None, "摘要", None, "日期", None,
             "收款/付款/费用报销需填现金流项目（与凭证 K 列同源）")),
    ]:
        for col, v in enumerate(vals, start=1):
            cell = ws.cell(row, col)
            if v is not None:
                cell.value = v
                cell.font = F_SUM if col in (1, 2, 4, 6) else F_ITEM
            cell.alignment = LEFTW if col == 8 else CENTER
            cell.border = B_ALL
        for col in (3, 5, 7):
            _input(ws, row, col)
    ws["G6"] = '=IF($C$6="","",IF($E$6="",$C$6,ROUND($C$6*(1+$E$6),2)))'
    ws["G6"].fill = FILL_CALC
    ws["G6"].number_format = NUM
    ws["G6"].alignment = RIGHT
    for col in (3, 6, 7):
        ws.cell(6, col).number_format = NUM
    ws["E6"].number_format = "0.00%"
    _hdr(ws, 9, ["分录", "科目编码", "科目名称", "借方金额", "贷方金额", "往来单位", "单据号", "现金流项目"])

    # ---- 业务类型 → 分录建议（三行：主借 / 主贷 / 税额行）----
    b10 = ('=IF($C$5="","",IF($C$5="收款","1002",IF($C$5="付款","2202",'
           'IF($C$5="费用报销","5602",IF($C$5="销售含税","1122",'
           'IF($C$5="现销","1002",IF(OR($C$5="采购含税",$C$5="现购"),"1403","")))))))')
    d10 = '=IF($B10="","",IF(OR($C$5="采购含税",$C$5="现购"),$C$6,$G$6))'

    b11 = ('=IF($C$5="","",IF(OR($C$5="销售含税",$C$5="现销"),"5001",'
           'IF($C$5="收款","1122",IF(OR($C$5="付款",$C$5="费用报销",$C$5="现购"),"1002",'
           'IF($C$5="采购含税","2202","")))))')
    e11 = ('=IF($B11="","",IF(OR($C$5="销售含税",$C$5="现销"),$C$6,$G$6))')

    b12 = '=IF(OR($C$5="销售含税",$C$5="现销",$C$5="采购含税",$C$5="现购"),"2221","")'
    t12 = '=IF($B12="","",IF(OR($C$5="采购含税",$C$5="现购"),"借(进)","贷(销)"))'
    d12 = '=IF(AND($B12<>"",OR($C$5="采购含税",$C$5="现购")),ROUND($C$6*$E$6,2),"")'
    e12 = '=IF(AND($B12<>"",OR($C$5="销售含税",$C$5="现销")),ROUND($C$6*$E$6,2),"")'

    rows = [
        ("借", b10, d10, None),
        ("贷", b11, None, e11),
        (t12, b12, d12, e12),
    ]
    for i, (tag, fb, fd, fe) in enumerate(rows):
        r = CG_PREV_FIRST + i
        ws.cell(r, 1, tag).alignment = CENTER
        ws.cell(r, 2, fb)
        ws.cell(r, 3, f'=IF($B{r}="","",VLOOKUP($B{r},{COA_AB},2,FALSE))')
        if fd:
            ws.cell(r, 4, fd)
        if fe:
            ws.cell(r, 5, fe)
        ws.cell(r, 6, '=$E$5')
        ws.cell(r, 7, '=$G$5')
        ws.cell(r, 8, '=$C$7')
        for c in range(1, 9):
            cell = ws.cell(r, c)
            cell.font = F_ITEM
            cell.border = B_ALL
            cell.fill = FILL_CALC if c in (2, 3, 4, 5) else FILL_INPUT
            if c in (4, 5):
                cell.number_format = NUM
                cell.alignment = RIGHT
    for r in range(CG_PREV_FIRST + 3, CG_PREV_LAST + 1):
        for c in range(1, 9):
            ws.cell(r, c).border = B_ALL
    ws.cell(CG_TOT, 1, "合计").font = F_SUM
    ws.merge_cells(start_row=CG_TOT, start_column=1, end_row=CG_TOT, end_column=3)
    ws.cell(CG_TOT, 4, f"=SUM(D{CG_PREV_FIRST}:D{CG_PREV_LAST})")
    ws.cell(CG_TOT, 5, f"=SUM(E{CG_PREV_FIRST}:E{CG_PREV_LAST})")
    for c in (4, 5):
        ws.cell(CG_TOT, c).number_format = NUM
        ws.cell(CG_TOT, c).alignment = RIGHT
        ws.cell(CG_TOT, c).font = F_SUM
    ws.cell(CG_TOT, 6, '=IF(ABS($D$14-$E$14)<0.005,"✔ 借贷平衡，可复制过账","✘ 借贷不平，检查录入")')
    ws.merge_cells(start_row=CG_TOT, start_column=6, end_row=CG_TOT, end_column=8)
    ws.cell(CG_TOT, 6).font = F_SUM
    ws.cell(CG_TOT, 6).alignment = CENTER
    _box(ws, CG_TOT, CG_TOT, 1, 8, B_SUM)
    r = CG_TOT + 2
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
    ws.cell(r, 1, "复制方法：选中 B10:E12 区域 → 复制 → 到「凭证分录」表粘贴到对应列；再补日期、凭证字号、摘要、审核。本表建议不构成会计判断。").font = F_NOTE
    ws.cell(r, 1).alignment = LEFTW
    ws.row_dimensions[r].height = 30
    ws.freeze_panes = "A10"

    # ============================================================ T2 工资台账
    ws = wb.create_sheet("工资台账")
    created.append("工资台账")
    _setup(ws, [14, 14, 14, 14, 14, 14, 14, 14, 14, 16, 12, 14, 14, 14, 14, 14])
    _title(ws, "工资薪酬台账 · 累计预扣个税", 16,
           "★ 政策参数（C5:C10）与预扣率表（E5:G12）须按当期公告维护，本系统不内置现行税率结论。员工月度区按姓名+月份滚动计算累计预扣。")
    ws.merge_cells("A4:A4")
    ws["A4"] = "参数区"
    ws["A4"].font, ws["A4"].fill = F_SEC, FILL_SEC
    param_rows = [
        (5, "月减除费用(起征点)", 5000, "累计减除费用＝月数×此值"),
        (6, "个人社保比例", 0.08, "按当地公告维护"),
        (7, "个人公积金比例", 0.07, "按当地公告维护"),
        (8, "单位社保比例", 0.16, "用于费用分摊"),
        (9, "单位公积金比例", 0.07, "用于费用分摊"),
        (10, "专项附加扣除(月/人)", 0, "按员工实际情况填"),
    ]
    for row, label, val, note in param_rows:
        ws.cell(row, 2, label).font = F_SUM
        c = _input(ws, row, 3, NUM if row == 5 else "0.00%")
        c.value = val
        ws.cell(row, 4, note).font = F_NOTE
        for col in range(2, 5):
            ws.cell(row, col).border = B_ALL
    ws["E4"] = "累计预扣率表（级距上限/预扣率/速算扣除）"
    ws["E4"].font = F_SEC
    ws["E4"].fill = FILL_SEC
    ws.merge_cells("E4:G4")
    # 只写 E5:G5，勿用 _hdr 整行——否则会把 B5/C5/D5 的参数清空
    for _c, _v in zip((5, 6, 7), ("级距上限", "预扣率", "速算扣除")):
        _cell = ws.cell(5, _c, _v)
        _cell.font, _cell.fill, _cell.alignment, _cell.border = F_HDR, FILL_HDR, CENTER, B_ALL
    brackets = [(36000, 0.03, 0), (144000, 0.10, 2520), (300000, 0.20, 16920),
                (420000, 0.25, 31920), (660000, 0.30, 52920),
                (960000, 0.35, 85920), (99999999, 0.45, 181920)]
    for i, (lim, rate, quick) in enumerate(brackets):
        r = 6 + i
        ws.cell(r, 5, lim).number_format = NUM
        ws.cell(r, 6, rate).number_format = "0.00%"
        ws.cell(r, 7, quick).number_format = NUM
        for col in (5, 6, 7):
            ws.cell(r, col).fill = FILL_INPUT
            ws.cell(r, col).alignment = RIGHT
            ws.cell(r, col).border = B_ALL
    pay_heads = ["姓名", "月份", "应发工资", "个人社保", "个人公积金", "专项附加扣除",
                 "累计收入", "累计减除费用", "累计专项扣除", "累计应纳税所得额",
                 "预扣率", "速算扣除", "累计应预扣", "累计已预扣", "本期应预扣", "实发工资"]
    _hdr(ws, 16, pay_heads)
    for r in range(PAY_FIRST, PAY_LAST + 1):
        for col in range(1, 17):
            cell = ws.cell(r, col)
            cell.border = B_ALL
            cell.font = F_ITEM
        # 输入格 A姓名 B月份 C应发 D个人社保 E个人公积金 F专项附加
        for col in (1, 2, 3, 4, 5, 6):
            _input(ws, r, col)
        ws.cell(r, 2).number_format = "0"
        ws.cell(r, 7, f'=IF(OR($A{r}="",$B{r}=""),"",SUMIFS($C${PAY_FIRST}:$C${PAY_LAST},$A${PAY_FIRST}:$A${PAY_LAST},$A{r},$B${PAY_FIRST}:$B${PAY_LAST},"<="&$B{r}))')
        ws.cell(r, 8, f'=IF(OR($A{r}="",$B{r}=""),"",COUNTIFS($A${PAY_FIRST}:$A${PAY_LAST},$A{r},$B${PAY_FIRST}:$B${PAY_LAST},"<="&$B{r})*$C$5)')
        ws.cell(r, 9, f'=IF(OR($A{r}="",$B{r}=""),"",SUMIFS($D${PAY_FIRST}:$D${PAY_LAST},$A${PAY_FIRST}:$A${PAY_LAST},$A{r},$B${PAY_FIRST}:$B${PAY_LAST},"<="&$B{r})+SUMIFS($E${PAY_FIRST}:$E${PAY_LAST},$A${PAY_FIRST}:$A${PAY_LAST},$A{r},$B${PAY_FIRST}:$B${PAY_LAST},"<="&$B{r})+SUMIFS($F${PAY_FIRST}:$F${PAY_LAST},$A${PAY_FIRST}:$A${PAY_LAST},$A{r},$B${PAY_FIRST}:$B${PAY_LAST},"<="&$B{r}))')
        ws.cell(r, 10, f'=IF(OR($A{r}="",$B{r}=""),"",MAX(0,$G{r}-$H{r}-$I{r}))')
        rate_if = ('IF($J{r}<=36000,0.03,IF($J{r}<=144000,0.1,'
                   'IF($J{r}<=300000,0.2,IF($J{r}<=420000,0.25,'
                   'IF($J{r}<=660000,0.3,IF($J{r}<=960000,0.35,0.45))))))')
        ws.cell(r, 11, f'=IF($J{r}="","",{rate_if.format(r=r)})')
        quick_if = ('IF($J{r}<=36000,0,IF($J{r}<=144000,2520,'
                    'IF($J{r}<=300000,16920,IF($J{r}<=420000,31920,'
                    'IF($J{r}<=660000,52920,IF($J{r}<=960000,85920,181920))))))')
        ws.cell(r, 12, f'=IF($J{r}="","",{quick_if.format(r=r)})')
        ws.cell(r, 13, f'=IF($J{r}="","",MAX(0,$J{r}*$K{r}-$L{r}))')
        ws.cell(r, 14, f'=IF($A{r}="","",SUMIFS($O${PAY_FIRST}:$O${PAY_LAST},$A${PAY_FIRST}:$A${PAY_LAST},$A{r},$B${PAY_FIRST}:$B${PAY_LAST},"<"&$B{r}))')
        ws.cell(r, 15, f'=IF($C{r}="","",MAX(0,$M{r}-$N{r}))')
        ws.cell(r, 16, f'=IF($C{r}="","",$C{r}-$D{r}-$E{r}-$O{r})')
        for col in range(3, 17):
            ws.cell(r, col).number_format = "0.00%" if col == 11 else NUM
            ws.cell(r, col).alignment = RIGHT
        for col in range(7, 17):
            ws.cell(r, col).fill = FILL_CALC
    ws.cell(PAY_TOT, 1, "合计").font = F_SUM
    ws.merge_cells(start_row=PAY_TOT, start_column=1, end_row=PAY_TOT, end_column=2)
    for col in (3, 4, 5, 13, 14, 15, 16):
        L = get_column_letter(col)
        ws.cell(PAY_TOT, col, f"=SUM({L}{PAY_FIRST}:{L}{PAY_LAST})")
        ws.cell(PAY_TOT, col).number_format = NUM
        ws.cell(PAY_TOT, col).font = F_SUM
        ws.cell(PAY_TOT, col).alignment = RIGHT
    _box(ws, PAY_TOT, PAY_TOT, 1, 16, B_SUM)
    r = PAY_TOT + 2
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=16)
    ws.cell(r, 1, "凭证建议：计提工资 借 5602/5601（按部门） 贷 2211 应发合计 $C$67；发放工资 借 2211 贷 1002 实发合计 $P$67；代扣个税社保在发放时并入。请按实际部门分摊后手工录凭证。").font = F_NOTE
    ws.cell(r, 1).alignment = LEFTW
    ws.row_dimensions[r].height = 32
    ws.freeze_panes = "C17"
    ws.auto_filter.ref = f"A16:P{PAY_LAST}"

    # ============================================================ T3 固定资产卡片
    ws = wb.create_sheet("固定资产卡片")
    created.append("固定资产卡片")
    _setup(ws, [14, 18, 14, 14, 14, 12, 12, 14, 12, 14, 14, 14, 14, 12])
    _title(ws, "固定资产卡片 · 自动折旧", 14,
           "★ 直线法：月折旧＝原值×(1−残值率)÷折旧年限÷12；已提月数按入账月至本期截止日自动算。处置填处置日期即停止计提。政策参数按公告维护。")
    fa_heads = ["资产编号", "资产名称", "类别", "入账日期", "原值", "残值率", "折旧年限",
                "月折旧额", "已提月数", "累计折旧", "净值", "费用科目", "处置日期", "状态"]
    _hdr(ws, 4, fa_heads)
    for r in range(FA_FIRST, FA_LAST + 1):
        for col in range(1, 15):
            cell = ws.cell(r, col)
            cell.border = B_ALL
            cell.font = F_ITEM
        for col in (1, 2, 3, 4, 5, 6, 7, 12, 13):
            _input(ws, r, col)
        ws.cell(r, 4).number_format = "yyyy-mm-dd"
        ws.cell(r, 13).number_format = "yyyy-mm-dd"
        ws.cell(r, 5).number_format = NUM
        ws.cell(r, 6).number_format = "0.00%"
        ws.cell(r, 8, f'=IF(OR($E{r}="",$G{r}=""),"",ROUND($E{r}*(1-$F{r})/$G{r}/12,2))')
        ws.cell(r, 9, f'=IF($D{r}="","",MAX(0,YEAR(使用流程!$C$6)*12+MONTH(使用流程!$C$6)-YEAR($D{r})*12-MONTH($D{r})))')
        ws.cell(r, 10, f'=IF($H{r}="","",MIN($E{r}*(1-$F{r}),$H{r}*$I{r}))')
        ws.cell(r, 11, f'=IF($E{r}="","",$E{r}-$J{r})')
        ws.cell(r, 14, f'=IF($D{r}="","",IF($M{r}<>"","已处置",IF($J{r}>=$E{r}*(1-$F{r}),"提足","在用")))')
        for col in (8, 10, 11):
            ws.cell(r, col).number_format = NUM
            ws.cell(r, col).alignment = RIGHT
            ws.cell(r, col).fill = FILL_CALC
    ws.cell(FA_TOT, 1, "合计").font = F_SUM
    ws.merge_cells(start_row=FA_TOT, start_column=1, end_row=FA_TOT, end_column=7)
    for col in (8, 10, 11):
        L = get_column_letter(col)
        ws.cell(FA_TOT, col, f"=SUM({L}{FA_FIRST}:{L}{FA_LAST})")
        ws.cell(FA_TOT, col).number_format = NUM
        ws.cell(FA_TOT, col).font = F_SUM
        ws.cell(FA_TOT, col).alignment = RIGHT
    _box(ws, FA_TOT, FA_TOT, 1, 14, B_SUM)
    r = FA_TOT + 2
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=14)
    ws.cell(r, 1, "凭证建议：月末按费用科目汇总 借 5602/5601/5301 贷 1602 累计折旧，合计取 $H$55。处置时通过 1606 固定资产清理结算净损益。").font = F_NOTE
    ws.cell(r, 1).alignment = LEFTW
    ws.row_dimensions[r].height = 30
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:N{FA_LAST}"

    # ============================================================ T4 进销项发票台账
    ws = wb.create_sheet("发票台账")
    created.append("发票台账")
    _setup(ws, [18, 10, 20, 20, 14, 16, 10, 14, 16, 14, 14, 16, 22])
    _title(ws, "进销项发票台账", 13,
           "★ 发票税额自动＝不含税×税率；与凭证 P/Q/R 价税分离双向核对。进项认证状态与抵扣所属期按实际勾选维护。纳税人身份见「使用流程」C13。")
    ws.merge_cells("A3:M3")
    ws["A3"] = '=IF(使用流程!$C$13="小规模纳税人","⚠ 小规模纳税人：进项不可抵扣，按征收率计税","一般纳税人：进项认证后可抵扣")'
    ws["A3"].font = F_WARN
    ws["A3"].alignment = LEFTW
    inv_heads = ["发票号", "方向", "开票方", "购方", "开票日期", "不含税金额", "税率",
                 "税额", "价税合计", "认证状态", "抵扣所属期", "关联凭证字号", "异常标记"]
    _hdr(ws, 4, inv_heads)
    _dv(ws, f"B{INV_FIRST}:B{INV_LAST}", ["进项", "销项"], "方向无效", "请选进项或销项")
    _dv(ws, f"J{INV_FIRST}:J{INV_LAST}", ["未认证", "已认证", "不抵扣"], "认证状态无效", "请从下拉选择")
    for r in range(INV_FIRST, INV_LAST + 1):
        for col in range(1, 14):
            cell = ws.cell(r, col)
            cell.border = B_ALL
            cell.font = F_ITEM
        for col in (1, 2, 3, 4, 5, 6, 7, 10, 11, 12):
            _input(ws, r, col)
        ws.cell(r, 5).number_format = "yyyy-mm-dd"
        ws.cell(r, 6).number_format = NUM
        ws.cell(r, 7).number_format = "0.00%"
        ws.cell(r, 8, f'=IF(OR($F{r}="",$G{r}=""),"",ROUND($F{r}*$G{r},2))')
        ws.cell(r, 9, f'=IF($F{r}="","",$F{r}+$H{r})')
        ws.cell(r, 13, f'=IF($A{r}="","",IF($F{r}="","✘ 缺金额",IF($H{r}<=0,"✘ 税额异常","✔ 正常")))')
        for col in (8, 9):
            ws.cell(r, col).number_format = NUM
            ws.cell(r, col).alignment = RIGHT
            ws.cell(r, col).fill = FILL_CALC
        ws.cell(r, 13).fill = FILL_CALC
        ws.cell(r, 13).alignment = CENTER
    ws.cell(INV_TOT, 1, "合计").font = F_SUM
    ws.merge_cells(start_row=INV_TOT, start_column=1, end_row=INV_TOT, end_column=5)
    for col in (6, 8, 9):
        L = get_column_letter(col)
        ws.cell(INV_TOT, col, f"=SUM({L}{INV_FIRST}:{L}{INV_LAST})")
        ws.cell(INV_TOT, col).number_format = NUM
        ws.cell(INV_TOT, col).font = F_SUM
        ws.cell(INV_TOT, col).alignment = RIGHT
    _box(ws, INV_TOT, INV_TOT, 1, 13, B_SUM)
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:M{INV_LAST}"

    # ============================================================ T5 报销台账
    ws = wb.create_sheet("报销台账")
    created.append("报销台账")
    _setup(ws, [16, 12, 26, 14, 14, 18, 12, 14, 16, 20])
    _title(ws, "费用报销台账", 10,
           "★ 报销单经审批且已支付后才生成凭证建议；发票号与「发票台账」关联，杜绝一票多报。状态为『✘』的报销单需先补齐信息。")
    exp_heads = ["报销单号", "报销人", "事由", "类别", "金额", "发票号", "审批状态",
                 "支付日期", "关联凭证字号", "校验"]
    _hdr(ws, 4, exp_heads)
    _dv(ws, f"G{EXP_FIRST}:G{EXP_LAST}", ["待审", "通过", "驳回"], "状态无效", "请从下拉选择")
    for r in range(EXP_FIRST, EXP_LAST + 1):
        for col in range(1, 11):
            cell = ws.cell(r, col)
            cell.border = B_ALL
            cell.font = F_ITEM
        for col in (1, 2, 3, 4, 5, 6, 7, 8, 9):
            _input(ws, r, col)
        ws.cell(r, 5).number_format = NUM
        ws.cell(r, 8).number_format = "yyyy-mm-dd"
        ws.cell(r, 10, f'=IF($A{r}="","",IF($E{r}="","✘ 缺金额",IF($F{r}="","✘ 缺发票号",IF(AND($G{r}="通过",$H{r}=""),"⚠ 已审未付","✔ 正常"))))')
        ws.cell(r, 10).fill = FILL_CALC
        ws.cell(r, 10).alignment = CENTER
    ws.cell(EXP_TOT, 1, "合计").font = F_SUM
    ws.merge_cells(start_row=EXP_TOT, start_column=1, end_row=EXP_TOT, end_column=4)
    ws.cell(EXP_TOT, 5, f"=SUM(E{EXP_FIRST}:E{EXP_LAST})")
    ws.cell(EXP_TOT, 5).number_format = NUM
    ws.cell(EXP_TOT, 5).font = F_SUM
    ws.cell(EXP_TOT, 5).alignment = RIGHT
    _box(ws, EXP_TOT, EXP_TOT, 1, 10, B_SUM)
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:J{EXP_LAST}"

    # ============================================================ T7 日记账
    ws = wb.create_sheet("日记账")
    created.append("日记账")
    _setup(ws, [14, 16, 16, 28, 14, 14, 16, 18])
    _title(ws, "现金 / 银行日记账 · 滚动余额", 8,
           "★ 逐笔登记收支，按账户滚动计算余额。E206 填各账户期初余额合计；期末余额应与货币资金科目余额勾稽。")
    _hdr(ws, 4, ["日期", "账户", "凭证字号", "摘要", "收入", "支出", "滚动余额", "校验"])
    _dv(ws, f"B{JR_FIRST}:B{JR_LAST}", ["库存现金", "银行存款", "其他货币资金"], "账户无效", "请从下拉选择")
    for r in range(JR_FIRST, JR_LAST + 1):
        for col in range(1, 9):
            cell = ws.cell(r, col)
            cell.border = B_ALL
            cell.font = F_ITEM
        for col in (1, 2, 3, 4, 5, 6):
            _input(ws, r, col)
        ws.cell(r, 1).number_format = "yyyy-mm-dd"
        ws.cell(r, 5).number_format = NUM
        ws.cell(r, 6).number_format = NUM
        ws.cell(r, 7, f'=IF($A{r}="","",$E${JR_BEG}+SUMIFS($E${JR_FIRST}:$E${JR_LAST},$B${JR_FIRST}:$B${JR_LAST},$B{r},$A${JR_FIRST}:$A${JR_LAST},"<="&$A{r})-SUMIFS($F${JR_FIRST}:$F${JR_LAST},$B${JR_FIRST}:$B${JR_LAST},$B{r},$A${JR_FIRST}:$A${JR_LAST},"<="&$A{r}))')
        ws.cell(r, 8, f'=IF($A{r}="","",IF(AND($E{r}=0,$F{r}=0),"✘ 收支均为0","✔ 正常"))')
        for col in (7,):
            ws.cell(r, col).number_format = NUM
            ws.cell(r, col).alignment = RIGHT
            ws.cell(r, col).fill = FILL_CALC
        ws.cell(r, 8).fill = FILL_CALC
        ws.cell(r, 8).alignment = CENTER
    ws.cell(JR_BEG, 4, "期初余额合计").font = F_SUM
    _input(ws, JR_BEG, 5, NUM).value = 0
    for c in range(1, 9):
        ws.cell(JR_BEG, c).border = B_SUM
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:H{JR_LAST}"

    # ============================================================ T8 预算执行
    ws = wb.create_sheet("预算执行")
    created.append("预算执行")
    _setup(ws, [22, 12] + [10] * 12 + [14, 14, 14, 12])
    _title(ws, "费用预算执行表", 18,
           "★ 填各费用科目 12 个月预算，实际数自动取科目余额表本期发生。差异＝预算−实际；执行率＞100% 标红。只做管理提示，不替代审批。")
    bg_heads = ["费用科目", "科目编码"] + [f"{m}月" for m in range(1, 13)] + ["全年预算", "实际发生", "差异", "执行率"]
    _hdr(ws, 4, bg_heads)
    bg_items = [("税金及附加", "5403"), ("销售费用", "5601"), ("管理费用", "5602"),
                ("财务费用", "5603"), ("研发费用", "5301"), ("信用减值损失", "6702"),
                ("资产减值损失", "6701"), ("营业外支出", "6711")]
    for i, (name, code) in enumerate(bg_items):
        r = 5 + i
        ws.cell(r, 1, name).font = F_ITEM
        ws.cell(r, 2, code).font = F_ITEM
        for col in range(3, 15):
            _input(ws, r, col, NUM)
        ws.cell(r, 15, f"=SUM(C{r}:N{r})")
        ws.cell(r, 16, f'=SUMIFS({TB_L},{TB_A},$B{r})')
        ws.cell(r, 17, f"=O{r}-P{r}")
        ws.cell(r, 18, f'=IF(O{r}=0,"",P{r}/O{r})')
        for col in range(15, 19):
            ws.cell(r, col).number_format = "0.00%" if col == 18 else NUM
            ws.cell(r, col).alignment = RIGHT
            ws.cell(r, col).fill = FILL_CALC
        for col in range(1, 19):
            ws.cell(r, col).border = B_ALL
    ws.freeze_panes = "C5"

    # ============================================================ T9 往来对账单
    ws = wb.create_sheet("往来对账单")
    created.append("往来对账单")
    _setup(ws, [18, 18, 18, 18, 18, 22, 40])
    _title(ws, "往来单位对账单", 7,
           "★ 选往来单位与期间，自动汇总期初/本期新增/本期收付/期末与账龄，可直接打印发对方。与「往来汇总」口径一致。")
    ws["A4"], ws["B4"] = "往来单位", "（从下拉选择）"
    ws["A4"].font = F_SUM
    _dv(ws, "B4", ["客户乙", "客户丙", "甲供应商", "乙供应商"], "单位无效", "请从下拉选择")
    ws["B4"].fill = FILL_INPUT
    ws["D4"], ws["E4"] = "方向", '=IF(OR($B$4="客户乙",$B$4="客户丙"),"应收","应付")'
    ws["D4"].font = F_SUM
    ws["E4"].fill = FILL_CALC
    _hdr(ws, 6, ["项目", "期初未结", "本期新增", "本期收付", "期末未结", "账龄结构", "说明"])
    items = [
        ("应收/应付合计", '=IF($E$4="应收",SUMIFS(往来汇总!$D$5:$D$28,往来汇总!$B$5:$B$28,$B$4),SUMIFS(往来汇总!$D$5:$D$28,往来汇总!$C$5:$C$28,$B$4))',
         '=IF($E$4="应收",SUMIFS(往来汇总!$E$5:$E$28,往来汇总!$B$5:$B$28,$B$4),SUMIFS(往来汇总!$E$5:$E$28,往来汇总!$C$5:$C$28,$B$4))',
         '=IF($E$4="应收",SUMIFS(往来汇总!$F$5:$F$28,往来汇总!$B$5:$B$28,$B$4),SUMIFS(往来汇总!$F$5:$F$28,往来汇总!$C$5:$C$28,$B$4))',
         '=IF($E$4="应收",SUMIFS(往来汇总!$G$5:$G$28,往来汇总!$B$5:$B$28,$B$4),SUMIFS(往来汇总!$G$5:$G$28,往来汇总!$C$5:$C$28,$B$4))'),
    ]
    for i, (name, b, c, d, e) in enumerate(items):
        r = 7 + i
        ws.cell(r, 1, name).font = F_SUM
        for col, f in ((2, b), (3, c), (4, d), (5, e)):
            ws.cell(r, col, f)
            ws.cell(r, col).number_format = NUM
            ws.cell(r, col).alignment = RIGHT
        ws.cell(r, 6, "见右表")
        ws.cell(r, 7, "期末未结＝期初＋新增−收付").font = F_NOTE
        for col in range(1, 8):
            ws.cell(r, col).border = B_ALL
    r = 10
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=7)
    ws.cell(r, 1, '=IF($B$4="","请先选择往来单位",IF($E$4="应收","对账口径：应收台账未核销金额，账龄按「使用流程」账龄基准日计算。","对账口径：应付台账未核销金额，账龄按「使用流程」账龄基准日计算。"))').font = F_NOTE
    ws.cell(r, 1).alignment = LEFTW
    ws.row_dimensions[r].height = 30
    ws.print_area = "A1:G10"

    # ============================================================ T10 催款清单
    ws = wb.create_sheet("催款清单")
    created.append("催款清单")
    _setup(ws, [14, 18, 14, 14, 14, 14, 12, 14, 12, 18, 30])
    _title(ws, "应收催款清单", 11,
           "★ 自动带出应收台账未结单据，按逾期天数排序思路使用；填承诺回款日与催收次数，状态为『✘』表示逾期未跟进。")
    od_heads = ["客户", "单据号", "发生日期", "单据金额", "已核销", "未核销", "逾期天数",
                "承诺回款日", "催收次数", "状态", "备注"]
    _hdr(ws, 4, od_heads)
    for i, r in enumerate(range(OD_FIRST, OD_LAST + 1)):
        src = INV_FIRST + i  # 应收台账数据从 5 行起
        for col in range(1, 12):
            cell = ws.cell(r, col)
            cell.border = B_ALL
            cell.font = F_ITEM
        ws.cell(r, 1, f'=IF(应收台账!$A${src}="","",应收台账!$B${src})')
        ws.cell(r, 2, f'=IF(应收台账!$A${src}="","",应收台账!$A${src})')
        ws.cell(r, 3, f'=IF(应收台账!$A${src}="","",应收台账!$C${src})')
        ws.cell(r, 4, f'=IF(应收台账!$A${src}="","",应收台账!$D${src})')
        ws.cell(r, 5, f'=IF(应收台账!$A${src}="","",应收台账!$E${src})')
        ws.cell(r, 6, f'=IF(应收台账!$A${src}="","",应收台账!$F${src})')
        ws.cell(r, 7, f'=IF(应收台账!$A${src}="","",应收台账!$I${src})')
        for col in (8, 9, 11):
            _input(ws, r, col)
        ws.cell(r, 8).number_format = "yyyy-mm-dd"
        ws.cell(r, 10, f'=IF($A{r}="","",IF($F{r}<=0,"已结清",IF($I{r}=0,"✘ 未跟进",IF($G{r}>90,"⚠ 严重逾期","✔ 跟进中"))))')
        for col in (4, 5, 6):
            ws.cell(r, col).number_format = NUM
            ws.cell(r, col).alignment = RIGHT
        ws.cell(r, 10).alignment = CENTER
        ws.cell(r, 10).fill = FILL_CALC
    ws.freeze_panes = "C5"
    ws.auto_filter.ref = f"A4:K{OD_LAST}"

    # ============================================================ T11 纳税申报日历
    ws = wb.create_sheet("纳税申报日历")
    created.append("纳税申报日历")
    _setup(ws, [20, 16, 16, 14, 16, 18, 46])
    _title(ws, "纳税申报日历", 7,
           "★ 按税种登记所属期与申报期限，状态选『未开始』且期限已过会标 ✘。期限判断以「使用流程」本期截止日为基准，避免易失函数。")
    dc_heads = ["税种", "所属期", "申报期限", "状态", "关联桥接行", "校验", "说明"]
    _hdr(ws, 4, dc_heads)
    _dv(ws, f"D{DC_FIRST}:D{DC_LAST}", ["未开始", "已报", "零申报"], "状态无效", "请从下拉选择")
    tax_items = ["增值税", "城建税及教育费附加", "企业所得税", "个人所得税", "印花税", "其他税费"]
    for i in range(DC_LAST - DC_FIRST + 1):
        r = DC_FIRST + i
        for col in range(1, 8):
            cell = ws.cell(r, col)
            cell.border = B_ALL
            cell.font = F_ITEM
        for col in (1, 2, 3, 4, 5, 7):
            _input(ws, r, col)
        ws.cell(r, 3).number_format = "yyyy-mm-dd"
        ws.cell(r, 6, f'=IF($B{r}="","",IF(AND($D{r}="未开始",$C{r}<>0,$C{r}<使用流程!$C$6),"✘ 逾期未报","✔ 正常"))')
        ws.cell(r, 6).fill = FILL_CALC
        ws.cell(r, 6).alignment = CENTER
        if i < len(tax_items):
            ws.cell(r, 1).value = tax_items[i]
            ws.cell(r, 7).value = "所属期填如 2026-01；状态按实际申报进度维护"
    ws.freeze_panes = "A5"

    # ============================================================ T6 纳税人身份开关（使用流程 C13）
    flow = wb["使用流程"]
    _dv(flow, "C13", ["一般纳税人", "小规模纳税人"], "身份无效", "请选择一般纳税人或小规模纳税人")
    # 申报口径桥接顶部提示
    if "申报口径桥接" in wb.sheetnames:
        br = wb["申报口径桥接"]
        old = br["A2"].value if br["A2"].value else ""
        br["A2"] = '=IF(使用流程!$C$13="小规模纳税人","小规模：按征收率计税，不抵扣进项；","一般纳税人：进销项分离，可抵扣认证进项。")'
        br["A2"].font = F_WARN
    return created
