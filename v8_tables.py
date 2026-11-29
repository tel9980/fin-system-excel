# -*- coding: utf-8 -*-
"""
v8 一人财务高效工作 · 新增业务表模块（T12 存货 / T13 增值税 / T14 余额调节）
由 build_fin_system.py 在 build_v7_tables 之后、apply_view_helpers 之前调用。
只建表、写公式，不改主脚本既有逻辑，也不写凭证。
"""
from openpyxl.utils import get_column_letter
from v7_tables import (
    F_TITLE, F_SEC, F_HDR, F_ITEM, F_SUM, F_NOTE, F_WARN,
    FILL_HDR, FILL_SEC, FILL_INPUT, FILL_SUM, FILL_CALC,
    B_ALL, B_SUM, NUM, CENTER, LEFT, RIGHT, LEFTW,
    _setup, _box, _title, _hdr, _input, _dv,
)

INV_LEDG_FIRST, INV_LEDG_LAST, INV_LEDG_TOT = 5, 104, 105


def _sec(ws, row, text, ncol):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    c = ws.cell(row=row, column=1, value=text)
    c.font, c.fill, c.alignment = F_SEC, FILL_SEC, LEFT
    ws.row_dimensions[row].height = 24
    for cc in range(1, ncol + 1):
        ws.cell(row=row, column=cc).fill = FILL_SEC


def build_v8_tables(wb, ctx):
    """ctx: P_START/P_END/TB_FIRST/TB_LAST/JV_FIRST/JV_LAST"""
    TBF, TBL = ctx["TB_FIRST"], ctx["TB_LAST"]
    JVF, JVL = ctx["JV_FIRST"], ctx["JV_LAST"]
    TB_E = f"科目余额表!$E${TBF}:$E${TBL}"   # 报表归属
    TB_F = f"科目余额表!$F${TBF}:$F${TBL}"   # 报表项目
    TB_G = f"科目余额表!$G${TBF}:$G${TBL}"   # 符号
    TB_H = f"科目余额表!$H${TBF}:$H${TBL}"   # 期初
    TB_I = f"科目余额表!$I${TBF}:$I${TBL}"   # 本期借方
    TB_K = f"科目余额表!$K${TBF}:$K${TBL}"   # 期末
    TB_A = f"科目余额表!$A${TBF}:$A${TBL}"
    JV_D = f"凭证分录!$D${JVF}:$D${JVL}"
    JV_F = f"凭证分录!$F${JVF}:$F${JVL}"
    JV_G = f"凭证分录!$G${JVF}:$G${JVL}"
    JV_O = f"凭证分录!$O${JVF}:$O${JVL}"
    JV_P = f"凭证分录!$P${JVF}:$P${JVL}"
    JV_Q = f"凭证分录!$Q${JVF}:$Q${JVL}"
    VAT = f'(LEFT({JV_D},4)="2221")*({JV_O}="增值税")'

    created = []

    # ============================================================ T12 存货台账
    ws = wb.create_sheet("存货台账")
    created.append("存货台账")
    _setup(ws, [13, 22, 7, 11, 15, 12, 15, 12, 13, 15, 11, 15, 30])
    _title(ws, "存货台账 · 月末一次加权平均成本结转", 13,
           "★ 一行一个物料：填期初与本期出入库数量金额 → 单价与出库成本自动算。本表只『出建议』，"
           "结转凭证需你确认后手工录入「凭证分录」。跌价准备须同步结转（准则第 1 号第十四条）。")
    heads = ["物料编码", "物料名称", "单位", "期初数量", "期初金额",
             "本期入库数量", "本期入库金额", "本期出库数量", "加权平均单价",
             "出库成本", "期末数量", "期末金额", "校验"]
    _hdr(ws, 4, heads)
    for r in range(INV_LEDG_FIRST, INV_LEDG_LAST + 1):
        for c in range(1, 14):
            cell = ws.cell(row=r, column=c)
            cell.font, cell.border = F_ITEM, B_ALL
        for c in (1, 2, 3, 4, 5, 6, 7, 8):
            _input(ws, r, c, NUM if c >= 4 else None)
        ws.cell(r, 9, f'=IF(OR($A{r}="",$D{r}+$F{r}=0),"",ROUND(($E{r}+$G{r})/($D{r}+$F{r}),4))')
        ws.cell(r, 9).number_format = NUM
        ws.cell(r, 9).fill = FILL_CALC
        ws.cell(r, 9).alignment = RIGHT
        ws.cell(r, 10, f'=IF(OR($A{r}="",$H{r}=""),"",ROUND($H{r}*$I{r},2))')
        ws.cell(r, 10).number_format = NUM
        ws.cell(r, 10).fill = FILL_CALC
        ws.cell(r, 10).alignment = RIGHT
        ws.cell(r, 11, f'=IF($A{r}="","",$D{r}+$F{r}-$H{r})')
        ws.cell(r, 11).number_format = NUM
        ws.cell(r, 11).fill = FILL_CALC
        ws.cell(r, 11).alignment = RIGHT
        ws.cell(r, 12, f'=IF($A{r}="","",$E{r}+$G{r}-N($J{r}))')
        ws.cell(r, 12).number_format = NUM
        ws.cell(r, 12).fill = FILL_CALC
        ws.cell(r, 12).alignment = RIGHT
        ws.cell(r, 13, f'=IF($A{r}="","",IF(OR($K{r}<0,$L{r}<-0.005),"✘ 期末为负，检查出库数量/金额","✔ 正常"))')
        ws.cell(r, 13).font = F_ITEM
        ws.cell(r, 13).alignment = LEFT
    tr = INV_LEDG_TOT
    ws.cell(tr, 1, "合计")
    for c, col in ((4, "D"), (5, "E"), (6, "F"), (7, "G"), (8, "H"), (10, "J"), (11, "K"), (12, "L")):
        cell = ws.cell(tr, c, f'=SUM({col}{INV_LEDG_FIRST}:{col}{INV_LEDG_LAST})')
        cell.number_format = NUM
    for c in range(1, 14):
        cell = ws.cell(tr, c)
        cell.font, cell.fill, cell.border, cell.alignment = F_SUM, FILL_SUM, B_SUM, CENTER
    ws.freeze_panes = "C5"

    # 结转凭证建议
    r = 108
    _sec(ws, r, "结转凭证建议（确认后手工录入「凭证分录」，本表不写凭证）", 13)
    _hdr(ws, r + 1, ["摘要", "科目编码", "科目名称", "借方金额", "贷方金额", "说明"])
    for rr in (r + 2, r + 3):
        for c in range(1, 7):
            cell = ws.cell(rr, c)
            cell.font, cell.border = F_ITEM, B_ALL
    ws.cell(r + 2, 1, "结转本期销售成本")
    ws.cell(r + 2, 2, "5401")
    ws.cell(r + 2, 3, '=IFERROR(VLOOKUP($B%d,科目表!$A$5:$B$124,2,FALSE),"")' % (r + 2))
    ws.cell(r + 2, 4, f"=$J${tr}").number_format = NUM
    ws.cell(r + 2, 6, "出库成本合计；若用 6xxx 明细科目，编码改 6401")
    ws.cell(r + 3, 1, "结转本期销售成本")
    ws.cell(r + 3, 2, "1405")
    ws.cell(r + 3, 3, '=IFERROR(VLOOKUP($B%d,科目表!$A$5:$B$124,2,FALSE),"")' % (r + 3))
    ws.cell(r + 3, 5, f"=$J${tr}").number_format = NUM
    ws.cell(r + 3, 6, "出库含原材料时贷方改 1403，或分行按物料所属科目拆")
    for rr in (r + 2, r + 3):
        ws.cell(rr, 1).alignment = LEFT
        ws.cell(rr, 3).alignment = LEFT
        ws.cell(rr, 4).alignment = RIGHT
        ws.cell(rr, 5).alignment = RIGHT
        ws.cell(rr, 6).font = F_NOTE
        ws.cell(rr, 6).alignment = LEFTW
    ws.cell(r + 4, 1, "借贷平衡校验").font = F_SUM
    ws.cell(r + 4, 4, f"=SUM(D{r + 2}:D{r + 3})").number_format = NUM
    ws.cell(r + 4, 5, f"=SUM(E{r + 2}:E{r + 3})").number_format = NUM
    ws.cell(r + 4, 6, f'=IF(ABS(D{r + 4}-E{r + 4})<0.005,"✔ 平衡","✘ 不平")')
    ws.cell(r + 4, 6).font = F_SUM
    ws.cell(r + 4, 6).alignment = LEFT
    for c in range(1, 7):
        ws.cell(r + 4, c).border = B_ALL
        ws.cell(r + 4, c).fill = FILL_SUM

    r = 115
    _sec(ws, r, "跌价准备同步结转提示（准则第 1 号第十四条）", 13)
    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=13)
    c = ws.cell(r + 1, column=1,
                value='=IF(SUMPRODUCT((LEFT(%s,4)="1471")*%s)=0,'
                      '"当前存货跌价准备余额为 0。后续如计提，已售存货结转成本时应同步结转相应跌价准备，'
                      '不得只结转成本（《企业会计准则第 1 号——存货》第十四条）。",'
                      '"现有存货跌价准备余额 "&TEXT(SUMPRODUCT((LEFT(%s,4)="1471")*%s),"#,##0.00")&'
                      '"，按已售比例同步结转（《企业会计准则第 1 号——存货》第十四条）。")'
                      % (TB_A, TB_K, TB_A, TB_K))
    c.font, c.alignment = F_WARN, LEFTW
    ws.row_dimensions[r + 1].height = 30

    # ============================================================ T13 增值税测算
    ws = wb.create_sheet("增值税测算")
    created.append("增值税测算")
    _setup(ws, [30, 20, 20, 58])
    _title(ws, "增值税与附加税费测算（参考值，以申报表为准）", 4,
           "★ 税率、附加费率全部为参数，本表不内置现行结论；起征点与减免属公告层，需按最新公告自行判断。"
           "销项取自凭证 2221 系列 + O 列税种=增值税，进项取自「发票台账」已认证进项。")

    _sec(ws, 4, "一、纳税人身份与税率参数（黄格可改）", 4)
    _hdr(ws, 5, ["参数", "取值", "单位", "说明"])
    params = [
        (6, "纳税人身份", "=使用流程!$C$13", "—", "决定销项分档与进项是否可抵扣；在「使用流程」C13 切换", False, None),
        (7, "城市维护建设税税率", 0.07, "%", "市区 7%、县城/镇 5%、其他 1%；按你所在地自行修改（本表不锁定）", True, "0.00%"),
        (8, "教育费附加率", 0.03, "%", "常见 3%，按所在地确认", True, "0.00%"),
        (9, "地方教育附加率", 0.02, "%", "常见 2%，按所在地确认", True, "0.00%"),
        (10, "上期留抵税额", 0, "元", "取上期申报表「期末留抵税额」", True, NUM),
        (11, "小规模征收率", 0.03, "%", "仅小规模模式使用；减征优惠属公告层，请自行核对", True, "0.00%"),
    ]
    for row, name, val, unit, note, is_input, fmt in params:
        ws.cell(row, 1, name).font = F_ITEM
        ws.cell(row, 1).alignment = LEFT
        c = ws.cell(row, 2, val)
        c.alignment = RIGHT if is_input else CENTER
        if fmt:
            c.number_format = fmt
        if is_input:
            c.fill = FILL_INPUT
        ws.cell(row, 3, unit).font = F_NOTE
        ws.cell(row, 3).alignment = CENTER
        ws.cell(row, 4, note).font = F_NOTE
        ws.cell(row, 4).alignment = LEFTW
        for cc in range(1, 5):
            ws.cell(row, cc).border = B_ALL
    ws.merge_cells("A12:D12")
    c = ws["A12"]
    c.value = ("起征点与减免提示：《中华人民共和国增值税法》第二十三条规定小规模纳税人销售额未达起征点的免征、"
              "达到起征点的全额计税，起征点标准由国务院规定——本表不内置金额。如符合免税/减征，请按最新公告自行判断并在申报表体现。")
    c.font, c.alignment = F_WARN, LEFTW
    ws.row_dimensions[12].height = 32
    for cc in range(1, 5):
        ws.cell(12, cc).border = B_ALL

    _sec(ws, 14, "二、销项税额（按凭证 2221 系列 + O 列税种=增值税分档）", 4)
    _hdr(ws, 15, ["税率档", "销项税额", "折算销售额", "口径说明"])
    brackets = [
        (16, "13%", "0.13", "销售货物、加工修理修配、有形动产租赁、进口货物（增值税法第十条）"),
        (17, "9%", "0.09", "交通运输、邮政、基础电信、建筑、不动产租赁、销售不动产、转让土地使用权"),
        (18, "6%", "0.06", "销售服务、无形资产（除上述列举外）"),
        (19, "0%", "0", "出口货物、跨境服务（零税率，出口退税范围以公告为准）"),
        (20, "3%（征收率）", "0.03", "简易计税/小规模征收率；减征优惠属公告层请自行核对"),
    ]
    for row, label, rate, note in brackets:
        ws.cell(row, 1, label).font = F_ITEM
        ws.cell(row, 1).alignment = LEFT
        c = ws.cell(row, 2, f'=SUMPRODUCT({VAT}*({JV_Q}={rate})*{JV_G})')
        c.number_format, c.fill, c.alignment = NUM, FILL_CALC, RIGHT
        if rate == "0":
            c2 = ws.cell(row, 3, f'=SUMPRODUCT({VAT}*({JV_Q}=0)*{JV_P})')
        else:
            c2 = ws.cell(row, 3, f'=IFERROR(B{row}/{rate},0)')
        c2.number_format, c2.fill, c2.alignment = NUM, FILL_CALC, RIGHT
        ws.cell(row, 4, note).font = F_NOTE
        ws.cell(row, 4).alignment = LEFTW
        for cc in range(1, 5):
            ws.cell(row, cc).border = B_ALL
    ws.cell(21, 1, "未标税率").font = F_ITEM
    ws.cell(21, 2, "=B22-SUM(B16:B20)").number_format = NUM
    ws.cell(21, 2).fill = FILL_CALC
    ws.cell(21, 3, 0).number_format = NUM
    ws.cell(21, 4, "凭证 Q 列未填税率的销项金额，请补齐税率后重新分档").font = F_WARN
    ws.cell(21, 4).alignment = LEFTW
    ws.cell(22, 1, "销项税额合计").font = F_SUM
    ws.cell(22, 2, f'=SUMPRODUCT({VAT}*{JV_G})').number_format = NUM
    ws.cell(22, 3, "=SUM(C16:C20)").number_format = NUM
    ws.cell(22, 4, "应与科目余额表 2221 系列贷方发生核对").font = F_NOTE
    for row in (21, 22):
        for cc in range(1, 5):
            cell = ws.cell(row, cc)
            cell.border = B_ALL
            if row == 22:
                cell.fill, cell.font = FILL_SUM, F_SUM

    _sec(ws, 24, "三、进项税额（按「发票台账」进项 + 已认证）", 4)
    _hdr(ws, 25, ["项目", "金额", "抵扣所属期", "说明"])
    inv_rows = [
        (26, "已认证可抵扣进项", '=SUMIFS(发票台账!$H$5:$H$204,发票台账!$B$5:$B$204,"进项",发票台账!$J$5:$J$204,"已认证")',
         "—", "一般纳税人认证后抵扣；抵扣所属期在发票台账 K 列维护", False),
        (27, "待认证进项", '=SUMIFS(发票台账!$H$5:$H$204,发票台账!$B$5:$B$204,"进项",发票台账!$J$5:$J$204,"<>已认证")',
         "—", "未认证不得抵扣，认证后转入上行", False),
        (28, "进项转出（手工）", 0, "—", "用于免税项目、集体福利、非正常损失等不得抵扣情形（手工填）", True),
        (29, "上期留抵税额", "=B10", "—", "取参数区第 10 行", False),
    ]
    for row, name, val, period, note, is_input in inv_rows:
        ws.cell(row, 1, name).font = F_ITEM
        ws.cell(row, 1).alignment = LEFT
        c = ws.cell(row, 2, val)
        c.number_format, c.alignment = NUM, RIGHT
        if is_input:
            c.fill = FILL_INPUT
        else:
            c.fill = FILL_CALC
        ws.cell(row, 3, period).font = F_NOTE
        ws.cell(row, 3).alignment = CENTER
        ws.cell(row, 4, note).font = F_NOTE
        ws.cell(row, 4).alignment = LEFTW
        for cc in range(1, 5):
            ws.cell(row, cc).border = B_ALL
    ws.cell(30, 1, "本期可抵扣合计").font = F_SUM
    ws.cell(30, 2, '=IF(使用流程!$C$13="小规模纳税人",0,B26-B28+B29)').number_format = NUM
    ws.cell(30, 3, "—")
    ws.cell(30, 4, "小规模纳税人不抵扣进项，本行自动为 0").font = F_NOTE
    ws.cell(30, 4).alignment = LEFTW
    for cc in range(1, 5):
        cell = ws.cell(30, cc)
        cell.border, cell.fill, cell.font = B_ALL, FILL_SUM, F_SUM

    _sec(ws, 32, "四、本期应纳增值税（参考值，以申报表为准）", 4)
    _hdr(ws, 33, ["项目", "金额", "说明", "口径"])
    calc_rows = [
        (34, "销项税额合计", "=B22", "取第二段合计", "凭证 2221 系列贷方"),
        (35, "可抵扣进项合计", "=B30", "含上期留抵、扣除进项转出", "发票台账已认证 + 留抵 − 转出"),
        (36, "本期应纳增值税", "=MAX(0,B34-B35)", "销项 − 可抵扣，负数转留抵", "增值税法第十条一般计税方法"),
        (37, "期末留抵税额", "=MAX(0,B35-B34)", "结转下期继续抵扣", "留抵不退税（除另有规定）"),
    ]
    for row, name, formula, note, basis in calc_rows:
        ws.cell(row, 1, name).font = F_SUM if row >= 36 else F_ITEM
        ws.cell(row, 1).alignment = LEFT
        c = ws.cell(row, 2, formula)
        c.number_format, c.fill, c.alignment = NUM, FILL_CALC, RIGHT
        ws.cell(row, 3, note).font = F_NOTE
        ws.cell(row, 3).alignment = LEFTW
        ws.cell(row, 4, basis).font = F_NOTE
        ws.cell(row, 4).alignment = LEFTW
        for cc in range(1, 5):
            ws.cell(row, cc).border = B_ALL
    ws.merge_cells("A38:D38")
    c = ws["A38"]
    c.value = ('=IF(使用流程!$C$13="小规模纳税人","当前为小规模模式：按征收率计税、进项不抵扣；'
               '如同时符合起征点免税条件，请按公告自行判断。","当前为一般纳税人：销项减可抵扣进项，差额为本期应纳；'
               '进项认证与抵扣所属期以发票台账为准。")')
    c.font, c.alignment = F_WARN, LEFTW
    ws.row_dimensions[38].height = 30

    _sec(ws, 40, "五、附加税费（以本期应纳增值税为计税依据）", 4)
    _hdr(ws, 41, ["税费", "税率", "金额", "说明"])
    for row, name, rate_ref, note in [
        (42, "城市维护建设税", "=B7", "以实际缴纳的增值税、消费税为计税依据；税率按所在地（参数 B7）"),
        (43, "教育费附加", "=B8", "以实际缴纳的增值税、消费税为计税依据；费率按所在地（参数 B8）"),
        (44, "地方教育附加", "=B9", "以实际缴纳的增值税、消费税为计税依据；费率按所在地（参数 B9）"),
    ]:
        ws.cell(row, 1, name).font = F_ITEM
        ws.cell(row, 1).alignment = LEFT
        c = ws.cell(row, 2, rate_ref)
        c.number_format, c.fill, c.alignment = "0.00%", FILL_CALC, RIGHT
        c2 = ws.cell(row, 3, f"=ROUND($B$36*B{row},2)")
        c2.number_format, c2.fill, c2.alignment = NUM, FILL_CALC, RIGHT
        ws.cell(row, 4, note).font = F_NOTE
        ws.cell(row, 4).alignment = LEFTW
        for cc in range(1, 5):
            ws.cell(row, cc).border = B_ALL
    ws.cell(45, 1, "附加税费合计").font = F_SUM
    ws.cell(45, 3, "=SUM(C42:C44)").number_format = NUM
    ws.cell(45, 4, "本期增值税为 0（留抵或免税）时，附加税费为 0").font = F_NOTE
    ws.cell(45, 4).alignment = LEFTW
    for cc in range(1, 5):
        cell = ws.cell(45, cc)
        cell.border, cell.fill, cell.font = B_ALL, FILL_SUM, F_SUM

    _sec(ws, 48, "六、与账载对比（差异属正常：待转销项、跨期认证、缴纳时点；本段只提示，不进勾稽总闸门）", 4)
    _hdr(ws, 49, ["项目", "测算值", "账载值", "差额"])
    ws.cell(50, 1, "销项税额合计").font = F_ITEM
    ws.cell(50, 1).alignment = LEFT
    ws.cell(50, 2, "=B22").number_format = NUM
    ws.cell(50, 3, f'=SUMPRODUCT({VAT}*{JV_G})').number_format = NUM
    ws.cell(50, 4, "=B50-C50").number_format = NUM
    ws.cell(51, 1, "附加税费").font = F_ITEM
    ws.cell(51, 1).alignment = LEFT
    ws.cell(51, 2, "=C45").number_format = NUM
    ws.cell(51, 3, f'=SUMPRODUCT(({TB_E}="利润表")*({TB_F}="税金及附加")*{TB_I})').number_format = NUM
    ws.cell(51, 4, "=B51-C51").number_format = NUM
    for row in (50, 51):
        for cc in range(1, 5):
            cell = ws.cell(row, cc)
            cell.border = B_ALL
            if cc >= 2:
                cell.fill, cell.alignment, cell.font = FILL_CALC, RIGHT, F_ITEM
    ws.merge_cells("A53:D53")
    c = ws["A53"]
    c.value = ("销项行差异应为 0（口径同源：凭证 2221 贷方＝本表销项合计），不为 0 说明销项漏填 Q 列税率或漏记凭证。"
               "附加行差异可能来自计提基数不同——账上按实缴增值税计提，本表按应纳测算，实缴未跟上时应纳时差额属正常，"
               "差额大就查 2221.11 计提凭证。应纳与实缴之间的时点差看「税费台账」，不在本表比对。")
    c.font, c.alignment = F_NOTE, LEFTW
    ws.row_dimensions[53].height = 46
    for _r in range(6, 12):
        ws.row_dimensions[_r].height = 22
    for _r in (16, 17, 18, 19, 20, 21, 22):
        ws.row_dimensions[_r].height = 22
    for _r in range(26, 31):
        ws.row_dimensions[_r].height = 22
    for _r in range(34, 39):
        ws.row_dimensions[_r].height = 22
    for _r in range(42, 46):
        ws.row_dimensions[_r].height = 22
    for _r in (50, 51):
        ws.row_dimensions[_r].height = 22
    ws.freeze_panes = "A5"

    # ============================================================ T14 银行余额调节表
    ws = wb.create_sheet("银行余额调节表")
    created.append("银行余额调节表")
    _setup(ws, [36, 20, 24, 54])
    _title(ws, "银行存款余额调节表（月末底稿）", 4,
           "★ 每月末按账户填一次：对账单余额手工填（黄），企业账面余额自动取科目余额表 1002。"
           "调节后两侧必须相等，否则先查漏记/错记凭证。本表不产生凭证。")

    _sec(ws, 4, "一、银行对账单侧", 4)
    _hdr(ws, 5, ["项目", "金额", "取数来源", "说明"])
    for row, name, val, src, note, is_input in [
        (6, "银行对账单期末余额", None, "银行对账单", "月末最后一日余额，按账户逐月填", True),
        (7, "加：企业已收、银行未收", None, "日记账已入账流水", "月末收到支票已入账、银行尚未到账", True),
        (8, "减：企业已付、银行未付", None, "日记账已入账流水", "月末开出支票未兑付", True),
    ]:
        ws.cell(row, 1, name).font = F_ITEM
        ws.cell(row, 1).alignment = LEFT
        c = ws.cell(row, 2, val)
        c.number_format, c.alignment = NUM, RIGHT
        if is_input:
            c.fill = FILL_INPUT
        ws.cell(row, 3, src).font = F_NOTE
        ws.cell(row, 3).alignment = CENTER
        ws.cell(row, 4, note).font = F_NOTE
        ws.cell(row, 4).alignment = LEFTW
        for cc in range(1, 5):
            ws.cell(row, cc).border = B_ALL
    ws.cell(9, 1, "调节后银行余额").font = F_SUM
    ws.cell(9, 1).alignment = LEFT
    ws.cell(9, 2, "=B6+B7-B8").number_format = NUM
    ws.cell(9, 3, "计算").font = F_NOTE
    ws.cell(9, 4, "＝对账单余额＋企业已收银行未收－企业已付银行未付").font = F_NOTE
    ws.cell(9, 4).alignment = LEFTW
    for cc in range(1, 5):
        cell = ws.cell(9, cc)
        cell.border, cell.fill, cell.font = B_ALL, FILL_SUM, F_SUM

    _sec(ws, 11, "二、企业账面侧", 4)
    _hdr(ws, 12, ["项目", "金额", "取数来源", "说明"])
    ws.cell(13, 1, "银行存款账面余额").font = F_ITEM
    ws.cell(13, 1).alignment = LEFT
    ws.cell(13, 2, f'=SUMPRODUCT((LEFT({TB_A},4)="1002")*{TB_K})').number_format = NUM
    ws.cell(13, 2).fill = FILL_CALC
    ws.cell(13, 2).alignment = RIGHT
    ws.cell(13, 3, "科目余额表 1002 期末").font = F_NOTE
    ws.cell(13, 3).alignment = CENTER
    ws.cell(13, 4, "自动取数，不需手填；多账户时按账户拆本表副本").font = F_NOTE
    ws.cell(13, 4).alignment = LEFTW
    for row, name, src, note in [
        (14, "加：银行已收、企业未收", "银行流水对账未匹配行", "银行已入账、企业未入账（利息、代收、退款）"),
        (15, "减：银行已付、企业未付", "银行流水对账未匹配行", "银行已扣、企业未入账（手续费、代扣、自动扣款）"),
    ]:
        ws.cell(row, 1, name).font = F_ITEM
        ws.cell(row, 1).alignment = LEFT
        c = _input(ws, row, 2, NUM)
        ws.cell(row, 3, src).font = F_NOTE
        ws.cell(row, 3).alignment = CENTER
        ws.cell(row, 4, note).font = F_NOTE
        ws.cell(row, 4).alignment = LEFTW
    for row in (13, 14, 15):
        for cc in range(1, 5):
            ws.cell(row, cc).border = B_ALL
    ws.cell(16, 1, "调节后企业余额").font = F_SUM
    ws.cell(16, 1).alignment = LEFT
    ws.cell(16, 2, "=B13+B14-B15").number_format = NUM
    ws.cell(16, 3, "计算").font = F_NOTE
    ws.cell(16, 4, "＝账面余额＋银行已收企业未收－银行已付企业未付").font = F_NOTE
    ws.cell(16, 4).alignment = LEFTW
    for cc in range(1, 5):
        cell = ws.cell(16, cc)
        cell.border, cell.fill, cell.font = B_ALL, FILL_SUM, F_SUM

    _sec(ws, 18, "三、调节结果", 4)
    ws.cell(19, 1, "差额（银行侧 − 企业侧）").font = F_SUM
    ws.cell(19, 1).alignment = LEFT
    ws.cell(19, 2, "=B9-B16").number_format = NUM
    ws.cell(19, 2).font = F_SUM
    ws.cell(19, 2).alignment = RIGHT
    ws.cell(20, 1, "调节结论").font = F_SUM
    ws.cell(20, 1).alignment = LEFT
    ws.cell(20, 2, '=IF($B$6="","○ 待填对账单余额",IF(ABS(B19)<0.005,"✔ 调节后两侧相等","✘ 差 "&TEXT(B19,"#,##0.00")))')
    ws.cell(20, 2).font = F_SUM
    ws.cell(20, 2).alignment = CENTER
    for row in (19, 20):
        for cc in range(1, 5):
            cell = ws.cell(row, cc)
            cell.border, cell.fill = B_ALL, FILL_SUM
    ws.merge_cells("C19:D19")
    ws.cell(19, 3, "两侧相等才说明账面与银行对得上；不等先查四类未达账项是否漏填").font = F_NOTE
    ws.cell(19, 3).alignment = LEFTW
    ws.merge_cells("C20:D20")
    ws.cell(20, 3, "未达账项来源：在「银行流水对账」H 列筛「✘」，按方向判断属哪一类").font = F_NOTE
    ws.cell(20, 3).alignment = LEFTW

    ws.merge_cells("A22:D22")
    c = ws["A22"]
    c.value = ("用法：①先把当月凭证全部录完、银行流水对账跑一遍；②填 B6 对账单余额与四类未达账项；"
               "③B9 与 B16 相等即可归档，作为月末结账清单的附件底稿。本表只做调节，不产生凭证；"
               "若连续数月无法平衡，优先查漏记凭证与跨月错记。")
    c.font, c.alignment, = F_WARN, LEFTW
    ws.row_dimensions[22].height = 34
    ws.freeze_panes = "A5"

    return created


# ======================================================================
# T16 期末结转助手
# ======================================================================
CG_FIRST, CG_LAST = 14, 20          # 7 个结转步骤
CG_CHK_FIRST, CG_CHK_LAST = 24, 29  # 结转结果校验区


def build_v8b_tables(wb, ctx):
    """T16 期末结转助手：只出金额建议与顺序校验，不生成结转凭证。

    为什么不生成：本账套「利润表」按损益类科目【本期净发生】取数，
    若在账内做结转损益凭证（收入/费用对冲进 4103），净发生会被对冲成 0，
    利润表随即变空。所以结转损益这一步只做体检，实际跨年结转走
    「年度衔接表」把上年损益净发生转成 4104 期初。
    """
    TBF, TBL = ctx["TB_FIRST"], ctx["TB_LAST"]
    TB_A = f"科目余额表!$A${TBF}:$A${TBL}"
    TB_D = f"科目余额表!$D${TBF}:$D${TBL}"
    TB_E = f"科目余额表!$E${TBF}:$E${TBL}"
    TB_F = f"科目余额表!$F${TBF}:$F${TBL}"
    TB_I = f"科目余额表!$I${TBF}:$I${TBL}"
    TB_J = f"科目余额表!$J${TBF}:$J${TBL}"
    TB_K = f"科目余额表!$K${TBF}:$K${TBL}"

    ws = wb.create_sheet("期末结转助手")
    _setup(ws, [6, 34, 16, 16, 14, 20, 24, 26, 54])
    _title(ws, "期末结转助手（T16）· 计提体检 + 顺序校验，不生成结转凭证", 9,
           "★ 顺序：① 结转成本 → ② 计提折旧 → ③ 计提摊销 → ④ 计提附加税费 → ⑤ 计提所得税 → ⑥ 结转损益 → ⑦ 年末结转未分配利润。"
           "「应处理」是本表算的金额，「已处理」取账上实际发生，差额为 0 才算做完。黄格可改，绿格自动。")

    _sec(ws, 4, "一、结转参数（黄格可改）", 9)
    _hdr(ws, 5, ["参数", "", "取值", "说明"])
    ws.merge_cells("A5:B5")
    ws.merge_cells("D5:I5")
    par = [
        ("结转期间", "=使用流程!$C$10", "取「使用流程」C10，与科目余额表同口径"),
        ("结转日期", "=使用流程!$C$6", "取账套截止日；季度/年度结转时在「使用流程」改截止日"),
        ("企业所得税率", 0.25, "一般 25%；小型微利企业优惠属公告层，请自行确认后改此格"),
        ("无形资产月摊销额", 0, "无无形资产就留 0；有则按摊余价值÷剩余月数手工填"),
        ("是否做年末结转", "否", "年末（12 月）结账时改「是」，⑥⑦ 两步才参与校验"),
    ]
    for i, (label, val, note) in enumerate(par):
        r = 6 + i
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        c = ws.cell(r, 1, label); c.font, c.alignment = F_ITEM, LEFT
        cell = ws.cell(r, 3, val)
        if isinstance(val, (int, float)):
            cell.number_format = "0.00%" if label.endswith("率") else NUM
            _input(ws, r, 3, cell.number_format)
        else:
            cell.alignment = CENTER
            if label == "是否做年末结转":
                _input(ws, r, 3)
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        c = ws.cell(r, 4, note); c.font, c.alignment = F_NOTE, LEFTW
        for cc in range(1, 10):
            ws.cell(r, cc).border = B_ALL
        ws.row_dimensions[r].height = 22
    _dv(ws, "C10", ["是", "否"])

    _sec(ws, 12, "二、结转步骤与金额建议（应处理 vs 账上已处理）", 9)
    _hdr(ws, 13, ["序", "结转步骤", "应处理金额", "已处理金额", "差额", "状态", "建议借方", "建议贷方", "说明"])

    steps = [
        ("①", "结转销售成本（存货 → 营业成本）",
         "=IF(存货台账!$J$105=0,0,存货台账!$J$105)",
         f'=SUMPRODUCT(({TB_F}="营业成本")*{TB_I})',
         "5401 主营业务成本", "1405 库存商品 / 1403 原材料",
         "金额取「存货台账」出库成本合计；账上已按台账金额入账则差额为 0", True),
        ("②", "计提固定资产折旧",
         '=SUMIFS(固定资产卡片!$H$5:$H$54,固定资产卡片!$N$5:$N$54,"在用")',
         f'=SUMIFS({TB_I},{TB_A},"6603")',
         "6603 管理费用-折旧", "1602 累计折旧",
         "月折旧额由「固定资产卡片」直线法算出；已提满的资产不再计提", True),
        ("③", "计提无形资产摊销",
         "=$C$9",
         f'=SUMIFS({TB_I},{TB_A},"6604")',
         "6604 管理费用-摊销", "1702 累计摊销",
         "摊销年限与方法在「科目表」备注里说明；本表按你填的月摊销额比对", True),
        ("④", "计提附加税费（城建税 + 教育费附加）",
         "=增值税测算!$C$45",
         f'=SUMIFS({TB_J},{TB_A},"2221.11")',
         "6403 税金及附加-城建税", "2221.11 应交税费-应交城建税",
         "金额取「增值税测算」附加税费合计；费率在增值税测算 B7:B9 改", True),
        ("⑤", "计提企业所得税",
         "=MAX(0,利润表!$C$23)*$C$8",
         f'=SUMIFS({TB_I},{TB_A},"6801")',
         "6801 所得税费用", "2221.21 应交税费-应交所得税",
         "按利润总额×税率粗算，不做纳税调整；有税会差异时以申报表为准", True),
        ("⑥", "结转损益（收入 / 费用 → 本年利润）",
         "=报表取数!$E$61",
         "—",
         "4103 本年利润", "全部损益类科目",
         "★ 本表不生成此凭证：利润表按损益净发生取数，账内做结转会把利润表对冲成 0。实际结转走「年度衔接表」", False),
        ("⑦", "年末结转本年利润 → 未分配利润",
         f'=IF($C$10="是",SUMIFS({TB_K},{TB_A},"4103"),0)',
         f'=SUMIFS({TB_J},{TB_A},"4104")',
         "4103 本年利润", "4104 利润分配-未分配利润",
         "仅 12 月结账时做；金额取 4103 期末余额，转入 4104 后 4103 应归零", False),
    ]
    for i, (no, name, cval, dval, gtxt, htxt, note, auto) in enumerate(steps):
        r = CG_FIRST + i
        c = ws.cell(r, 1, no); c.font, c.alignment = F_ITEM, CENTER
        c = ws.cell(r, 2, name); c.font, c.alignment = F_ITEM, LEFTW
        c = ws.cell(r, 3, cval); c.font, c.number_format = F_ITEM, NUM
        c.alignment = RIGHT
        if auto:
            c = ws.cell(r, 4, dval); c.font, c.number_format = F_ITEM, NUM
            c.alignment = RIGHT
            c = ws.cell(r, 5, f"=$C{r}-$D{r}"); c.number_format = NUM
            c.font, c.alignment = F_ITEM, RIGHT
            ws.cell(r, 6, f'=IF(AND(ROUND($C{r},2)=0,ROUND($D{r},2)=0),"○ 本期无此项",'
                          f'IF(ABS($E{r})<0.005,"✔ 已处理",IF(ROUND($D{r},2)=0,"○ 待处理",'
                          f'"✘ 差 "&TEXT($E{r},"#,##0.00"))))')
        else:
            c = ws.cell(r, 4, dval); c.alignment = CENTER
            c = ws.cell(r, 5, "—"); c.alignment = CENTER
            ws.cell(r, 6, '=IF($C$10="否","○ 年末结转时处理","○ 见「年度衔接表」")')
        ws.cell(r, 6).font = F_ITEM
        ws.cell(r, 6).alignment = LEFTW
        ws.cell(r, 7, gtxt).font = F_ITEM
        ws.cell(r, 8, htxt).font = F_ITEM
        c = ws.cell(r, 9, note); c.font, c.alignment = F_NOTE, LEFTW
        for cc in range(1, 10):
            ws.cell(r, cc).border = B_ALL
            if cc in (3, 5):
                ws.cell(r, cc).fill = FILL_CALC
            if cc == 4 and auto:
                ws.cell(r, cc).fill = FILL_CALC
        ws.row_dimensions[r].height = 34
    _box(ws, CG_FIRST, CG_LAST, 1, 9)

    _sec(ws, 22, "三、结转结果校验", 9)
    _hdr(ws, 23, ["校验项目", "", "金额 / 结论", "说明"])
    ws.merge_cells("A23:B23")
    ws.merge_cells("D23:I23")
    checks = [
        ("本期净利润（利润表）", "=利润表!$C$25", "利润表 C25：收入−成本−费用−所得税"),
        ("损益类净发生合计（取数表）", "=报表取数!$E$61", "全部损益类科目本期净发生之和，两个口径必须相等"),
        ("差额", "=$C$24-$C$25", "不为 0 说明利润表与科目余额表口径不一致，先查凭证"),
        ("损益类科目期末余额（贷−借）",
         f'=SUMPRODUCT(({TB_E}="利润表")*({TB_D}="贷")*{TB_K})-SUMPRODUCT(({TB_E}="利润表")*({TB_D}="借")*{TB_K})',
         "★ 不做结转时应等于本期净利润；若手工做过结转、损益已被对冲，这里会变成 0——这正是本表不生成结转的原因"),
        ("4103 本年利润余额", f'=SUMIFS({TB_K},{TB_A},"4103")',
         "年末把 4103 转入 4104 后应为 0；不为 0 说明年度结转未做完"),
        ("顺序校验", '=IF(COUNTIF($F$14:$F$18,"✘*")>0,"✘ 有计提差额未处理","✔ 计提步骤无金额冲突")',
         "先处理 ①–⑤ 的 ✘ 差额，再去做 ⑥⑦；顺序错了后面全部白做"),
    ]
    for i, (label, val, note) in enumerate(checks):
        r = CG_CHK_FIRST + i
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        c = ws.cell(r, 1, label); c.font, c.alignment = F_ITEM, LEFT
        c = ws.cell(r, 3, val); c.font = F_ITEM
        if isinstance(val, str) and val.startswith("=") and "COUNTIF" not in val:
            c.number_format = NUM
            c.alignment = RIGHT
        else:
            c.alignment = LEFTW
        ws.merge_cells(start_row=r, start_column=4, end_row=r, end_column=9)
        c = ws.cell(r, 4, note); c.font, c.alignment = F_NOTE, LEFTW
        for cc in range(1, 10):
            ws.cell(r, cc).border = B_ALL
        ws.row_dimensions[r].height = 24
    _box(ws, CG_CHK_FIRST, CG_CHK_LAST, 1, 9)

    _sec(ws, 31, "四、为什么这里不生成结转凭证（重要，别跳过）", 9)
    notes = [
        "本账套「利润表」的口径是：每个项目＝该类损益科目的【本期净发生】。这是硬设定，好处是不做期末结转也能直接出表。",
        "代价是：如果你在「凭证分录」里做「结转损益」凭证（借收入、贷费用、差额进 4103 本年利润），损益科目的净发生会被自己对冲成 0，"
        "利润表当场变空，资产负债表未分配利润也跟着错。所以本表只出体检结果，不生成这两类凭证。",
        "跨年怎么办：用「年度衔接表」。它把上年损益净发生转成 4104 未分配利润的期初，新一年账套里 4103 从 0 开始——既保住利润表口径，也完成结转。",
        "记住顺序：①成本 → ②折旧 → ③摊销 → ④附加 → ⑤所得税，五步全做完、差额都为 0，才去动年末衔接。步子颠倒，后面全部要重做。",
    ]
    for i, t in enumerate(notes):
        r = 32 + i
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=9)
        c = ws.cell(r, 1, "· " + t)
        c.font, c.alignment = F_NOTE, LEFTW
        ws.row_dimensions[r].height = 32
    return ws


# ======================================================================
# T15 十三周滚动资金预测
# ======================================================================
FP_FIRST, FP_LAST = 30, 42          # 13 周
FP_TOT = 43


def build_v8c_tables(wb, ctx):
    """T15 十三周滚动资金预测：把应收/应付/工资/税费/费用摊到周，滚出现金缺口。

    只算不写凭证；「其他流出」列留黄格给手工补大额事项（设备款、还款本金）。
    """
    TBF, TBL = ctx["TB_FIRST"], ctx["TB_LAST"]
    TB_A = f"科目余额表!$A${TBF}:$A${TBL}"
    TB_K = f"科目余额表!$K${TBF}:$K${TBL}"

    ws = wb.create_sheet("资金预测13周")
    _setup(ws, [6, 12, 12, 15, 13, 14, 14, 13, 13, 14, 14, 14, 14, 15, 14, 18])
    _title(ws, "十三周滚动资金预测（T15）· 钱够不够花，提前八周知道", 16,
           "★ 数据全部自动取：应收未核销按账龄摊回款、应付未核销按期摊付款、工资按月均摊到周、税费按「纳税申报日历」的申报期限所在周、"
           "期间费用按「预算执行」月预算摊到周。「其他流出」是黄格，填设备款、还款本金这类一次性支出。")

    _sec(ws, 3, "一、预测参数（黄格可改）", 16)
    _hdr(ws, 4, ["参数", "", "", "取值", "说明"])
    ws.merge_cells("A4:C4")
    ws.merge_cells("E4:P4")
    par = [
        ("预测起始周（周一）", "=使用流程!$C$5-WEEKDAY(使用流程!$C$5,3)", "自动取本期起始日所在周的周一；改「使用流程」C5 即整体平移"),
        ("期初可用现金", f'=SUMPRODUCT(((LEFT({TB_A},4)="1001")+(LEFT({TB_A},4)="1002"))*{TB_K})-使用流程!$C$8',
         "＝库存现金＋银行存款－受限资金（使用流程 C8）；自动取，不用填"),
        ("月工资总额（含个人社保公积金）", 0, "填最近一个月的实发工资合计（可参考「工资台账」P 列合计）；填 0 则不预测工资"),
        ("最低现金安全线", 0, "低于这条线就标 ✘；一般填 1–2 个月固定支出，或填贷款合同要求的最低存款额"),
        ("90 天内应收回款率", 0.9, "账龄 90 天内的应收，预计能收回的比例；保守可以填 0.7"),
        ("90 天以上应收回款率", 0.5, "账龄超 90 天的应收，按经验打折；催不回来的就填 0，别自我安慰"),
    ]
    for i, (label, val, note) in enumerate(par):
        r = 5 + i
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        c = ws.cell(r, 1, label); c.font, c.alignment = F_ITEM, LEFT
        cell = ws.cell(r, 4, val)
        if isinstance(val, float):
            cell.number_format, cell.alignment = "0.00%", CENTER
            _input(ws, r, 4, "0.00%")
        elif isinstance(val, int):
            cell.number_format, cell.alignment = NUM, RIGHT
            _input(ws, r, 4, NUM)
        elif label.startswith("预测起始周"):
            cell.number_format, cell.alignment = "yyyy-mm-dd", CENTER
        else:
            cell.number_format, cell.alignment = NUM, RIGHT
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=16)
        c = ws.cell(r, 5, note); c.font, c.alignment = F_NOTE, LEFTW
        for cc in range(1, 17):
            ws.cell(r, cc).border = B_ALL
        ws.row_dimensions[r].height = 22

    _sec(ws, 12, "二、数据来源小计（自动，勿改）", 16)
    _hdr(ws, 13, ["项目", "", "", "金额", "说明"])
    ws.merge_cells("A13:C13")
    ws.merge_cells("E13:P13")
    src = [
        ("应收未核销 0-30 天", '=SUMIFS(应收台账!$F$5:$F$204,应收台账!$H$5:$H$204,"0-30 天")', "取「应收台账」未核销余额，按账龄分档"),
        ("应收未核销 31-60 天", '=SUMIFS(应收台账!$F$5:$F$204,应收台账!$H$5:$H$204,"31-60 天")', ""),
        ("应收未核销 61-90 天", '=SUMIFS(应收台账!$F$5:$F$204,应收台账!$H$5:$H$204,"61-90 天")', ""),
        ("应收未核销 90 天以上", '=SUMIFS(应收台账!$F$5:$F$204,应收台账!$H$5:$H$204,"90 天以上")', "催不回来的部分，回款率请按实际调低"),
        ("应收未核销合计", "=SUM($D$14:$D$17)", "应与「应收台账」未核销合计、科目余额表 1122 净额对得上"),
        ("应付未核销 0-30 天", '=SUMIFS(应付台账!$F$5:$F$204,应付台账!$H$5:$H$204,"0-30 天")', "取「应付台账」未核销余额，按账龄分档"),
        ("应付未核销 31-60 天", '=SUMIFS(应付台账!$F$5:$F$204,应付台账!$H$5:$H$204,"31-60 天")', ""),
        ("应付未核销 61-90 天", '=SUMIFS(应付台账!$F$5:$F$204,应付台账!$H$5:$H$204,"61-90 天")', ""),
        ("应付未核销 90 天以上", '=SUMIFS(应付台账!$F$5:$F$204,应付台账!$H$5:$H$204,"90 天以上")', "已逾期，压到前两周付，别拖成诉讼"),
        ("应付未核销合计", "=SUM($D$19:$D$22)", "应与「应付台账」未核销合计、科目余额表 2202 对得上"),
        ("月工资总额", "=$D$7", "从参数区带过来；周工资＝月工资÷4.33"),
        ("月税费合计（期末未交）", "=SUM(税费台账!$F$5:$F$10)", "取「税费台账」期末未交；按申报期限所在周一次性支付"),
        ("月期间费用预算", "=IF(SUM(预算执行!$C$5:$N$11)=0,0,SUM(预算执行!$C$5:$N$11)/12)", "取「预算执行」12 个月预算合计÷12；没填预算则为 0"),
    ]
    for i, (label, val, note) in enumerate(src):
        r = 14 + i
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
        c = ws.cell(r, 1, label); c.font, c.alignment = F_ITEM, LEFT
        c = ws.cell(r, 4, val); c.font, c.number_format, c.alignment = F_ITEM, NUM, RIGHT
        ws.merge_cells(start_row=r, start_column=5, end_row=r, end_column=16)
        c = ws.cell(r, 5, note); c.font, c.alignment = F_NOTE, LEFTW
        for cc in range(1, 17):
            ws.cell(r, cc).border = B_ALL
            if cc == 4:
                ws.cell(r, cc).fill = FILL_CALC
        ws.row_dimensions[r].height = 20

    _sec(ws, 28, "三、13 周滚动预测（每周一行，看 N 列现金余额）", 16)
    _hdr(ws, 29, ["周次", "周起始", "周结束", "销售回款", "其他流入", "流入合计",
                  "采购付款", "工资", "税费", "期间费用", "其他流出", "流出合计",
                  "净流量", "期末现金", "安全线差额", "状态"])
    for i in range(13):
        r = FP_FIRST + i
        s = i + 1
        c = ws.cell(r, 1, f"W{s}"); c.font, c.alignment = F_ITEM, CENTER
        c = ws.cell(r, 2, f"=$D$5+{i * 7}"); c.number_format, c.font, c.alignment = "yyyy-mm-dd", F_ITEM, CENTER
        c = ws.cell(r, 3, f"=$B{r}+6"); c.number_format, c.font, c.alignment = "yyyy-mm-dd", F_ITEM, CENTER
        # 销售回款：0-30 → W1-W2，31-60 → W3-W4，61-90 → W5-W6，90+ → W7-W13 均摊
        c = ws.cell(r, 4, f'=$D$14*$D$9/2*(--OR({s}=1,{s}=2))'
                          f'+$D$15*$D$9/2*(--OR({s}=3,{s}=4))'
                          f'+$D$16*$D$9/2*(--OR({s}=5,{s}=6))'
                          f'+$D$17*$D$10/7*(--({s}>=7))')
        c.number_format, c.font, c.alignment = NUM, F_ITEM, RIGHT
        c = ws.cell(r, 5, None); _input(ws, r, 5, NUM)
        c = ws.cell(r, 6, f"=$D{r}+$E{r}"); c.number_format, c.font, c.alignment = NUM, F_ITEM, RIGHT
        # 采购付款：0-30 与 90+ 压前两周，31-60 → W3，61-90 → W4
        c = ws.cell(r, 7, f'=($D$19+$D$22)/2*(--OR({s}=1,{s}=2))'
                          f'+$D$20*(--({s}=3))+$D$21*(--({s}=4))')
        c.number_format, c.font, c.alignment = NUM, F_ITEM, RIGHT
        c = ws.cell(r, 8, "=ROUND($D$24/4.33,2)"); c.number_format, c.font, c.alignment = NUM, F_ITEM, RIGHT
        c = ws.cell(r, 9, f'=IF(COUNTIFS(纳税申报日历!$C$5:$C$15,">="&$B{r},纳税申报日历!$C$5:$C$15,"<="&$C{r})>0,$D$25,0)')
        c.number_format, c.font, c.alignment = NUM, F_ITEM, RIGHT
        c = ws.cell(r, 10, "=ROUND($D$26/4.33,2)"); c.number_format, c.font, c.alignment = NUM, F_ITEM, RIGHT
        c = ws.cell(r, 11, None); _input(ws, r, 11, NUM)
        c = ws.cell(r, 12, f"=SUM($G{r}:$K{r})"); c.number_format, c.font, c.alignment = NUM, F_ITEM, RIGHT
        c = ws.cell(r, 13, f"=$F{r}-$L{r}"); c.number_format, c.font, c.alignment = NUM, F_ITEM, RIGHT
        prev = "$D$6" if i == 0 else f"$N{r-1}"
        c = ws.cell(r, 14, f"={prev}+$M{r}"); c.number_format, c.font, c.alignment = NUM, F_ITEM, RIGHT
        c = ws.cell(r, 15, f"=$N{r}-$D$8"); c.number_format, c.font, c.alignment = NUM, F_ITEM, RIGHT
        c = ws.cell(r, 16, f'=IF($D$6=0,"○ 先填货币资金",IF($O{r}<0,"✘ 缺口 "&TEXT(-$O{r},"#,##0.00"),"✔ 安全"))')
        c.font, c.alignment = F_ITEM, LEFTW
        for cc in range(1, 17):
            ws.cell(r, cc).border = B_ALL
            if cc in (6, 12, 13, 14, 15):
                ws.cell(r, cc).fill = FILL_CALC
        ws.row_dimensions[r].height = 21
    _box(ws, FP_FIRST, FP_LAST, 1, 16)

    # 合计行
    r = FP_TOT
    c = ws.cell(r, 1, "合计"); c.font, c.alignment = F_SUM, CENTER
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    for col in (4, 5, 6, 7, 8, 9, 10, 11, 12, 13):
        L = get_column_letter(col)
        c = ws.cell(r, col, f"=SUM({L}{FP_FIRST}:{L}{FP_LAST})")
        c.number_format, c.font, c.alignment = NUM, F_SUM, RIGHT
    c = ws.cell(r, 14, f"=$N${FP_LAST}"); c.number_format, c.font, c.alignment = NUM, F_SUM, RIGHT
    c = ws.cell(r, 15, f"=$N${FP_LAST}-$D$8"); c.number_format, c.font, c.alignment = NUM, F_SUM, RIGHT
    c = ws.cell(r, 16, f'=IF(COUNTIF($P${FP_FIRST}:$P${FP_LAST},"✘*")>0,'
                       f'"✘ "&COUNTIF($P${FP_FIRST}:$P${FP_LAST},"✘*")&" 周缺口","✔ 13 周内不缺钱")')
    c.font, c.alignment = F_SUM, LEFTW
    for cc in range(1, 17):
        ws.cell(r, cc).border = B_SUM
        ws.cell(r, cc).fill = FILL_SUM

    _sec(ws, 45, "四、怎么读这张表（三句话）", 16)
    tips = [
        "先看 P 列有没有「✘ 缺口」。第一个 ✘ 出现的周，就是你需要提前安排钱（催回款、延期付款、还是去借）的那一周——不是等到那一周才去找。",
        "再看 M 列净流量：连续几周为负，说明经营本身在失血，不是时点问题。这时候调「90 天内应收回款率」没用，得看毛利和费用。",
        "O 列是安全线差额。安全线不是 0，是你自己定的「低于这个数就睡不着」的金额；把大额一次性支出（设备款、还款本金）填在 K 列，别让它突然出现。",
    ]
    for i, t in enumerate(tips):
        r = 46 + i
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=16)
        c = ws.cell(r, 1, "· " + t); c.font, c.alignment = F_NOTE, LEFTW
        ws.row_dimensions[r].height = 30
    return ws
