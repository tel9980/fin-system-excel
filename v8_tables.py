# -*- coding: utf-8 -*-
"""
v8 一人财务高效工作 · 新增业务表模块（T12 存货 / T13 增值税 / T14 余额调节）
由 build_fin_system.py 在 build_v7_tables 之后、apply_view_helpers 之前调用。
只建表、写公式，不改主脚本既有逻辑，也不写凭证。
"""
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
