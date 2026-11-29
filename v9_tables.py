# -*- coding: utf-8 -*-
"""
v9 一人财务高效工作 · 收尾四张（T17 凭证规则 / T18 披露底稿 / T19 发票检查 / T20 项目辅助）
由 build_fin_system.py 在 build_v8c_tables 之后、apply_view_helpers 之前调用。
只建表、写公式，不写凭证。
"""
from openpyxl.utils import get_column_letter
from v7_tables import (
    F_TITLE, F_SEC, F_HDR, F_ITEM, F_SUM, F_NOTE, F_WARN,
    FILL_HDR, FILL_SEC, FILL_INPUT, FILL_SUM, FILL_CALC,
    B_ALL, B_SUM, NUM, CENTER, LEFT, RIGHT, LEFTW,
    _setup, _box, _title, _hdr, _input, _dv,
)
from v8_tables import _sec

# ---- 凭证规则生成器 ----
RULE_FIRST, RULE_LAST = 5, 24
GEN_FIRST, GEN_LAST = 28, 127

# ---- 应收账龄披露 ----
AGE_FIRST, AGE_TOT = 5, 9

# ---- 损失准备变动 ----
LLP_OPEN, LLP_ADD, LLP_LESS, LLP_END, LLP_TB, LLP_DIFF = 5, 6, 7, 8, 9, 10

# ---- 固定资产变动 ----
FA_OPEN, FA_ADD, FA_LESS, FA_END = 5, 6, 7, 8

# ---- 发票检查 ----
INV_OUT, INV_IN, INV_CERT, INV_UNCERT, INV_DUP = 5, 6, 7, 8, 9

# ---- 项目辅助核算 ----
PRJ_FIRST, PRJ_LAST = 5, 19
ALC_FIRST, ALC_LAST = 23, 122
ALC_SUM, ALC_REF, ALC_GAP, ALC_CHK = 126, 127, 128, 129


def _kv(ws, r, label, val, note, ncol=8, fmt=NUM, bd=True):
    """两列式：label(A) / val(B) / note(C..)。"""
    c = ws.cell(r, 1, label); c.font, c.alignment = F_ITEM, LEFT
    c = ws.cell(r, 2, val); c.font, c.number_format, c.alignment = F_ITEM, fmt, RIGHT
    ws.merge_cells(start_row=r, start_column=3, end_row=r, end_column=ncol)
    c = ws.cell(r, 3, note); c.font, c.alignment = F_NOTE, LEFTW
    if bd:
        for cc in range(1, ncol + 1):
            ws.cell(r, cc).border = B_ALL
    ws.row_dimensions[r].height = 20


def build_v9_rules(wb, ctx):
    """T17 银行流水 → 凭证草稿规则表。只出草稿，不写凭证。"""
    TBF, TBL = ctx["TB_FIRST"], ctx["TB_LAST"]
    ws = wb.create_sheet("凭证规则生成器")
    _setup(ws, [10, 26, 14, 14, 10, 20, 44, 16])
    _title(ws, "凭证规则生成器（T17）· 流水摘要命中规则 → 出凭证草稿，你只确认", 8,
           "★ 规则按「流水摘要含关键词」匹配，同一行命中多条时取规则号大的（把更具体的规则排后）。"
           "本表只出借贷科目与金额建议，不写「凭证分录」——凭证仍是你确认后手工录或按草稿抄。")

    _sec(ws, 3, "一、规则表（黄格可改）", 8)
    _hdr(ws, 4, ["规则号", "匹配关键词", "借方科目", "贷方科目", "税种", "现金流项目", "说明", ""])
    ws.merge_cells("G4:H4")
    rules = [
        (1, "收到客户", "1002", "1122", "", "销售商品、提供劳务收到的现金", "客户回款：借银行 / 贷应收"),
        (2, "支付供应商", "2202", "1002", "", "购买商品、接受劳务支付的现金", "付货款：借应付 / 贷银行"),
        (3, "手续费", "6603", "1002", "", "支付其他与经营活动有关的现金", "银行手续费"),
        (4, "工资", "2211", "1002", "", "支付给职工以及为职工支付的现金", "发工资（含代扣代缴部分另做）"),
        (5, "社保", "2211", "1002", "", "支付给职工以及为职工支付的现金", "缴社保公积金"),
        (6, "税", "2221", "1002", "", "支付的各项税费", "缴税：借应交税费 / 贷银行"),
        (7, "利息", "6603", "1002", "", "分配股利、利润或偿付利息支付的现金", "付贷款利息"),
        (8, "房租", "5602", "1002", "", "支付其他与经营活动有关的现金", "房租、物业"),
    ]
    for i in range(RULE_LAST - RULE_FIRST + 1):
        r = RULE_FIRST + i
        if i < len(rules):
            no, kw, db, cr, tax, cf, note = rules[i]
            ws.cell(r, 1, no).alignment = CENTER
            ws.cell(r, 2, kw)
            ws.cell(r, 3, db).alignment = CENTER
            ws.cell(r, 4, cr).alignment = CENTER
            ws.cell(r, 5, tax).alignment = CENTER
            ws.cell(r, 6, cf)
            ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
            ws.cell(r, 7, note)
            for cc in (1, 2, 3, 4, 5, 6, 7):
                _input(ws, r, cc)
        else:
            ws.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
        for cc in range(1, 9):
            c = ws.cell(r, cc)
            c.font = F_ITEM
            c.border = B_ALL
            if cc in (3, 4, 5):
                c.alignment = CENTER
        ws.row_dimensions[r].height = 20
    _box(ws, RULE_FIRST, RULE_LAST, 1, 8)

    _sec(ws, 26, "二、生成结果（自动读「银行流水对账」，前 100 行）", 8)
    _hdr(ws, 27, ["流水序号", "交易日期", "摘要", "命中规则", "借方科目", "贷方科目", "金额", "校验"])
    for i in range(GEN_LAST - GEN_FIRST + 1):
        r = GEN_FIRST + i
        src = 5 + i
        c = ws.cell(r, 1, f'=IF(银行流水对账!$B{src}="","",银行流水对账!$A{src})')
        c.font, c.alignment = F_ITEM, CENTER
        c = ws.cell(r, 2, f'=IF(银行流水对账!$B{src}="","",银行流水对账!$B{src})')
        c.font, c.number_format, c.alignment = F_ITEM, "yyyy-mm-dd", CENTER
        c = ws.cell(r, 3, f'=IF(银行流水对账!$B{src}="","",银行流水对账!$C{src})')
        c.font, c.alignment = F_ITEM, LEFTW
        c = ws.cell(r, 4, f'=IF($B{r}="","",SUMPRODUCT(MAX((ISNUMBER(SEARCH($B${RULE_FIRST}:$B${RULE_LAST},$C{r})))'
                          f'*($B${RULE_FIRST}:$B${RULE_LAST}<>"")*$A${RULE_FIRST}:$A${RULE_LAST})))')
        c.font, c.alignment = F_ITEM, CENTER
        c = ws.cell(r, 5, f'=IF(OR($B{r}="",N($D{r})=0),"",IFERROR(INDEX($C${RULE_FIRST}:$C${RULE_LAST},'
                          f'MATCH($D{r},$A${RULE_FIRST}:$A${RULE_LAST},0)),""))')
        c.font, c.alignment = F_ITEM, CENTER
        c = ws.cell(r, 6, f'=IF($E{r}="","",IFERROR(INDEX($D${RULE_FIRST}:$D${RULE_LAST},'
                          f'MATCH($D{r},$A${RULE_FIRST}:$A${RULE_LAST},0)),""))')
        c.font, c.alignment = F_ITEM, CENTER
        c = ws.cell(r, 7, f'=IF($B{r}="","",银行流水对账!$D{src}+银行流水对账!$E{src})')
        c.font, c.number_format, c.alignment = F_ITEM, NUM, RIGHT
        c = ws.cell(r, 8, f'=IF($B{r}="","",IF(N($D{r})=0,"⚠ 未命中规则",'
                          f'IF(AND($E{r}<>"",$F{r}<>""),"✔ 可生成草稿","✘ 规则缺借贷科目")))')
        c.font, c.alignment = F_ITEM, LEFTW
        for cc in range(1, 9):
            ws.cell(r, cc).border = B_ALL
            if cc in (4, 5, 6, 7):
                ws.cell(r, cc).fill = FILL_CALC
        ws.row_dimensions[r].height = 19
    _box(ws, GEN_FIRST, GEN_LAST, 1, 8)

    _sec(ws, 129, "三、怎么用（三步）", 8)
    tips = [
        "先在规则表加关键词：摘要里出现「收到客户」「手续费」这类固定词，就能命中；同一个词别写在两条规则里。",
        "回来看「生成结果」：命中规则的流水会带出借贷科目和建议金额；「⚠ 未命中规则」的行，去规则表补一条词就行。",
        "确认后手工录进「凭证分录」——本表不写凭证，也不替你判断摘要写得对不对。规则命中的只是科目建议，业务实质还得你认。",
    ]
    for i, t in enumerate(tips):
        r = 130 + i
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=8)
        c = ws.cell(r, 1, "· " + t); c.font, c.alignment = F_NOTE, LEFTW
        ws.row_dimensions[r].height = 30
    return ws


def build_v9_disclosure(wb, ctx):
    """T18 披露底稿三表：应收账龄、损失准备变动、固定资产变动。"""
    TBF, TBL = ctx["TB_FIRST"], ctx["TB_LAST"]
    TB_A = f"科目余额表!$A${TBF}:$A${TBL}"
    TB_H = f"科目余额表!$H${TBF}:$H${TBL}"
    TB_I = f"科目余额表!$I${TBF}:$I${TBL}"
    TB_J = f"科目余额表!$J${TBF}:$J${TBL}"
    TB_K = f"科目余额表!$K${TBF}:$K${TBL}"

    # ---- 1 应收账龄披露 ----
    ws = wb.create_sheet("应收账龄披露")
    _setup(ws, [18, 18, 18, 18, 14, 46])
    _title(ws, "应收账龄披露底稿（T18）· 账龄组合 + 单项评估", 6,
           "★ 直接取「坏账准备计算」的余额与准备，不用重算。这张表是年报附注「应收账款账龄」和「坏账准备」两段的底稿。")
    _sec(ws, 3, "一、按账龄披露（账面余额 / 损失准备 / 账面价值）", 6)
    _hdr(ws, 4, ["账龄档", "账面余额", "损失准备", "账面价值", "占比", "口径说明"])
    for i in range(4):
        r = AGE_FIRST + i
        c = ws.cell(r, 1, f"=坏账准备计算!$A{5+i}"); c.font, c.alignment = F_ITEM, LEFT
        c = ws.cell(r, 2, f"=坏账准备计算!$B{5+i}"); c.number_format = NUM
        c = ws.cell(r, 3, f"=坏账准备计算!$D{5+i}"); c.number_format = NUM
        c = ws.cell(r, 4, f"=$B{r}-$C{r}"); c.number_format = NUM
        c = ws.cell(r, 5, f"=IF($B${AGE_TOT}=0,0,$B{r}/$B${AGE_TOT})"); c.number_format = "0.0%"
        c = ws.cell(r, 6, "组合计提（账龄组合）")
        for cc in range(1, 7):
            ws.cell(r, cc).font = F_ITEM
            ws.cell(r, cc).border = B_ALL
            if cc > 1:
                ws.cell(r, cc).alignment = RIGHT if cc in (2, 3, 4) else CENTER
        ws.row_dimensions[r].height = 20
    r = AGE_TOT
    c = ws.cell(r, 1, "合计"); c.font, c.alignment = F_SUM, LEFT
    for cc, L in ((2, "B"), (3, "C"), (4, "D")):
        c = ws.cell(r, cc, f"=SUM({L}{AGE_FIRST}:{L}{AGE_TOT-1})")
        c.number_format, c.font, c.alignment = NUM, F_SUM, RIGHT
    c = ws.cell(r, 5, f"=IF($B{r}=0,0,1)"); c.number_format, c.font, c.alignment = "0.0%", F_SUM, CENTER
    c = ws.cell(r, 6, "账龄组合合计"); c.font, c.alignment = F_SUM, LEFT
    for cc in range(1, 7):
        ws.cell(r, cc).border = B_SUM
        ws.cell(r, cc).fill = FILL_SUM
    _box(ws, AGE_FIRST, AGE_TOT, 1, 6)

    _kv(ws, 11, "单项评估：账面余额", "=坏账准备计算!$B$9", "客户信用风险显著不同、单独评估的部分（台账 M 列标「是」）", 6)
    _kv(ws, 12, "单项评估：损失准备", "=坏账准备计算!$D$9", "单项评估准备率见「坏账准备计算」C9", 6)
    _kv(ws, 13, "单项评估：账面价值", "=$B$11-$B$12", "", 6)
    _kv(ws, 15, "损失准备合计（两组取大）", "=坏账准备计算!$D$10",
        "与科目余额表 1231 期末余额核对；小企业准则下自动为 0", 6)

    ws.merge_cells("A17:F17")
    c = ws.cell(17, 1, "披露口径提示：按《企业会计准则第 37 号——金融工具列报》第八十四条，需披露损失准备期初、本期计提、本期转回、本期核销等变动信息——"
                       "见下一张「损失准备变动」。账龄组合的划分应体现共同信用风险特征；若某客户信用风险显著不同，应转入单项评估，不得继续留在原账龄组合。")
    c.font, c.alignment = F_NOTE, LEFTW
    ws.row_dimensions[17].height = 46

    # ---- 2 损失准备变动 ----
    ws = wb.create_sheet("损失准备变动")
    _setup(ws, [26, 18, 16, 16, 10, 46])
    _title(ws, "损失准备变动表（T18）· CAS 37 第八十四条披露项", 3,
           "★ 期初 + 本期计提 − 本期转回/核销 = 期末，且必须等于科目余额表 1231 期末余额。这是年审必看的一张表。")
    _sec(ws, 3, "一、损失准备变动", 3)
    _hdr(ws, 4, ["项目", "金额", "取数与口径"])
    _kv(ws, LLP_OPEN, "期初余额", f'=SUMIFS({TB_H},{TB_A},"1231")', "取科目余额表 1231 期初余额", 3)
    _kv(ws, LLP_ADD, "本期计提（增加）", f'=SUMIFS({TB_J},{TB_A},"1231")', "1231 贷方发生＝本期计提", 3)
    _kv(ws, LLP_LESS, "本期转回 / 核销（减少）", f'=SUMIFS({TB_I},{TB_A},"1231")', "1231 借方发生＝本期转回或实际核销", 3)
    _kv(ws, LLP_END, "期末余额（计算）", f"=$B${LLP_OPEN}+$B${LLP_ADD}-$B${LLP_LESS}", "＝期初＋计提−转回/核销", 3)
    _kv(ws, LLP_TB, "科目余额表 1231 期末余额", f'=SUMIFS({TB_K},{TB_A},"1231")', "与上一行核对", 3)
    _kv(ws, LLP_DIFF, "差额", f"=$B${LLP_END}-$B${LLP_TB}", "不为 0 说明 1231 有未归入计提/转回的发生", 3)
    _kv(ws, LLP_DIFF + 1, "核对结论", f'=IF(ABS($B${LLP_DIFF})<0.005,"✔ 变动表与科目余额一致","✘ 差 "&TEXT($B${LLP_DIFF},"#,##0.00"))',
        "勾稽检查第 45 项用同一口径自动判定", 3)

    ws.merge_cells("A13:C13")
    c = ws.cell(13, 1, "口径提示：本期计提＝信用减值损失确认的准备增加；本期转回＝已计提准备的冲回；本期核销＝确认无法收回并冲减准备。"
                       "小企业会计准则不要求预期信用损失模型，本表在 C11＝小企业会计准则时数值为 0，属正常。")
    c.font, c.alignment = F_NOTE, LEFTW
    ws.row_dimensions[13].height = 44

    # ---- 3 固定资产变动 ----
    ws = wb.create_sheet("固定资产变动")
    _setup(ws, [30, 18, 54])
    _title(ws, "固定资产变动表（T18）· 原值 / 累计折旧 / 净值", 3,
           "★ 期初原值 + 本期增加 − 本期减少 = 期末原值；累计折旧同理。数据取科目余额表 1601/1602，与「固定资产卡片」交叉核对。")
    _sec(ws, 3, "一、原值与累计折旧变动", 3)
    _hdr(ws, 4, ["项目", "金额", "取数与口径"])
    _kv(ws, FA_OPEN, "原值期初", f'=SUMIFS({TB_H},{TB_A},"1601")', "1601 期初余额（借方）", 3)
    _kv(ws, FA_ADD, "原值本期增加", f'=SUMIFS({TB_I},{TB_A},"1601")', "1601 借方发生＝购置/在建转入", 3)
    _kv(ws, FA_LESS, "原值本期减少", f'=SUMIFS({TB_J},{TB_A},"1601")', "1601 贷方发生＝处置/报废", 3)
    _kv(ws, FA_END, "原值期末（计算）", f"=$B${FA_OPEN}+$B${FA_ADD}-$B${FA_LESS}", "", 3)
    _kv(ws, 9, "累计折旧期初", f'=SUMIFS({TB_H},{TB_A},"1602")', "1602 期初余额（贷方）", 3)
    _kv(ws, 10, "本期计提折旧", f'=SUMIFS({TB_J},{TB_A},"1602")', "1602 贷方发生＝计提", 3)
    _kv(ws, 11, "处置转出折旧", f'=SUMIFS({TB_I},{TB_A},"1602")', "1602 借方发生＝处置转出", 3)
    _kv(ws, 12, "累计折旧期末（计算）", "=$B$9+$B$10-$B$11", "", 3)
    _kv(ws, 13, "净值期末", f"=$B${FA_END}-$B$12", "＝原值期末−累计折旧期末", 3)
    _kv(ws, 15, "固定资产卡片原值合计", "=SUM(固定资产卡片!$E$5:$E$54)", "与上面「原值期末」核对", 3)
    _kv(ws, 16, "固定资产卡片累计折旧合计", "=SUM(固定资产卡片!$J$5:$J$54)", "与「累计折旧期末」核对", 3)
    _kv(ws, 17, "原值差额", f"=$B${FA_END}-$B$15", "卡片明细与账载原值应一致", 3)
    _kv(ws, 18, "核对结论", '=IF(ABS($B$17)<0.005,"✔ 一致",IF($B$15=0,"○ 尚未建卡","⚠ 卡片未录全"))',
        "本行比卡片明细；勾稽第 46 项比的是账载口径")
    ws.merge_cells("A19:C19")
    c = ws.cell(19, 1, '=IF(ABS($B$17)<0.005,"卡片原值与账载一致，披露底稿可直接用。",'
                       'IF($B$15=0,"尚未建固定资产卡片：先到「固定资产卡片」按资产逐项录入原值、残值率、折旧年限，本表会自动汇总。",'
                       '"卡片仅录 "&TEXT($B$15,"#,##0.00")&" 元，账载 "&TEXT($B$8,"#,##0.00")&" 元；差在卡片没录全，补录即可——这不影响勾稽第 46 项（它比的是账载口径）。"))')
    c.font, c.alignment = F_NOTE, LEFTW
    ws.row_dimensions[19].height = 34
    ws.merge_cells("A19:C19") if False else None

    _sec(ws, 20, "二、分类明细（取卡片，按类别汇总）", 3)
    _hdr(ws, 21, ["类别", "原值", "累计折旧"])
    cats = ["房屋建筑物", "机器设备", "运输工具", "电子设备", "其他"]
    for i, cat in enumerate(cats):
        r = 22 + i
        c = ws.cell(r, 1, cat); c.font, c.alignment = F_ITEM, LEFT
        c = ws.cell(r, 2, f'=IF(COUNTIF(固定资产卡片!$C$5:$C$54,$A{r})=0,"",SUMIFS(固定资产卡片!$E$5:$E$54,固定资产卡片!$C$5:$C$54,$A{r}))'); c.number_format = NUM
        c = ws.cell(r, 3, f'=IF(COUNTIF(固定资产卡片!$C$5:$C$54,$A{r})=0,"",SUMIFS(固定资产卡片!$J$5:$J$54,固定资产卡片!$C$5:$C$54,$A{r}))'); c.number_format = NUM
        for cc in range(1, 4):
            ws.cell(r, cc).font = F_ITEM
            ws.cell(r, cc).border = B_ALL
            if cc > 1:
                ws.cell(r, cc).alignment = RIGHT
    r = 27
    c = ws.cell(r, 1, "合计"); c.font, c.alignment = F_SUM, LEFT
    for cc, L in ((2, "B"), (3, "C")):
        c = ws.cell(r, cc, f"=SUM({L}22:{L}26)"); c.number_format, c.font, c.alignment = NUM, F_SUM, RIGHT
    for cc in range(1, 4):
        ws.cell(r, cc).border = B_SUM
        ws.cell(r, cc).fill = FILL_SUM
    return wb


def build_v9_invoice(wb, ctx):
    """T19 发票自检：进销项汇总、未认证进项、重号。"""
    ws = wb.create_sheet("发票检查")
    _setup(ws, [28, 18, 14, 60])
    _title(ws, "发票自检（T19）· 进销项汇总 / 未认证进项 / 重复发票号", 4,
           "★ 全部自动算。「认证期限」不判断——相关规定在公告层，本表不内置结论；这里只告诉你「还有多少未认证」，具体能不能抵、要不要勾选，以税局口径为准。")
    _sec(ws, 3, "一、进销项与认证情况", 4)
    _hdr(ws, 4, ["项目", "税额合计", "张数", "说明"])
    rows = [
        (INV_OUT, "销项税额合计", '=SUMIFS(发票台账!$H$5:$H$204,发票台账!$B$5:$B$204,"销项")',
         '=COUNTIFS(发票台账!$B$5:$B$204,"销项",发票台账!$A$5:$A$204,"<>")', "销项发票税额合计"),
        (INV_IN, "进项税额合计", '=SUMIFS(发票台账!$H$5:$H$204,发票台账!$B$5:$B$204,"进项")',
         '=COUNTIFS(发票台账!$B$5:$B$204,"进项",发票台账!$A$5:$A$204,"<>")', "进项发票税额合计"),
        (INV_CERT, "其中：已认证进项", '=SUMIFS(发票台账!$H$5:$H$204,发票台账!$B$5:$B$204,"进项",发票台账!$J$5:$J$204,"已认证")',
         '=COUNTIFS(发票台账!$B$5:$B$204,"进项",发票台账!$J$5:$J$204,"已认证",发票台账!$A$5:$A$204,"<>")', "可以在本期抵扣的部分"),
        (INV_UNCERT, "其中：未认证进项", f"=$B${INV_IN}-$B${INV_CERT}",
         f"=$C${INV_IN}-$C${INV_CERT}", "未认证不得抵扣；何时必须认证以税局口径为准"),
        (INV_DUP, "重复发票号（涉及张数）",
         '=SUMPRODUCT((发票台账!$A$5:$A$204<>"")*(COUNTIF(发票台账!$A$5:$A$204,发票台账!$A$5:$A$204)>1))',
         '=""', "同一发票号登记多于一次；合计应为 0"),
    ]
    for r, label, amt, cnt, note in rows:
        c = ws.cell(r, 1, label); c.font, c.alignment = F_ITEM, LEFT
        c = ws.cell(r, 2, amt); c.font, c.number_format, c.alignment = F_ITEM, NUM, RIGHT
        c = ws.cell(r, 3, cnt); c.font, c.alignment = F_ITEM, CENTER
        c = ws.cell(r, 4, note); c.font, c.alignment = F_NOTE, LEFTW
        for cc in range(1, 5):
            ws.cell(r, cc).border = B_ALL
            if cc == 2:
                ws.cell(r, cc).fill = FILL_CALC
        ws.row_dimensions[r].height = 21

    _sec(ws, 11, "二、自检提示（自动出结论，不用你判断）", 4)
    _hdr(ws, 12, ["检查项", "结论", "", "说明"])
    ws.merge_cells("B12:C12")
    checks = [
        ("未认证进项是否为零", f'=IF(ROUND($B${INV_UNCERT},2)=0,"✔ 全部已认证","⚠ 尚有 "&TEXT($B${INV_UNCERT},"#,##0.00")&" 元未认证")',
         "未认证进项不能抵扣；申报前请确认是否需要在平台勾选"),
        ("重复发票号", f'=IF(N($B${INV_DUP})=0,"✔ 无重复","✘ "&$B${INV_DUP}&" 张涉及重复，逐张核对")',
         "重复登记会导致税额虚增、勾稽不符"),
        ("销项与凭证是否匹配", '=IF(ROUND(发票检查!$B$5-增值税测算!$B$22,2)=0,"✔ 与增值税测算一致","⚠ 与增值税测算口径差异，看两表说明")',
         "发票台账销项 vs 凭证 2221 销项分档；差异常来自跨期开票"),
    ]
    for i, (label, res, note) in enumerate(checks):
        r = 13 + i
        c = ws.cell(r, 1, label); c.font, c.alignment = F_ITEM, LEFT
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
        c = ws.cell(r, 2, res); c.font, c.alignment = F_ITEM, LEFTW
        c = ws.cell(r, 4, note); c.font, c.alignment = F_NOTE, LEFTW
        for cc in range(1, 5):
            ws.cell(r, cc).border = B_ALL
        ws.row_dimensions[r].height = 22
    ws.merge_cells("A17:D17")
    c = ws.cell(17, 1, "为什么不做「认证期限倒计时」：增值税专用发票的认证/勾选期限在不同时期多次调整过，且属公告层规定，本系统不内置任何期限结论。"
                       "请以国家税务总局最新公告和你所在地电子税务局的提示为准；本表只负责把「未认证金额」摆在你面前。")
    c.font, c.alignment = F_NOTE, LEFTW
    ws.row_dimensions[17].height = 44
    return ws


def build_v9_project(wb, ctx):
    """T20 项目辅助核算：不改凭证列结构，用旁路分配明细表。"""
    TBF, TBL = ctx["TB_FIRST"], ctx["TB_LAST"]
    ws = wb.create_sheet("项目辅助核算")
    _setup(ws, [14, 26, 16, 16, 14, 44])
    _title(ws, "项目辅助核算（T20）· 不改凭证表，用旁路分配", 6,
           "★ 为什么不给凭证加两列：凭证分录 20 列的列号被 30 多处公式与保护白名单引用，加列会牵一发动全身。"
           "这里用「凭证字号 + 项目 + 金额」的旁路登记，效果一样，风险小得多。")
    _sec(ws, 3, "一、项目清单（黄格录编码、名称、预算）", 6)
    _hdr(ws, 4, ["项目编码", "项目名称", "预算金额", "已归集金额", "预算执行率", "提示"])
    for i in range(PRJ_LAST - PRJ_FIRST + 1):
        r = PRJ_FIRST + i
        c = ws.cell(r, 1, None); _input(ws, r, 1)
        c = ws.cell(r, 2, None); _input(ws, r, 2)
        c = ws.cell(r, 3, None); _input(ws, r, 3, NUM); c.number_format = NUM
        c = ws.cell(r, 4, f'=IF($A{r}="","",SUMIFS($D${ALC_FIRST}:$D${ALC_LAST},$B${ALC_FIRST}:$B${ALC_LAST},$A{r}))')
        c.number_format = NUM
        c = ws.cell(r, 5, f'=IF(OR($A{r}="",N($C{r})=0),"",N($D{r})/$C{r})'); c.number_format = "0.0%"
        c = ws.cell(r, 6, f'=IF($A{r}="","",IF(N($C{r})=0,"○ 未设预算",IF($D{r}>$C{r},"✘ 超预算 "&TEXT($D{r}-$C{r},"#,##0.00"),"✔ 预算内")))')
        for cc in range(1, 7):
            ws.cell(r, cc).font = F_ITEM
            ws.cell(r, cc).border = B_ALL
            if cc in (3, 4):
                ws.cell(r, cc).alignment = RIGHT
            elif cc == 5:
                ws.cell(r, cc).alignment = CENTER
            elif cc == 6:
                ws.cell(r, cc).alignment = LEFTW
            elif cc == 1:
                ws.cell(r, cc).alignment = CENTER
        ws.row_dimensions[r].height = 20
    _box(ws, PRJ_FIRST, PRJ_LAST, 1, 6)

    _sec(ws, 21, "二、凭证金额分配明细（黄格：凭证字号 + 项目编码 + 金额）", 6)
    _hdr(ws, 22, ["凭证字号", "项目编码", "项目名称", "分配金额", "校验", "说明"])
    for i in range(ALC_LAST - ALC_FIRST + 1):
        r = ALC_FIRST + i
        c = ws.cell(r, 1, None); _input(ws, r, 1); c.alignment = CENTER
        c = ws.cell(r, 2, None); _input(ws, r, 2); c.alignment = CENTER
        c = ws.cell(r, 3, f'=IF($B{r}="","",IFERROR(VLOOKUP($B{r},$A${PRJ_FIRST}:$B${PRJ_LAST},2,FALSE),"未定义"))')
        c.font, c.alignment = F_ITEM, LEFT
        c = ws.cell(r, 4, None); _input(ws, r, 4, NUM); c.number_format = NUM
        c = ws.cell(r, 5, f'=IF($A{r}="","",IF($B{r}="","✘ 缺项目编码",IF(COUNTIF($A${PRJ_FIRST}:$A${PRJ_LAST},$B{r})=0,'
                          f'"✘ 项目未定义","✔")))')
        c.font, c.alignment = F_ITEM, CENTER
        c = ws.cell(r, 6, f'=IF($A{r}="","","—")')
        c.font, c.alignment = F_NOTE, LEFTW
        for cc in range(1, 7):
            ws.cell(r, cc).border = B_ALL
            if cc == 3:
                ws.cell(r, cc).fill = FILL_CALC
        ws.row_dimensions[r].height = 19
    _box(ws, ALC_FIRST, ALC_LAST, 1, 6)

    _sec(ws, 124, "三、汇总与校验", 6)
    _hdr(ws, 125, ["项目", "金额", "说明"])
    ws.merge_cells("C125:F125")
    _kv(ws, ALC_SUM, "已分配金额合计", f"=SUM($D${ALC_FIRST}:$D${ALC_LAST})",
        "分配明细 D 列合计", 6)
    _kv(ws, ALC_REF, "本期凭证借方合计", f"=科目余额表!$I${TBL + 1}",
        "作为上限参考：所有分配金额不应超过本期发生额合计", 6)
    _kv(ws, ALC_GAP, "未分配金额", f"=$B${ALC_REF}-$B${ALC_SUM}",
        "习惯上只对项目相关支出做分配，所以这里通常大于 0，属正常", 6)
    _kv(ws, ALC_CHK, "校验", f'=IF($B${ALC_GAP}<-0.005,"✘ 分配金额超过凭证发生额","✔ 分配未超额")',
        "勾稽检查第 48 项自动判定", 6)
    ws.merge_cells("A131:F131")
    c = ws.cell(131, 1, "用法：项目清单先建好编码；发生与项目相关的收入/成本/费用时，在这里按「凭证字号 + 项目 + 金额」分配一行。"
                        "同一张凭证涉及两个项目就写两行，合计等于该凭证相关金额即可。项目口径与会计口径是两条线，不做强制相等。")
    c.font, c.alignment = F_NOTE, LEFTW
    ws.row_dimensions[131].height = 40
    return ws


def build_v9_tables(wb, ctx):
    build_v9_rules(wb, ctx)
    build_v9_disclosure(wb, ctx)
    build_v9_invoice(wb, ctx)
    build_v9_project(wb, ctx)
