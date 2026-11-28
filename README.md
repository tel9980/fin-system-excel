# 财务管理系统（Excel / openpyxl 版）

面向「小公司一人财务」的纯 Excel 财务管理系统，由 `build_fin_system.py` 生成、
`fill_demo.py` 灌入演示数据、`finalize_calc.py` 做交付后处理。

## 当前版本（v6）

- **38 张工作表**：凭证录入、应收/应付台账、核销记录、三大报表、间接法补充资料、
  19 项勾稽检查、导航仪表盘、日常任务清单、README 等
- **19 项勾稽**：借贷平衡、资产负债表、现金流量表、净利润、坏账、间接法、价税分离、
  行级 ✘ 校验（凭证/核销/银行流水/附件索引）
- **打开即用**：交付版带公式缓存，`fullCalcOnLoad=0`，打开不再触发 6.5 秒全量重算
- **工作表保护**：仅输入区（黄格）解锁，公式格 locked + hidden
- **准则模式**：企业会计准则 / 小企业会计准则切换，坏账口径与对应勾稽自动豁免

## 文件说明

| 文件 | 用途 |
|---|---|
| `build_fin_system.py` | 构建空白原型（`财务管理系统原型.xlsx`） |
| `fill_demo.py` | 向原型灌入 53 行演示凭证与各表演示数据 |
| `finalize_calc.py` | 对已重算的 xlsx 关闭 `fullCalcOnLoad` 并保留缓存（zipfile 直改 calcPr） |
| `财务管理系统原型.xlsx` | 空白模板，可直接使用 |
| `财务管理系统示例.xlsx` | 含演示数据，19 项勾稽全绿 |
| `财务管理系统整合优化方案.md/.docx` | 初版整合方案（v1） |
| `财务管理系统后续优化方案_v3.md/.docx` | v3 后续优化方案与 A1–A6/B 系列验收 |
| `财务管理系统优化方案_v4.md/.docx` | v4（O1–O7）小公司一人财务多年账优化 |
| `财务管理系统性能与体验优化方案_v5.md/.docx` | v5 性能/稳定/高效/便捷审计方案 |
| `财务管理系统性能与体验优化v6实施说明.md/.docx` | v6 实施与验收记录 |

## 复现构建

```bash
python3 build_fin_system.py     # 生成原型
python3 fill_demo.py            # 生成示例
# 用 office_recalculate 重算后，把临时输出复制回工作区，再执行：
python3 finalize_calc.py 财务管理系统原型.xlsx 财务管理系统示例.xlsx
```

依赖：Python 3.11 + openpyxl。文档由 pandoc 从 Markdown 生成 docx。

## 边界

单文件为一年 12 期；跨年通过「年度衔接表」每年一文件承接。不做 VBA/SQLite 审计日志、
多用户权限、实时银行接口、自动申报。
