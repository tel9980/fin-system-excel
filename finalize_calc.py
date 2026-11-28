# -*- coding: utf-8 -*-
"""
交付后处理（P0-2）：对已用 office_recalculate 重算并复制到工作区的文件，
用 zipfile 直接改写 xl/workbook.xml 的 calcPr，关闭打开时的全量重算，
同时保留已缓存的公式结果（openpyxl 重存会丢缓存，故必须走 zipfile）。

用法：
  python3 finalize_calc.py 财务管理系统示例.xlsx [更多文件...]

注意：本脚本不触发重算——调用前请确保传入的文件已经过 office_recalculate
并把临时输出复制回该路径。
"""
import sys, re, shutil, zipfile
from pathlib import Path


def set_calc_norecalc(path):
    path = Path(path)
    assert path.exists(), f"文件不存在: {path}"
    tmp = str(path) + ".__tmp"
    with zipfile.ZipFile(path, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/workbook.xml":
                xml = data.decode("utf-8")
                xml = re.sub(r"<calcPr[^>]*/>", "", xml)
                xml = xml.replace(
                    "</workbook>",
                    '<calcPr calcId="191029" calcMode="auto" fullCalcOnLoad="0" forceFullCalc="0"/></workbook>',
                )
                data = xml.encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, str(path))
    # 校验
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/workbook.xml").decode("utf-8")
    m = re.search(r"<calcPr[^>]*/>", xml)
    print(f"  {path.name}: {m.group(0) if m else 'calcPr 缺失'}")


if __name__ == "__main__":
    if len(sys.argv) < 2:
        print("用法: python3 finalize_calc.py <已重算的xlsx> [...]")
        sys.exit(1)
    for f in sys.argv[1:]:
        set_calc_norecalc(f)
