"""既存システムが出力した請求書PDFと、本ツールの計算結果を突き合わせる（並行稼働期間の検証用）。

使い方:
    python verify_samples.py OrderDL_xxx.xlsx 既存PDF1.pdf 既存PDF2.pdf ...

既存PDFのファイル名先頭8桁（バイヤ企業コード）で会社を対応付け、表紙の金額6項目
（請求額10%/8%/0%、消費税10%/8%、合計請求額）と、明細一覧の行数（商品明細+手数料行）を比較します。
"""
import re
import sys
from pathlib import Path

import pandas as pd
from pypdf import PdfReader

from invoice_tool import load_settings
from invoice_tool.billing import build_invoices, read_order_excel


def main():
    if len(sys.argv) < 3:
        sys.exit(__doc__)
    invs = {i.code: i for i in build_invoices(read_order_excel(sys.argv[1]), load_settings())}
    ng = 0
    for f in sys.argv[2:]:
        m = re.search(r"(\d{8})", Path(f).name)
        if not m or m.group(1) not in invs:
            print(f"?? {f}: 会社コードを特定できません")
            ng += 1
            continue
        inv = invs[m.group(1)]
        pages = PdfReader(f).pages
        cover = pages[0].extract_text()
        amounts = {int(v.replace(",", "")) for v in re.findall(r"¥([\d,]+)", cover)}
        b, t = inv.base_by_rate(), inv.tax_by_rate()
        expected = {b[10], b[8], b[0], t[10], t[8], inv.grand_total}
        rows = sum(len(re.findall(r"\d{8}\s*PYKG\d+\s*\d{3}-\d{2}", p.extract_text())) for p in pages[1:])
        ok_amt = expected <= amounts
        ok_rows = rows == len(inv.items) + len(inv.fees)
        mark = "OK" if ok_amt and ok_rows else "NG"
        ng += mark == "NG"
        print(f"{mark} {inv.code} {inv.name}: 合計 ¥{inv.grand_total:,} "
              f"金額{'一致' if ok_amt else '不一致 ' + str(sorted(expected - amounts))} / "
              f"明細行 PDF={rows} 計算={len(inv.items) + len(inv.fees)}")
    sys.exit(1 if ng else 0)


if __name__ == "__main__":
    main()
