"""出力済みの請求書PDFと元Excelの金額をダブルチェックする。

使い方:
    python crosscheck.py OrderDL_xxx.xlsx output        # PDFが入ったフォルダ
    python crosscheck.py OrderDL_xxx.xlsx a.pdf b.pdf   # PDFを個別に指定

PDFファイル名の先頭8桁（バイヤ企業コード）で会社を対応付けます。
結果は画面表示に加え、「照合結果.xlsx」に出力します。NGが1件でもあれば終了コード1。
"""
import argparse
import re
import sys
from pathlib import Path

from invoice_tool import load_settings
from invoice_tool.crosscheck import crosscheck, report_excel


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("excel")
    ap.add_argument("pdfs", nargs="+", help="PDFファイル、またはPDFの入ったフォルダ")
    ap.add_argument("-o", "--out", default="照合結果.xlsx")
    a = ap.parse_args()
    files = []
    for p in map(Path, a.pdfs):
        files += sorted(p.glob("*.pdf")) if p.is_dir() else [p]
    pdfs = {}
    for f in files:
        m = re.match(r"(\d{8})", f.name)
        if m:
            pdfs[m.group(1)] = f.read_bytes()
    result = crosscheck(a.excel, pdfs, load_settings()["fee"])
    ng = result[result["結果"] != "OK"]
    for (code, name), g in result.groupby(["コード", "会社名"], sort=False):
        bad = g[g["結果"] != "OK"]
        print(f"{'OK' if bad.empty else 'NG'}  {code} {name}  （{len(g)}項目）")
        for _, r in bad.iterrows():
            print(f"      ✗ {r['チェック項目']}: Excel={r['元Excel(期待値)']} / PDF={r['PDF(印字値)']}")
    Path(a.out).write_bytes(report_excel(result))
    print(f"\n{'すべて一致しました' if ng.empty else f'NG {len(ng)} 件'}。詳細: {Path(a.out).resolve()}")
    sys.exit(1 if len(ng) else 0)


if __name__ == "__main__":
    main()
