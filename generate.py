"""コマンドラインから請求書PDFを一括発行する。

使い方:
    python generate.py OrderDL_20261130151500.xlsx [-o output] [--closing 2026-11-30]
"""
import argparse
import datetime as dt
import sys
from pathlib import Path

from invoice_tool import InputError, build_detail, covers_file_name, covers_pdf, generate, load_settings
import pandas as pd

from invoice_tool.crosscheck import check_covers, check_detail_excel, crosscheck, report_excel


def main():
    ap = argparse.ArgumentParser(description="横河G向け 請求書PDF 一括発行")
    ap.add_argument("excel", help="OrderDL_*.xlsx")
    ap.add_argument("-o", "--out", default="output", help="出力フォルダ（既定: output）")
    ap.add_argument("--closing", help="締め日 YYYY-MM-DD（省略時は最新検収日の月末）")
    ap.add_argument("--created", help="作成日 YYYY-MM-DD（省略時は締め日）")
    ap.add_argument("--no-check", action="store_true", help="元Excelとの金額照合を省略する")
    a = ap.parse_args()
    d = lambda s: dt.date.fromisoformat(s) if s else None
    try:
        results = generate(a.excel, closing=d(a.closing), created=d(a.created))
    except InputError as e:
        sys.exit(f"入力エラー: {e}")
    out = Path(a.out)
    out.mkdir(parents=True, exist_ok=True)
    print(f"{'コード':<9}{'会社名':<24}{'税抜合計':>12}{'手数料':>9}{'税込合計':>13}  請求書番号")
    for r in results:
        (out / r.file_name).write_bytes(r.pdf)
        inv = r.invoice
        print(f"{inv.code:<9}{inv.name:<24}{inv.subtotal:>12,}{inv.fee_total:>9,}{inv.grand_total:>13,}  {r.invoice_no}")
        for w in r.warnings:
            print(f"    ⚠ {w}")
    covers = covers_pdf(results)
    (out / covers_file_name(results)).write_bytes(covers)
    print(f"\n{len(results)} 件のPDFを {out.resolve()} に出力しました。")
    print(f"押印申請用の一括PDF（表紙のみ {len(results)} ページ）: {covers_file_name(results)}")
    detail_name, detail = build_detail(a.excel, closing=d(a.closing))
    (out / detail_name).write_bytes(detail)
    print(f"先方提出用の請求明細データ: {detail_name}")
    if a.no_check:
        return
    print("\n元Excelと出力PDFの金額を照合しています…")
    pdfs = {r.invoice.code: r.pdf for r in results}
    check = crosscheck(a.excel, pdfs, load_settings()["fee"])
    check = pd.concat([check, pd.DataFrame(check_covers(covers, pdfs)),
                       pd.DataFrame(check_detail_excel(detail, a.excel, load_settings()["fee"], pdfs))],
                      ignore_index=True)
    (out / "照合結果.xlsx").write_bytes(report_excel(check))
    ng = check[check["結果"] != "OK"]
    if ng.empty:
        print(f"✅ ダブルチェックOK：{len(check)}項目すべて一致（詳細: {out / '照合結果.xlsx'}）")
    else:
        print(f"❌ ダブルチェックNG：{len(ng)}項目が不一致（詳細: {out / '照合結果.xlsx'}）")
        for _, r in ng.iterrows():
            print(f"    {r['コード']} {r['チェック項目']}: Excel={r['元Excel(期待値)']} / PDF={r['PDF(印字値)']}")
        sys.exit(1)


if __name__ == "__main__":
    main()
