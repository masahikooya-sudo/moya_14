"""請求書PDF 一括発行 Webアプリ（Streamlit）

起動:  streamlit run app.py
"""
import datetime as dt

import pandas as pd
import streamlit as st

import io

from invoice_tool import (ROOT, InputError, build_detail, covers_file_name, covers_pdf, generate, load_settings,
                          zip_results)
from invoice_tool.crosscheck import check_covers, check_detail_excel, crosscheck, report_excel
from invoice_tool.spec import build_spec


@st.cache_data(show_spinner=False, max_entries=3)
def run(data: bytes, closing, created):
    """PDF作成 → 作成したPDFを読み直して元Excelと照合（同じ入力なら再計算しない）。"""
    results = generate(io.BytesIO(data), closing=closing, created=created)
    pdfs = {r.invoice.code: r.pdf for r in results}
    check = crosscheck(io.BytesIO(data), pdfs, load_settings()["fee"])
    covers = covers_pdf(results)
    detail_name, detail = build_detail(io.BytesIO(data), closing=closing)
    check = pd.concat([check, pd.DataFrame(check_covers(covers, pdfs)),
                       pd.DataFrame(check_detail_excel(detail, io.BytesIO(data), load_settings()["fee"], pdfs))],
                      ignore_index=True)
    return results, check, covers, (detail_name, detail)

st.set_page_config(page_title="横河G 請求書発行", page_icon="🧾", layout="wide")
st.title("🧾 横河G 請求書PDF 一括発行")
st.caption("OrderDL_*.xlsx をアップロードすると、バイヤ企業ごとの請求書PDFを作成します。")
with st.sidebar:
    st.subheader("ドキュメント")
    st.download_button("📘 仕様書をダウンロード（Excel）",
                       build_spec(load_settings(), ROOT / "config" / "companies.csv"),
                       file_name=f"仕様書_請求書発行ツール_{dt.date.today():%Y%m%d}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.caption("設定ファイルの現在値を反映した仕様書を出力します。")

up = st.file_uploader("検収データ（Excel）", type=["xlsx"])
c1, c2 = st.columns(2)
closing = c1.date_input("締め日（空欄なら最新検収日の月末）", value=None)
created = c2.date_input("作成日（空欄なら締め日）", value=None)

if up:
    try:
        with st.spinner("PDFを作成し、元Excelとの金額照合をしています…（数十秒かかります）"):
            results, check, covers, detail = run(up.getvalue(), closing, created)
    except InputError as e:
        st.error(f"入力エラー: {e}")
        st.stop()

    rows = []
    for r in results:
        inv = r.invoice
        base, tax = inv.base_by_rate(), inv.tax_by_rate()
        rows.append({
            "コード": inv.code, "会社名": inv.name, "明細数": len(inv.items),
            "請求額10%": base[10], "請求額8%": base[8], "請求額0%": base[0],
            "消費税10%": tax[10], "消費税8%": tax[8], "うち手数料": inv.fee_total,
            "合計(税込)": inv.grand_total, "請求書番号": r.invoice_no,
            "注意": " / ".join(r.warnings),
        })
    table = pd.DataFrame(rows)
    judge = check[check["コード"].isin(table["コード"])].groupby("コード")["結果"].apply(lambda x: "✅ OK" if (x == "OK").all() else "❌ NG")
    table.insert(0, "照合", table["コード"].map(judge))
    ng = check[check["結果"] != "OK"]
    if ng.empty:
        st.success(f"✅ ダブルチェックOK：元Excelと出力PDFの金額がすべて一致しました（{len(check)}項目）")
    else:
        st.error(f"❌ ダブルチェックNG：元Excelと出力PDFで {len(ng)} 項目が一致しません。送付前に確認してください。")
        st.dataframe(ng, hide_index=True, use_container_width=True)
    st.subheader(f"作成結果（{len(results)}社）")
    st.dataframe(table, hide_index=True, use_container_width=True,
                 column_config={k: st.column_config.NumberColumn(format="%,d") for k in
                                ["請求額10%", "請求額8%", "請求額0%", "消費税10%", "消費税8%", "うち手数料", "合計(税込)"]})
    st.metric("総請求額（税込）", f"¥{table['合計(税込)'].sum():,}")
    if any(r.warnings for r in results):
        st.warning("「注意」欄のある会社があります。内容を確認してから送付してください。")

    stamp = dt.datetime.now().strftime("%Y%m%d_%H%M")
    st.download_button("📦 全社分をZIPでダウンロード", zip_results(results),
                       file_name=f"請求書_{stamp}.zip", mime="application/zip", type="primary")
    st.download_button(f"📊 先方提出用：{detail[0]} をダウンロード", detail[1], file_name=detail[0],
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.download_button(f"🖋 押印申請用：全社分の請求書（表紙のみ・{len(results)}ページ）を一括PDFでダウンロード",
                       covers, file_name=covers_file_name(results), mime="application/pdf")
    st.download_button("🔍 照合結果（Excel）をダウンロード", report_excel(check),
                       file_name=f"照合結果_{stamp}.xlsx",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    with st.expander("照合の詳細（全チェック項目）"):
        st.dataframe(check, hide_index=True, use_container_width=True)
    with st.expander("会社ごとにダウンロード"):
        for r in results:
            st.download_button(r.file_name, r.pdf, file_name=r.file_name, mime="application/pdf",
                               key=r.invoice.code)
