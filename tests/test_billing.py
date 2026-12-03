import datetime as dt
import io

import pandas as pd
from pypdf import PdfReader

from invoice_tool import generate, load_settings
from invoice_tool.billing import build_invoices, payment_due_date

SB = "株式会社MonotaRO （SB C&S取扱品）※"
AMZ = "アマゾンジャパン合同会社"


def row(code, order, line, price, qty, rate, supplier, date="2026/11/10", name="テスト品"):
    return {"バイヤ企業コード": code, "バイヤ企業名": f"会社{code}", "案件番号": order, "明細番号": line,
            "検収単価": str(price), "検収数量": str(qty), "検収金額": str(price * qty), "消費税率": str(rate),
            "メーカー品番": "X-1", "品名": name, "単位": "個", "検収日": date, "サプライヤ企業名": supplier,
            "サプライヤ企業コード": "sd001" if supplier == AMZ else "PMV01"}


def excel(rows) -> io.BytesIO:
    buf = io.BytesIO()
    pd.DataFrame(rows).to_excel(buf, index=False)
    buf.seek(0)
    return buf


ROWS = [
    row("72526000", "PYKG2", "002-01", 5320, 1, 8, AMZ, "2026/11/05"),   # 手数料 53（税率10%）
    row("72526000", "PYKG2", "001-01", 298, 1, 10, AMZ, "2026/11/05"),   # 手数料 2
    row("72526000", "PYKG1", "001-01", 48400, 1, 10, SB, "2026/11/24"),  # 手数料なし
    row("72526000", "PYKG3", "001-01", 1000, 1, 0, AMZ, "2026/10/30"),   # 非課税・前月分
    row("34763000", "PYKG9", "001-01", 1000, 3, 10, SB),
]


def test_fee_and_tax_rules():
    df = pd.read_excel(excel(ROWS), dtype=str).fillna("")
    invs = {i.code: i for i in build_invoices(df, load_settings())}
    p = invs["72526000"]
    assert [f.amount for f in p.fees] == [10, 2, 53]           # floor(1000*1%)=10, 2, 53
    assert all(f.tax_rate == 10 for f in p.fees)
    assert p.base_by_rate() == {10: 298 + 48400 + 65, 8: 5320, 0: 1000}
    assert p.tax_by_rate() == {10: 4876, 8: 425, 0: 0}          # 切り捨て
    # 並び順: 検収日 → 注文番号 → 行番号
    assert [(i.date, i.order_no, i.line_no) for i in p.items] == [
        ("20261030", "PYKG3", "001-01"), ("20261105", "PYKG2", "001-01"),
        ("20261105", "PYKG2", "002-01"), ("20261124", "PYKG1", "001-01")]
    assert invs["34763000"].fees == []


def test_payment_due_is_end_of_next_month():
    assert payment_due_date(dt.date(2026, 11, 30), 1) == dt.date(2026, 12, 31)
    assert payment_due_date(dt.date(2026, 12, 31), 1) == dt.date(2027, 1, 31)


def test_generate_pdf():
    res = generate(excel(ROWS), issued_at=dt.datetime(2026, 11, 30, 15, 42))
    assert [r.invoice.code for r in res] == ["34763000", "72526000"]
    p = res[1]
    assert p.invoice_no == "26113015420" + "2"
    text = "".join(pg.extract_text() for pg in PdfReader(io.BytesIO(p.pdf)).pages)
    assert "請求書" in text and "支払代行手数料合計" in text
    assert "¥60,384" in text  # 合計請求額(税込) = 税抜 55,083 + 消費税 4,876 + 425
    assert any("締め月以外" in w for w in p.warnings)


def test_fee_summary_shows_none_when_no_fee():
    res = generate(excel([row("72516000", "PYKG1", "001-01", 1000, 1, 10, SB)]))
    pages = PdfReader(io.BytesIO(res[0].pdf)).pages
    last = pages[-1].extract_text()
    assert "支払代行手数料合計" in last and "対象無し" in last


def test_spec_excel():
    from openpyxl import load_workbook
    from invoice_tool import ROOT
    from invoice_tool.spec import build_spec
    wb = load_workbook(io.BytesIO(build_spec(load_settings(), ROOT / "config" / "companies.csv")))
    assert wb.sheetnames == ["1_概要", "2_入力項目", "3_計算ルール", "4_帳票レイアウト", "4b_ご請求明細データ", "5_ダブルチェック", "6_設定項目", "7_会社マスタ"]
    rules = " ".join(str(c.value) for r in wb["3_計算ルール"].iter_rows() for c in r)
    assert "1%" in rules and "対象無し" in rules


def test_crosscheck_ok_and_detects_mismatch():
    from invoice_tool.crosscheck import crosscheck
    fee = load_settings()["fee"]
    res = generate(excel(ROWS))
    pdfs = {r.invoice.code: r.pdf for r in res}
    ok = crosscheck(excel(ROWS), pdfs, fee)
    assert (ok["結果"] == "OK").all()
    bad_rows = [dict(r) for r in ROWS]
    bad_rows[2]["検収金額"] = "48401"   # 元Excelを1円変える → PDFと不一致
    ng = crosscheck(excel(bad_rows), pdfs, fee)
    assert set(ng[ng["結果"] == "NG"]["コード"]) == {"72526000", "全社"}
    missing = crosscheck(excel(ROWS), {"72526000": pdfs["72526000"]}, fee)
    assert "PDFの有無" in set(missing[missing["結果"] == "NG"]["チェック項目"])


def test_covers_pdf_for_seal_application():
    from invoice_tool import covers_pdf, covers_file_name
    from invoice_tool.crosscheck import check_covers
    res = generate(excel(ROWS))
    covers = covers_pdf(res)
    pages = PdfReader(io.BytesIO(covers)).pages
    assert len(pages) == 2                                   # 1社1ページ（表紙のみ）
    text = "".join(p.extract_text() for p in pages)
    assert "ご請求対象一覧" not in text and "支払代行手数料合計" not in text
    assert all(r["結果"] == "OK" for r in check_covers(covers, {r.invoice.code: r.pdf for r in res}))
    assert covers_file_name(res).startswith("押印申請用_請求書一括_")


def test_font_falls_back_with_warning_when_ms_mincho_missing():
    from invoice_tool import pdf_render
    res = generate(excel(ROWS))
    if pdf_render.FONT_LABEL.startswith("MS 明朝"):
        assert not any("MS 明朝" in w for w in res[0].warnings)
    else:
        assert any("MS 明朝が見つからない" in w for w in res[0].warnings)


def test_detail_excel_rows_and_fee_rows():
    from invoice_tool import build_detail
    from invoice_tool.crosscheck import check_detail_excel
    rows = [dict(r) for r in ROWS]
    rows[0].update({"管理項目データ内容１（明細）": "C03031 他_[ORG]開発統括部伝送器2部-GeneralAct-長い名称のテスト",
                    "管理項目データ内容２（明細）": "HE HE(Hard Expense)", "管理項目データ内容３（明細）": "1TF 伝送器_DRD",
                    "管理項目データ内容４（明細）": "000 固定値"})
    name, data = build_detail(excel(rows))
    assert name == "ご請求明細データ_202611.xlsx"
    out = pd.read_excel(io.BytesIO(data), dtype=str).fillna("")
    assert len(out) == len(rows) + 3                      # Amazon 3行に手数料行
    assert list(out["品名"][-3:]) == ["手数料（検収金額の1%)"] * 3
    assert list(out["検収承認完了日"][:len(rows)]) == sorted(out["検収承認完了日"][:len(rows)])
    wbs = out[out["管理項目コード１（明細）"] != ""]
    assert set(wbs["管理項目コード１（明細）"]) == {"C03031-HE-1TF-000"}
    assert all(len(v) <= 29 for v in wbs["管理項目データ内容１（明細）"])
    fee = out[out["品名"].str.startswith("手数料")]
    assert set(fee["消費税率"]) == {"10"} and set(fee["単位"]) == {"式"}
    assert all(r["結果"] == "OK" for r in check_detail_excel(data, excel(rows), load_settings()["fee"]))


def test_unit_price_is_floored_to_yen():
    from openpyxl import load_workbook
    from invoice_tool import build_detail
    rows = [dict(r) for r in ROWS]
    rows[2].update({"検収単価": "1234.56", "検収数量": "10", "検収金額": "12345"})
    _, data = build_detail(excel(rows))
    ws = load_workbook(io.BytesIO(data)).active
    col = [c.value for c in ws[1]].index("検収単価") + 1
    vals = [ws.cell(r, col) for r in range(2, ws.max_row + 1)]
    assert 1234 in [c.value for c in vals]
    assert all(isinstance(c.value, int) and ".00" not in c.number_format for c in vals)
    res = generate(excel(rows))                          # 請求書PDFも小数単価でエラーにならない
    assert any(i.unit_price == 1234 for r in res for i in r.invoice.items)
