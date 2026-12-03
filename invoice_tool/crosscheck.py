"""元Excel と 出力済みPDF の金額ダブルチェック。

PDF作成処理（billing.py / pdf_render.py）とは別に、
  * 元Excelから期待値を独自に計算し、
  * 出力されたPDFから実際に印字された数字を読み取って、
両者を突き合わせる。PDF作成側のバグや印字漏れ・取り違えを検出するためのもの。
"""
from __future__ import annotations

import io
import math
import re
from collections import Counter
from dataclasses import dataclass, field

import pandas as pd
import pdfplumber


# ------------------------------------------------------------ PDF読み取り
@dataclass
class PdfFigures:
    cover: list[int] = field(default_factory=list)   # 請求額10/8/0, 消費税10/8, 合計
    items: list[tuple[str, str, int]] = field(default_factory=list)   # (注文番号, 行番号, 金額)
    fees: list[tuple[str, str, int]] = field(default_factory=list)
    list_total: int | None = None
    fee_summary: int | None = None   # 対象無し の場合は 0
    fee_summary_none: bool = False


def _int(s: str) -> int:
    return int(s.replace("¥", "").replace(",", ""))


def read_pdf(pdf_bytes: bytes, fee_item_name: str) -> PdfFigures:
    f = PdfFigures()
    with pdfplumber.open(io.BytesIO(pdf_bytes)) as pdf:
        for i, page in enumerate(pdf.pages):
            words = page.extract_words()
            texts = [w["text"] for w in words]
            if i == 0:
                yen = sorted((w for w in words if w["text"].startswith("¥") and w["x0"] < 300 and w["top"] < 110),
                             key=lambda w: (round(w["top"]), w["x0"]))
                f.cover = [_int(w["text"]) for w in yen]
            elif "ご請求対象一覧" in texts:
                for w in words:
                    if w["x0"] < 25 and re.fullmatch(r"\d{8}", w["text"]) and w["top"] > 60:
                        row = [x for x in words if abs(x["top"] - w["top"]) < 1.5]
                        get = lambda lo, hi: [x["text"] for x in row if lo <= x["x0"] < hi]
                        order, line = get(60, 128), get(128, 167)
                        name = get(167, 455)
                        amount = get(700, 772)
                        rec = (order[0], line[0], _int(amount[0]))
                        (f.fees if name and name[0] == fee_item_name else f.items).append(rec)
                    if w["text"] == "合計金額（税抜き）円":
                        v = [x["text"] for x in words if abs(x["top"] - w["top"]) < 1.5 and x["x0"] >= 700]
                        f.list_total = _int(v[0])
            elif "支払代行手数料合計" in texts:
                if "対象無し" in texts:
                    f.fee_summary, f.fee_summary_none = 0, True
                else:
                    v = [w["text"] for w in words if w["top"] > 60 and w["x0"] > 350 and w["top"] < 100]
                    f.fee_summary = _int(v[0]) if v else None
    return f


# ------------------------------------------------------------ Excelから期待値
def expected_from_excel(df: pd.DataFrame, code: str, fee_cfg: dict) -> dict:
    d = df[df["バイヤ企業コード"].str.strip() == code]
    amt = pd.to_numeric(d["検収金額"]).astype(int)
    rate = pd.to_numeric(d["消費税率"]).astype(int)
    is_fee_target = d["サプライヤ企業コード"].str.strip().isin(fee_cfg["target_supplier_codes"])
    fees = [math.floor(a * fee_cfg["rate"] + 1e-9) for a in amt[is_fee_target]] if fee_cfg["enabled"] else []
    fee_total = sum(fees)
    b10 = int(amt[rate == 10].sum()) + fee_total
    b8 = int(amt[rate == 8].sum())
    b0 = int(amt[rate == 0].sum())
    t10, t8 = b10 * 10 // 100, b8 * 8 // 100
    return {
        "items": Counter(zip(d["案件番号"].str.strip(), d["明細番号"].str.strip(), amt)),
        "item_count": len(d), "item_total": int(amt.sum()),
        "fee_count": len(fees), "fee_total": fee_total,
        "cover": [b10, b8, b0, t10, t8, b10 + b8 + b0 + t10 + t8],
    }


# ------------------------------------------------------------ 照合
COVER_LABELS = ["請求額(10%)", "請求額(8%)", "請求額(0%)", "消費税(10%)", "消費税(8%)", "合計請求額(税込)"]


def check_company(df: pd.DataFrame, code: str, name: str, pdf_bytes: bytes, fee_cfg: dict) -> list[dict]:
    exp = expected_from_excel(df, code, fee_cfg)
    got = read_pdf(pdf_bytes, fee_cfg["item_name"])
    rows = []

    def add(item, e, g, ok=None):
        rows.append({"コード": code, "会社名": name, "チェック項目": item, "元Excel(期待値)": e,
                     "PDF(印字値)": g, "結果": "OK" if (e == g if ok is None else ok) else "NG"})

    add("明細件数", exp["item_count"], len(got.items))
    add("明細金額合計", exp["item_total"], sum(a for *_, a in got.items))
    missing = exp["items"] - Counter(got.items)
    extra = Counter(got.items) - exp["items"]
    add("明細1行ずつの一致（注文番号・行番号・金額）", "全行一致",
        "全行一致" if not missing and not extra else
        f"PDFに無い: {list(missing)[:3]} / Excelに無い: {list(extra)[:3]}")
    add("手数料件数", exp["fee_count"], len(got.fees))
    add("手数料合計（明細一覧）", exp["fee_total"], sum(a for *_, a in got.fees))
    add("手数料合計（支払代行手数料合計ページ）", exp["fee_total"], got.fee_summary)
    if exp["fee_total"] == 0 and exp["fee_count"] == 0:
        add("手数料なし→「対象無し」表示", "対象無し", "対象無し" if got.fee_summary_none else "表示なし")
    add("明細一覧の合計金額（税抜き）", exp["item_total"] + exp["fee_total"], got.list_total)
    if len(got.cover) != 6:
        add("表紙の金額読み取り", "6項目", f"{len(got.cover)}項目", ok=False)
    else:
        for label, e, g in zip(COVER_LABELS, exp["cover"], got.cover):
            add(f"表紙 {label}", e, g)
        add("表紙の税抜合計 ＝ 明細一覧の合計", sum(got.cover[:3]), got.list_total)
    return rows


def crosscheck(excel, pdfs: dict[str, bytes], fee_cfg: dict, names: dict[str, str] | None = None) -> pd.DataFrame:
    """pdfs: {バイヤ企業コード: PDFバイト列}"""
    if hasattr(excel, "seek"):
        excel.seek(0)
    df = pd.read_excel(excel, dtype=str).fillna("")
    df = df[df["バイヤ企業コード"].str.strip() != ""]
    codes = sorted(df["バイヤ企業コード"].str.strip().unique())
    names = names or dict(zip(df["バイヤ企業コード"].str.strip(), df["バイヤ企業名"]))
    rows = []
    for code in codes:
        if code not in pdfs:
            rows.append({"コード": code, "会社名": names.get(code, ""), "チェック項目": "PDFの有無",
                         "元Excel(期待値)": "あり", "PDF(印字値)": "なし", "結果": "NG"})
            continue
        rows += check_company(df, code, names.get(code, ""), pdfs[code], fee_cfg)
    for code in sorted(set(pdfs) - set(codes)):
        rows.append({"コード": code, "会社名": "", "チェック項目": "PDFの有無",
                     "元Excel(期待値)": "なし", "PDF(印字値)": "あり（Excelに無い会社）", "結果": "NG"})
    # 全体: Excelの総額がPDFに漏れなく入っているか
    total_excel = int(pd.to_numeric(df["検収金額"]).sum())
    total_pdf = sum(r["PDF(印字値)"] for r in rows if r["チェック項目"] == "明細金額合計"
                    and isinstance(r["PDF(印字値)"], int))
    rows.append({"コード": "全社", "会社名": f"{len(codes)}社", "チェック項目": "Excel全行の検収金額合計 ＝ 全PDFの明細金額合計",
                 "元Excel(期待値)": total_excel, "PDF(印字値)": total_pdf,
                 "結果": "OK" if total_excel == total_pdf else "NG"})
    return pd.DataFrame(rows)


def report_excel(result: pd.DataFrame) -> bytes:
    from openpyxl.styles import Font, PatternFill
    summary = (result.groupby(["コード", "会社名"], sort=False)["結果"]
               .apply(lambda s: "OK" if (s == "OK").all() else f"NG（{(s != 'OK').sum()}件）")
               .reset_index().rename(columns={"結果": "判定"}))
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as w:
        summary.to_excel(w, sheet_name="サマリー", index=False)
        result.to_excel(w, sheet_name="チェック明細", index=False)
        for ws in w.book.worksheets:
            for col in ws.columns:
                ws.column_dimensions[col[0].column_letter].width = min(
                    60, max(10, max(len(str(c.value or "")) for c in col) * 1.6))
            for row in ws.iter_rows():
                for c in row:
                    c.font = Font(name="Meiryo UI", bold=c.row == 1)
                    if isinstance(c.value, str) and c.value.startswith("NG"):
                        c.fill = PatternFill("solid", fgColor="F8CBAD")
                    if isinstance(c.value, int) and c.row > 1:
                        c.number_format = "#,##0"
    return buf.getvalue()


def check_covers(covers: bytes, pdfs: dict[str, bytes]) -> list[dict]:
    """押印申請用の一括PDFが、各社請求書の表紙と同じ内容・同じ順番で全社分そろっているか確認する。"""
    with pdfplumber.open(io.BytesIO(covers)) as pdf:
        pages = [p.extract_text() or "" for p in pdf.pages]
    codes = sorted(pdfs)
    rows = [{"コード": "押印申請用", "会社名": "一括PDF", "チェック項目": "ページ数（＝会社数）",
             "元Excel(期待値)": len(codes), "PDF(印字値)": len(pages),
             "結果": "OK" if len(pages) == len(codes) else "NG"}]
    for code, text in zip(codes, pages):
        with pdfplumber.open(io.BytesIO(pdfs[code])) as pdf:
            original = pdf.pages[0].extract_text() or ""
        disp = f"{code[:5]} - {code[5:]}"
        rows.append({"コード": "押印申請用", "会社名": code, "チェック項目": "表紙が各社請求書の表紙と同一",
                     "元Excel(期待値)": "同一", "PDF(印字値)": "同一" if text == original and disp in text else "相違",
                     "結果": "OK" if text == original and disp in text else "NG"})
    return rows


def check_detail_excel(detail: bytes, excel, fee_cfg: dict, pdfs: dict[str, bytes] | None = None) -> list[dict]:
    """ご請求明細データ（Excel）を元Excel・請求書PDFと照合する。"""
    if hasattr(excel, "seek"):
        excel.seek(0)
    df = pd.read_excel(excel, dtype=str).fillna("")
    df = df[df["バイヤ企業コード"].str.strip() != ""]
    out = pd.read_excel(io.BytesIO(detail), dtype=str).fillna("")
    is_fee = out["品名"] == fee_cfg["item_name"]
    rows = []

    def add(code, name, item, e, g):
        rows.append({"コード": "ご請求明細データ", "会社名": f"{code} {name}".strip(), "チェック項目": item,
                     "元Excel(期待値)": e, "PDF(印字値)": g, "結果": "OK" if e == g else "NG"})

    n_fee_exp = int(df["サプライヤ企業コード"].str.strip().isin(fee_cfg["target_supplier_codes"]).sum())
    add("全社", "", "行数（明細＋手数料）", len(df) + n_fee_exp, len(out))
    add("全社", "", "手数料行数", n_fee_exp, int(is_fee.sum()))
    exp_items = Counter(zip(df["案件番号"], df["明細番号"], pd.to_numeric(df["検収金額"]).astype(int)))
    got_items = Counter(zip(out["案件番号"][~is_fee], out["明細番号"][~is_fee],
                            pd.to_numeric(out["検収金額"][~is_fee]).astype(int)))
    add("全社", "", "明細1行ずつの一致（案件番号・明細番号・金額）", "全行一致",
        "全行一致" if exp_items == got_items else "相違あり")
    for code in sorted(df["バイヤ企業コード"].str.strip().unique()):
        exp = expected_from_excel(df, code, fee_cfg)
        part = out[out["バイヤ企業コード"].str.strip() == code]
        got_total = int(pd.to_numeric(part["検収金額"]).sum())
        name = df[df["バイヤ企業コード"].str.strip() == code]["バイヤ企業名"].iloc[0]
        add(code, name, "検収金額合計（税抜・手数料込）", exp["item_total"] + exp["fee_total"], got_total)
        if pdfs and code in pdfs:
            pdf_total = read_pdf(pdfs[code], fee_cfg["item_name"]).list_total
            add(code, name, "請求書PDFの合計金額（税抜き）と一致", pdf_total, got_total)
    return rows
