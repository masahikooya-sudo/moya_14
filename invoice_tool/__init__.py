"""横河G向け 請求書PDF 一括発行ツール。"""
from __future__ import annotations

import datetime as dt
import io
import re
import tomllib
import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from zoneinfo import ZoneInfo

from .billing import (CompanyInvoice, InputError, build_invoices, default_closing_date,
                      load_companies, payment_due_date, read_order_excel,
                      unknown_fee_suppliers)
from . import pdf_render
from .pdf_render import RenderContext, render_invoice

ROOT = Path(__file__).resolve().parent.parent
__all__ = ["generate", "GeneratedInvoice", "InputError", "zip_results", "load_settings", "covers_pdf", "covers_file_name", "build_detail"]


def load_settings(path: Path | None = None) -> dict:
    with open(path or ROOT / "config" / "settings.toml", "rb") as f:
        return tomllib.load(f)


@dataclass
class GeneratedInvoice:
    invoice: CompanyInvoice
    invoice_no: str
    file_name: str
    pdf: bytes
    warnings: list[str] = field(default_factory=list)


def _safe(name: str) -> str:
    return re.sub(r'[\\/:*?"<>|]', "_", name)


def generate(excel, closing: dt.date | None = None, created: dt.date | None = None,
             issued_at: dt.datetime | None = None, settings: dict | None = None,
             companies_csv: Path | None = None) -> list[GeneratedInvoice]:
    settings = settings or load_settings()
    df = read_order_excel(excel)
    invoices = build_invoices(df, settings)
    closing = closing or default_closing_date(df)
    created = created or closing
    issued_at = issued_at or dt.datetime.now(ZoneInfo("Asia/Tokyo"))
    due = payment_due_date(closing, settings["billing"]["payment_month_offset"])
    companies = load_companies(companies_csv or ROOT / "config" / "companies.csv")
    pdf_render.configure_fonts(settings.get("font", {}).get("candidates"), ROOT)
    pdf_render.register_font()
    font_warning = None if pdf_render.FONT_LABEL.startswith("MS 明朝") else \
        f"MS 明朝が見つからないため、代替フォント「{pdf_render.FONT_LABEL}」で作成しました"

    results = []
    for seq, inv in enumerate(invoices, start=1):
        warnings = []
        bank = companies.get(inv.code)
        if bank is None:
            warnings.append("companies.csv に未登録の会社です（振込先口座が空欄になります）")
            bank = {}
        elif not (bank.get("三菱UFJ_口座番号") and bank.get("みずほ_口座番号")):
            warnings.append("companies.csv に振込先口座が未設定です")
        if font_warning:
            warnings.append(font_warning)
        unk = unknown_fee_suppliers(df[df["バイヤ企業コード"].str.strip() == inv.code], settings["fee"])
        if len(unk):
            names = "、".join(sorted(set(unk["サプライヤ企業コード"] + ":" + unk["サプライヤ企業名"])))
            warnings.append(f"手数料対象コードに無い SB C&S取扱品以外の仕入先があります（{names}）。手数料の要否を確認してください")
        out_of_period = [i for i in inv.items if i.date[:6] != closing.strftime("%Y%m")]
        if out_of_period:
            warnings.append(f"締め月以外の検収日の明細が {len(out_of_period)} 件含まれています（請求に含めています）")
        inv_no = settings["billing"]["invoice_no_format"].format(closing=closing, issued=issued_at, seq=seq)
        ctx = RenderContext(issuer=settings["issuer"], billing=settings["billing"], fee=settings["fee"],
                            closing=closing, created=created, payment_due=due, invoice_no=inv_no,
                            bank=bank, base_dir=ROOT)
        fname = _safe(settings["billing"]["file_name_format"].format(
            code=inv.code, name=bank.get("請求先名") or inv.name, closing=closing))
        results.append(GeneratedInvoice(inv, inv_no, fname, render_invoice(inv, ctx), warnings))
    return results


def zip_results(results: list[GeneratedInvoice]) -> bytes:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w", zipfile.ZIP_DEFLATED) as z:
        for r in results:
            z.writestr(r.file_name, r.pdf)
    return buf.getvalue()


def covers_pdf(results: list[GeneratedInvoice]) -> bytes:
    """押印申請用: 全社分の請求書（表紙1ページ目のみ）を1つのPDFにまとめる。

    各社の請求書PDFの1ページ目をそのまま取り出すので、送付するPDFの表紙と完全に同じ内容になる
    （ご請求対象一覧・支払代行手数料合計は含めない）。並びは会社コード順。
    """
    from pypdf import PdfReader, PdfWriter
    w = PdfWriter()
    for r in sorted(results, key=lambda r: r.invoice.code):
        w.add_page(PdfReader(io.BytesIO(r.pdf)).pages[0])
        w.add_outline_item(f"{r.invoice.code} {r.invoice.name}", len(w.pages) - 1)
    buf = io.BytesIO()
    w.write(buf)
    return buf.getvalue()


def covers_file_name(results: list[GeneratedInvoice], settings: dict | None = None) -> str:
    closing = re.search(r"(\d{8})\.pdf$", results[0].file_name) if results else None
    return f"押印申請用_請求書一括_{closing.group(1) if closing else ''}.pdf"


def build_detail(excel, closing: dt.date | None = None, settings: dict | None = None) -> tuple[str, bytes]:
    """先方提出用「ご請求明細データ_yyyymm.xlsx」を作る。(ファイル名, バイト列) を返す。"""
    from .detail_excel import build_detail_excel, detail_file_name
    settings = settings or load_settings()
    if hasattr(excel, "seek"):
        excel.seek(0)
    df = read_order_excel(excel)
    closing = closing or default_closing_date(df)
    return detail_file_name(settings, closing), build_detail_excel(df, settings)
