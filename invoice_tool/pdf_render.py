"""請求書PDFの描画（表紙 + ご請求対象一覧 + 支払代行手数料合計）。"""
from __future__ import annotations

import datetime as dt
import io
from dataclasses import dataclass
from pathlib import Path

from reportlab.lib.colors import black, white, Color
from reportlab.lib.pagesizes import A4, landscape
from reportlab.pdfbase import pdfmetrics
from reportlab.pdfbase.cidfonts import UnicodeCIDFont
from reportlab.pdfbase.ttfonts import TTFont
from reportlab.pdfgen.canvas import Canvas

from .billing import CompanyInvoice, LineItem

PAGE_W, PAGE_H = landscape(A4)
GRAY = Color(0.85, 0.85, 0.85)

import os

# 既定のフォント候補（config/settings.toml の [font] で上書き可）。先頭から順に探し、最初に見つかったものを使う。
DEFAULT_FONT_CANDIDATES = [
    # MS 明朝（Windows 標準。msmincho.ttc の 0番目が「MS 明朝」、1番目が「MS P明朝」）
    {"path": "%WINDIR%/Fonts/msmincho.ttc", "index": 0, "label": "MS 明朝"},
    {"path": "C:/Windows/Fonts/msmincho.ttc", "index": 0, "label": "MS 明朝"},
    {"path": "~/Library/Fonts/msmincho.ttc", "index": 0, "label": "MS 明朝"},
    {"path": "/Library/Fonts/msmincho.ttc", "index": 0, "label": "MS 明朝"},
    {"path": "fonts/msmincho.ttc", "index": 0, "label": "MS 明朝"},
    # 代替（MS 明朝が無い環境用）
    {"path": "/usr/share/fonts/opentype/ipafont-mincho/ipam.ttf", "index": 0, "label": "IPA明朝（代替）"},
    {"path": "/usr/share/fonts/truetype/fonts-japanese-mincho.ttf", "index": 0, "label": "IPA明朝（代替）"},
    {"path": "/usr/share/fonts/opentype/ipafont-gothic/ipag.ttf", "index": 0, "label": "IPAゴシック（代替）"},
]
_FONT: str | None = None
FONT_LABEL = ""
_CANDIDATES = DEFAULT_FONT_CANDIDATES


def configure_fonts(candidates: list[dict] | None, base_dir: Path | None = None):
    """設定ファイルのフォント候補を使うようにする（次回の描画から有効）。"""
    global _CANDIDATES, _FONT
    _CANDIDATES = [dict(c, path=str((base_dir / c["path"]) if base_dir and not Path(os.path.expandvars(os.path.expanduser(c["path"]))).is_absolute()
                                    and not c["path"].startswith(("%", "~")) else c["path"]))
                   for c in candidates] if candidates else DEFAULT_FONT_CANDIDATES
    _FONT = None


def register_font() -> str:
    """日本語フォントを登録してフォント名を返す。候補が1つも無ければ組込みCIDフォント（明朝）を使う。"""
    global _FONT, FONT_LABEL
    if _FONT:
        return _FONT
    for c in _CANDIDATES:
        p = os.path.expandvars(os.path.expanduser(c["path"]))
        if Path(p).exists():
            try:
                name = f"JP_{abs(hash((p, c.get('index', 0))))}"
                pdfmetrics.registerFont(TTFont(name, p, subfontIndex=int(c.get("index", 0))))
                _FONT, FONT_LABEL = name, c.get("label", Path(p).name)
                return _FONT
            except Exception:
                continue
    pdfmetrics.registerFont(UnicodeCIDFont("HeiseiMin-W3"))
    _FONT, FONT_LABEL = "HeiseiMin-W3", "平成明朝（PDF組込・代替）"
    return _FONT


def yen(v: int) -> str:
    return f"¥{v:,}"


def num(v: int) -> str:
    return f"{v:,}"


@dataclass
class RenderContext:
    issuer: dict
    billing: dict
    fee: dict
    closing: dt.date
    created: dt.date
    payment_due: dt.date
    invoice_no: str
    bank: dict  # companies.csv の行
    base_dir: Path


class _Pdf:
    def __init__(self, buf):
        self.font = register_font()
        self.c = Canvas(buf, pagesize=(PAGE_W, PAGE_H))

    # y は「上端からの距離」で指定する
    def text(self, x, y, s, size=9, align="left", color=black):
        c = self.c
        c.setFillColor(color)
        c.setFont(self.font, size)
        yy = PAGE_H - y
        if align == "right":
            c.drawRightString(x, yy, s)
        elif align == "center":
            c.drawCentredString(x, yy, s)
        else:
            c.drawString(x, yy, s)
        c.setFillColor(black)

    def bold_text(self, x, y, s, size=9):
        c = self.c
        t = c.beginText(x, PAGE_H - y)
        t.setFont(self.font, size)
        t.setTextRenderMode(2)  # fill+stroke で太字風
        c.setLineWidth(0.3)
        t.textLine(s)
        t.setTextRenderMode(0)
        c.drawText(t)
        c.setLineWidth(1)

    def rect(self, x, y, w, h, fill=None, stroke=True, lw=0.6):
        c = self.c
        c.setLineWidth(lw)
        if fill is not None:
            c.setFillColor(fill)
        c.rect(x, PAGE_H - y - h, w, h, stroke=1 if stroke else 0, fill=1 if fill is not None else 0)
        c.setFillColor(black)

    def line(self, x1, y1, x2, y2, lw=0.6):
        self.c.setLineWidth(lw)
        self.c.line(x1, PAGE_H - y1, x2, PAGE_H - y2)

    def image(self, path: Path, x, y, w, h):
        if path and path.exists():
            self.c.drawImage(str(path), x, PAGE_H - y - h, w, h, mask="auto", preserveAspectRatio=True)

    def width(self, s, size):
        return pdfmetrics.stringWidth(s, self.font, size)

    def wrap(self, s: str, width: float, size: float) -> list[str]:
        """文字単位で折り返す（日本語向け）。"""
        s = str(s).replace("\r", "").replace("\n", " ")
        lines, cur = [], ""
        for ch in s:
            if self.width(cur + ch, size) > width and cur:
                lines.append(cur)
                cur = ch
            else:
                cur += ch
        lines.append(cur)
        return lines

    def fit(self, s: str, width: float, size: float) -> float:
        """収まらない場合はフォントサイズを縮小する。"""
        while size > 5 and self.width(s, size) > width:
            size -= 0.25
        return size


# ---------------------------------------------------------------- 表紙
def _draw_cover(p: _Pdf, inv: CompanyInvoice, ctx: RenderContext):
    iss = ctx.issuer
    base = inv.base_by_rate()
    tax = inv.tax_by_rate()

    p.text(18, 26, f"販社コード： {inv.code_display}", 10)
    name = f"{ctx.bank.get('請求先名') or inv.name} 御中"
    p.bold_text(18, 43, name, p.fit(name, 330, 13))

    # 請求額ボックス
    cols = [(18, 95), (113, 80), (193, 102)]
    heads1 = ["請求額（10%）", "請求額（8%）", "請求額（0%）"]
    vals1 = [base[10], base[8], base[0]]
    heads2 = ["消費税（10%）", "消費税（8%）", "合計請求額(税込)"]
    vals2 = [tax[10], tax[8], inv.grand_total]
    for row, (heads, vals) in enumerate([(heads1, vals1), (heads2, vals2)]):
        y0 = 52 + row * 29
        for (x, w), h, v in zip(cols, heads, vals):
            p.rect(x, y0, w, 11, fill=GRAY)
            p.text(x + w / 2, y0 + 8.5, h, 8, "center")
            p.rect(x, y0 + 11, w, 18)
            p.text(x + w - 3, y0 + 25, yen(v), 11, "right")

    # タイトル
    p.rect(363, 17, 129, 24, fill=black, stroke=False)  # 影
    p.rect(360, 14, 129, 24, fill=white, lw=1)
    p.text(424.5, 33, "請　　求　　書", 17, "center")
    p.text(360, 97, f"作成日： {ctx.created.year}年{ctx.created.month}月{ctx.created.day}日", 10)

    # 発行元
    x = 567
    p.text(x, 26, iss["name"], 10)
    for i, s in enumerate([iss["address1"], iss["address2"], iss["department"]]):
        p.text(x + 6, 37 + i * 11, s, 8.5)
    for i, s in enumerate([f"担当営業： {iss['sales_rep']}", f"電話番号： {iss['tel']}",
                           f"ＦＡＸ番号： {iss['fax']}", f"登録番号： {iss['registration_no']}"]):
        p.text(x + 12, 72 + i * 10.5, s, 8)
    p.image(ctx.base_dir / iss.get("seal_image", ""), 690, 18, 46, 46)

    # 請求書番号
    p.rect(748, 16, 80, 11, fill=GRAY)
    p.text(788, 25, "請求書番号", 8.5, "center")
    p.rect(748, 27, 80, 15)
    p.text(788, 38.5, ctx.invoice_no, 9, "center")
    # 承認印枠
    p.rect(728, 52, 50, 48)
    p.rect(778, 52, 50, 48)
    p.image(ctx.base_dir / iss.get("stamp_image", ""), 789, 60, 28, 28)

    # 明細
    xs = [18, 53, 92, 185, 241, 515, 547, 599, 670, 706, 808]
    heads = ["日 付", "伝票NO", "注文NO", "商品コード", "商　　品　　名", "数量", "単 価", "金　額", "税区分", "摘　　要"]
    y0 = 115
    for i, h in enumerate(heads):
        p.rect(xs[i], y0, xs[i + 1] - xs[i], 12, fill=GRAY)
        p.text((xs[i] + xs[i + 1]) / 2, y0 + 9, h, 8, "center")
    yy = y0 + 12
    b = ctx.billing
    cl = ctx.closing
    import calendar
    fmt = dict(year=cl.year, month=cl.month, last_day=calendar.monthrange(cl.year, cl.month)[1])
    item_name = b["summary_item_name"].format(**fmt)
    note = b["summary_note"].format(**fmt)
    for rate in (10, 8, 0):
        if base[rate] == 0:
            continue
        for i in range(10):
            p.rect(xs[i], yy, xs[i + 1] - xs[i], 14)
        p.text(xs[0] + 2, yy + 10, ctx.closing.strftime("%y%m%d"), 8)
        p.text(xs[4] + 3, yy + 10, item_name, 7.5)
        p.text(xs[6] - 2, yy + 10, "1", 8, "right")
        p.text(xs[7] - 3, yy + 10, f"¥{base[rate]}", 7, "right")
        p.text(xs[8] - 3, yy + 10.5, yen(base[rate]), 10, "right")
        p.text((xs[8] + xs[9]) / 2, yy + 10, f"{rate:02d}", 8, "center")
        p.text(xs[9] + 2, yy + 10, note, p.fit(note, xs[10] - xs[9] - 4, 6.5))
        yy += 14

    # フッター
    y = 552
    fx = [18, 100, 369, 469, 529, 683, 808]
    for i in range(6):
        p.rect(fx[i], y, fx[i + 1] - fx[i], 26)
    p.text(fx[0] + 3, y + 11, "1/1頁", 9)
    p.text(fx[1] + 8, y + 10, iss["name"], 9)
    p.text(fx[1] + 18, y + 21, f"請求書番号: {ctx.invoice_no}", 8)
    p.text((fx[2] + fx[3]) / 2, y + 10, "お支払予定日", 7.5, "center")
    p.text((fx[2] + fx[3]) / 2, y + 21, ctx.payment_due.strftime("%Y/%m/%d"), 8.5, "center")
    p.text(fx[3] + 3, y + 10, "お振込先銀行", 7.5)
    bank = ctx.bank
    p.text(fx[4] + 3, y + 10, "三菱ＵＦＪ銀行", 8)
    p.text(fx[4] + 3, y + 21, f"{bank.get('三菱UFJ_支店', '')} 普通 {bank.get('三菱UFJ_口座番号', '')}", 8)
    p.text(fx[5] + 3, y + 10, "みずほ銀行", 8)
    p.text(fx[5] + 3, y + 21, f"{bank.get('みずほ_支店', '')}", 8)
    p.text(fx[6] - 3, y + 21, f"普通 {bank.get('みずほ_口座番号', '')}", 8, "right")
    p.c.showPage()


# ---------------------------------------------------------------- 明細一覧
DX = [18, 63, 128, 167, 455, 570, 618, 660, 700, 772, 826]
D_HEADS = ["検収日", "注文番号", "行番号", "品名", "メーカー品番", "単価（円）", "検収数量", "単位", "金額（円）", "税率"]
D_SIZE = 7.5
D_LINE = 9.0
D_TOP = 50
D_BOTTOM = 555


def _section_bar(p: _Pdf, title: str):
    p.rect(18, 15, 808, 5, fill=black, stroke=False)
    p.rect(18, 15, 157, 26, fill=black, stroke=False)
    p.text(50, 31, title, 9, color=white)


def _detail_rows(p: _Pdf, items: list[LineItem]):
    rows = []
    for it in items:
        name_lines = p.wrap(it.name, DX[4] - DX[3] - 4, D_SIZE)
        part_lines = p.wrap(it.maker_part, DX[5] - DX[4] - 4, D_SIZE)
        n = max(len(name_lines), len(part_lines))
        rows.append((it, name_lines, part_lines, n * D_LINE + 2))
    return rows


def _draw_details(p: _Pdf, inv: CompanyInvoice):
    rows = _detail_rows(p, inv.items + inv.fees)
    total_h = 14
    # ページ割り
    pages, cur, y = [], [], D_TOP + 12
    for r in rows:
        if y + r[3] > D_BOTTOM:
            pages.append(cur)
            cur, y = [], D_TOP + 12
        cur.append(r)
        y += r[3]
    if y + total_h > D_BOTTOM and cur:
        pages.append(cur)
        cur = []
    pages.append(cur)

    for pi, page_rows in enumerate(pages):
        _section_bar(p, "ご請求対象一覧")
        for i, h in enumerate(D_HEADS):
            p.rect(DX[i], D_TOP, DX[i + 1] - DX[i], 12, fill=black, stroke=False)
            p.text((DX[i] + DX[i + 1]) / 2, D_TOP + 9, h, 7.5, "center", color=white)
        y = D_TOP + 12
        for it, name_lines, part_lines, h in page_rows:
            for i in range(10):
                p.rect(DX[i], y, DX[i + 1] - DX[i], h, lw=0.4)
            base = y + D_LINE - 1
            p.text(DX[0] + 2, base, it.date, D_SIZE)
            p.text(DX[1] + 2, base, it.order_no, D_SIZE)
            p.text(DX[2] + 2, base, it.line_no, D_SIZE)
            for k, s in enumerate(name_lines):
                p.text(DX[3] + 2, base + k * D_LINE, s, D_SIZE)
            for k, s in enumerate(part_lines):
                p.text(DX[4] + 2, base + k * D_LINE, s, D_SIZE)
            p.text(DX[6] - 2, base, num(it.unit_price), D_SIZE, "right")
            p.text((DX[6] + DX[7]) / 2, base, str(it.qty), D_SIZE, "center")
            p.text((DX[7] + DX[8]) / 2, base, it.unit, p.fit(it.unit, DX[8] - DX[7] - 2, D_SIZE), "center")
            p.text(DX[9] - 2, base, num(it.amount), D_SIZE, "right")
            p.text(DX[10] - 2, base, str(it.tax_rate), D_SIZE, "right")
            y += h
        if pi == len(pages) - 1:
            p.rect(DX[5] + 20, y, DX[8] - DX[5] - 20, 12, fill=black, stroke=False)
            p.text((DX[5] + 20 + DX[8]) / 2, y + 9, "合計金額（税抜き）円", 7.5, "center", color=white)
            p.rect(DX[8], y, DX[10] - DX[8], 12, lw=0.4)
            p.text(DX[10] - 2, y + 9, num(inv.subtotal), D_SIZE, "right")
        p.text(PAGE_W / 2, 572, f"{pi + 1} / {len(pages)} ページ", 7, "center")
        p.c.showPage()


# ---------------------------------------------------------------- 手数料合計
def _draw_fee_summary(p: _Pdf, inv: CompanyInvoice, ctx: RenderContext):
    _section_bar(p, "支払代行手数料合計")
    xs = [18, 63, 350, 477]
    heads = ["検収日", "企業名", "合計金額（税抜き）円"]
    for i, h in enumerate(heads):
        p.rect(xs[i], D_TOP, xs[i + 1] - xs[i], 12, fill=black, stroke=False)
        p.text(xs[i] + 2, D_TOP + 9, h, 7.5, color=white)
    y = D_TOP + 12
    if not inv.fees:
        # 手数料の対象明細が無い会社は「対象無し」と表示する
        p.text(xs[0], y + 20, ctx.fee.get("none_text", "対象無し"), 8)
    else:
        for i in range(3):
            p.rect(xs[i], y, xs[i + 1] - xs[i], 11, lw=0.4)
        p.text(xs[0] + 2, y + 8.5, ctx.closing.strftime("%Y%m%d"), D_SIZE)
        p.text(xs[1] + 2, y + 8.5, inv.name, D_SIZE)
        p.text(xs[3] - 2, y + 8.5, num(inv.fee_total), D_SIZE, "right")
    p.text(PAGE_W / 2, 572, "1 / 1 ページ", 7, "center")
    p.c.showPage()


def render_invoice(inv: CompanyInvoice, ctx: RenderContext) -> bytes:
    buf = io.BytesIO()
    p = _Pdf(buf)
    p.c.setTitle(f"請求書 {inv.name} {ctx.closing:%Y年%m月}")
    p.c.setAuthor(ctx.issuer["name"])
    _draw_cover(p, inv, ctx)
    _draw_details(p, inv)
    _draw_fee_summary(p, inv, ctx)
    p.c.save()
    return buf.getvalue()
