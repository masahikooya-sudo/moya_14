"""請求データの集計ロジック（Excel → 会社別請求データ）。

見本PDF（2026年11月締め 5社分）と照合して確認したルール:
  * Excel の全行（ステータス=検収完了）を バイヤ企業コード ごとに請求する。
    検収日が締め月より前の行（遅れ検収分）も含める。
  * サプライヤ企業コードが sd001(Amazon)・MOE02(ミスミ)・MHR50(宮野商工) の明細には
    明細ごとに 検収金額×1% (円未満切り捨て) の支払代行手数料を加算する。
    手数料の税率は元明細の税率に関係なく 10%。
  * 請求額(10%) = 10%明細の合計 + 手数料合計、請求額(8%) = 8%明細の合計、
    請求額(0%) = 非課税明細の合計。
  * 消費税は税率ごとの請求額合計に税率を掛けて円未満切り捨て。
  * 明細一覧は 検収日→注文番号→行番号 の昇順。手数料行は商品明細の後ろに同じ順で並べる。
"""
from __future__ import annotations

import calendar
import datetime as dt
import math
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal
from pathlib import Path

import pandas as pd

REQUIRED_COLUMNS = [
    "バイヤ企業コード", "バイヤ企業名", "案件番号", "明細番号",
    "検収単価", "検収数量", "検収金額", "消費税率",
    "メーカー品番", "品名", "単位", "検収日", "サプライヤ企業コード", "サプライヤ企業名",
]


class InputError(ValueError):
    pass


def _round(value: float, mode: str) -> int:
    if mode == "floor":
        return math.floor(value + 1e-9)
    if mode == "ceil":
        return math.ceil(value - 1e-9)
    if mode == "round":
        return int(Decimal(str(value)).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
    raise ValueError(f"unknown rounding mode: {mode}")


def _tax_amount(base: int, rate: int, mode: str) -> int:
    # 整数演算で誤差を避ける
    num = base * rate
    if mode == "floor":
        return num // 100
    if mode == "ceil":
        return -((-num) // 100)
    return _round(num / 100, "round")


@dataclass
class LineItem:
    date: str          # yyyymmdd
    order_no: str
    line_no: str
    name: str
    maker_part: str
    unit_price: int
    qty: int
    unit: str
    amount: int
    tax_rate: int
    is_fee: bool = False


@dataclass
class CompanyInvoice:
    code: str
    name: str
    items: list[LineItem] = field(default_factory=list)
    fees: list[LineItem] = field(default_factory=list)
    tax_rounding: str = "floor"

    @property
    def fee_total(self) -> int:
        return sum(f.amount for f in self.fees)

    def base_by_rate(self) -> dict[int, int]:
        out = {10: 0, 8: 0, 0: 0}
        for it in self.items + self.fees:
            out[it.tax_rate] = out.get(it.tax_rate, 0) + it.amount
        return out

    def tax_by_rate(self) -> dict[int, int]:
        return {r: _tax_amount(v, r, self.tax_rounding) for r, v in self.base_by_rate().items()}

    @property
    def subtotal(self) -> int:
        return sum(self.base_by_rate().values())

    @property
    def grand_total(self) -> int:
        return self.subtotal + sum(self.tax_by_rate().values())

    @property
    def code_display(self) -> str:
        return f"{self.code[:5]} - {self.code[5:]}" if len(self.code) == 8 else self.code


def floor_yen(v) -> int:
    """1円未満切り捨て（"1234.56" → 1234）。浮動小数の誤差を避けるため Decimal で計算する。"""
    from decimal import ROUND_FLOOR
    return int(Decimal(str(v).replace(",", "").strip()).to_integral_value(rounding=ROUND_FLOOR))


def _to_int(v, col: str, row: int) -> int:
    try:
        f = float(str(v).replace(",", ""))
    except ValueError:
        raise InputError(f"{row}行目: 「{col}」が数値ではありません: {v!r}")
    if f != int(f):
        raise InputError(f"{row}行目: 「{col}」に小数があります: {v!r}")
    return int(f)


def _floor_price(v, row: int) -> int:
    try:
        return floor_yen(v)
    except Exception:
        raise InputError(f"{row}行目: 「検収単価」が数値ではありません: {v!r}")


def _to_date(v, row: int) -> str:
    if isinstance(v, (dt.date, dt.datetime, pd.Timestamp)):
        return v.strftime("%Y%m%d")
    s = str(v).strip()
    for fmt in ("%Y/%m/%d", "%Y-%m-%d", "%Y%m%d", "%Y-%m-%d %H:%M:%S"):
        try:
            return dt.datetime.strptime(s, fmt).strftime("%Y%m%d")
        except ValueError:
            pass
    raise InputError(f"{row}行目: 「検収日」が日付として読めません: {v!r}")


def read_order_excel(path_or_buffer) -> pd.DataFrame:
    df = pd.read_excel(path_or_buffer, dtype=str).fillna("")
    missing = [c for c in REQUIRED_COLUMNS if c not in df.columns]
    if missing:
        raise InputError("Excelに必要な列がありません: " + ", ".join(missing))
    df = df[df["バイヤ企業コード"].str.strip() != ""]
    if df.empty:
        raise InputError("Excelに明細行がありません")
    return df


def build_invoices(df: pd.DataFrame, settings: dict) -> list[CompanyInvoice]:
    fee_cfg = settings["fee"]
    tax_mode = settings["billing"]["tax_rounding"]
    invoices: dict[str, CompanyInvoice] = {}
    for idx, r in df.iterrows():
        row = idx + 2  # Excel上の行番号（ヘッダー=1行目）
        code = r["バイヤ企業コード"].strip()
        inv = invoices.setdefault(code, CompanyInvoice(code, r["バイヤ企業名"].strip(), tax_rounding=tax_mode))
        rate = _to_int(r["消費税率"], "消費税率", row)
        if rate not in (0, 8, 10):
            raise InputError(f"{row}行目: 想定外の消費税率です: {rate}")
        item = LineItem(
            date=_to_date(r["検収日"], row),
            order_no=r["案件番号"].strip(),
            line_no=r["明細番号"].strip(),
            name=r["品名"],
            maker_part=r["メーカー品番"],
            unit_price=_floor_price(r["検収単価"], row),  # 単価は1円未満切り捨て
            qty=_to_int(r["検収数量"], "検収数量", row),
            unit=r["単位"],
            amount=_to_int(r["検収金額"], "検収金額", row),
            tax_rate=rate,
        )
        inv.items.append(item)
        if fee_cfg["enabled"] and r["サプライヤ企業コード"].strip() in fee_cfg["target_supplier_codes"]:
            fee = _round(item.amount * fee_cfg["rate"], fee_cfg["rounding"])
            inv.fees.append(LineItem(
                date=item.date, order_no=item.order_no, line_no=item.line_no,
                name=fee_cfg["item_name"], maker_part="-", unit_price=fee, qty=1,
                unit=fee_cfg["unit"], amount=fee, tax_rate=int(fee_cfg["tax_rate"]), is_fee=True,
            ))
    key = lambda x: (x.date, x.order_no, x.line_no)
    for inv in invoices.values():
        inv.items.sort(key=key)
        inv.fees.sort(key=key)
    return sorted(invoices.values(), key=lambda i: i.code)


def default_closing_date(df: pd.DataFrame) -> dt.date:
    """最も新しい検収日の月末を締め日とする。"""
    latest = max(_to_date(v, 0) for v in df["検収日"])
    d = dt.datetime.strptime(latest, "%Y%m%d").date()
    return d.replace(day=calendar.monthrange(d.year, d.month)[1])


def payment_due_date(closing: dt.date, month_offset: int) -> dt.date:
    m = closing.month - 1 + month_offset
    y, m = closing.year + m // 12, m % 12 + 1
    return dt.date(y, m, calendar.monthrange(y, m)[1])


def load_companies(path: Path) -> dict[str, dict]:
    if not path.exists():
        return {}
    df = pd.read_csv(path, dtype=str).fillna("")
    return {r["バイヤ企業コード"].strip(): r.to_dict() for _, r in df.iterrows()}


def unknown_fee_suppliers(df: pd.DataFrame, fee_cfg: dict) -> pd.DataFrame:
    """「SB C&S取扱品」ではないのに手数料対象コードにも無い仕入先（手数料の付け漏れの可能性）。"""
    kw = fee_cfg.get("sb_supplier_keyword", "SB C&S取扱品")
    m = (~df["サプライヤ企業名"].str.contains(kw, regex=False)
         & ~df["サプライヤ企業コード"].str.strip().isin(fee_cfg["target_supplier_codes"]))
    return df[m]
