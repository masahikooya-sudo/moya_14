"""先方提出用「ご請求明細データ_yyyymm.xlsx」の作成。

既存の提出ファイル（ご請求明細データ_202611.xlsx, 4,214行）と元データ（OrderDL_20261130151500.xlsx, 3,122行）
を突き合わせて確認したルール:
  * 検収単価は1円未満切り捨ての整数で出力し、小数点以下は表示しない（#,##0）。
  * 列は元データの 51 列（サプライヤ企業コード・サプライヤ企業名・管理項目名４・管理項目データ内容４ を除く）。
    見出しの「管理項目名１〜３（明細）」は「管理項目コード１〜３（明細）」、「検収日」は「検収承認完了日」に変える。
  * 行は 商品明細（全行）→ 手数料行（手数料対象の仕入先の明細ごとに1行）の順。
    それぞれ元データの並びのまま 検収日 の昇順に並べ替える（同じ日付は元の順番を保つ）。
  * 手数料行は元の明細行をコピーし、次の列だけ置き換える:
      検収単価=検収金額=手数料（検収金額×1% 切り捨て）、検収数量=1、課税区分=課税（税抜き）、消費税率=10、
      メーカー品番="-"、品名="手数料（検収金額の1%)"、カタログ品番=0、単位="式"、サプライヤ分類1〜3コード/名=0
  * 管理項目（開発WBS）: 元データの 管理項目データ内容１〜４ が入っている明細は
      管理項目コード１ = 各データ内容の先頭コードを「-」でつないだもの（例: C03031-HE-1TF-000）
      管理項目データ内容１ = データ内容１のコードを除いた名称（先頭29文字）
    とし、管理項目コード２・３、データ内容２・３は空欄。入っていない明細はすべて空欄。
"""
from __future__ import annotations

import io
import math

import pandas as pd

from .billing import floor_yen
from openpyxl import Workbook
from openpyxl.styles import Border, Font, PatternFill, Side

RENAME = {
    "管理項目名１（明細）": "管理項目コード１（明細）",
    "管理項目名２（明細）": "管理項目コード２（明細）",
    "管理項目名３（明細）": "管理項目コード３（明細）",
    "検収日": "検収承認完了日",
}
OUT_COLUMNS = [
    "バイヤ企業コード", "バイヤ企業名", "組織１－コード", "組織１－名称", "組織２－コード", "組織２－名称",
    "組織３－コード", "組織３－名称", "案件番号", "明細番号", "テンプレートコード", "テンプレート名称",
    "検収単価", "検収数量", "検収金額", "課税区分", "消費税率", "メーカー品番", "品名", "カタログ品番", "単位",
    "サプライヤ分類1コード", "サプライヤ分類1名", "サプライヤ分類2コード", "サプライヤ分類2名",
    "サプライヤ分類3コード", "サプライヤ分類3名", "依頼者ID", "依頼者名", "納入先コード", "納入先名",
    "納入先企業名", "納入先郵便番号", "納入先住所", "納入先部門", "納入先担当者", "納入先TEL（外線）",
    "勘定科目コード", "勘定科目名", "原価センターコード", "原価センター名",
    "管理項目コード１（明細）", "管理項目データ内容１（明細）", "管理項目コード２（明細）", "管理項目データ内容２（明細）",
    "管理項目コード３（明細）", "管理項目データ内容３（明細）", "検収承認完了日", "締め処理実行日", "計上年月", "ステータス名",
]
INT_COLS = {"検収単価", "検収数量", "検収金額", "消費税率"}
FMT = {
    "検収単価": "#,##0_);[Red]\\(#,##0\\)", "消費税率": "#,##0.00;[Red]#,##0.00",
    "検収数量": "#,##0_);[Red]\\(#,##0\\)", "検収金額": "#,##0_);[Red]\\(#,##0\\)",
}
WBS = ["管理項目コード１（明細）", "管理項目データ内容１（明細）", "管理項目コード２（明細）",
       "管理項目データ内容２（明細）", "管理項目コード３（明細）", "管理項目データ内容３（明細）"]


def _wbs(src: pd.Series, name_len: int) -> list:
    vals = [str(src.get(f"管理項目データ内容{n}（明細）", "")).strip() for n in "１２３４"]
    if not vals[0]:
        return [None, "", None, None, None, None]
    code = "-".join(v.split(" ", 1)[0] for v in vals if v)
    name = vals[0].split(" ", 1)[1] if " " in vals[0] else ""
    return [code, name[:name_len], None, None, None, None]


def build_rows(df: pd.DataFrame, settings: dict) -> list[dict]:
    fee = settings["fee"]
    dcfg = settings.get("detail_excel", {})
    name_len = int(dcfg.get("wbs_name_max_len", 29))
    targets = set(fee["target_supplier_codes"])
    src = df.rename(columns=RENAME).reset_index(drop=True)
    date = pd.to_datetime(src["検収承認完了日"], format="mixed")
    src = src.assign(_d=date).sort_values("_d", kind="stable")

    items, fees = [], []
    for _, r in src.iterrows():
        row = {c: r.get(c, "") for c in OUT_COLUMNS}
        for c in INT_COLS:
            row[c] = floor_yen(row[c])  # 検収単価は1円未満切り捨て（他の列は元々整数）
        row.update(dict(zip(WBS, _wbs(df.loc[r.name], name_len))))
        items.append(row)
        if fee["enabled"] and str(r["サプライヤ企業コード"]).strip() in targets:
            amount = math.floor(row["検収金額"] * fee["rate"] + 1e-9)
            f = dict(row)
            f.update({
                "検収単価": amount, "検収数量": 1, "検収金額": amount,
                "課税区分": dcfg.get("fee_tax_category", "課税（税抜き）"), "消費税率": int(fee["tax_rate"]),
                "メーカー品番": "-", "品名": fee["item_name"], "カタログ品番": 0, "単位": fee["unit"],
                "サプライヤ分類1コード": 0, "サプライヤ分類1名": 0, "サプライヤ分類2コード": 0,
                "サプライヤ分類2名": 0, "サプライヤ分類3コード": 0, "サプライヤ分類3名": 0,
            })
            fees.append(f)
    return items + fees


def build_detail_excel(df: pd.DataFrame, settings: dict) -> bytes:
    dcfg = settings.get("detail_excel", {})
    rows = build_rows(df, settings)
    wb = Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    font = Font(name="Meiryo UI", size=11)
    thin = Side(style="thin")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)
    head_fill = PatternFill("solid", fgColor=dcfg.get("header_color", "E2EFDA"))
    hi_fill = PatternFill("solid", fgColor="FFFF00")
    highlight = set(dcfg.get("highlight_columns", ["検収単価", "検収金額", "検収承認完了日"]))
    bold = set(dcfg.get("bold_columns", ["検収承認完了日"]))
    for c, h in enumerate(OUT_COLUMNS, 1):
        cell = ws.cell(1, c, h)
        cell.font = Font(name="Meiryo UI", size=11, bold=h in bold)
        cell.fill = hi_fill if h in highlight else head_fill
        cell.border = border
    for i, row in enumerate(rows, 2):
        for c, h in enumerate(OUT_COLUMNS, 1):
            cell = ws.cell(i, c, row[h])
            cell.font = font
            cell.border = border
            cell.number_format = FMT.get(h, "@")
    ws.auto_filter.ref = f"A1:{ws.cell(len(rows) + 1, len(OUT_COLUMNS)).coordinate}"
    widths = {"バイヤ企業名": 30, "品名": 40, "納入先住所": 30, "原価センター名": 22, "管理項目データ内容１（明細）": 28}
    for c, h in enumerate(OUT_COLUMNS, 1):
        ws.column_dimensions[ws.cell(1, c).column_letter].width = widths.get(h, 12)
    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


def detail_file_name(settings: dict, closing) -> str:
    fmt = settings.get("detail_excel", {}).get("file_name_format", "ご請求明細データ_{closing:%Y%m}.xlsx")
    return fmt.format(closing=closing)
