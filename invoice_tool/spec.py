"""システム仕様書（Excel）の出力。

設定ファイル（config/settings.toml）と会社マスタ（config/companies.csv）の現在値を読み込んで
仕様書を作るため、設定を変えた後に出力し直せば仕様書も最新になる。
"""
from __future__ import annotations

import datetime as dt
import io
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from .billing import REQUIRED_COLUMNS, load_companies

FONT = "Meiryo UI"
HEAD_FILL = PatternFill("solid", fgColor="1F3864")
SUB_FILL = PatternFill("solid", fgColor="D9E1F2")
WARN_FILL = PatternFill("solid", fgColor="FFF2CC")
THIN = Side(style="thin", color="A6A6A6")
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
WRAP = Alignment(wrap_text=True, vertical="top")

INPUT_COLUMN_USE = {
    "サプライヤ企業コード": "sd001 / MOE02 / MHR50 の場合に支払代行手数料の対象",
    "バイヤ企業コード": "請求先の単位（1コード = 1請求書）。表紙の販社コード（5桁 - 3桁）",
    "バイヤ企業名": "表紙の宛名（会社マスタに請求先名があればそちらを優先）、手数料合計ページの企業名",
    "案件番号": "明細一覧の「注文番号」。並び順の第2キー",
    "明細番号": "明細一覧の「行番号」。並び順の第3キー",
    "検収単価": "明細一覧の「単価（円）」、ご請求明細データの「検収単価」。小数がある場合は1円未満切り捨て",
    "検収数量": "明細一覧の「検収数量」。整数であること",
    "検収金額": "明細一覧の「金額（円）」、請求額・手数料計算の基準",
    "消費税率": "10 / 8 / 0 のいずれか。税率別の請求額・消費税に集計",
    "メーカー品番": "明細一覧の「メーカー品番」",
    "品名": "明細一覧の「品名」（長い場合は折り返して全文表示）",
    "単位": "明細一覧の「単位」",
    "検収日": "明細一覧の「検収日」(yyyymmdd)。並び順の第1キー。締め日の自動判定に使用",
    "サプライヤ企業名": "手数料対象コードの確認用（「SB C&S取扱品」を含まないのに対象コードに無い場合は注意を表示）",
}


def _sheet(wb: Workbook, title: str, headers: list[str], rows: list[list], widths: list[int],
           note: str | None = None):
    ws = wb.create_sheet(title)
    r0 = 1
    ws.cell(1, 1, title).font = Font(name=FONT, size=14, bold=True)
    r0 = 2
    if note:
        ws.cell(2, 1, note).font = Font(name=FONT, size=9, color="595959")
        r0 = 3
    r0 += 1
    for c, h in enumerate(headers, 1):
        cell = ws.cell(r0, c, h)
        cell.font = Font(name=FONT, bold=True, color="FFFFFF")
        cell.fill = HEAD_FILL
        cell.border = BORDER
        cell.alignment = Alignment(vertical="center", wrap_text=True)
    for i, row in enumerate(rows, r0 + 1):
        warn = bool(row and isinstance(row[-1], str) and row[-1].startswith("⚠"))
        for c, v in enumerate(row, 1):
            cell = ws.cell(i, c, v)
            cell.font = Font(name=FONT, size=10)
            cell.border = BORDER
            cell.alignment = WRAP
            if warn:
                cell.fill = WARN_FILL
    for c, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(c)].width = w
    ws.freeze_panes = ws.cell(r0 + 1, 1)
    ws.sheet_view.showGridLines = False
    return ws


def build_spec(settings: dict, companies_csv: Path, version_date: dt.date | None = None) -> bytes:
    version_date = version_date or dt.date.today()
    iss, bil, fee = settings["issuer"], settings["billing"], settings["fee"]
    pct = f"{fee['rate'] * 100:g}%"
    rnd = {"floor": "円未満切り捨て", "round": "円未満四捨五入", "ceil": "円未満切り上げ"}
    wb = Workbook()
    wb.remove(wb.active)

    # 1. 概要
    _sheet(wb, "1_概要", ["項目", "内容"], [
        ["システム名", "横河G 請求書PDF 一括発行ツール"],
        ["目的", "パーチェスワンの検収データ（Excel）から、バイヤ企業（横河G各社）ごとの請求書PDFを一括作成する"],
        ["発行元", f"{iss['name']} {iss['department']}"],
        ["入力", "OrderDL_*.xlsx（パーチェスワンの検収データダウンロード。1シート目・1行目が見出し）"],
        ["出力", "バイヤ企業コードごとの請求書PDF（A4横、全社分ZIPで一括ダウンロード可）、押印申請用 請求書一括PDF、先方提出用 ご請求明細データ_yyyymm.xlsx、照合結果.xlsx（ダブルチェック結果）"],
        ["PDFの構成", "① 請求書（表紙） ② ご請求対象一覧（明細＋手数料明細） ③ 支払代行手数料合計"],
        ["押印申請用 一括PDF", "全社分の請求書（表紙）のみを会社コード順に1社1ページで1ファイルにまとめたもの。ご請求対象一覧・支払代行手数料合計は含まない。各社PDFの表紙ページをそのまま取り出すため送付物と同一内容。ファイル名: 押印申請用_請求書一括_締め日(yyyymmdd).pdf。会社ごとのしおり付き"],
        ["動作環境", "Windows / Mac / Linux、Python 3.11以上。必要ライブラリは requirements.txt（start.bat 起動時に自動インストール）"],
        ["処理の流れ", "① Excelアップロード → ② 入力チェック → ③ 会社別に集計・PDF作成 → ④ 出力PDFを読み直して元Excelと照合（ダブルチェック） → ⑤ 結果確認・ダウンロード"],
        ["操作方法（Web画面）", "start.bat をダブルクリック、または「python -m streamlit run app.py」→ Excelをアップロード → ダブルチェックのOK/NGと結果一覧を確認 → ZIP・押印申請用一括PDF・ご請求明細データ・照合結果をダウンロード"],
        ["操作方法（コマンド）", "python generate.py OrderDL_xxx.xlsx -o output [--closing YYYY-MM-DD] [--created YYYY-MM-DD]（各社PDF・押印申請用一括PDF・ご請求明細データ・照合結果.xlsxを出力。NG時は終了コード1）"],
        ["ダブルチェック", "詳細は「5_ダブルチェック」シート。PDF作成後に自動で、出力したPDFを読み直して元Excelと照合（明細件数・明細1行ずつの金額・手数料・表紙の請求額/消費税/合計・PDFの有無・全社総額）。結果はOK/NGで表示し、照合結果.xlsx に出力。後から行う場合: python crosscheck.py OrderDL_xxx.xlsx output"],
        ["既存のご請求明細データとの照合（並行稼働時）", "python verify_detail_sample.py OrderDL_xxx.xlsx 提出済みのご請求明細データ.xlsx （全セルを比較）"],
        ["既存システムPDFとの照合（並行稼働時）", "python verify_samples.py OrderDL_xxx.xlsx 既存PDF... （表紙の金額6項目と明細行数を比較）"],
        ["設定ファイル", "config/settings.toml（発行元・計算ルール・文言）、config/companies.csv（会社別の請求先名・振込先口座）"],
        ["仕様書の出力", "python make_spec.py（設定の現在値を反映して出力）、またはWeb画面の「仕様書をダウンロード」"],
        ["検証実績", "2026年11月締めデータ（3,122行・10社）で、既存システム出力PDF 5社分（横河電機・横河エコサイクルソリューションズ・アムニモ・横河パイオニックス・横河デジタル）と表紙金額・明細行数が一致。手数料なしの「対象無し」表示は既存PDF（横河電機健康保険組合 2026/10/01）と同形式"],
        ["未確定事項", "① 会社マスタの振込先口座が未設定の会社（7_会社マスタの黄色行） ② 請求書番号の採番ルール（現在は仮ルール） ③ 出力ファイル名の命名ルール（現在は仮ルール）"],
        ["仕様書出力日", version_date.strftime("%Y/%m/%d")],
    ], [24, 100])

    # 2. 入力項目
    _sheet(wb, "2_入力項目", ["No", "列名（Excel見出し）", "必須", "用途"],
           [[i, c, "○", INPUT_COLUMN_USE.get(c, "")] for i, c in enumerate(REQUIRED_COLUMNS, 1)]
           + [[len(REQUIRED_COLUMNS) + 1, "上記以外の列", "－", "使用しない（あっても無視）"]],
           [6, 26, 8, 90],
           note="見出し名で列を特定するため、列の順番が変わっても動作します。必須列が無い場合はエラーになります。")

    # 3. 計算ルール
    _sheet(wb, "3_計算ルール", ["No", "項目", "ルール", "設定キー"], [
        [1, "請求単位", "Excelの全行をバイヤ企業コードごとに集計し、1社1請求書とする", "－"],
        [2, "請求対象期間", "Excelに含まれる行はすべて請求に含める（締め月より前の検収日の行も含む）。締め月以外の行がある場合は画面に注意を表示", "－"],
        [3, "支払代行手数料の対象", f"サプライヤ企業コード（AZ列）が {' / '.join(fee['target_supplier_codes'])} の明細（sd001=アマゾン、MOE02=ミスミ、MHR50=宮野商工）。SB C&S取扱品以外なのに対象コードに無い仕入先があれば画面に注意を表示", "fee.target_supplier_codes"],
        [4, "支払代行手数料の金額", f"明細1行ごとに 検収金額 × {pct}、{rnd[fee['rounding']]}", "fee.rate / fee.rounding"],
        [5, "手数料の税率", f"元明細の税率（8%・0%を含む）に関係なく {fee['tax_rate']}%", "fee.tax_rate"],
        [6, "手数料の明細表記", f"品名「{fee['item_name']}」、メーカー品番「-」、単価＝金額＝手数料、数量 1、単位「{fee['unit']}」", "fee.item_name / fee.unit"],
        [7, "請求額（10%）", "税率10%の明細合計 ＋ 支払代行手数料合計", "－"],
        [8, "請求額（8%）", "税率8%（軽減税率）の明細合計", "－"],
        [9, "請求額（0%）", "税率0%（非課税）の明細合計", "－"],
        [10, "消費税", f"税率ごとの請求額 × 税率、{rnd[bil['tax_rounding']]}（明細ごとではなく税率ごとに1回計算）", "billing.tax_rounding"],
        [11, "合計請求額（税込）", "請求額(10%)＋請求額(8%)＋請求額(0%)＋消費税(10%)＋消費税(8%)", "－"],
        [12, "明細一覧の並び順", "商品明細を 検収日→注文番号→行番号 の昇順。その後ろに手数料行を同じ順で並べる", "－"],
        [13, "合計金額（税抜き）", "明細一覧の最終ページに、商品明細＋手数料の合計を表示（＝請求額の合計）", "－"],
        [14, "締め日", "既定は最も新しい検収日の月末。画面・コマンドで変更可", "－"],
        [15, "作成日", "既定は締め日。画面・コマンドで変更可", "－"],
        [16, "お支払予定日", f"締め日の {bil['payment_month_offset']} か月後の月末", "billing.payment_month_offset"],
        [17, "請求書番号", f"書式「{bil['invoice_no_format']}」= 締め日(yymmdd)＋発行時刻(HHMM, 日本時間)＋会社コード順の連番(2桁)", "billing.invoice_no_format"],
        [18, "出力ファイル名", f"書式「{bil['file_name_format']}」。ファイル名に使えない文字は「_」に置換", "billing.file_name_format"],
        [19, "手数料の対象が無い会社", f"支払代行手数料合計ページに見出しのみ表示し、その下に「{fee.get('none_text', '対象無し')}」と表示", "fee.none_text"],
        [20, "入力チェック", "必須列の欠落、単価・数量・金額の非数値／小数、税率が10・8・0以外、日付として読めない検収日はエラーとして発行を中止", "－"],
    ], [6, 22, 90, 28])

    # 4. 帳票レイアウト
    _sheet(wb, "4_帳票レイアウト", ["ページ", "表示項目", "内容・データ元"], [
        ["① 請求書（表紙）", "販社コード", "バイヤ企業コード（例: 72526000 → 72526 - 000）"],
        ["", "宛名", "会社マスタの請求先名（未登録時はExcelのバイヤ企業名）＋「御中」"],
        ["", "請求額（10%/8%/0%）・消費税（10%/8%）・合計請求額(税込)", "計算ルール No.7〜11"],
        ["", "作成日", "計算ルール No.15"],
        ["", "発行元情報", f"{iss['name']} / {iss['address1']} {iss['address2']} / {iss['department']} / 担当営業 {iss['sales_rep']} / TEL {iss['tel']} / FAX {iss['fax']} / 登録番号 {iss['registration_no']}"],
        ["", "印影", f"角印 {iss.get('seal_image', '')}、担当印 {iss.get('stamp_image', '')}（画像が無い場合は印影なし）"],
        ["", "請求書番号", "計算ルール No.17"],
        ["", "明細行", f"税率ごとに1行（金額0の税率は省略）。日付=締め日(yymmdd)、商品名「{bil['summary_item_name']}」、数量1、税区分 10/08/00、摘要「{bil['summary_note']}」"],
        ["", "フッター", "頁、発行元名、請求書番号、お支払予定日、お振込先銀行（三菱UFJ銀行・みずほ銀行の支店・口座番号＝会社マスタ）"],
        ["② ご請求対象一覧", "列", "検収日 / 注文番号 / 行番号 / 品名 / メーカー品番 / 単価（円） / 検収数量 / 単位 / 金額（円） / 税率"],
        ["", "行", "商品明細 → 手数料明細（計算ルール No.12）。品名・メーカー品番は折り返して全文表示"],
        ["", "最終行", "合計金額（税抜き）円"],
        ["", "ページ番号", "「n / N ページ」（この一覧の中での通し番号）"],
        ["③ 支払代行手数料合計", "列", "検収日（＝締め日 yyyymmdd） / 企業名 / 合計金額（税抜き）円"],
        ["", "手数料が無い場合", "計算ルール No.19"],
        ["共通", "用紙・フォント", "A4横。フォントは「MS 明朝」（Windows標準の msmincho.ttc を使用しPDFに埋め込み）。MS 明朝が無い環境では代替の明朝体（IPA明朝等）で作成し、画面の「注意」欄に表示。候補は settings.toml の [font] で変更可"],
    ], [22, 34, 90])

    # 4b. ご請求明細データ
    _sheet(wb, "4b_ご請求明細データ", ["No", "項目", "仕様"], [
        [1, "目的", "先方へ請求書と合わせて提出する、全社分の請求明細データ（Excel）"],
        [2, "ファイル名", "ご請求明細データ_yyyymm.xlsx（yyyymm = 締め年月。書式は detail_excel.file_name_format）"],
        [3, "シート・書式", "Sheet1 の1シート。フォント Meiryo UI 11pt、罫線あり、見出し行にオートフィルタ。見出しは薄緑（検収単価・検収金額・検収承認完了日は黄色、検収承認完了日は太字）"],
        [4, "列（51列）", "元データの列から サプライヤ企業コード・サプライヤ企業名・管理項目名４・管理項目データ内容４ を除いたもの。見出し「管理項目名１〜３（明細）」→「管理項目コード１〜３（明細）」、「検収日」→「検収承認完了日」"],
        [5, "行の構成", "商品明細（元データ全行）の後ろに、手数料行（手数料対象の明細1行につき1行）を付ける"],
        [6, "並び順", "商品明細・手数料行それぞれ、元データの並びのまま検収承認完了日の昇順（同じ日付は元データの順番）"],
        [7, "手数料行", f"元の明細行をコピーし、検収単価＝検収金額＝手数料（検収金額×{pct}、{rnd[fee['rounding']]}）、検収数量 1、課税区分「課税（税抜き）」、消費税率 {fee['tax_rate']}、メーカー品番「-」、品名「{fee['item_name']}」、カタログ品番 0、単位「{fee['unit']}」、サプライヤ分類1〜3コード・名 0 に置き換え"],
        [8, "管理項目（開発WBS）", "元データの管理項目データ内容１〜４がある明細: 管理項目コード１ = 各データ内容の先頭コードを「-」でつないだもの（例 C03031-HE-1TF-000）、管理項目データ内容１ = データ内容１からコードを除いた名称の先頭29文字。コード２・３、データ内容２・３は空欄。データが無い明細はすべて空欄"],
        [9, "数値の書式", "検収単価（M列）は1円未満切り捨ての整数で #,##0（小数点以下を表示しない）。検収数量・検収金額 #,##0、消費税率 #,##0.00（いずれもマイナスは赤）。その他の列は文字列"],
        [10, "検証実績", "2026年11月締めデータで、提出済みの ご請求明細データ_202611.xlsx（4,214行×51列 = 214,914セル）と全セル一致（verify_detail_sample.py）"],
    ], [6, 22, 110])

    # 5. ダブルチェック
    _sheet(wb, "5_ダブルチェック", ["No", "対象", "チェック項目", "元Excel側（期待値）", "PDF側（印字値）"], [
        [1, "会社ごと", "PDFの有無", "Excelにあるバイヤ企業コード", "出力PDF（ファイル名先頭8桁で対応付け）"],
        [2, "会社ごと", "明細件数", "Excelの行数", "ご請求対象一覧の商品明細行数"],
        [3, "会社ごと", "明細金額合計", "検収金額の合計", "商品明細の金額（円）の合計"],
        [4, "会社ごと", "明細1行ずつの一致", "（案件番号, 明細番号, 検収金額）の組", "（注文番号, 行番号, 金額）の組"],
        [5, "会社ごと", "手数料件数", "手数料対象の明細数", "手数料行の数"],
        [6, "会社ごと", "手数料合計（明細一覧）", f"対象明細の 検収金額×{pct}（{rnd[fee['rounding']]}）の合計", "手数料行の金額合計"],
        [7, "会社ごと", "手数料合計（支払代行手数料合計ページ）", "同上", "支払代行手数料合計ページの金額"],
        [8, "会社ごと", "「対象無し」表示", "手数料対象が0件", "支払代行手数料合計ページに「対象無し」"],
        [9, "会社ごと", "明細一覧の合計金額（税抜き）", "明細金額合計＋手数料合計", "一覧最終行の合計金額"],
        [10, "会社ごと", "表紙 請求額(10%/8%/0%)", "税率別合計（10%は手数料込み）", "表紙の請求額欄"],
        [11, "会社ごと", "表紙 消費税(10%/8%)", "税率別請求額×税率（切り捨て）", "表紙の消費税欄"],
        [12, "会社ごと", "表紙 合計請求額(税込)", "請求額＋消費税", "表紙の合計請求額欄"],
        [13, "会社ごと", "表紙と一覧の整合", "表紙の請求額(10%+8%+0%)", "明細一覧の合計金額（税抜き）"],
        [14, "全社", "総額の一致", "Excel全行の検収金額合計", "全PDFの明細金額合計"],
        [15, "押印申請用", "ページ数", "会社数", "押印申請用 一括PDFのページ数"],
        [16, "押印申請用", "表紙の同一性", "各社請求書PDFの表紙", "一括PDFの各ページ（会社コード順・内容が一致すること）"],
        [17, "ご請求明細データ", "行数", "Excel行数＋手数料対象行数", "ご請求明細データの行数"],
        [18, "ご請求明細データ", "手数料行数", "手数料対象コードの行数", "品名が手数料の行数"],
        [19, "ご請求明細データ", "明細1行ずつの一致", "（案件番号, 明細番号, 検収金額）の組", "手数料以外の行の同じ組"],
        [20, "ご請求明細データ", "会社別の検収金額合計", "明細金額合計＋手数料合計", "会社別の検収金額合計"],
        [21, "ご請求明細データ", "請求書PDFとの一致", "請求書PDFの合計金額（税抜き）", "会社別の検収金額合計"],
    ], [6, 10, 34, 40, 40],
           note=("PDF作成後に自動実行。照合値は作成処理とは別のコードで元Excelから計算し、PDFに印字された数字を読み取って比較する。"
                 "結果は画面にOK/NG表示し、照合結果.xlsx（サマリー／チェック明細）に出力。NGがある場合は送付前に確認すること。"))

    # 6. 設定項目
    desc = {
        "issuer": "発行元情報", "billing": "請求書の共通設定", "fee": "支払代行手数料",
    }
    rows = []
    for sec, vals in settings.items():
        for k, v in vals.items():
            rows.append([f"[{sec}]", k, str(v), desc.get(sec, "")])
    _sheet(wb, "6_設定項目", ["セクション", "キー", "現在値", "区分"], rows, [14, 30, 60, 20],
           note="config/settings.toml の現在値です。値を変更すると次回の発行から反映されます。")

    # 6. 会社マスタ
    comp = load_companies(companies_csv)
    cols = ["バイヤ企業コード", "請求先名", "三菱UFJ_支店", "三菱UFJ_口座番号", "みずほ_支店", "みずほ_口座番号"]
    rows = []
    for code, r in sorted(comp.items()):
        ok = r.get("三菱UFJ_口座番号") and r.get("みずほ_口座番号")
        rows.append([r.get(c, "") for c in cols] + ["設定済" if ok else "⚠ 振込先口座が未設定"])
    _sheet(wb, "7_会社マスタ", cols + ["状態"], rows, [16, 36, 18, 16, 16, 16, 22],
           note="config/companies.csv の現在値です。未設定の会社は請求書の口座欄が空欄になります（黄色の行）。")

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()
