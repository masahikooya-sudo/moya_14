"""作成した「ご請求明細データ」と、過去に提出した「ご請求明細データ」を1セルずつ比較する（並行稼働時の検証用）。

使い方:
    python verify_detail_sample.py OrderDL_xxx.xlsx 提出済み_ご請求明細データ_yyyymm.xlsx
"""
import io
import sys

import pandas as pd

from invoice_tool import build_detail


def norm(df: pd.DataFrame) -> pd.DataFrame:
    df = df.fillna("").astype(str)
    return df.apply(lambda s: s.str.replace(r"\.0$", "", regex=True))


def main():
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    _, data = build_detail(sys.argv[1])
    ours = norm(pd.read_excel(io.BytesIO(data), dtype=object))
    theirs = norm(pd.read_excel(sys.argv[2], dtype=object))
    print(f"行数: 作成={len(ours)} / 提出済み={len(theirs)}、列数: 作成={ours.shape[1]} / 提出済み={theirs.shape[1]}")
    if list(ours.columns) != list(theirs.columns):
        print("NG 列見出しが異なります:", [(a, b) for a, b in zip(ours.columns, theirs.columns) if a != b])
        sys.exit(1)
    if len(ours) != len(theirs):
        print("NG 行数が異なります")
        sys.exit(1)
    diff = (ours.values != theirs.values)
    n = int(diff.sum())
    if n == 0:
        print(f"OK 全 {ours.size:,} セルが一致しました（並び順・手数料行・管理項目の変換を含む）")
        return
    print(f"NG {n} セルが不一致")
    for r, c in list(zip(*diff.nonzero()))[:20]:
        print(f"  {r + 2}行目 {ours.columns[c]}: 作成={ours.iat[r, c]!r} / 提出済み={theirs.iat[r, c]!r}")
    sys.exit(1)


if __name__ == "__main__":
    main()
