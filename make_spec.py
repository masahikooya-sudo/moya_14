"""仕様書（Excel）を出力する。

使い方:
    python make_spec.py [-o 仕様書.xlsx]
"""
import argparse
from pathlib import Path

from invoice_tool import ROOT, load_settings
from invoice_tool.spec import build_spec


def main():
    ap = argparse.ArgumentParser(description="請求書発行ツールの仕様書をExcelで出力")
    ap.add_argument("-o", "--out", default="仕様書_請求書発行ツール.xlsx")
    a = ap.parse_args()
    out = Path(a.out)
    out.write_bytes(build_spec(load_settings(), ROOT / "config" / "companies.csv"))
    print(f"仕様書を出力しました: {out.resolve()}")


if __name__ == "__main__":
    main()
