#!/usr/bin/env python3
"""ops/効果測定ログ.csv を作業区分別に集計し、報告書作成時間比などの KPI を表示する。
使い方: python3 ops/集計.py [ログCSV]
"""
import csv
import sys
from collections import defaultdict
from pathlib import Path

LOG = Path(__file__).resolve().parent / "効果測定ログ.csv"


def main(path=LOG):
    agg = defaultdict(lambda: [0.0, 0.0, 0, 0])
    with open(path, encoding="utf-8-sig", newline="") as f:
        for r in csv.DictReader(f):
            try:
                base, act = float(r["従来想定時間(h)"]), float(r["実績時間(h)"])
            except (ValueError, KeyError):
                continue
            a = agg[r["作業区分"]]
            a[0] += base
            a[1] += act
            a[2] += 1
            a[3] += int(r.get("照査指摘A") or 0)
    print("| 作業区分 | 件数 | 従来想定(h) | 実績(h) | 時間比 | 削減(h) | 照査指摘A |")
    print("|---|---:|---:|---:|---:|---:|---:|")
    tb = ta = 0.0
    for k, (b, a, n, ea) in sorted(agg.items()):
        tb += b
        ta += a
        print(f"| {k} | {n} | {b:.1f} | {a:.1f} | {a / b if b else 0:.2f} | {b - a:.1f} | {ea} |")
    if tb:
        print(f"| **合計** | | {tb:.1f} | {ta:.1f} | {ta / tb:.2f} | {tb - ta:.1f} | |")


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        _s.reconfigure(encoding="utf-8")
    main(Path(sys.argv[1]) if len(sys.argv) > 1 else LOG)
