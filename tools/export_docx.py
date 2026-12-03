#!/usr/bin/env python3
"""Markdown 原稿を Word（.docx）に変換する（pandoc が必要）。

使い方:
  python3 tools/export_docx.py 05_報告書/第3章_線形検討.md [-o 出力.docx]
  複数ファイルを渡すと1つの .docx に結合する（章順にファイル名を並べる）。

事務所の書式（フォント・余白・見出しスタイル）を使う場合は
templates/報告書/reference.docx を置く（pandoc --reference-doc として使用）。
作り方: pandoc -o templates/報告書/reference.docx --print-default-data-file reference.docx
        → Word で開いてスタイルを事務所書式に変更して保存
"""
import argparse
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
REFERENCE = ROOT / "templates" / "報告書" / "reference.docx"
COMMENT = re.compile(r"<!--.*?-->", re.S)


def main(argv=None):
    ap = argparse.ArgumentParser(description="Markdown → Word")
    ap.add_argument("files", nargs="+")
    ap.add_argument("-o", "--output")
    a = ap.parse_args(argv)
    if not shutil.which("pandoc"):
        sys.exit("pandoc が見つかりません。https://pandoc.org/installing.html からインストールしてください。")

    srcs = [Path(f) for f in a.files]
    out = Path(a.output) if a.output else srcs[0].with_suffix(".docx")
    # 【AI下書き】等のHTMLコメントは Word に出さない
    merged = "\n\n".join(COMMENT.sub("", s.read_text(encoding="utf-8")) for s in srcs)
    with tempfile.NamedTemporaryFile("w", suffix=".md", delete=False, encoding="utf-8") as tmp:
        tmp.write(merged)
    cmd = ["pandoc", tmp.name, "-f", "gfm", "-o", str(out)]
    if REFERENCE.exists():
        cmd += ["--reference-doc", str(REFERENCE)]
    try:
        subprocess.run(cmd, check=True)
    finally:
        Path(tmp.name).unlink(missing_ok=True)
    print(f"出力しました: {out}")
    leftovers = re.findall(r"【(要データ|要確認|技術士判断|判読不能)[^】]*】", merged)
    if leftovers:
        print(f"注意: マーカーが {len(leftovers)} 件残っています（/review で確認）")


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        _s.reconfigure(encoding="utf-8")
    main()
