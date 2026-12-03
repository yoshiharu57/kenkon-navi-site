#!/usr/bin/env python3
"""表記ゆれ・文体・長文・マーカー残りのチェック。

knowledge/表記ルール.tsv（誤り<TAB>正しい表記<TAB>備考）に従って表記を検査し、
あわせて次を指摘する:
  - である調の文書への「です・ます」混入（--desu で逆）
  - 100字を超える文
  - 【要データ】【要確認】【技術士判断】【AI下書き】【判読不能 の残り
  - 曖昧表現（と思われる、かもしれない 等）

使い方: python3 tools/hyoki.py <file.md> [<file2.md> ...] [--desu] [--max-len 100] [--quiet]
終了コード: 指摘があれば 1
"""
import argparse
import re
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
RULES = ROOT / "knowledge" / "表記ルール.tsv"
MARKERS = ["【要データ】", "【要確認", "【技術士判断】", "【AI下書き】", "【判読不能"]
VAGUE = ["と思われる", "かもしれない", "と考えられなくもない", "なんとなく", "おそらく", "たぶん"]
PAREN = r"(?:[（(][^）)]*[）)])?"  # 文末の出典括弧「…です（表-1）。」を許容
DESU = re.compile(r"(です|ます|でした|ました|でしょう|ません)" + PAREN + r"[。」]")
DEARU = re.compile(r"(である|であった|だった|する|した|ない|れる|られる)" + PAREN + r"。")
COMMENT = re.compile(r"<!--.*?-->", re.S)
CODE = re.compile(r"```.*?```", re.S)


def load_rules(path=RULES):
    rules = []
    if not path.exists():
        return rules
    for line in path.read_text(encoding="utf-8").splitlines():
        if not line.strip() or line.startswith("#"):
            continue
        cols = line.split("\t")
        if len(cols) >= 2 and cols[0] and cols[0] != cols[1]:
            rules.append((cols[0], cols[1], cols[2] if len(cols) > 2 else ""))
    return rules


def sentences(line):
    return [s for s in re.split(r"(?<=[。！？])", line) if s.strip()]


def check_text(text, rules, desu_mode=False, max_len=100):
    findings = []
    in_code = False
    for no, raw in enumerate(text.splitlines(), 1):
        if raw.strip().startswith("```"):
            in_code = not in_code
            continue
        if in_code:
            continue
        line = COMMENT.sub("", raw)
        for m in MARKERS:
            if m in raw:
                findings.append((no, "マーカー残り", f"{m}…"))
        for wrong, right, note in rules:
            if wrong in line:
                findings.append((no, "表記", f"「{wrong}」→「{right}」{(' ' + note) if note else ''}"))
        if not line.strip() or line.lstrip().startswith("|"):
            continue  # 空行・表の行は表記ルールのみ適用
        for v in VAGUE:
            if v in line:
                findings.append((no, "曖昧表現", f"「{v}」→ 根拠と確度を明示"))
        if not line.lstrip().startswith("#"):
            if not desu_mode and DESU.search(line):
                findings.append((no, "文体", "である調の文書に「です・ます」が混在"))
            if desu_mode and DEARU.search(line):
                findings.append((no, "文体", "です・ます調の文書に「である」調が混在"))
            for s in sentences(line):
                plain = re.sub(r"[\s*_`]", "", s)
                if len(plain) > max_len:
                    findings.append((no, "長文", f"{len(plain)}字：「{plain[:25]}…」"))
    return findings


def main(argv=None):
    ap = argparse.ArgumentParser(description="表記・文体チェック")
    ap.add_argument("files", nargs="+")
    ap.add_argument("--desu", action="store_true", help="です・ます調の文書として検査")
    ap.add_argument("--max-len", type=int, default=100)
    ap.add_argument("--quiet", action="store_true", help="指摘がないとき何も出力しない")
    a = ap.parse_args(argv)
    rules = load_rules()
    total = 0
    for f in a.files:
        text = Path(f).read_text(encoding="utf-8")
        fs = check_text(text, rules, a.desu, a.max_len)
        total += len(fs)
        if fs:
            print(f"## {f}（{len(fs)}件）")
            for no, kind, msg in fs:
                print(f"- {no}行目 [{kind}] {msg}")
        elif not a.quiet:
            print(f"## {f}：指摘なし")
    return 1 if total else 0


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        _s.reconfigure(encoding="utf-8")
    sys.exit(main())
