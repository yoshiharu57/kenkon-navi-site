#!/usr/bin/env python3
"""申請書・提案書の字数チェック。

Markdown の見出しの直後（同じ節の中）に
    <!-- 字数上限: 400 -->
と書いておくと、その節の本文字数を数えて上限と比較する。
任意で <!-- 字数下限: 300 --> も指定できる（未指定なら上限の90%を目安に「不足気味」と表示）。

数え方（様式の一般的な数え方に合わせた既定値）:
  - 改行・空白（半角/全角）は数えない
  - Markdown 記号（見出し記号、強調の * _、表の |、リスト記号、コメント）は数えない
  - 句読点・括弧・英数字は1文字として数える（半角も1文字）
  --count-spaces を付けると全角空白を数える

使い方: python3 tools/jisu.py 06_申請書/〇〇申請_記載案.md [--count-spaces]
終了コード: 超過があれば 1
"""
import argparse
import re
import sys
from pathlib import Path

HEADING = re.compile(r"^(#{1,6})\s+(.*)$")
UPPER = re.compile(r"<!--\s*字数上限\s*[:：]\s*(\d+)\s*-->")
LOWER = re.compile(r"<!--\s*字数下限\s*[:：]\s*(\d+)\s*-->")
COMMENT = re.compile(r"<!--.*?-->", re.S)


def clean(text, count_spaces=False):
    text = COMMENT.sub("", text)
    out = []
    for line in text.splitlines():
        s = line.strip()
        if re.fullmatch(r"\|?\s*:?-{3,}:?\s*(\|\s*:?-{3,}:?\s*)*\|?", s):
            continue  # 表の区切り行
        s = re.sub(r"^([-*+]|\d+\.)\s+", "", s)  # リスト記号
        s = re.sub(r"^>\s?", "", s)  # 引用
        s = s.replace("|", "")
        s = re.sub(r"(\*\*|__|\*|`)", "", s)
        out.append(s)
    body = "".join(out)
    body = re.sub(r"[ \t\r\n]", "", body)
    if not count_spaces:
        body = body.replace("　", "")
    return body


def count(text, count_spaces=False):
    return len(clean(text, count_spaces))


def sections(md):
    """(見出し, 本文) のリストを返す。"""
    result, title, buf = [], "(冒頭)", []
    for line in md.splitlines():
        m = HEADING.match(line)
        if m:
            result.append((title, "\n".join(buf)))
            title, buf = m.group(2).strip(), []
        else:
            buf.append(line)
    result.append((title, "\n".join(buf)))
    return result


def check(md, count_spaces=False):
    rows = []
    for title, body in sections(md):
        up = UPPER.search(body)
        if not up:
            continue
        upper = int(up.group(1))
        lo = LOWER.search(body)
        lower = int(lo.group(1)) if lo else None
        n = count(body, count_spaces)
        if n > upper:
            status = f"超過 +{n - upper}"
        elif lower is not None and n < lower:
            status = f"不足 -{lower - n}"
        elif lower is None and n < upper * 0.9:
            status = "不足気味(<90%)"
        else:
            status = "OK"
        rows.append((title, n, upper, lower, status))
    return rows


def main(argv=None):
    ap = argparse.ArgumentParser(description="字数チェック")
    ap.add_argument("file")
    ap.add_argument("--count-spaces", action="store_true", help="全角空白を数える")
    a = ap.parse_args(argv)
    md = Path(a.file).read_text(encoding="utf-8")
    rows = check(md, a.count_spaces)
    if not rows:
        print("字数上限の指定（<!-- 字数上限: N -->）がある節が見つかりません。")
        return 0
    print("| 項目 | 字数 | 上限 | 下限 | 判定 |")
    print("|---|---:|---:|---:|---|")
    over = False
    for title, n, upper, lower, status in rows:
        over |= status.startswith("超過")
        print(f"| {title} | {n} | {upper} | {lower if lower is not None else '-'} | {status} |")
    return 1 if over else 0


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        _s.reconfigure(encoding="utf-8")
    sys.exit(main())
