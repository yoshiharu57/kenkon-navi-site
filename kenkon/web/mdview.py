"""画面で Markdown（表の差し込みの確認・照査チェック結果・章立てなど）を読むための小さな変換。

見出し（#）・表（| … |）・箇条書き（- ）・段落だけを HTML にする。文字はすべてエスケープする（書式の埋め込みは解釈しない）。
[要確認…] は目立つように印をつける。
"""

from __future__ import annotations

import html
import re
from urllib.parse import quote

from ..photofig import IMAGE

_PENDING = re.compile(r"\[要確認[^\]]*\]")


def _inline(text: str) -> str:
    out = html.escape(text)
    out = re.sub(r"`([^`]+)`", r"<code>\1</code>", out)
    out = re.sub(r"\*\*([^*]+)\*\*", r"<strong>\1</strong>", out)
    return _PENDING.sub(lambda m: f'<mark>{m.group(0)}</mark>', out)


def _cells(line: str) -> list[str]:
    line = line.strip()
    if line.startswith("|"):
        line = line[1:]
    if line.endswith("|"):
        line = line[:-1]
    return [c.strip() for c in line.split("|")]


def render(md: str) -> str:
    lines = md.replace("\r\n", "\n").split("\n")
    out: list[str] = []
    i = 0
    para: list[str] = []

    def flush():
        if para:
            out.append("<p>" + "<br>".join(_inline(x) for x in para) + "</p>")
            para.clear()

    while i < len(lines):
        ln = lines[i]
        s = ln.strip()
        if not s:
            flush()
            i += 1
            continue
        if s.startswith("<!--") and s.endswith("-->"):      # 改ページなどの印は出さない
            flush()
            i += 1
            continue
        m = re.match(r"^(#{1,6})\s+(.*)$", s)
        if m:
            flush()
            n = len(m.group(1))
            out.append(f"<h{n + 1 if n < 6 else 6}>{_inline(m.group(2))}</h{n + 1 if n < 6 else 6}>")
            i += 1
            continue
        fig = IMAGE.fullmatch(s)
        if fig:      # 表の差し込みの確認にある写真（業務の画面の写真の配信から）
            flush()
            area, name = fig.group(2).split("/", 1)
            out.append(f'<figure><img src="photo?area={area}&amp;file={quote(name)}" alt="" loading="lazy"><figcaption>{_inline(fig.group(1))}</figcaption></figure>')
            i += 1
            continue
        if s.startswith("|") and i + 1 < len(lines) and re.match(r"^\|?\s*:?-{2,}", lines[i + 1].strip()):
            flush()
            head = _cells(s)
            rows = []
            i += 2
            while i < len(lines) and lines[i].strip().startswith("|"):
                rows.append(_cells(lines[i]))
                i += 1
            out.append("<table><thead><tr>" + "".join(f"<th>{_inline(c)}</th>" for c in head) + "</tr></thead><tbody>"
                       + "".join("<tr>" + "".join(f"<td>{_inline(c)}</td>" for c in r) + "</tr>" for r in rows)
                       + "</tbody></table>")
            continue
        if re.match(r"^\s*[-*]\s+", ln):
            flush()
            items = []
            while i < len(lines) and re.match(r"^\s*[-*]\s+", lines[i]):
                depth = (len(lines[i]) - len(lines[i].lstrip())) // 2
                items.append(f'<li class="d{min(depth, 3)}">' + _inline(re.sub(r"^\s*[-*]\s+", "", lines[i])) + "</li>")
                i += 1
            out.append("<ul>" + "".join(items) + "</ul>")
            continue
        para.append(s)
        i += 1
    flush()
    return "\n".join(out)
