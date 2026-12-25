"""報告書のとりまとめ（python -m kenkon report、画面の「報告書をまとめる」）。

章ごとの下書き（drafts/報告書_第n章*.md）を章の番号順にプログラムでつなぎ、表紙・目次・ページ番号つきの
Word（output/<書名>.docx）にする。AIに全章を写させないため、本文はそのまま使い、書き換えない。

確認すること（確認事項として返す。Wordは作る）：
- 章立て（drafts/報告書_章立て.md）にある章の下書きがない／番号が飛んでいる／同じ番号の下書きが2つある
- 章の下書きの最初の見出しが「# 」（見出し1）でない
- [要確認] の残り（章ごとの件数）
"""

from __future__ import annotations

import re
import unicodedata
from dataclasses import dataclass, field
from pathlib import Path

from .docx_writer import markdown_to_docx

OUTLINE = "報告書_章立て.md"
_CHAPTER = re.compile(r"^報告書_第([0-9０-９]+)章")
_PENDING = re.compile(r"\[要確認[^\]]*\]")


class ReportError(ValueError):
    pass


@dataclass
class Chapter:
    no: int
    path: Path
    title: str
    pending: int


@dataclass
class Result:
    path: Path
    chapters: list[Chapter]
    notes: list[str] = field(default_factory=list)

    @property
    def pending(self) -> int:
        return sum(c.pending for c in self.chapters)


def written(text: str) -> str:
    """下書きのうち技術者・AI 担当が書いたところ（まだ書いていないひな形の「- 設計条件：[要確認]」の一覧の行と、
    [要確認：…] の案内・手がかりの言葉を除く）。言葉の有無で書いたかを見るチェックに使う。"""
    text = "\n".join(ln for ln in text.splitlines() if not re.search(r"：\s*\[要確認\]\s*$", ln))
    return re.sub(r"\[要確認[^\]]*\]", "", text)


def without_method(text: str, unconfirmed: bool = False) -> str:
    """「実施方法」の節（業務内容の項目ごとの進め方。method.py が条文から写す）を除いた下書き。
    進め方を書いただけの項目を、結果を書いたものに数えないために使う。
    unconfirmed=True なら、条文を写したままで技術者がまだ確かめていない節だけを除く（業務計画書を見るとき）。"""
    from .method import CONFIRM, TITLES
    if unconfirmed and CONFIRM not in text:
        return text
    out, skip = [], 0
    for ln in text.splitlines():
        m = re.match(r"^(#+)\s*(.+?)\s*$", ln)
        if m and (not skip or len(m.group(1)) <= skip):
            title = re.sub(r"^[第\d０-９.．\-－§章節編\s　（）()]+", "", m.group(2))
            skip = len(m.group(1)) if TITLES.fullmatch(re.sub(r"[\s　]+", "", title)) else 0
        if not skip:
            out.append(ln)
    return "\n".join(out)


def _no(text: str) -> int:
    return int(unicodedata.normalize("NFKC", text))


def chapters(project: Path) -> list[Chapter]:
    d = Path(project) / "drafts"
    out = []
    for f in sorted(d.glob("報告書_第*章*.md")) if d.is_dir() else []:
        m = _CHAPTER.match(f.name)
        if not m or f.name.startswith((".", "~$")):
            continue
        text = f.read_text(encoding="utf-8")
        head = next((l.strip() for l in text.splitlines() if l.strip()), "")
        out.append(Chapter(_no(m.group(1)), f, head.lstrip("#").strip(), len(_PENDING.findall(text))))
    return sorted(out, key=lambda c: (c.no, c.path.name))


def default_title(led) -> str:
    """業務台帳の成果品に「調査報告書」などがあればその名前、なければ「報告書」。"""
    for item in led.get("成果品") or []:
        name = str(item).strip()
        if name.endswith("報告書") and "照査" not in name and len(name) <= 12:
            return name
    return "報告書"


def check(project: Path, chs: list[Chapter]) -> list[str]:
    notes: list[str] = []
    nos = [c.no for c in chs]
    for n in sorted({n for n in nos if nos.count(n) > 1}):
        names = "、".join(c.path.name for c in chs if c.no == n)
        notes.append(f"第{n}章の下書きが複数あります（{names}）。ファイル名の順につなぎました")
    if nos:
        missing = [n for n in range(1, max(nos) + 1) if n not in nos]
        if missing:
            notes.append("章の番号が飛んでいます：" + "、".join(f"第{n}章" for n in missing) + " の下書きがありません")
    outline = Path(project) / "drafts" / OUTLINE
    if outline.exists():
        planned = sorted({_no(m) for m in re.findall(r"第([0-9０-９]+)[章編]", outline.read_text(encoding="utf-8"))})
        lack = [n for n in planned if n not in nos]
        if lack:
            notes.append("章立て（" + OUTLINE + "）にあって下書きがない章：" + "、".join(f"第{n}章" for n in lack))
    else:
        notes.append(f"章立て（drafts/{OUTLINE}）がありません。章の過不足は確かめていません")
    from .outline import binder_of
    for c in chs:
        b = binder_of(c.title.split(" ", 1)[-1]) if "本文を書かず" in c.path.read_text(encoding="utf-8") else None
        if b and b[2]:
            found = [f for g in b[2] for f in sorted(Path(project).glob(g))]
            if found:
                notes.append(f"{c.path.name}: 綴じる成果があります（{'、'.join(f.name for f in found[:3])}）。Word の報告書には入らないので、印刷・電子納品で綴じる")
            else:
                notes.append(f"{c.path.name}: 綴じる成果（{b[1]}）がまだありません")
    for c in chs:
        first = next((l for l in c.path.read_text(encoding="utf-8").splitlines() if l.strip()), "")
        if not re.match(r"^#\s", first.strip()):
            notes.append(f"{c.path.name}: 最初の行が「# 」の見出し（章の題名）ではありません。目次に章が出ません")
        if c.pending:
            notes.append(f"{c.path.name}: [要確認] が {c.pending}件 残っています")
        from . import review_plan
        text = c.path.read_text(encoding="utf-8")
        if "〔" in text:
            try:
                left = review_plan.leftover(review_plan.render(text, Path(project)))
            except Exception:  # 記録の誤りは各コマンドで知らせる
                left = []
            if left:
                notes.append(f"{c.path.name}: Word にしても置き換わらない印があります：{'、'.join(left[:5])}"
                             "（印の名前の書き違いか、業務台帳にない値。「表の差し込みを確かめる」で使える印を確かめる）")
        extra = review_plan.table_pending(Path(project), text)
        if extra:
            notes.append(f"{c.path.name}: Word にするとき、表の差し込み（〔設計条件〕〔橋梁点検結果一覧〕など）から [要確認] が {extra}件 出ます"
                         "（承諾日・診断の区分などもとの記録を書くと消えます）")
    return notes


def run(project_dir: str | Path, title: str | None = None, final: bool = False) -> Result:
    from . import ledger, review_plan
    project = Path(project_dir)
    chs = chapters(project)
    if not chs:
        raise ReportError("章の下書き（drafts/報告書_第1章.md のような名前の .md）がありません")
    led = ledger.load(project)
    notes = check(project, chs)
    raw = "\n\n<!-- pagebreak -->\n\n".join(c.path.read_text(encoding="utf-8").strip() for c in chs) + "\n"
    body = review_plan.render(raw, project, led)
    if final:
        try:
            review_plan.final_guard(body, raw)
        except ValueError as e:
            raise ReportError(str(e)) from None
    name = (title or "").strip() or default_title(led)
    from . import wordstyle
    style = wordstyle.find(project, "報告書")
    if style:
        notes.append(f"書式の見本（{wordstyle.DIR}/{style.name}）の用紙・余白・スタイルで作りました")
        left = wordstyle.cover_pending(style)
        if left:
            if final:
                raise ReportError(f"書式の見本の表紙に [要確認] が {left}件 残っているため、下書き表示を外せません"
                                  f"（{wordstyle.DIR}/{style.name} を Word で開いて今回の名称にする）")
            notes.append(f"書式の見本の表紙に [要確認] が {left}件 あります（{wordstyle.DIR}/{style.name} を Word で開いて今回の名称にする）")
    out = markdown_to_docx(body, project / "output" / f"{name}.docx", ledger=led, title=name, draft=not final,
                           toc=True, page_numbers=True, style=style, photos=project)
    return Result(out, chs, notes)
