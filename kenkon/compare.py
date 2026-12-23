"""比較検討の記録と比較表（橋梁形式・擁壁構造・整備方式・ルート案など）。報告書の 〔比較検討：橋梁形式〕。

- drafts/比較検討.csv に、比べる案を1案1行で書く（技術者が書く。AI は評価・採用を決めない）。
- Word にするとき、案を横に並べた比較表になる。工事費の比率（いちばん安い案を 1.00）はプログラムが計算する。
- 決まった列のほかに列を足すと（Excel で「走行性」など）、その列も比較の項目になる。
"""

from __future__ import annotations

import csv
import io
import re
import unicodedata
from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal, InvalidOperation
from pathlib import Path

LIST_NAME = "比較検討.csv"          # drafts/ に置く
OUT_NAME = "比較検討表.docx"
STUDY, PLAN, COST, FIG, RANK, ADOPT, REASON = "検討", "案", "概算工事費（千円）", "図", "総合評価", "採用", "選定理由"
COLUMNS = (STUDY, PLAN, "概要", "構造性", "施工性", "経済性", "維持管理性", "環境・景観", COST, FIG, RANK, ADOPT, REASON)
RANKS = ("◎", "○", "△", "×")
YES, NO = "採用", "不採用"
_FIXED = (STUDY, PLAN, COST, FIG, RANK, ADOPT, REASON)      # 比較の項目（表の行）にそのまま並べない列
TOKEN = "〔比較検討〕"
TOKEN_RE = re.compile(r"〔比較検討(?:[：:]([^〔〕\n]+))?〕")
_TITLE = re.compile(r"(.{2,}?)の?(?:比較検討書?|比較評価表?|比較一覧表?|比較表|比較|(?:概略)?選定表?)"
                    r"|(.*(?:形式|工法|方式|構造|案))の検討")


class CompareError(ValueError):
    pass


@dataclass
class Result:
    path: Path | None              # できた Word（書いた比較がまだなければ None）
    studies: list[str]
    added: list[str] = field(default_factory=list)     # 一覧に足した検討の名前
    pending: int = 0
    notes: list[str] = field(default_factory=list)


def read_list(path: Path) -> tuple[list[str], list[dict[str, str]]]:
    """（見出し, 行）。技術者が足した列も残す。"""
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:      # Excel で「CSV」保存したもの（Shift_JIS）
        try:
            text = raw.decode("cp932")
        except UnicodeDecodeError:
            raise CompareError(f"{Path(path).name} の文字コードを読めません（UTF-8 か Shift_JIS で保存してください）") from None
    rows = csv.DictReader(io.StringIO(text))
    head = [(c or "").strip() for c in rows.fieldnames or []]
    for need in (STUDY, PLAN):
        if need not in head:
            raise CompareError(f"{Path(path).name} の1行目に「{need}」の列がありません")
    out = []
    for r in rows:
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if isinstance(v, str)}
        if any(r.values()):
            out.append(r)
    return [h for h in head if h], out


def write_list(path: Path, rows: list[dict[str, str]], head=COLUMNS) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=list(head), restval="", extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)


def load(project: Path) -> tuple[list[str], list[dict[str, str]]]:
    f = Path(project) / "drafts" / LIST_NAME
    return read_list(f) if f.is_file() else (list(COLUMNS), [])


def _written(row: dict[str, str]) -> bool:
    return any(v for k, v in row.items() if k not in (STUDY, PLAN))


def studies(rows: list[dict[str, str]]) -> dict[str, list[dict[str, str]]]:
    """検討の名前 → 案の行。名前が空欄の行は、すぐ上の検討の続きとみる。"""
    out: dict[str, list[dict[str, str]]] = {}
    name = ""
    for r in rows:
        name = r.get(STUDY) or name
        out.setdefault(name, []).append(r)
    return out


def recorded(project: Path) -> bool:
    try:
        return any(_written(r) for r in load(project)[1])
    except (CompareError, OSError, csv.Error):
        return False


def _flat(text: str) -> str:
    return re.sub(r"[\s　・（）()]", "", unicodedata.normalize("NFKC", text or ""))


def find(all_: dict[str, list[dict[str, str]]], name: str) -> list[str]:
    """印の言葉に当たる検討。同じ名前があればそれだけ、なければ言葉を含むもの（逆は、別の検討の表を出すおそれがあるので当てない）。"""
    w = _flat(name)
    same = [k for k in all_ if _flat(k) == w]
    return same or [k for k in all_ if w and w in _flat(k)]


def cost(text: str) -> Decimal | None:
    """「12,300」「12,300千円」→ 12300。ほかの単位や文字が混ざるものは None（単位を取り違えて計算しない）。"""
    t = re.sub(r"[\s,]", "", unicodedata.normalize("NFKC", text or "")).removesuffix("千円")
    if not re.fullmatch(r"\d+(?:\.\d+)?", t):
        return None
    try:
        v = Decimal(t)
    except InvalidOperation:
        return None
    return v if v > 0 else None


def ratios(plans: list[dict[str, str]]) -> list[str] | None:
    """工事費の比率（いちばん安い案を 1.00）。すべての案の工事費が読めるときだけ。"""
    vals = [cost(p.get(COST, "")) for p in plans]
    if len(vals) < 2 or any(v is None for v in vals):
        return None
    low = min(vals)
    return [str((v / low).quantize(Decimal("0.01"), ROUND_HALF_UP)) for v in vals]


def _name(p: dict[str, str], n: int) -> str:
    return p.get(PLAN) or f"第{n}案"


def one(name: str, plans: list[dict[str, str]], head: list[str]) -> str:
    """1つの検討の比較表と、採用した案の文。"""
    from .plantables import _cell
    plans = [p for p in plans if _written(p)]
    if not plans:
        return f"[要確認：「{name}」の比較検討の記録（比べる案の概要・評価・採用。画面の「記録の表に書く」の「比較検討」に技術者が書く）]"
    names = [_name(p, n) for n, p in enumerate(plans, 1)]
    lines = []
    figs = [(f.strip(), names[n]) for n, p in enumerate(plans) for f in re.split(r"[、,，]", p.get(FIG, "")) if f.strip()]
    if figs:
        lines += ["〔図：" + "、".join(f if "｜" in f else f"{f}｜{re.sub('[、,，〔〕]', '・', t)}" for f, t in figs) + "〕", ""]
    lines += ["| 項目 | " + " | ".join(_cell(x) for x in names) + " |", "|" + "---|" * (len(plans) + 1)]

    def row(label: str, values: list[str], ask: str) -> None:
        if any(values):         # どの案にも書いていない項目は、この比較では使わない項目とみて出さない
            lines.append(f"| {_cell(label)} | " + " | ".join(_cell(v) or f"[要確認：{_cell(ask)}]" for v in values) + " |")

    for c in head:
        if c not in _FIXED:
            row(c, [p.get(c, "") for p in plans], c)
    row(COST, [f"{v:,}" if (v := cost(p.get(COST, ""))) is not None else p.get(COST, "") for p in plans], "概算工事費")
    rate = ratios(plans)
    if rate:
        lines.append("| 工事費の比率（最も安い案を1.00） | " + " | ".join(rate) + " |")
    row(RANK, [p.get(RANK, "") for p in plans], RANK)
    chosen = [n for n, p in enumerate(plans) if p.get(ADOPT) == YES]
    if chosen:
        lines.append(f"| {ADOPT} | " + " | ".join(YES if n in chosen else "－" for n in range(len(plans))) + " |")
    lines.append("")
    if len(chosen) == 1:
        why = plans[chosen[0]].get(REASON, "")
        lines.append(f"比較検討の結果、「{names[chosen[0]]}」を採用する。選定理由は、次のとおりである。")
        lines += ["", f"- {_cell(why)}" if why else "- [要確認：選定理由]"]
    else:
        lines.append(f"[要確認：「{name}」で採用する案（{'「採用」が2つ以上ある' if chosen else '技術者が決めて「採用」の列に書く'}）]")
    return "\n".join(lines)


def markdown(project: Path, name: str = "") -> str:
    try:
        head, rows = load(project)
    except (CompareError, OSError, csv.Error) as e:
        return f"[要確認：比較検討の記録（{e}）]"
    all_ = studies(rows)
    if name:
        hit = find(all_, name)
        if not hit:
            return one(name, [], head)
    else:
        hit = [k for k, v in all_.items() if any(_written(p) for p in v)]
        if not hit:
            return "[要確認：比較検討の記録（画面の「記録の表に書く」の「比較検討」に技術者が書く）]"
    out = []
    for k in hit:
        if len(hit) > 1:
            out += [f"**{k or '比較検討'}**", ""]
        out += [one(k or name, all_[k], head), ""]
    return "\n".join(out).rstrip() + "\n"


def expand(text: str, project: Path) -> str:
    return TOKEN_RE.sub(lambda m: markdown(Path(project), (m.group(1) or "").strip()).rstrip("\n"), text) if "〔比較検討" in text else text


def subject(title: str) -> str:
    """節の題名（「擁壁構造比較」「ゲート形式の選定」）→ 比べるもの（「擁壁構造」「ゲート形式」）。比較検討の節でなければ空。"""
    t = re.sub(r"[\s　]+", "", title)
    if re.search(r"[\[〔\]〕]|計算|条件|流れ|フロー", t):
        return ""
    m = _TITLE.fullmatch(t)
    return (m.group(1) or m.group(2) or "").removesuffix("の") if m else ""


def missing(project: Path, rows: list[dict[str, str]]) -> list[str]:
    """下書きの 〔比較検討：ゲート形式〕 で使っているのに、一覧にない検討の名前。"""
    have, out = studies(rows), []
    for f in sorted((Path(project) / "drafts").glob("*.md")):
        try:
            text = f.read_text(encoding="utf-8-sig", errors="replace")
        except OSError:
            continue
        for m in TOKEN_RE.finditer(re.sub(r"\[要確認[^\]]*\]", "", text)):
            w = (m.group(1) or "").strip()
            if w and w not in out and not find(have, w):
                out.append(w)
    return out


def blank_rows(names: list[str]) -> list[dict[str, str]]:
    return [{STUDY: n, PLAN: f"第{i}案"} for n in names for i in (1, 2, 3)]


def check(project: Path, head: list[str], rows: list[dict[str, str]]) -> list[str]:
    from .photofig import figures
    notes = []
    have = {n.rsplit("/", 1)[-1] for n in figures(project)}
    have |= {Path(n).stem for n in have}
    blank = []
    for name, plans in studies(rows).items():
        plans = [p for p in plans if _written(p)]
        label = name or "（検討の名前が空欄）"
        if not name:
            notes.append("「検討」の列（何の比較か）が空欄の行があります")
        if not plans:
            blank.append(label)
            continue
        if len(plans) < 2:
            notes.append(f"{label}：案が1つしかありません")
        if len(plans) > 5:
            notes.append(f"{label}：案が{len(plans)}つあり、表の列が狭くなります。1次選定と2次選定に分けることを検討してください")
        vals = [p.get(COST, "") for p in plans]
        bad = [v for v in vals if v and cost(v) is None]
        if bad:
            notes.append(f"{label}：概算工事費は千円の数字だけで書いてください（{'、'.join(bad)}）。比率を計算していません")
        elif any(vals) and not all(vals):
            notes.append(f"{label}：概算工事費が書かれていない案があるので、比率を計算していません")
        chosen = [p for p in plans if p.get(ADOPT) == YES]
        if len(chosen) != 1:
            notes.append(f"{label}：採用する案が{'決まっていません' if not chosen else '2つ以上あります'}（技術者が決める）")
        else:
            if not chosen[0].get(REASON):
                notes.append(f"{label}：選定理由が空欄です")
            got = [cost(v) for v in vals]
            if all(v is not None for v in got) and cost(chosen[0][COST]) > min(got):
                notes.append(f"{label}：採用した案は工事費がいちばん安い案ではありません。安い案にしない理由が選定理由に書かれているか確かめてください")
        odd = [p[ADOPT] for p in plans if p.get(ADOPT) and p[ADOPT] not in (YES, NO)]
        if odd:
            notes.append(f"{label}：「採用」の列は {YES}／{NO} のどちらかにしてください（{'、'.join(odd)}）")
        lost = [f.strip() for p in plans for f in re.split(r"[、,，]", p.get(FIG, "")) if f.strip()
                and f.split("｜")[0].strip().removeprefix("figures/") not in have]
        if lost:
            notes.append(f"{label}：「報告書に入れる図」にない図：{'、'.join(lost)}")
    if blank:
        notes.append(f"案の内容がまだ書かれていない検討：{'、'.join(blank)}")
    return notes


def run(project_dir: str | Path, draft: bool = True) -> Result:
    """記録の表がなければ作り、下書きの印にある検討の行を足す。書いた検討の比較表を1つの Word にする。"""
    from . import captions, ledger, photofig, review_plan
    from .docx_writer import markdown_to_docx
    project = Path(project_dir)
    led = ledger.load(project)
    f = project / "drafts" / LIST_NAME
    head, rows = load(project)
    added = missing(project, rows)
    if added or not f.is_file():
        rows += blank_rows(added)
        write_list(f, rows, head)
    all_ = studies(rows)
    names = [k for k, v in all_.items() if any(_written(p) for p in v)]
    notes = check(project, head, rows)
    if not names:
        return Result(None, [], added, 0, notes)
    text = f"# 比較検討表\n\n業務名：{led.get('業務名') or ''}\n\n" + "\n\n".join(
        f"## {n} {k or '比較検討'}\n\n{one(k, all_[k], head)}" for n, k in enumerate(names, 1)) + "\n"
    text = captions.expand(photofig.expand(text, project), project)
    left = review_plan.pending(text)
    if not draft and left:
        raise CompareError(f"[要確認] が {left}件 残っているため、下書き表示を外せません（drafts/{LIST_NAME} に書く）")
    out = markdown_to_docx(text, project / "output" / OUT_NAME, draft=draft, photos=project)
    return Result(out, names, added, left, notes)
