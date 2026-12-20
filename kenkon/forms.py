"""発注者指定の様式（Excel）への差し込み。

発注者の様式ファイル（.xlsx）はそのまま使い、「差し込み定義」（YAML）に書いたセルへ、業務台帳・
会社情報・数量計算・点検データ・下書きの値を書き込んで output/ に保存する。様式の罫線・書式は変えない。

差し込み定義の書き方は templates/project/form_sample.yaml を参照。
"""

from __future__ import annotations

import re
import zipfile
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal
from pathlib import Path

import yaml
from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font
from openpyxl.utils.cell import coordinate_from_string, range_boundaries
from openpyxl.utils.exceptions import CellCoordinatesException

from . import ledger as ledger_mod
from .docx_writer import DRAFT_MARK, company_info

ROOT = Path(__file__).resolve().parent.parent
STANDARD_DIRS = [ROOT / "standards" / d / "様式" for d in ("tochigi", "company", "design", "bridge", "environment")]
PROJECT_DIR = "forms"


class FormError(ValueError):
    pass


@dataclass
class FormDef:
    path: Path
    name: str
    template: Path
    sheet: str
    output: str
    kinds: list[str]
    cells: dict[str, dict]
    uses_draft: bool

    @property
    def label(self) -> str:
        return self.name


@dataclass
class Record:
    cell: str
    source: str
    value: str


@dataclass
class Result:
    out: Path
    records: list[Record] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


# ---- 定義の読み込み ----

_SOURCES = ("台帳", "会社", "数量", "点検", "値", "下書き項目", "下書き本文", "チェック")


def load_def(path: Path) -> FormDef:
    try:
        with path.open(encoding="utf-8") as f:
            doc = yaml.safe_load(f) or {}
    except yaml.YAMLError as e:
        mark = getattr(e, "problem_mark", None)
        raise FormError(f"{path.name}: 書き方に誤りがあります（{mark.line + 1}行目付近）" if mark else f"{path.name}: 書き方に誤りがあります") from None
    if not isinstance(doc, dict):
        raise FormError(f"{path.name}: 「名称」「様式」「差し込み」を書いてください")
    for key in ("名称", "様式", "差し込み"):
        if not doc.get(key):
            raise FormError(f"{path.name}: 「{key}」がありません")
    template = (path.parent / str(doc["様式"])).resolve()
    if template.parent != path.parent.resolve():
        # 別の業務・別のフォルダのファイルを読まないよう、様式は定義と同じフォルダに置く
        raise FormError(f"{path.name}: 様式は差し込み定義と同じフォルダに置き、ファイル名だけを書いてください（{doc['様式']}）")
    if template.suffix.lower() == ".xls":
        raise FormError(f"{path.name}: 様式「{template.name}」は古い形式（.xls）です。Excelで開き「Excelブック（.xlsx）」で保存し直してください")
    if template.suffix.lower() != ".xlsx":
        raise FormError(f"{path.name}: 様式は .xlsx のファイルにしてください（{template.name}）")
    cells = doc["差し込み"]
    if not isinstance(cells, dict):
        raise FormError(f"{path.name}: 「差し込み」は「セル: {{元: …}}」の形で書いてください")
    norm = {}
    for cell, spec in cells.items():
        cell = str(cell).strip().upper()
        try:
            coordinate_from_string(cell)
        except (ValueError, CellCoordinatesException):
            raise FormError(f"{path.name}: セル番地「{cell}」が正しくありません（例: D16）") from None
        if not isinstance(spec, dict) or not any(k in spec for k in _SOURCES):
            raise FormError(f"{path.name} {cell}: 元のデータ（{'／'.join(_SOURCES)}）を書いてください")
        norm[cell] = spec
    kinds = doc.get("区分") or []
    return FormDef(path=path, name=str(doc["名称"]), template=template, sheet=str(doc.get("シート") or ""),
                   output=str(doc.get("出力名") or doc["名称"]), kinds=[kinds] if isinstance(kinds, str) else list(kinds),
                   cells=norm, uses_draft=any("下書き項目" in s or "下書き本文" in s or _draft_in_check(s) for s in norm.values()))


def _draft_in_check(spec: dict) -> bool:
    c = spec.get("チェック")
    return isinstance(c, dict) and "下書き項目" in c


def available(project: Path, kind: str = "") -> list[tuple[str, FormDef | None, str]]:
    """使える差し込み定義。(キー, 定義, 読み込めないときの理由)。キーは画面から指定するときに使う。"""
    out = []
    for base, prefix in [(d, "標準") for d in STANDARD_DIRS] + [(project / PROJECT_DIR, "業務")]:
        if not base.is_dir():
            continue
        for p in sorted(base.glob("*.yaml")):
            key = f"{prefix}:{p.relative_to(ROOT if prefix == '標準' else project).as_posix()}"
            try:
                d = load_def(p)
            except FormError as e:
                out.append((key, None, str(e)))
                continue
            if not d.kinds or not kind or kind in d.kinds:
                out.append((key, d, ""))
    return out


def resolve(project: Path, key: str) -> Path:
    for k, d, err in available(project):
        if k == key:
            if d is None:
                raise FormError(err)
            return d.path
    raise FormError(f"差し込み定義が見つかりません: {key}")


# ---- 値の取り出し ----

def wareki(d: date) -> str:
    n = d.year - 2018
    if n < 1:
        return f"{d.year}年{d.month}月{d.day}日"
    return f"令和{'元' if n == 1 else n}年{d.month}月{d.day}日"


def _as_date(v) -> date | None:
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if isinstance(v, str) and re.fullmatch(r"\d{4}-\d{1,2}-\d{1,2}", v.strip()):
        y, m, d = map(int, v.strip().split("-"))
        try:
            return date(y, m, d)
        except ValueError:
            return None
    return None


def _dig(data, path: str):
    cur = data
    for part in str(path).split("."):
        if isinstance(cur, dict):
            cur = cur.get(part)
        elif isinstance(cur, list) and part.isdigit() and int(part) < len(cur):
            cur = cur[int(part)]
        else:
            return None
    return cur


def _text(v) -> str:
    if v is None:
        return ""
    if isinstance(v, list):
        return "、".join(_text(x) for x in v)
    if isinstance(v, dict):
        return "、".join(f"{k} {_text(x)}" for k, x in v.items())
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


_ITEM = re.compile(r"^\s*[-*・]?\s*\**(?P<k>[^:：|*]+?)\**\s*[:：]\s*(?P<v>.*)$")
_ROW = re.compile(r"^\s*\|\s*(?P<k>[^|]+?)\s*\|\s*(?P<v>[^|]*?)\s*\|")


def draft_item(text: str, name: str) -> str | None:
    """下書きの「項目：値」または表の「| 項目 | 値 |」から値を取り出す。"""
    for line in text.splitlines():
        m = _ITEM.match(line) or _ROW.match(line)
        if m and m.group("k").strip().strip("*") == name:
            return m.group("v").strip().strip("*").strip()
    return None


def draft_body(text: str, heading: str = "") -> list[str]:
    """見出し（## …）の下の本文を行に分ける。表は列を全角空白でつなぐ。見出しを省くと本文全体。"""
    lines = text.splitlines()
    if heading:
        start, level = None, 0
        for i, line in enumerate(lines):
            m = re.match(r"^(#+)\s*(.+)$", line)
            if m and heading in m.group(2):
                start, level = i + 1, len(m.group(1))
                break
        if start is None:
            return []
        end = len(lines)
        for j in range(start, len(lines)):
            m = re.match(r"^(#+)\s", lines[j])
            if m and len(m.group(1)) <= level:
                end = j
                break
        lines = lines[start:end]
    out = []
    for line in lines:
        s = line.rstrip()
        if re.match(r"^\s*\|?\s*:?-{2,}", s):
            continue  # 表の区切り行
        if s.lstrip().startswith("|"):
            s = "　".join(c.strip() for c in s.strip().strip("|").split("|"))
        s = re.sub(r"^#+\s*", "", s).replace("**", "")
        if s.strip() or (out and out[-1] != ""):
            out.append(s)
    while out and not out[-1].strip():
        out.pop()
    return out


class _Sources:
    def __init__(self, project: Path, draft_text: str | None):
        self.project = project
        self.led = ledger_mod.load(project)
        self.company = company_info()
        self.draft = draft_text
        self._q = None
        self._insp = None

    def quantities(self) -> list[tuple[str, str, Decimal, str]]:
        if self._q is None:
            from .checklist import quantity_totals
            self._q = quantity_totals(self.project)
        return self._q

    def inspection(self) -> dict:
        if self._insp is None:
            from .bridge import data_files
            p = self.project / "bridge" / "inspection.yaml"
            if not p.exists():  # 複数の橋の業務では最初のファイル（橋ごとの様式は橋ごとに差し込む）
                p = next(iter(data_files(self.project)), p)
            self._insp = (yaml.safe_load(p.read_text(encoding="utf-8")) or {}) if p.exists() else {}
        return self._insp

    def value(self, spec: dict, cell: str) -> tuple[object, str]:
        """(値, 元の説明)。値が None なら見つからない。"""
        if "値" in spec:
            return spec["値"], "値"
        if "台帳" in spec:
            return _dig(self.led.data, spec["台帳"]), f"業務台帳 {spec['台帳']}"
        if "会社" in spec:
            v = self.company.get(str(spec["会社"]))
            return (None if v is None or str(v).startswith("[") else v), f"会社情報 {spec['会社']}"
        if "点検" in spec:
            return _dig(self.inspection(), spec["点検"]), f"点検データ {spec['点検']}"
        if "数量" in spec:
            want = str(spec["数量"])
            src, _, kind = want.rpartition("/")
            hits = [(f, k, t, u) for f, k, t, u in self.quantities() if k == kind and (not src or f in (src, src + ".yaml"))]
            if len(hits) > 1:
                raise FormError(f"{cell}: 数量「{want}」が複数あります（{'、'.join(h[0] for h in hits)}）。「ファイル名/種別」で指定してください")
            if not hits:
                return None, f"数量計算 {want}"
            f, k, t, u = hits[0]
            return (f"{t}{u}" if spec.get("単位") else t), f"数量計算 {f} {k}"
        if "下書き項目" in spec:
            if self.draft is None:
                return None, f"下書き {spec['下書き項目']}"
            return draft_item(self.draft, str(spec["下書き項目"])), f"下書き {spec['下書き項目']}"
        return None, ""


def _align_kwargs(a: Alignment) -> dict:
    return {k: getattr(a, k) for k in ("horizontal", "vertical", "wrap_text", "indent", "text_rotation")}


def _top_left(ws, coord: str) -> str:
    for rng in ws.merged_cells.ranges:
        if coord in rng:
            return ws.cell(row=rng.min_row, column=rng.min_col).coordinate
    return coord


def _format(v, spec: dict) -> object:
    d = _as_date(v)
    if d is not None and spec.get("和暦", True):
        v = wareki(d)
    if isinstance(v, Decimal):
        v = int(v) if v == v.to_integral() else float(v)
    if spec.get("書式"):
        return str(spec["書式"]).replace("{}", _text(v))
    return v if isinstance(v, (int, float)) else _text(v)


def fill(project: str | Path, def_path: Path, draft: Path | None = None, final: bool = False) -> Result:
    project = Path(project)
    fd = load_def(def_path)
    if not fd.template.exists():
        raise FormError(f"{def_path.name}: 様式ファイルがありません: {fd.template.name}")
    draft_text = None
    if draft is not None:
        from .hikari import fill_tokens
        draft_text = fill_tokens(draft.read_text(encoding="utf-8"), ledger_mod.load(project))
    src = _Sources(project, draft_text)
    res = Result(out=project / "output" / f"{fd.output}{'_' + draft.stem if draft else ''}.xlsx")
    if fd.uses_draft and draft is None:
        res.warnings.append("この様式は下書きの値を使います。下書き（drafts/*.md）を選ぶと、打合せ日・内容なども入ります")

    with zipfile.ZipFile(fd.template) as z:
        if any(n.startswith(("xl/drawings/", "xl/media/")) for n in z.namelist()):
            res.warnings.append("様式に図形・画像があります。差し込み後のファイルでは図形・画像が消えることがあるため、印刷前に確認してください")
    wb = load_workbook(fd.template)
    if fd.sheet and fd.sheet not in wb.sheetnames:
        raise FormError(f"{def_path.name}: シート「{fd.sheet}」が様式にありません（{'、'.join(wb.sheetnames)}）")
    ws = wb[fd.sheet] if fd.sheet else wb.worksheets[0]

    for cell, spec in fd.cells.items():
        target = ws[_top_left(ws, cell)]
        if "チェック" in spec:
            words = spec["チェック"]
            how = "チェック"
            if isinstance(words, dict):
                if "下書き項目" in words and draft_text is None:
                    continue
                v, how = src.value(words, cell)
                words = re.split(r"[、,\s]+", _text(v)) if v else []
            words = [str(w).strip() for w in (words if isinstance(words, list) else [words]) if str(w).strip()]
            text = str(target.value or "")
            for w in words:
                new = re.sub(rf"□(\s*){re.escape(w)}", rf"■\g<1>{w}", text, count=1)
                if new == text:
                    res.warnings.append(f"{cell}: 「□ {w}」が様式の文字に見つかりません")
                text = new
            if words:
                target.value = text
                res.records.append(Record(cell, how, "■ " + "、".join(words)))
            continue
        if "下書き本文" in spec:
            if draft_text is None:
                continue
            lines = draft_body(draft_text, str(spec["下書き本文"] or ""))
            rng = str(spec.get("範囲") or f"{cell}:{cell}")
            try:
                c1, r1, c2, r2 = range_boundaries(rng)
            except ValueError:
                raise FormError(f"{def_path.name} {cell}: 範囲「{rng}」が正しくありません（例: C21:C45）") from None
            rows = list(range(r1, r2 + 1))
            if not lines:
                res.warnings.append(f"{cell}: 下書きに「{spec['下書き本文']}」の見出しまたは本文がありません")
            for row, line in zip(rows, lines):
                ws[_top_left(ws, ws.cell(row=row, column=c1).coordinate)].value = line
            if len(lines) > len(rows):
                res.warnings.append(f"{cell}: 本文が {len(lines)}行あり、様式の {len(rows)}行に入りきりません。"
                                    f"{len(lines) - len(rows)}行を別紙にしてください")
            res.records.append(Record(f"{rng}", f"下書き本文 {spec['下書き本文'] or '（全体）'}", f"{min(len(lines), len(rows))}行"))
            continue
        if "下書き項目" in spec and draft_text is None:
            continue  # 下書きを選んでいないとき（まとめて確認事項に書いている）
        v, how = src.value(spec, cell)
        if "[要確認" in _text(v):
            res.warnings.append(f"{cell}: {how} が未確定です（{_text(v)}）")
        if v is None or v == "":
            res.warnings.append(f"{cell}: {how} の値がありません（空欄のままにしました）")
            continue
        target.value = _format(v, spec)
        if not target.alignment.wrap_text:
            target.alignment = Alignment(**{**_align_kwargs(target.alignment), "shrink_to_fit": True})
        res.records.append(Record(cell, how, _text(target.value)))

    if not final:
        ws.oddHeader.center.text = "【下書き】技術者の確認前"
        ws.oddHeader.center.color = "C00000"
        log = wb.create_sheet("差し込みの記録")
        log["A1"] = DRAFT_MARK
        log["A1"].font = Font(bold=True, color="C00000")
        log["A2"] = f"様式: {fd.name}（{fd.template.name}）　定義: {def_path.name}" + (f"　下書き: {draft.name}" if draft else "")
        log.append([])
        log.append(["セル", "元のデータ", "差し込んだ内容"])
        for r in res.records:
            log.append([r.cell, r.source, r.value])
        log.append([])
        log.append(["確認事項"])
        for w in res.warnings or ["なし"]:
            log.append([w])
        for col, w in zip("ABC", (14, 30, 60)):
            log.column_dimensions[col].width = w
        wb.active = wb.index(ws)
    res.out.parent.mkdir(parents=True, exist_ok=True)
    wb.save(str(res.out))
    return res
