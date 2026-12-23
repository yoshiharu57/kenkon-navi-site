"""現地踏査の記録と、現地踏査報告書（共通仕様書 第1202条・第1209条第2項・第3項、調査業務は第1207条・第1210条第3項）。

- 現地で確かめたことを drafts/現地踏査の記録.csv に1件1行で書く（技術者が書く。プログラムも AI も状況を補わない）。
- 報告書の 〔現地踏査〕 は、踏査日・確認したことの表（写真番号つき）・貸与資料と相違する事項・写真に置き換わる。
- `python -m kenkon survey <フォルダ>` は、記録の抜けを知らせ、記録から現地踏査報告書の下書きと Word を作る。
"""

from __future__ import annotations

import csv
import io
import re
from dataclasses import dataclass, field
from datetime import date
from pathlib import Path

LIST_NAME = "現地踏査の記録.csv"          # drafts/ に置く
REPORT_NAME = "現地踏査報告書.md"
OUT_NAME = "現地踏査報告書.docx"
COLUMNS = ("踏査日", "地点", "項目", "確認したこと", "設計への反映", "貸与資料との相違", "写真")
KINDS = ("地形・地質", "土地利用・用地", "既設構造物", "支障物件・埋設物", "交通", "河川・排水", "環境・景観", "施工条件", "その他")
TOKEN = "〔現地踏査〕"
PHOTOS = "〔現地踏査：写真〕"      # 踏査の記録の写真だけ（「現地写真」の節）
PHOTO_TITLES = re.compile(r"(?:現地|現況|踏査)(?:の)?写真(?:集|一覧)?")
NONE = ("なし", "無", "無し", "ない")
TITLES = re.compile(r"現地踏査(?:の?(?:結果|概要|結果報告|結果の(?:報告|整理|まとめ)))?|踏査結果|現地踏査写真(?:集)?|現地調査結果")


class SurveyError(ValueError):
    pass


@dataclass
class Item:
    day: str = ""
    place: str = ""
    kind: str = ""
    seen: str = ""
    effect: str = ""
    diff: str = ""
    photos: str = ""

    def row(self) -> list[str]:
        return [self.day, self.place, self.kind, self.seen, self.effect, self.diff, self.photos]

    @property
    def files(self) -> list[str]:
        return [x.strip() for x in re.split(r"[、,，]", self.photos) if x.strip()]

    @property
    def differs(self) -> bool:
        return bool(self.diff) and self.diff not in NONE


@dataclass
class Result:
    path: Path | None              # できた Word（記録がまだなければ None）
    items: list[Item]
    created: bool = False          # 記録の表を作った
    drafted: bool = False          # 下書きを作った
    pending: int = 0
    notes: list[str] = field(default_factory=list)


def read_list(path: Path) -> list[Item]:
    raw = Path(path).read_bytes()
    try:
        text = raw.decode("utf-8-sig")
    except UnicodeDecodeError:      # Excel で「CSV」保存したもの（Shift_JIS）
        try:
            text = raw.decode("cp932")
        except UnicodeDecodeError:
            raise SurveyError(f"{Path(path).name} の文字コードを読めません（UTF-8 か Shift_JIS で保存してください）") from None
    rows = csv.DictReader(io.StringIO(text))
    if "確認したこと" not in [(c or "").strip() for c in rows.fieldnames or []]:
        raise SurveyError(f"{Path(path).name} の1行目に「確認したこと」の列がありません")
    out = []
    for r in rows:
        r = {(k or "").strip(): (v or "").strip() for k, v in r.items() if isinstance(v, str)}
        if any(r.get(c) for c in COLUMNS):
            out.append(Item(*(r.get(c, "") for c in COLUMNS)))
    return out


def write_list(path: Path, items: list[Item]) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    with path.open("w", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        w.writerow(COLUMNS)
        w.writerows(x.row() for x in items)


def items_of(project: Path) -> list[Item]:
    f = Path(project) / "drafts" / LIST_NAME
    return read_list(f) if f.is_file() else []


def recorded(project: Path) -> bool:
    """記録に1行でも書いてあるか。"""
    try:
        return bool(items_of(project))
    except (SurveyError, OSError, csv.Error):
        return False


def _date(text: str) -> date | None:
    try:
        y, m, d = (int(v) for v in text.strip().replace("/", "-").split("-"))
        return date(y, m, d)
    except ValueError:
        return None


def markdown(project: Path) -> str:
    from .forms import wareki
    from .plantables import _cell
    try:
        items = items_of(project)
    except (SurveyError, OSError, csv.Error) as e:
        return f"[要確認：現地踏査の記録（{e}）]"
    if not items:
        return f"[要確認：現地踏査の記録（drafts/{LIST_NAME}）がない。画面の「記録の表に書く」の「現地踏査の記録」に技術者が書く]"
    days = sorted({d for x in items if (d := _date(x.day))})
    out = [f"現地踏査は、{'、'.join(wareki(d) for d in days) if days else '[要確認：踏査日]'}に行った。確認した事項を次の表に示す。", "",
           "| No. | 地点 | 項目 | 確認したこと | 設計への反映 | 写真 |", "|---|---|---|---|---|---|"]
    for n, x in enumerate(items, 1):
        out.append("| " + " | ".join((
            str(n), _cell(x.place) or "[要確認：地点]", _cell(x.kind), _cell(x.seen) or "[要確認：確認したこと]",
            _cell(x.effect) or "[要確認：設計への反映（なければ「なし」）]", "、".join(f"〔写真番号：{_cell(f)}〕" for f in x.files))) + " |")
    diffs = [(n, x) for n, x in enumerate(items, 1) if x.differs]
    blank = [str(n) for n, x in enumerate(items, 1) if not x.diff]
    out.append("")
    if diffs:
        out += ["貸与資料と相違する事項は、次のとおりである。", ""]
        out += [f"- No.{n}　{_cell(x.place)}：{_cell(x.diff)}" for n, x in diffs]
    elif not blank:
        out.append("貸与資料と相違する事項は、確認されなかった。")
    if blank:
        out += ["", f"[要確認：No.{'、'.join(blank)} の貸与資料との相違の有無（なければ「なし」と書く）]"]
    files = list(dict.fromkeys(f for x in items for f in x.files))
    if files:
        out += ["", f"〔写真：{'、'.join(files)}〕"]
    return "\n".join(out) + "\n"


def photos_markdown(project: Path) -> str:
    try:
        files = list(dict.fromkeys(f for x in items_of(project) for f in x.files))
    except (SurveyError, OSError, csv.Error) as e:
        return f"[要確認：現地踏査の記録（{e}）]"
    return f"〔写真：{'、'.join(files)}〕" if files else f"[要確認：現地踏査の記録（drafts/{LIST_NAME}）に写真がない。写真のファイル名を「写真」の欄に書く]"


def expand(text: str, project: Path) -> str:
    if PHOTOS in text:
        text = text.replace(PHOTOS, photos_markdown(Path(project)))
    return text.replace(TOKEN, markdown(Path(project)).rstrip("\n")) if TOKEN in text else text


def check(project: Path, items: list[Item], led) -> list[str]:
    from . import conditions, photobook, photofig
    project = Path(project)
    notes = []
    lost: list[str] = []
    f = project / "photos" / photobook.LIST_NAME
    try:
        photos = photobook.read_list(f) if f.is_file() else []
    except (UnicodeDecodeError, csv.Error):
        photos = []
    for n, x in enumerate(items, 1):
        if not x.day:
            notes.append(f"No.{n}: 踏査日が空欄です")
        elif _date(x.day) is None:
            notes.append(f"No.{n}: 踏査日は YYYY-MM-DD で書いてください（{x.day}）")
        if x.kind and x.kind not in KINDS:
            notes.append(f"No.{n}: 項目は {'／'.join(KINDS)} のいずれかにしてください（{x.kind}）")
        lost += [p for p in x.files if photofig._find(photos, p) is None]
    if lost:
        notes.append("写真一覧にない写真：" + "、".join(dict.fromkeys(lost)) + "（写真を「現場写真」にアップロードし、「写真の説明」の画面で保存する）")
    if items and not any(x.files for x in items):
        notes.append("写真が1枚もありません（現地踏査の結果は、現地の状況を示す写真と共にまとめる。写真の列にファイル名を書く）")
    diffs = [str(n) for n, x in enumerate(items, 1) if x.differs]
    if diffs:
        mode = conditions.mode_for(led)
        path = project / "drafts" / mode.list_name
        try:
            noted = path.is_file() and any(c.kind == conditions.DIFF for c in conditions.read_list(path, mode))
        except (UnicodeDecodeError, csv.Error):
            noted = False
        if not noted:
            notes.append(f"貸与資料と相違する事項（No.{'、'.join(diffs)}）は監督職員と協議し、{mode.cond}の一覧に区分「{conditions.DIFF}」で記録してください"
                         f"（{conditions.SPEC}{mode.article}第3項）")
    return notes


def _other_report(project: Path) -> list[Path]:
    from .meeting_items import is_report_chapter
    return [f for f in sorted((project / "drafts").glob("*踏査*報告*.md")) if not is_report_chapter(f.name)]


def run(project_dir: str | Path, draft: bool = True) -> Result:
    """記録の表がなければ空の表を作る。記録があれば、現地踏査報告書の下書き（まだなければ）と Word を作る。"""
    from . import ledger, review_plan, wordstyle
    from .docx_writer import markdown_to_docx
    project = Path(project_dir)
    led = ledger.load(project)
    f = project / "drafts" / LIST_NAME
    created = not f.is_file()
    if created:
        write_list(f, [])
    items = read_list(f)
    if not items:
        return Result(None, [], created, notes=["現地踏査の記録がまだありません（技術者が書く）"])
    found = _other_report(project)
    src = found[0] if found else project / "drafts" / REPORT_NAME
    if not found:
        src.write_text("# 現地踏査報告書\n\n## 1 踏査の範囲\n\n〔位置図〕\n\n[要確認：踏査した範囲・天候・参加者]\n\n"
                       f"## 2 踏査の結果\n\n{TOKEN}\n\n## 3 設計上の課題と対応\n\n"
                       "[要確認：設計に影響する課題と対応の方針、監督職員に確認する事項を技術者が書く]\n", encoding="utf-8")
    raw = src.read_text(encoding="utf-8-sig")
    notes = check(project, items, led)
    if TOKEN not in raw:
        notes.append(f"{src.name} に {TOKEN} の印がないので、記録の表は入りません（入れるところに印を1行で書く）")
    body = review_plan.render(raw, project, led)
    if not draft:
        try:
            review_plan.final_guard(body, raw)
        except ValueError as e:
            raise SurveyError(str(e)) from None
    title = src.stem
    out = markdown_to_docx(body, project / "output" / f"{title}.docx", ledger=led, title=title, draft=draft,
                           style=wordstyle.find(project, wordstyle.kind_of(title)), photos=project)
    return Result(out, items, created, not found, review_plan.pending(body), notes)
