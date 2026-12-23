"""練習用の業務：架空の見本（samples/）の写しを利用者ごとに作り、手順を1つずつ試せるようにする。

日付は、いまが業務の途中になるようにずらす。期限の一覧・技術者の配置には出さない（agenda.project_dirs が除く）。
"""

from __future__ import annotations

import json
import re
import shutil
from dataclasses import dataclass
from datetime import date, timedelta
from pathlib import Path
from typing import Callable

from . import forms, ledger, project, review_plan

MARK = ".practice.json"        # 練習用の業務の印
SAMPLES = project.ROOT / "samples"
# 業務区分 → 見本のフォルダ、見本の日付のうち「きょう」にする日
_SOURCES = {"設計": ("design", date(2026, 7, 6)), "橋梁点検": ("bridge", date(2026, 11, 16)), "環境調査": ("env", date(2026, 11, 16))}
_ISO = re.compile(r"\b(\d{4})-(\d{2})-(\d{2})\b")
_WAREKI = re.compile(r"令和(\d+)年(\d+)月(\d+)日")


@dataclass(frozen=True)
class Lesson:
    title: str
    do: str                    # すること
    look: str                  # 見るところ
    action: str = ""           # 押すボタン（progress.BUTTONS のキー）
    page: str = ""             # 開く画面（/p/<業務>/ のあと）
    page_name: str = ""
    done: Callable[[Path], bool] | None = None      # できたかを確かめる（なければ印を出さない）


def _made(pattern: str) -> Callable[[Path], bool]:
    return lambda p: any((p / "output").glob(pattern))


def _calcs_ok(p: Path) -> bool:
    from . import calcread, calcs
    try:
        items = calcs.load(p)
        return bool(items) and not calcread.verify(p, items) and all(x.result == calcs.OK for x in items)
    except (calcs.CalcError, OSError):
        return False


def _filled(p: Path) -> bool:
    files = list((p / "drafts").glob("報告書_第*.md"))
    return bool(files) and not any(review_plan.PENDING.search(f.read_text(encoding="utf-8")) for f in files)


_LEDGER = Lesson("業務台帳を見る", "業務台帳を開き、業務名・履行期間・業務内容・体制を見る。", "書類の業務名や数量は、すべてこの台帳から写される。初めに正しく書けば、書類ごとに打ち直さなくてよい。", page="ledger", page_name="台帳を開く")
_CHECK = Lesson("食い違いを調べる", "整合チェックのボタンを押す。", "「③ 成果」に照査チェックリスト（Excel）ができる。プログラムが見るのは食い違いだけで、照査の合否は照査技術者が決める。", action="check", done=_made("照査チェックリスト.xlsx"))

LESSONS: dict[str, tuple[Lesson, ...]] = {
    "設計": (
        _LEDGER,
        Lesson("業務工程表を作る", "ボタンを押し、下の「③ 成果」から業務工程表.xlsx をダウンロードして開く。", "工程のデータから棒の工程表ができる。日程は、ボタンの下の「書くところ」で直せる。", action="schedule", done=_made("業務工程表.xlsx")),
        Lesson("数量を計算する", "ボタンを押し、「③ 成果」の数量集計表.xlsx を開く。", "式に値を入れた計算の過程と、集計が入る。値を直してもう一度押すと、集計も変わる。", action="quantity", done=_made("数量集計表.xlsx")),
        Lesson("写し間違いを見つける", "計算結果の一覧を作るボタンを押し、出てくる知らせを読む。計算書のページを開いて正しい値を確かめ、一覧の表で直して、もう一度押す。",
               "滑動の安全率を、わざと写し間違えてある。知らせが消えれば直っている。", action="calcs", page="calcread?file=delivery/安定計算書.pdf", page_name="計算書のページを見る", done=_calcs_ok),
        Lesson("[要確認] を埋める", "画面を開き、擁壁の基数を書いて保存する（答えは業務台帳の業務内容にある）。", "資料にないことは [要確認] のまま残る。残っていると、下書き表示を外した書類は作れない。", page="todo", page_name="下書きの [要確認] を1件ずつ埋める", done=_filled),
        Lesson("報告書をまとめる", "ボタンを押し、「③ 成果」の報告書（Word）を開く。", "下書きの〔業務概要〕〔計算結果〕などの印が、記録から作った表に変わっている。記録を直して作り直せば、表も変わる。", action="report", done=_made("*報告書*.docx")),
        _CHECK,
    ),
    "橋梁点検": (
        _LEDGER,
        Lesson("点検データを見る", "点検データの画面を開き、諸元・状態の記録・区分（案）を見る。", "「診断（技術者記入）」は技術者だけが書く欄で、AI もプログラムも書かない。", page="bridge?path=bridge/inspection.yaml", page_name="点検データを開く"),
        Lesson("点検調書を作る", "ボタンを押し、「③ 成果」の点検調書と点検記録様式を開く。", "点検データと写真が、国交省の様式に入っている。技術者が診断を書くまでは「未確定」と出る。", action="bridge", done=_made("点検調書_*.xlsx")),
        Lesson("写真台帳を作る", "ボタンを押し、「③ 成果」の写真台帳.xlsx を開く。", "写真の番号・説明が入っている。説明は「写真の説明」の画面で写真を見ながら直せる。", action="photos", done=_made("写真台帳.xlsx")),
        Lesson("橋ごとの進み具合を見る", "ボタンを押し、「③ 成果」の橋ごとの点検の進み具合.xlsx を開く。", "写真の抜け・区分の未確定などが並ぶ。橋が多い業務で、残りの作業を見つけるのに使う。", action="bridgestatus", done=_made("橋ごとの点検の進み具合.xlsx")),
        _CHECK,
    ),
    "環境調査": (
        _LEDGER,
        Lesson("確認種を整理する", "ボタンを押し、「③ 成果」の確認種リストを開く。", "「おいかわ」と「オイカワ」のような表記の揺れがそろい、レッドリストの重要種と照らし合わせてある。", action="env", done=_made("確認種*.xlsx")),
        Lesson("調査計画と実施状況を見る", "ボタンを押し、出てくる知らせを読む。", "調査の計画を書くと、確認記録と比べて、まだの調査や記録のない地点を知らせる。", action="envplan", done=_made("調査計画*.xlsx")),
        Lesson("重要種の位置を確かめる", "ボタンを押す。", "報告書の公開版に重要種の確認地点が出ていないかを調べる。公開してよいかは技術者が決める。", action="sensitive", done=_made("重要種の位置の確認.xlsx")),
        _CHECK,
    ),
}


def is_practice(p: Path) -> bool:
    return (Path(p) / MARK).is_file()


def folder(kind: str, user: str) -> str:
    return project.folder_name(f"練習_{kind}", user)


def _shift(text: str, days: int) -> str:
    def iso(m: re.Match) -> str:
        try:
            return (date(int(m[1]), int(m[2]), int(m[3])) + timedelta(days=days)).isoformat()
        except ValueError:
            return m[0]

    def wareki(m: re.Match) -> str:
        try:
            return forms.wareki(date(2018 + int(m[1]), int(m[2]), int(m[3])) + timedelta(days=days))
        except ValueError:
            return m[0]
    return _WAREKI.sub(wareki, _ISO.sub(iso, text))


def create(base: Path, kind: str, user: str, today: date | None = None) -> Path:
    """練習用の業務を作る。もうあれば FileExistsError。"""
    if kind not in _SOURCES:
        raise ValueError(f"業務区分は {' / '.join(_SOURCES)} のいずれかです: {kind}")
    name, day = _SOURCES[kind]
    target = Path(base) / folder(kind, user)
    if target.exists():
        raise FileExistsError(f"練習用の業務がもうあります: {target.name}")
    if not (SAMPLES / name / ledger.LEDGER_FILE).is_file():
        raise ValueError(f"見本がありません（samples/{name}）")
    # 途中で止まっても業務に見えないよう、点で始まる名前で作ってから名前を変える
    tmp = target.with_name(f".{target.name}.tmp")
    shutil.rmtree(tmp, ignore_errors=True)
    shutil.copytree(SAMPLES / name, tmp, ignore=shutil.ignore_patterns("output"))
    extra = SAMPLES / "_練習" / kind
    if extra.is_dir():
        shutil.copytree(extra, tmp, dirs_exist_ok=True)
    for d in project.COMMON_DIRS:
        (tmp / d).mkdir(exist_ok=True)
    days = ((today or date.today()) - day).days // 7 * 7          # 曜日が変わらないように週でずらす
    old = json.loads((tmp / ledger.LEDGER_FILE).read_text(encoding="utf-8"))
    for f in tmp.rglob("*"):
        if f.suffix.lower() in (".md", ".json", ".yaml", ".csv"):
            data = f.read_bytes().decode("utf-8")
            data = _shift(data, days).replace(old["業務番号"], f"練習-{kind}").replace(old["業務名"], f"【練習】{old['業務名']}")
            f.write_bytes(data.encode("utf-8"))
    (tmp / MARK).write_text(json.dumps({"利用者": user, "業務区分": kind}, ensure_ascii=False), encoding="utf-8")
    tmp.rename(target)
    return target


def delete(p: Path) -> None:
    """練習用の業務だけを消す。"""
    if not is_practice(p):
        raise ValueError("練習用の業務ではありません。消せるのは練習用の業務だけです")
    shutil.rmtree(p)


def lessons(p: Path) -> list[tuple[Lesson, bool | None]]:
    """手順と、できたか（確かめられないものは None）。"""
    if not is_practice(p):
        return []
    kind = json.loads((Path(p) / MARK).read_text(encoding="utf-8")).get("業務区分", "")
    return [(x, x.done(Path(p)) if x.done else None) for x in LESSONS.get(kind, ())]
