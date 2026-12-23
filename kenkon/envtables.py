"""環境調査の報告書の 〔確認種一覧〕〔確認種数〕〔重要種一覧〕〔調査計画〕 を表に置き換える。

- 確認記録（env/observations.csv）と重要種リスト（standards/environment/redlist.csv）から作る（確認種リスト・重要種照合と同じ）。
- 重要種の確認位置は取扱注意なので、確認種・重要種の表には地点を出さない（確認時期だけ）。
- 〔調査計画〕 は調査計画の一覧（drafts/調査計画.csv）の分類群・調査時期・期間・地点・手法・調査努力量・実施日。
  〔調査計画：地点〕 のように列の名前を書くと、分類群・調査時期とその列だけの表になる（「、」で区切ると2列以上）。
記録がないときは [要確認]。重要種かどうか・評価は技術者が確かめる。
"""

from __future__ import annotations

import re
from pathlib import Path

SPECIES = "〔確認種一覧〕"
COUNTS = "〔確認種数〕"
IMPORTANT = "〔重要種一覧〕"
PLAN = "〔調査計画〕"
PLAN_RE = re.compile(r"〔調査計画(?:[：:]([^〔〕\n]+))?〕")
PLAN_COLUMNS = ("分類群", "調査時期", "期間", "地点", "手法", "調査努力量", "実施日")
TOKENS = (SPECIES, COUNTS, IMPORTANT, PLAN)
_NO_OBS = "[要確認：確認記録（env/observations.csv）がない。現地調査の記録を書いてから Word にする]"


_EMPTY = ("[要確認：確認記録（env/observations.csv）に記録がない。調査の記録を書いてから Word にする。"
          "調査して確認種がなかったときは、技術者が確かめてその旨を書く]")


def _cell(v) -> str:
    return str(v if v is not None else "").replace("|", "／").replace("\n", " ").strip()


def _load(project: Path):
    from . import env
    path = Path(project) / "env" / "observations.csv"
    if not path.is_file():
        return None
    records, _ = env.load_observations(path)
    redlist = env.load_redlist()
    return env.summarize(records, redlist), redlist


def _group_order(species) -> dict[str, int]:
    """分類群の並び：確認記録に出てくる順。"""
    order: dict[str, int] = {}
    for g, _ in species:
        order.setdefault(g, len(order))
    return order


def _seasons(seasons: list[str], have) -> str:
    return "・".join(s for s in seasons if s in have)


def species_markdown(project: Path) -> str:
    got = _load(project)
    if not got:
        return _NO_OBS
    (seasons, species, important, _), _ = got
    if not species:
        return _EMPTY
    imp = {(g, n) for g, n, _, _ in important}
    lines = ["| No. | 分類群 | 和名 | 学名 | 確認時期 | 重要種 |", "|---|---|---|---|---|---|"]
    go = _group_order(species)
    for n, ((group, name), s) in enumerate(sorted(species.items(), key=lambda kv: (go[kv[0][0]], kv[0][1])), 1):
        lines.append(f"| {n} | {_cell(group) or '[要確認：分類群]'} | {_cell(name)} | {_cell(s['学名'])} | "
                     f"{_seasons(seasons, s['時期']) or '[要確認：調査時期]'} | "
                     f"{'○' if (group, name) in imp else ''} |")
    lines += ["", "（確認記録（env/observations.csv）から。和名の表記は種名の表記ゆれ表でそろえ、重要種は重要種リストと照合した）", "",
              "（重要種の確認位置は取扱注意のため示さない）"]
    return "\n".join(lines) + "\n"


def counts_markdown(project: Path) -> str:
    got = _load(project)
    if not got:
        return _NO_OBS
    (seasons, species, _, counts), _ = got
    if not species:   # 記録がないのに「0種」の表を出さない
        return _EMPTY
    lines = ["| 分類群 | " + " | ".join(s or "[要確認：調査時期]" for s in seasons) + " | 合計（種） |", "|---|" + "---|" * (len(seasons) + 1)]
    total = 0
    go = _group_order(species)
    for group in sorted(counts, key=lambda g: go.get(g, 99)):
        n = sum(1 for (g, _) in species if g == group)
        total += n
        lines.append(f"| {_cell(group) or '[要確認：分類群]'} | " + " | ".join(str(counts[group].get(s, 0)) for s in seasons) + f" | {n} |")
    per_season = [sum(1 for sp in species.values() if s in sp["時期"]) for s in seasons]
    lines.append("| 合計 | " + " | ".join(str(n) for n in per_season) + f" | {total} |")
    lines += ["", "（確認記録から数えた種数。時期ごとの数は、その時期に確認した種の数）"]
    return "\n".join(lines) + "\n"


def important_markdown(project: Path) -> str:
    got = _load(project)
    if not got:
        return _NO_OBS
    (seasons, species, important, _), redlist = got
    if not species:   # 記録がないのに「該当する種がない」と書かない
        return _EMPTY
    go = _group_order(species)
    if not redlist:
        return "[要確認：重要種リスト（standards/environment/redlist.csv）がない]"
    if not important:
        return "[要確認：重要種リストと照合して該当する種がない。重要種が確認されなかったことを技術者が確かめ、その旨を書く]"
    lines = ["| No. | 分類群 | 和名 | 学名 | 確認時期 | 環境省RL | 栃木県RDB | その他 |", "|---|---|---|---|---|---|---|---|"]
    for n, (group, name, s, rl) in enumerate(sorted(important, key=lambda x: (go.get(x[0], 99), x[1])), 1):
        lines.append(f"| {n} | {_cell(group)} | {_cell(name)} | {_cell(s['学名'] or rl.get('学名'))} | {_seasons(seasons, s['時期'])} | "
                     f"{_cell(rl.get('環境省RL'))} | {_cell(rl.get('栃木県RDB'))} | {_cell(rl.get('その他'))} |")
    lines += ["", "（確認記録と重要種リスト（standards/environment/redlist.csv）を照合した結果。選定基準の版は重要種リストで確かめる）", "",
              "（重要種の確認位置は取扱注意のため示さない）"]
    return "\n".join(lines) + "\n"


def plan_markdown(project: Path, only: str = "") -> str:
    from . import envplan
    from .bridge import _wareki_text
    path = Path(project) / "drafts" / envplan.LIST_NAME
    if not path.is_file():
        return f"[要確認：調査計画（drafts/{envplan.LIST_NAME}）がない。「調査計画と実施状況を作る」で作る]"
    plans = envplan.read_plan(path)
    if not plans:
        return f"[要確認：調査計画（drafts/{envplan.LIST_NAME}）に計画がない]"
    names = [w for w in re.split(r"[、,]", re.sub(r"[\s　]+", "", only)) if w]
    lost = [w for w in names if w not in PLAN_COLUMNS]
    if lost:
        return f"[要確認：調査計画の列「{'、'.join(lost)}」はない。{'・'.join(PLAN_COLUMNS)}から選ぶ]"
    keep = [n for n, c in enumerate(PLAN_COLUMNS) if not names or n < 2 or c in names]
    lines = ["| " + " | ".join(PLAN_COLUMNS[n] for n in keep) + " |", "|" + "---|" * len(keep)]
    rows: list[str] = []
    for x in plans:
        span = "〜".join(_wareki_text(d) for d in (x.begin, x.end) if d)
        done = "、".join(_wareki_text(d.strip()) for d in x.done.replace("・", "、").split("、") if d.strip())
        cells = (
            x.group or "[要確認：分類群]", x.season or "[要確認：調査時期]", span or "[要確認：期間]", x.sites or "[要確認：地点]",
            x.method or "[要確認：手法]", x.effort, done)
        rows.append("| " + " | ".join(_cell(cells[n]) for n in keep) + " |")
    lines += dict.fromkeys(rows) if names else rows      # 列を選んだとき、同じになった行は1つにする
    lines += ["", f"（調査計画（drafts/{envplan.LIST_NAME}）から）", "", "（調査時期・手法・地点は特記仕様書による）"]
    return "\n".join(lines) + "\n"


def expand(text: str, project: Path, led=None) -> str:
    for token, fn in ((SPECIES, species_markdown), (COUNTS, counts_markdown), (IMPORTANT, important_markdown)):
        if token in text:
            text = text.replace(token, fn(Path(project)).rstrip("\n"))
    return PLAN_RE.sub(lambda m: plan_markdown(Path(project), m.group(1) or "").rstrip("\n"), text)
