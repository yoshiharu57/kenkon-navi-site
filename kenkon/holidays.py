"""日本の祝日と「休日等」（行政機関の休日）の判定。

- 祝日：国民の祝日に関する法律の現行の規定（2020年以降）。振替休日・国民の休日を含む。
  2019〜2021年の特例（即位の日、東京オリンピック・パラリンピックに伴う移動）も入れている。
- 休日等：土曜・日曜・祝日・年末年始（12月29日〜1月3日）。行政機関の休日に関する法律 第1条。
- 春分の日・秋分の日は計算式による（官報で前年2月に公表される日と、2099年までは一致する）。
  公表された日と違っていたら、この表を直す。
"""

from __future__ import annotations

from datetime import date, timedelta
from functools import lru_cache


def _nth_monday(y: int, m: int, n: int) -> date:
    d = date(y, m, 1)
    d += timedelta(days=(7 - d.weekday()) % 7)  # 最初の月曜
    return d + timedelta(weeks=n - 1)


def _equinox(y: int, base: float) -> int:
    return int(base + 0.242194 * (y - 1980) - int((y - 1980) / 4))


@lru_cache(maxsize=None)
def holidays(y: int) -> dict[date, str]:
    """y 年の祝日（振替休日・国民の休日を含む）。"""
    h: dict[date, str] = {
        date(y, 1, 1): "元日",
        _nth_monday(y, 1, 2): "成人の日",
        date(y, 2, 11): "建国記念の日",
        date(y, 3, _equinox(y, 20.8431)): "春分の日",
        date(y, 4, 29): "昭和の日",
        date(y, 5, 3): "憲法記念日",
        date(y, 5, 4): "みどりの日",
        date(y, 5, 5): "こどもの日",
        _nth_monday(y, 9, 3): "敬老の日",
        date(y, 9, _equinox(y, 23.2488)): "秋分の日",
        date(y, 11, 3): "文化の日",
        date(y, 11, 23): "勤労感謝の日",
    }
    if y >= 2020:
        h[date(y, 2, 23)] = "天皇誕生日"
    elif y <= 2018:
        h[date(y, 12, 23)] = "天皇誕生日"
    # 海の日・山の日・スポーツの日（2020・2021年は東京大会に伴う特例）
    special = {2020: (date(2020, 7, 23), date(2020, 8, 10), date(2020, 7, 24)),
               2021: (date(2021, 7, 22), date(2021, 8, 8), date(2021, 7, 23))}
    sea, mountain, sports = special.get(y, (_nth_monday(y, 7, 3), date(y, 8, 11), _nth_monday(y, 10, 2)))
    h[sea] = "海の日"
    if y >= 2016:
        h[mountain] = "山の日"
    h[sports] = "スポーツの日" if y >= 2020 else "体育の日"
    if y == 2019:
        h[date(2019, 5, 1)] = "天皇の即位の日"
        h[date(2019, 10, 22)] = "即位礼正殿の儀の行われる日"
    # 国民の休日：前日と翌日が祝日である日（日曜・祝日を除く）
    for d in sorted(h):
        mid = d + timedelta(days=1)
        if mid not in h and d + timedelta(days=2) in h and mid.weekday() != 6:
            h[mid] = "国民の休日"
    # 振替休日：祝日が日曜なら、その後の最も近い祝日でない日
    for d in sorted(h):
        if d.weekday() == 6 and not h[d].startswith("振替"):
            sub = d + timedelta(days=1)
            while sub in h:
                sub += timedelta(days=1)
            h[sub] = "振替休日"
    return h


def holiday_name(d: date) -> str | None:
    return holidays(d.year).get(d)


def closed_reason(d: date) -> str | None:
    """休日等（行政機関の休日）であれば、その理由。開庁日なら None。"""
    name = holiday_name(d)
    if name:
        return name
    if (d.month == 12 and d.day >= 29) or (d.month == 1 and d.day <= 3):
        return "年末年始"
    if d.weekday() == 5:
        return "土曜日"
    if d.weekday() == 6:
        return "日曜日"
    return None


def add_business_days(d: date, n: int) -> date:
    """d の翌日から数えて、休日等を除いた n 日目。"""
    while n > 0:
        d += timedelta(days=1)
        if closed_reason(d) is None:
            n -= 1
    return d
