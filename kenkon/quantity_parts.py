"""数量計算の部品（よく使う計算式）。

YAMLの計算行に「式」の代わりに「部品: 平均断面法」と書くと、ここに登録した式で計算する。
式は数量計算書の「計算式」欄にそのまま表示されるので、技術者が検算できる。
部品の式を変えると過去の計算結果も変わるため、変更は照査技術者の確認を受けてから行う。
"""

from __future__ import annotations

from dataclasses import dataclass


@dataclass(frozen=True)
class Part:
    name: str
    group: str
    expr: str
    unit: str
    values: dict[str, str]   # 記号 → 意味
    use: str


PARTS: dict[str, Part] = {p.name: p for p in [
    # 土工
    Part("平均断面法", "土工", "(A1 + A2) / 2 * L", "m3",
         {"A1": "始点側の断面積（m2）", "A2": "終点側の断面積（m2）", "L": "区間距離（m）"},
         "掘削・盛土・路床置換など。横断図の断面積から体積を求める"),
    Part("法面積", "土工", "sqrt(H ** 2 + (N * H) ** 2) * L", "m2",
         {"H": "法高（m）", "N": "法勾配 1:N の N", "L": "延長（m）"},
         "法面整形・植生工・法枠工の面積"),
    # 擁壁・構造物
    Part("台形柱", "擁壁", "(B1 + B2) / 2 * H * L", "m3",
         {"B1": "天端幅（m）", "B2": "下端幅（m）", "H": "高さ（m）", "L": "延長（m）"},
         "重力式擁壁・もたれ式擁壁の本体、たて壁にテーパーのある擁壁"),
    Part("型枠面積", "擁壁", "H * L * M", "m2",
         {"H": "型枠高さ（m）", "L": "延長（m）", "M": "面数（両面なら2）"},
         "側面の型枠。端部・妻型枠は別の行で計算する"),
    Part("基礎材", "擁壁", "B * T * L", "m3",
         {"B": "幅（m）", "T": "厚さ（m）", "L": "延長（m）"},
         "基礎砕石・均しコンクリート"),
    # 舗装
    Part("長方形面積", "舗装", "B * L", "m2",
         {"B": "幅員（m）", "L": "延長（m）"},
         "表層・基層・路盤の面積、区画線以外の面積"),
    Part("台形面積", "舗装", "(B1 + B2) / 2 * L", "m2",
         {"B1": "始点の幅員（m）", "B2": "終点の幅員（m）", "L": "延長（m）"},
         "幅員がすりつく区間・交差点の隅切り以外の拡幅部"),
    Part("三角形面積", "舗装", "B * H / 2", "m2",
         {"B": "底辺（m）", "H": "高さ（m）"},
         "すりつけ部の三角形部分"),
    Part("層の体積", "舗装", "B * L * T", "m3",
         {"B": "幅員（m）", "L": "延長（m）", "T": "層厚（m）"},
         "路盤材・置換材の体積"),
    # 共通
    Part("延長", "共通", "L", "m",
         {"L": "延長（m）"},
         "側溝・縁石・区画線・防護柵などの延長"),
    Part("直方体", "共通", "B * H * L", "m3",
         {"B": "幅（m）", "H": "高さ・厚さ（m）", "L": "長さ（m）"},
         "床掘・既設構造物の取壊し・基礎コンクリートなど"),
]}


def get(name: str) -> Part | None:
    return PARTS.get(str(name).strip())


def names() -> list[str]:
    return list(PARTS)


def describe() -> str:
    """部品の一覧（CLIと画面で表示する）。"""
    lines = []
    group = None
    for p in PARTS.values():
        if p.group != group:
            group = p.group
            lines.append(f"■ {group}")
        vals = "、".join(f"{k}={v}" for k, v in p.values.items())
        lines.append(f"  {p.name}（{p.unit}）  式: {p.expr}")
        lines.append(f"    値: {vals}")
        lines.append(f"    用途: {p.use}")
    return "\n".join(lines)
