#!/usr/bin/env python3
"""業務番号ベースの業務フォルダを projects/_template から作成する。

使い方:
  python3 tools/new_project.py --no 2026-012 --name 国道〇号道路詳細設計 --domain 道路 --client 〇〇県

業務データをファイルサーバ等に置く場合（推奨）:
  環境変数 KENKON_PROJECTS_ROOT（または --data-root）に共有先を指定すると、
  業務フォルダの実体をそこに作り、projects/ には同名のシンボリックリンクを作る。
  例) export KENKON_PROJECTS_ROOT="//fileserver/業務/projects"
"""
import argparse
import os
import re
import shutil
import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
TEMPLATE = ROOT / "projects" / "_template"
DOMAINS = ROOT / "domains"
NO_PATTERN = re.compile(r"^\d{4}-\d{3}$")
FORBIDDEN = re.compile(r'[\\/:*?"<>|]')


def available_domains():
    return sorted(p.stem for p in DOMAINS.glob("*.md") if not p.name.startswith("_"))


def main(argv=None):
    ap = argparse.ArgumentParser(description="業務フォルダを作成する")
    ap.add_argument("--no", required=True, help="業務番号 YYYY-NNN")
    ap.add_argument("--name", required=True, help="業務名")
    ap.add_argument("--domain", required=True, help="分野（domains/ のファイル名）")
    ap.add_argument("--client", required=True, help="発注者")
    ap.add_argument("--data-root", default=os.environ.get("KENKON_PROJECTS_ROOT"),
                    help="業務フォルダの実体を置く共有先（既定: 環境変数 KENKON_PROJECTS_ROOT）")
    a = ap.parse_args(argv)

    if not NO_PATTERN.match(a.no):
        sys.exit(f"業務番号の形式が違います（YYYY-NNN）: {a.no}")
    if FORBIDDEN.search(a.name):
        sys.exit(f"業務名にフォルダ名で使えない文字があります: {a.name}")
    domains = available_domains()
    if a.domain not in domains:
        sys.exit(f"分野 '{a.domain}' はありません。選択肢: {', '.join(domains)}")

    existing = list((ROOT / "projects").glob(f"{a.no}_*"))
    if existing:
        sys.exit(f"業務番号 {a.no} のフォルダは既にあります: {existing[0].name}")

    folder = f"{a.no}_{a.name}"
    link = ROOT / "projects" / folder
    # 相対パスはカレントディレクトリ基準で絶対パスにする（リンクの参照先が projects/ 基準にずれるのを防ぐ）
    dest = Path(a.data_root).resolve() / folder if a.data_root else link
    if dest.exists():
        sys.exit(f"既に存在します: {dest}")
    shutil.copytree(TEMPLATE, dest)
    for gk in dest.rglob(".gitkeep"):
        gk.unlink()

    claude_md = dest / "CLAUDE.md"
    text = claude_md.read_text(encoding="utf-8")
    for key, val in {"業務番号": a.no, "業務名": a.name, "分野": a.domain, "発注者": a.client}.items():
        text = text.replace("{{" + key + "}}", val)
    claude_md.write_text(text, encoding="utf-8")

    secret = dest / "機密語.txt"
    with secret.open("a", encoding="utf-8") as f:
        f.write(f"{a.name}\n{a.client}\n")

    if a.data_root:
        try:
            os.symlink(dest, link, target_is_directory=True)
            print(f"リンクを作成しました: projects/{folder} -> {dest}")
        except OSError as e:
            print(f"注意: リンクを作成できませんでした（{e}）。Windows は開発者モードを有効にするか、"
                  f"管理者 PowerShell で New-Item -ItemType SymbolicLink -Path \"{link}\" -Target \"{dest}\" を実行してください。")
    print(f"作成しました: {dest}")
    print("次の作業: 特記仕様書を 00_契約・仕様/ に入れ、/conditions", a.no, "を実行")
    print("機密語.txt に地名・関係者名など外部検索で使ってはいけない語を追記してください。")


if __name__ == "__main__":
    for _s in (sys.stdout, sys.stderr):
        _s.reconfigure(encoding="utf-8")
    main()
