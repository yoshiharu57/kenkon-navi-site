"""コマンドライン: python -m kenkon <コマンド> ...

Claude Code（専門AI担当）からも、人が直接でも使える。
"""

from __future__ import annotations

import argparse
from datetime import date
import sys
from pathlib import Path

from . import ocr, carry, emergency, survey, siteinfo, specs, calcs, compare, construction, estimate, handover, improve, obstacles, recycling, flow, outline, tables, todo, agenda, articles, kinds, basis, deliverables, roadwork, conditions, ecodesign, studyresults, infosec, envplan, inquiries, thirdparty, sensitive, bridgestatus, planchange, staff, bridge, changes, check, completion, incidents, liaison, plancheck, privacy, repairs, subcontract, extension, sitework, submittals, loans, meeting_items, monthly, delivery, edelivery, env, ledger, ledgerread, forms, pdftext, photobook, progress, project, report, quantity, quantity_parts, redlist, review_plan, review_report, schedule, search
from .docx_writer import markdown_to_docx


def _project(path: str) -> Path:
    p = Path(path)
    if not (p / ledger.LEDGER_FILE).exists():
        sys.exit(f"業務フォルダではありません（ledger.json がない）: {p}")
    return p


def cmd_new(a):
    target = project.create(a.number, a.name, a.type)
    print(f"業務フォルダを作成しました: {target}")
    print("次に、設計書・特記仕様書などを input/ に入れてください。")


def cmd_extract(a):
    p = _project(a.project)
    results = pdftext.extract_dir(p / "input", p / "input" / "_text")
    if not results:
        print("input/ に PDF・Word（.docx）・Excel（.xlsx）がありません。")
    for old in pdftext.old_formats(p / "input"):
        print(f"  読めません: {old.name}（.doc・.xls は .docx・.xlsx か PDF で保存し直す）")
    for dest, empty in results:
        msg = f"  文字が取れないページ: {empty}（スキャン画像の可能性。目視で確認）" if empty else ""
        print(f"抽出: {dest}{msg}")


def cmd_ocr(a):
    p = _project(a.project)
    if why := ocr.missing():
        sys.exit(why)
    try:
        nos = [n for x in a.pages.split(",") if x for lo, _, hi in [x.partition("-")] for n in range(int(lo), int(hi or lo) + 1)] if a.pages else None
    except ValueError:
        sys.exit("ページは 3 や 1-8,12 のように書いてください")
    res = ocr.run(p, a.file, nos, a.again, tell=lambda done, total, name: print(f"  {done}/{total} {name}") if name else None)
    print(ocr.message(res))


def cmd_ledger(a):
    led = ledger.load(_project(a.project))
    if not led.issues:
        print("業務台帳: 指摘なし")
    for i in led.issues:
        print(i)
    if any(i.level == "エラー" for i in led.issues):
        sys.exit(1)


def cmd_ledgerread(a):
    p = _project(a.project)
    res = ledgerread.run(p)
    for c in res.items:
        print(f"[{c.state}] {c.field}：{' / '.join(c.lines) or '—'}（{c.source}）")
        if c.note:
            print(f"    注意：{c.note}")
        if c.state == ledgerread.DIFF:
            print(f"    今の台帳：{c.now}")
    for n in res.notes:
        print(f"[確認] {n}")
    none = [k for k in ledgerread.FIELDS if not any(c.field == k for c in res.items)]
    if res.files and none:
        print(f"読み取れなかった欄：{'、'.join(none)}（資料を見て書く。なければ [要確認]）")
    print("業務台帳は書き換えていません。資料のページと見比べて、使う値だけを ledger.json（画面の「台帳を開く」）に入れてください")


def cmd_status(a):
    p = _project(a.project)
    led = ledger.load(p)
    items = progress.steps(p, led)
    print(f"{led.get('業務名') or p.name}（{led.get('業務区分') or '業務区分 未入力'}）の進み具合")
    for s in items:
        if s.status == progress.NA:
            continue
        hint = f"　→ {s.button}" if s.status in (progress.CHECK, progress.TODO) and s.button else ""
        print(f"  [{s.status}] {s.label}：{s.detail}{hint}")
    na = [s.label for s in items if s.status == progress.NA]
    if na:
        print(f"  今は対象外（{len(na)}件。起きたとき・必要になったときに使う）：" + "、".join(na))
    print("  " + "／".join(f"{k} {v}" for k, v in progress.summary(items).items()))
    dl = progress.deadlines(p, led)
    if dl:
        print("期限")
        for d in dl:
            print(f"  {d.day.isoformat()}　{d.label}：{d.text}" + (f"（{d.note}）" if d.note else ""))


def cmd_deadlines(a):
    root = Path(a.root)
    if not root.is_dir():
        sys.exit(f"フォルダがありません: {root}")
    res = agenda.collect(agenda.project_dirs(root), days=a.days)
    out = Path(a.out) if a.out else root
    x = agenda.write_excel(res, out / agenda.XLSX_NAME)
    c = agenda.write_ics(res, out / agenda.ICS_NAME)
    print(f"期限の一覧（過ぎたもの {len(res.overdue)}件、{a.days}日以内 {len(res.rows) - len(res.overdue)}件）")
    for r in res.rows:
        d = r.deadline
        print(f"  {d.day.isoformat()}　{d.text}　[{r.number}] {r.name}：{d.label}")
    for name in res.skipped:
        print(f"  確認: {name} の業務台帳を読めません")
    print(f"出力しました: {x}、{c}（予定表に取り込める）")


def cmd_references(a):
    from . import references
    root = Path(a.root)
    if not root.is_dir():
        sys.exit(f"フォルダがありません: {root}")
    if a.allow:
        added, gone = references.add_allowed(root, a.allow)
        print(f"写してよい言葉に {len(added)}語を足しました" + (f"（{'、'.join(added)}）" if added else "（すべて既にあります）"))
        for k, ws in gone.items():
            print(f"  {k}：写さない言葉から {'、'.join(ws)} を消しました（見直し済みだったものは、見直し直しを知らせます）")
        if not gone:
            print("  写さない言葉に同じ言葉はありませんでした")
        return
    if a.reviewed:
        kind, _, name = a.reviewed.replace("／", "/").partition("/")
        d = references.root(root) / kind / name
        if kind not in references.KINDS or not name or not d.is_dir():
            sys.exit(f"参考報告書が見つかりません: {a.reviewed}（「種類/参考業務」の形で。例：設計/道路予備設計_サンプル1）")
        try:
            rec = references.mark_reviewed(d, a.by or "")
        except (FileNotFoundError, ValueError) as e:
            sys.exit(str(e))
        print(f"{kind}／{d.name} の写さない言葉（{rec['言葉の数']}語）を {rec['日付']} に {rec['見直した人']} が見直したと記録しました"
              f"（{references.REVIEW_NAME}。後で言葉が変わると「見直した後に言葉が変わった」と知らせます）")
        return
    res = references.prepare(root, force=a.force)
    print(f"参考報告書の置き場所: {res.root}")
    if not res.refs:
        print("  参考報告書がまだありません。種類のフォルダ（" + "・".join(references.KINDS) + "）の中に業務ごとのフォルダを作り、PDF を入れてください")
    for r in res.refs:
        chs = sum(len(d.chapters) for d in r.docs)
        print(f"  {r.kind}／{r.name}：PDF {len(r.docs)}件、章 {chs}、写さない言葉 {len(r.words)}"
              + ("（候補を作りました。技術者が見直してください）" if r.words_created else ""))
    for n in res.notes:
        print(f"  確認: {n}")


def cmd_staff(a):
    root = Path(a.root)
    if not root.is_dir():
        sys.exit(f"フォルダがありません: {root}")
    made = staff.ensure_roster(root)
    res = staff.collect(agenda.project_dirs(root), staff.roster_path(root), days=a.days)
    out = staff.write_excel(res, (Path(a.out) if a.out else root) / staff.OUT_NAME)
    if made:
        print(f"技術者名簿（{res.roster}）を見出しだけで作りました。氏名・資格・部門・区分・登録番号・有効期限を1行に1つの資格で書いてください")
    print(f"技術者の配置（実施中・これからの業務。技術者 {len(res.counts)}人、資格 {len(res.quals)}件、"
          f"有効期限が過ぎた・{a.days}日以内 {len(res.expiring)}件）")
    for c in res.counts:
        print(f"  {c.person}　主任 {c.chief}・照査 {c.checker}・担当 {c.staff}（計 {c.total}件）")
    for w in res.notes:
        print(f"  確認: {w}")
    for name in res.skipped:
        print(f"  確認: {name} の業務台帳を読めません")
    print(f"出力しました: {out}")


def cmd_docx(a):
    p = _project(a.project)
    src = Path(a.markdown)
    if not src.is_absolute():
        src = p / src
    led = ledger.load(p)
    title = a.title or src.stem
    out = p / "output" / f"{title}.docx"
    from . import wordstyle
    style = wordstyle.find(p, wordstyle.kind_of(title))
    raw = src.read_text(encoding="utf-8")
    body = review_plan.render(raw, p, led)
    if a.final:
        try:
            review_plan.final_guard(body, raw)
        except ValueError as e:
            sys.exit(f"エラー: {e}")
    markdown_to_docx(body, out, ledger=led, title=title,
                     draft=not a.final, style=style, photos=p)
    print(f"Wordを出力しました: {out}" + ("" if a.final else "（下書き表示つき）")
          + (f"。書式の見本（{wordstyle.DIR}/{style.name}）の書式で作りました" if style else ""))


def cmd_parts(a):
    print(quantity_parts.describe())


def cmd_quantity(a):
    p = _project(a.project)
    outs = quantity.run(p, draft=not a.final)
    if not outs:
        print("quantities/ に計算データ（*.yaml）がありません（記入前のひな形 sample.yaml は計算しません。寸法と根拠の図面番号を書いてください）。")
    for o in outs:
        print(f"{'数量集計表' if o.name == quantity.SUMMARY_NAME else '数量計算書'}を出力しました: {o}")


def cmd_conditions(a):
    res = conditions.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"  一覧（drafts/{res.mode.list_name}）を作りました。{res.mode.cond}を1件ずつ書いてください")
    print(f"{res.mode.cond}の一覧を出力しました: {res.path}（{len(res.items)}件、承諾・協議の記録がない {len(res.open_items)}件）"
          + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_eco(a):
    res = ecodesign.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"  一覧（drafts/{ecodesign.LIST_NAME}）を作りました。項目ごとに検討の内容か対象外の理由を書いてください")
    print(f"環境配慮・維持管理の検討一覧を出力しました: {res.path}（{len(res.items)}件、未検討・協議待ち {len(res.open_items)}件）"
          + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_results(a):
    res = studyresults.run(_project(a.project), draft=not a.final)
    print(f"調査業務の成果の確認を出力しました: {res.path}（報告書の章 {res.chapters}件、見当たらない {len(res.missing)}件）"
          + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_articles(a):
    items = articles.for_kind(articles.load(), a.kind)
    out = articles.write_excel(items, Path(a.out) if a.out else Path(articles.OUT_NAME), a.kind)
    print(f"条文の対応表を出力しました: {out}（{len(items)}条、建コンナビで扱う条文 {sum(1 for x in items if x.handled)}条）")


def cmd_carry(a):
    dst, src = _project(a.project), _project(a.source)
    try:
        res = carry.run(dst, src)
        for n, x in enumerate(res.items, 1):
            print(f"{n}. [{x.state}] {x.group}／{x.title}{'｜' + x.detail if x.detail else ''}{'　注意：' + x.note if x.note else ''}")
        for n in res.notes:
            print(f"[確認] {n}")
        if not a.pick:
            print("何も写していません。写すものの番号を --pick 1,3 のように指定してください（選ぶのは技術者）" if res.new else "新しく写せるものはありません")
            return
        nums = {int(t) for t in a.pick.split(",") if t.strip().isdigit()}
        picked = [x for n, x in enumerate(res.items, 1) if n in nums]
        if len(picked) != len([t for t in a.pick.split(",") if t.strip()]) or any(x.state != carry.NEW for x in picked):
            raise carry.CarryError("--pick には「写せる」の番号だけを書いてください（何も写していません）")
        done = carry.apply(dst, src, [x.key for x in picked])
    except carry.CarryError as e:
        raise SystemExit(str(e)) from None
    print(f"{len(done)}件を写しました。承諾日などの日付は写していません。今回の業務に合うかを技術者が確かめてください")


def cmd_search(a):
    p = _project(a.project) if a.project else None
    projects = Path("projects") if p is None else p.resolve().parent
    try:
        res = search.run(" ".join(a.words), p, standards=not a.no_standards, projects=projects if a.references else None, kind=a.kind or "")
    except search.SearchError as e:
        raise SystemExit(str(e)) from None
    for group, docs in res.groups():
        print(f"■ {group}")
        for d in docs:
            print(f"  {d.label}（{d.total}か所）")
            for h in d.hits:
                print(f"    {h.where}：{h.before}【{h.word}】{h.after}")
    print(f"{res.total}か所で見つかりました" if res.docs else "見つかりませんでした（言葉を短くするか、別の言い方でさがしてください）")
    for n in res.notes:
        print(f"[確認] {n}")
    if res.skipped:
        print(f"[確認] さがしていないファイルが{len(res.skipped)}件あります（Word・Excel の成果など）")


def cmd_kinds(a):
    items = kinds.load(a.kind)
    out = kinds.write_excel(items, Path(a.out) if a.out else Path(kinds.OUT_NAME), a.kind)
    note = "（橋梁点検には共通仕様書の種別ごとの条がありません。道路橋定期点検要領による）" if a.kind == "橋梁点検" else ""
    print(f"設計種別・調査種別の一覧を出力しました: {out}（{len(items)}種別）{note}")


def cmd_roadwork(a):
    res = roadwork.run(_project(a.project), draft=not a.final)
    got = f"、受領の記録がない標準の貸与資料 {len(res.not_received)}件" if res.mode.kind == roadwork.DESIGN else ""
    print(f"{res.mode.title}の確認を出力しました: {res.path}（{res.mode.what} {len(res.kinds)}件、見当たらない項目 {len(res.missing)}件、条件つき {len(res.optional)}件"
          f"{got}）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_deliverables(a):
    res = deliverables.run(_project(a.project), draft=not a.final)
    print(f"設計種別の成果品一覧表との照合を出力しました: {res.path}（設計種別 {len(res.matches)}件、成果品 {len(res.rows)}件、"
          f"名前が見当たらない {len(res.missing)}件）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_bridgestatus(a):
    res = bridgestatus.run(_project(a.project), draft=not a.final)
    counts = "、".join(f"{s} {res.count(s)}橋" for s in bridgestatus.ORDER if res.count(s))
    print(f"橋ごとの点検の進み具合を出力しました: {res.path}（全{len(res.rows)}橋：{counts}。点検予定日を過ぎた橋 {len(res.late)}橋）"
          + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_bridge(a):
    res = bridge.run_all(_project(a.project), final=a.final)
    if res.created:
        print(f"橋梁一覧から点検データを {len(res.created)}件 作りました: {'、'.join('bridge/' + n for n in res.created)}")
    for out, insp in res.results:
        m = insp.mlit
        print(f"{insp.bridge.get('橋梁名') or out.stem}：点検調書（下書き）{out.name}、"
              f"国交省の点検記録様式（様式1〜3）{m.path.name}{'' if m.final else '（下書き）'}")
        for w in insp.warnings:
            print(f"  確認: {w}")
        print(f"  状況写真 {len(m.photos)}枚に写真番号を割り当て、photos/ の写真を {m.pictures}枚 貼りました"
              "（対応は点検調書の「国交省様式への差し込み」シート）")
        for w in m.warnings:
            print(f"  様式の確認: {w}")
    print(f"点検結果総括表を出力しました: {res.summary}（{len(res.results)}橋）")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_env(a):
    out, n_species, n_important, has_rl = env.run(_project(a.project), Path(a.redlist) if a.redlist else None)
    print(f"確認種リストを出力しました: {out}（{n_species}種、重要種 {n_important}種）")
    if not has_rl:
        print("  注意: 重要種リスト（standards/environment/redlist.csv）が未登録のため、照合していません。")


def cmd_redlist(a):
    out, n, notes = redlist.run(Path(a.source), Path(a.out) if a.out else redlist.REDLIST_FILE)
    print(f"重要種リストを作成しました: {out}（{n}種）。出典は {out.with_name(redlist.SOURCE_FILE.name)}")
    for w in notes:
        print(f"  確認: {w}")


def cmd_edelivery(a):
    res = edelivery.run(_project(a.project))
    if res.created:
        print(f"電子納品の準備のひな形を作りました: {edelivery.FILE.as_posix()}（業務台帳・会社情報から。契約書を見て直す）")
    print(f"電子納品の事前確認を出力しました: {res.path}（要修正 {len(res.errors)}件）")
    for f in res.errors:
        print(f"  要修正: {f.area} {f.target}: {f.message}")


def cmd_delivery(a):
    res = delivery.run(_project(a.project))
    if res.created:
        print(f"成果品の構成のひな形を作りました: {delivery.FILE.as_posix()}（業務台帳の成果品から。ファイルは名前で選んだ候補なので確かめて直す）")
    print(f"成果品一覧を出力しました: {res.list_path}")
    if res.zip_path:
        print(f"成果品をまとめました: {res.zip_path}")
    else:
        print("ZIP は作っていません（次の指摘を直してから、もう一度実行してください）")
        for t in res.problems:
            print(f"  確認: {t}")


def cmd_review(a):
    res = review_report.run(_project(a.project), stage=a.stage, final=a.final)
    c = res.counts
    print(f"照査報告書を出力しました: {res.path}（{res.source.name} から。○{c['○']} ×{c['×']} －{c['－']} 未記入{c['未記入']}）"
          + ("" if a.final else "（下書き表示つき）"))
    for t in res.open_items:
        print(f"  確認: 対応が未記入の指摘 {t}")
    if res.blank_items:
        print(f"  確認: 照査結果が未記入の項目 {len(res.blank_items)}件")


def cmd_schedule(a):
    res = schedule.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"工程データのひな形を作りました: {schedule.FILE.as_posix()}（業務台帳の業務内容・打合せから。日付は空欄）")
    print(f"業務工程表を出力しました: {res.xlsx}、{res.md.name}（下書きの {schedule.TOKEN} はWordにするときこの表になる）")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_report(a):
    res = report.run(_project(a.project), title=a.title, final=a.final)
    print(f"報告書を出力しました: {res.path}（{len(res.chapters)}章：" + "、".join(f"第{c.no}章" for c in res.chapters) + "）"
          + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_outline(a):
    res = outline.run(_project(a.project), ref=a.ref or "", file=a.file or "", force=a.force, doc_kind=a.doc)
    print(f"参考報告書 {res.ref} の章立て（章 {sum(1 for h in res.headings if h.level == 1)}・節と項 "
          f"{sum(1 for h in res.headings if h.level > 1)}）から、{a.doc}の下書きのひな形を作りました（{len(res.written)}ファイル）")
    for p in res.written:
        print(f"  作成: drafts/{p.name}")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_wordstyle(a):
    from . import wordstyle
    res = wordstyle.run(_project(a.project), kind=a.doc, src=a.source, ref=a.ref or "", file=a.file or "", force=a.force,
                       cover=not a.no_cover)
    print(f"書式の見本を作りました: {res.path}（{res.source} から。本文 {res.removed_body}段落・表、"
          f"ヘッダー・フッターの文字 {res.removed_header}文字を消しました）")
    for w in res.notes:
        print(f"  書式: {w}")
    print(f"  {'報告書をまとめる（report）' if a.doc == '報告書' else '名前に「計画書」を含む下書きを Word にする（docx）'}ときにこの書式を使います")


def cmd_todo(a):
    res = todo.run(_project(a.project))
    print(f"[要確認] の一覧を出力しました: {res.path}（下書き {len(res.docs)}ファイル、[要確認] {len(res.items)}件"
          + (f"、前の一覧は {res.before}件" if res.before is not None else "")
          + (f"、担当などの記入 {res.kept}件を引き継ぎ" if res.kept else "") + "）")
    for s, n in res.by_source()[:5]:
        print(f"  もとの記録を書くと {n}件 消える：{s}")


def cmd_tables(a):
    res = tables.run(_project(a.project))
    for u in res.uses:
        print(f"  {u.token}（{'、'.join(u.files)}）：[要確認] {u.pending}件　もと：{u.source}")
    if not res.uses:
        print("  下書きに表の差し込みの印はありません")
    for t, fs in res.unknown.items():
        print(f"  確認: 置き換わらない印 {t}（{'、'.join(fs)}）。印の名前の書き違いか、業務台帳にない値")
    print(f"表の差し込みの確認を出力しました: {res.path}（印 {len(res.uses)}種類、表から出る [要確認] {res.pending}件）")


def cmd_flow(a):
    res = flow.run(_project(a.project), draft_mark=not a.final)
    print(f"業務のフローチャートを出力しました: {res.path}（作業 {len(res.steps)}件、{res.source}{'から案を作った' if res.made else ''}）" + ("" if a.final else "（下書き表示つき）"))
    print(f"  作業の順番、照査と打合せの時期は drafts/{flow.LIST_NAME} で技術者が直してください。業務計画書・報告書には 〔業務フロー〕 の印で入ります")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_emergency(a):
    res = emergency.run(_project(a.project), draft=not a.final)
    print(f"緊急時の連絡体制を出力しました: {res.path}（連絡先 {len(res.contacts)}件、[要確認] {res.pending}件）" + ("" if a.final else "（下書き表示つき）"))
    print(f"  連絡先は drafts/{emergency.LIST_NAME} に技術者が書いてください。業務計画書には 〔緊急連絡体制〕 の印で入ります")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_compare(a):
    res = compare.run(_project(a.project), draft=not a.final)
    if res.added:
        print(f"drafts/{compare.LIST_NAME} に、下書きの印にある検討の行を足しました: {'、'.join(res.added)}")
    if res.path is None:
        print(f"drafts/{compare.LIST_NAME} に、比べる案を1案1行で書いてください")
    else:
        print(f"比較検討表を出力しました: {res.path}（検討 {len(res.studies)}件、[要確認] {res.pending}件）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_handover(a):
    res = handover.run(_project(a.project), draft=not a.final)
    if res.added:
        print(f"drafts/{handover.LIST_NAME} に、業務の記録で終わっていないものから候補 {res.added}件を足しました")
    if res.path is None:
        print(f"drafts/{handover.LIST_NAME} に申し送る事項を書くか、候補の「載せる」の列を決めてください（ないときは、申し送る内容に「なし」）")
    else:
        print(f"申し送り事項を出力しました: {res.path}（[要確認] {res.pending}件）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_estimate(a):
    res = estimate.run(_project(a.project), draft=not a.final)
    if res.added:
        print(f"drafts/{estimate.LIST_NAME} に、数量計算データの項目 {res.added}件を足しました")
    if res.path is None:
        print(f"drafts/{estimate.LIST_NAME} に、監督職員と協議した単価を書いてください（数量が空欄の行は数量計算データの数量を使います）")
    else:
        print(f"概算工事費を出力しました: {res.path}（[要確認] {res.pending}件）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_construction(a):
    res = construction.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"drafts/ に記録の表を作りました: {'、'.join(res.created)}")
    if res.path is None:
        print("施工方法・使用機械など（施工計画.csv）と、日当り施工量など（施工計画_工程.csv）を書いてください")
    else:
        end = construction.total_days(res.bars)
        print(f"施工計画書を出力しました: {res.path}（{f'全体の工程 {end}日、' if end else ''}[要確認] {res.pending}件）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_obstacles(a):
    res = obstacles.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"drafts/{obstacles.LIST_NAME} を作りました")
    if res.path is None:
        print(f"drafts/{obstacles.LIST_NAME} に、地下埋設物と地上物件を1件1行で書いてください（ないときは、種類に「なし」）")
    else:
        print(f"支障物件・埋設物の一覧を出力しました: {res.path}（{sum(not x.none for x in res.items)}件、支障あり {sum(x.state == obstacles.HIT for x in res.items)}件）")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_recycling(a):
    res = recycling.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"drafts/ に記録の表を作りました: {'、'.join(res.created)}")
    if res.path is None:
        print("建設資材の利用量と建設副産物の発生量の内訳を書いてください（使わない・発生しない種類は行を消すか、総量に 0）")
    else:
        print(f"リサイクル計画書を出力しました: {res.path}（[要確認] {res.pending}件）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_siteinfo(a):
    res = siteinfo.run(_project(a.project), draft=not a.final)
    if res.added:
        print(f"報告書の下書きで使う項目の行を足しました：{'、'.join(res.added)}")
    if res.path is None:
        print(f"drafts/{siteinfo.LIST_NAME} に、計画箇所の現況・法規制を、資料で確かめて1項目1行で書いてください")
    else:
        print(f"現況の整理を出力しました: {res.path}（{len(res.items)}項目）")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_specs(a):
    res = specs.run(_project(a.project), draft=not a.final)
    if res.added:
        print(f"報告書の下書きで使う節の行を足しました（要らない項目は行を消す）：{'、'.join(res.added)}")
    if res.path is None:
        print(f"drafts/{specs.LIST_NAME} に、設計で決めた寸法・規格を1つ1行で書いてください")
    else:
        print(f"設計諸元の一覧を出力しました: {res.path}（{len(res.items)}行、規定値を満たさないもの {sum(x.result == calcs.NG for x in res.items)}行）")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_calcs(a):
    res = calcs.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"drafts/{calcs.LIST_NAME} を作りました")
    if res.path is None:
        print(f"drafts/{calcs.LIST_NAME} に、設計計算の照査を1つ1行で、計算書から写してください")
    else:
        print(f"計算結果の一覧を出力しました: {res.path}（照査 {len(res.items)}件、許容値を満たさないもの {sum(x.result == calcs.NG for x in res.items)}件）")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_improve(a):
    res = improve.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"drafts/{improve.LIST_NAME} を作りました")
    if res.path is None:
        print(f"drafts/{improve.LIST_NAME} に、検討したことを1件1行で書いてください（検討して当たるものがなかったときは、項目に「なし」）")
    else:
        print(f"コスト縮減・新技術などの検討を出力しました: {res.path}（[要確認] {res.pending}件）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_survey(a):
    res = survey.run(_project(a.project), draft=not a.final)
    if res.path is None:
        print(f"drafts/{survey.LIST_NAME} に、現地で確かめたことを1件1行で書いてください（{'・'.join(survey.COLUMNS)}）")
        return
    print(f"現地踏査報告書を出力しました: {res.path}（記録 {len(res.items)}件、[要確認] {res.pending}件）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_basis(a):
    res = basis.run(_project(a.project), draft=not a.final)
    print(f"使用する技術基準の一覧を出力しました: {res.path}（{len(res.items)}件、承諾の記録なし {len(res.open_items)}件）"
          + ("" if a.final else "（下書き表示つき）"))
    if res.added:
        print(f"  一覧（drafts/{basis.LIST_NAME}）に業務台帳の適用基準 {res.added}件を追加しました。承諾の申請日・承諾日・承諾の記録を書いてください")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_planchange(a):
    res = planchange.run(_project(a.project), draft=not a.final)
    print(f"業務計画書の変更の確認を出力しました: {res.path}（{res.base['区分']}（{res.base['日付']}）から変わった項目 {len(res.diffs)}）"
          + ("" if a.final else "（下書き表示つき）"))
    for d in res.diffs:
        print(f"  変わった: {d.item}　{d.before or '（空欄）'} → {d.now or '（空欄）'}")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_sensitive(a):
    res = sensitive.run(_project(a.project), draft=not a.final)
    print(f"重要種の位置の確認を出力しました: {res.path}（重要種 {len(res.species)}種、文書 {len(res.files)}件（公開版 {len(res.public_files)}件）、"
          f"公開版で要修正 {len(res.public_hits)}箇所、参考 {len(res.hits) - len(res.public_hits)}箇所）" + ("" if a.final else "（下書き表示つき）"))
    print("  この一覧は重要種の確認位置を含むため取扱注意（社外に出さない）")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_envplan(a):
    res = envplan.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"  調査計画のひな形（drafts/{envplan.LIST_NAME}）を作りました。予定期間・地点・手法・調査努力量を書いてください")
    done = sum(1 for x in res.plans if x.state == envplan.DONE)
    print(f"調査計画と実施状況を出力しました: {res.path}（計画 {len(res.plans)}件、実施済み {done}件、"
          f"予定期間を過ぎた（記録なし） {len(res.late)}件）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_thirdparty(a):
    res = thirdparty.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"  記録の表（drafts/{thirdparty.LIST_NAME}）を作りました。第三者被害のおそれのある箇所を1件ずつ書いてください")
    unrep = sum(1 for x in res.records if not x.done and not x.reported)
    print(f"第三者被害・応急措置の記録を出力しました: {res.path}（{len(res.records)}件、措置なし・未報告 {unrep}件、"
          f"報告の要否を確かめる橋 {len(res.watch)}橋）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_inquiries(a):
    res = inquiries.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"  記録の表（drafts/{inquiries.LIST_NAME}）を作りました。質問・問合せ・設計図書の点検（疑義）を1件ずつ書いてください")
    asked = sum(1 for x in res.open_items if x.kind == inquiries.ASKED)
    print(f"質疑応答の記録を出力しました: {res.path}（{len(res.items)}件、発注者からの問合せで未回答 {asked}件、"
          f"受注者からの質問で回答待ち {sum(1 for x in res.open_items if x.kind == inquiries.ASK)}件、"
          f"設計図書の疑義で指示待ち {sum(1 for x in res.open_items if x.kind == inquiries.DOUBT)}件）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_loans(a):
    res = loans.run(_project(a.project), draft=not a.final)
    print(f"貸与資料管理簿を出力しました: {res.path}（{len(res.loans)}件、返却・消去の記録なし {len(res.open_loans)}件）"
          + ("" if a.final else "（下書き表示つき）"))
    if res.added:
        print(f"  管理簿（drafts/{loans.LIST_NAME}）に業務台帳の貸与資料 {res.added}件を追加しました。受領日・形態・保管場所を書いてください")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_changes(a):
    res = changes.run(_project(a.project), draft=not a.final)
    print(f"業務内容変更対比表を出力しました: {res.path}（{len(res.lines)}項目、変更 {len(res.changed)}項目）"
          + ("" if a.final else "（下書き表示つき）"))
    if res.added:
        print(f"  一覧（drafts/{changes.LIST_NAME}）に業務台帳の業務内容 {res.added}件を追加しました。変更数量・変更理由・根拠を書いてください")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_extension(a):
    res = extension.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"履行期間の変更の元データ（{extension.FILE.as_posix()}）を業務台帳・工程データから作りました。延長理由・影響日数・変更後の日付を書いてください")
    days = f"{res.days}日" if res.days is not None else "[要確認]"
    print(f"履行期間変更理由書を出力しました: {res.path}（延長 {days}）" + ("" if a.final else "（下書き表示つき）"))
    if res.plan:
        print(f"変更工程表を出力しました: {res.plan}")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_sitework(a):
    res = sitework.run(_project(a.project), draft=not a.final)
    for name in res.created:
        print(f"記録の表（drafts/{name}）を作りました。現地作業の日ごと・身分証明書の人ごとに書いてください")
    print(f"現地作業管理表を出力しました: {res.path}（{len(res.works)}日、休日等・夜間 {len(res.off_hours)}日、身分証明書 {len(res.cards)}人）"
          + ("" if a.final else "（下書き表示つき）"))
    for c in res.cards:
        if c.due and not c.returned:
            print(f"  身分証明書の返却期限: {c.name} {c.due.isoformat()}")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_completion(a):
    res = completion.run(_project(a.project), draft=not a.final)
    print(f"完了検査準備表を出力しました: {res.path}（{len(res.rows)}項目、要対応 {res.count(completion.ACTION)}件、"
          f"技術者が確認 {res.count(completion.ENGINEER)}件）" + ("" if a.final else "（下書き表示つき）"))
    for r in res.rows:
        if r.state in (completion.ACTION, completion.ENGINEER):
            print(f"  {r.state}: {r.name}（{r.basis}）{r.detail}")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_repairs(a):
    res = repairs.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"記録の表（drafts/{repairs.LIST_NAME}）を作りました。検査職員の修補の指示を書いてください")
    print(f"修補管理表を出力しました: {res.path}（{len(res.repairs)}件、未完了・確認待ち {len(res.open)}件）"
          + ("" if a.final else "（下書き表示つき）"))
    for r in res.open:
        print(f"  {r.label}: 期限 {r.due.isoformat() if r.due else '[要確認]'}（{r.state(res.today)}）")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_subcontract(a):
    res = subcontract.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"記録の表（drafts/{subcontract.LIST_NAME}）を作りました。再委託するときに協力者と内容を書いてください")
    print(f"再委託管理表を出力しました: {res.path}（{len(res.subs)}件、承諾・書面の契約の記録が足りないもの {len(res.open)}件）"
          + ("" if a.final else "（下書き表示つき）"))
    if res.subs:
        print(f"  再委託の金額の合計 {res.total:,} 円（うち承諾が必要なもの {res.approved_total:,} 円"
              + (f"、業務委託料の {res.ratio}%" if res.ratio is not None else "") + "）")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_liaison(a):
    res = liaison.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"記録の表（drafts/{liaison.LIST_NAME}）を作りました。関係官公庁・地元関係者との協議・交渉を書いてください")
    print(f"関係者協議記録を出力しました: {res.path}（{len(res.talks)}件、報告・承諾の記録が足りないもの {len(res.open)}件）"
          + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_incidents(a):
    res = incidents.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"記録の表（drafts/{incidents.LIST_NAME}）を作りました。事故・臨機の措置・一時中止・不当介入があったときに書いてください")
    print(f"事故・中止等の記録を出力しました: {res.path}（{len(res.events)}件、記録が足りないもの・中止中 {len(res.open)}件。"
          "安全確認表のシートつき）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_privacy(a):
    res = privacy.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"記録の表（{'、'.join('drafts/' + n for n in res.created)}）を作りました。個人情報を含む資料と周知日を書いてください")
    print(f"個人情報管理台帳を出力しました: {res.path}（資料 {len(res.records)}件、返却等・承諾の記録が足りないもの {len(res.open)}件、"
          f"周知していない従事者 {len(res.untold)}人）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_infosec(a):
    res = infosec.run(_project(a.project), draft=not a.final)
    if res.created:
        print(f"記録の表（{'、'.join('drafts/' + n for n in res.created)}）を作りました。使うパソコン・記録媒体、移送、周知日を書いてください")
    print(f"行政情報の流出防止対策の記録を出力しました: {res.path}（機器・媒体 {len(res.devices)}件、移送 {len(res.moves)}件、"
          f"周知の対象 {len(res.staff)}人、確認事項 {len(res.notes)}件）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_plancheck(a):
    try:
        res = plancheck.run(_project(a.project))
    except plancheck.PlanCheckError as e:
        sys.exit(str(e))
    print(f"業務計画書の記載事項チェックを出力しました: {res.path}（対象 drafts/{res.plan.name}、"
          f"見当たらない {res.count(plancheck.MISSING)}件、[要確認] {res.pending}件）")
    for r in res.rows:
        if r.state == plancheck.MISSING:
            print(f"  見当たらない: {r.name}（{r.basis}）{r.detail}")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_submittals(a):
    res = submittals.run(_project(a.project), draft=not a.final)
    left = [x for x in res.items if not x.submitted]
    print(f"提出書類管理簿を出力しました: {res.path}（{len(res.items)}件、未提出 {len(left)}件）" + ("" if a.final else "（下書き表示つき）"))
    if res.added:
        print(f"  管理簿（drafts/{submittals.LIST_NAME}）に書類 {res.added}件を追加しました。提出したら提出日を書いてください")
    for x in sorted(left, key=lambda i: i.due or date.max):
        print(f"  {x.name}: 期限 {x.due.isoformat() if x.due else '[要確認]'}（{x.state(res.today)}）")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_monthly(a):
    res = monthly.run(_project(a.project), month=a.month, draft=not a.final)
    act = "[要確認]" if res.actual_total is None else f"{res.actual_total}%"
    print(f"履行状況報告書を出力しました: {res.path}（予定 {res.plan_total if res.plan_total is not None else '[要確認]'}%、実績 {act}）"
          + ("" if a.final else "（下書き表示つき）"))
    if res.added:
        print(f"  一覧（drafts/{monthly.LIST_NAME}）に {res.month} の作業 {res.added}件を追加しました。実績進捗率と実施内容を書いてください")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_meetings(a):
    res = meeting_items.run(_project(a.project), draft=not a.final)
    print(f"協議・指示事項の処理一覧を出力しました: {res.path}（{len(res.items)}件、未処理 {len(res.open_items)}件）"
          + ("" if a.final else "（下書き表示つき）"))
    if res.added:
        print(f"  一覧（drafts/{meeting_items.LIST_NAME}）に{res.added}件を追加しました。対応状況・対応内容は技術者が書いてください")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_locmap(a):
    from . import locmap
    p = _project(a.project)
    try:
        if a.source:
            src = Path(a.source) if Path(a.source).is_file() else p / a.source
            if not src.is_file():
                sys.exit(f"エラー: ファイルがありません: {a.source}")
            if src.suffix.lower() == ".pdf" and not a.page:
                for pg in locmap.pages(src)[:20]:
                    print(f"  p.{pg.no}  {pg.word or ('色のついた図（文字なし）' if pg.likely else '文字なし' if not pg.chars else '')}")
                print("--page でページを選んでください（「位置図」などの言葉・色のついた図があるページが先）")
                return
            if src.suffix.lower() == ".pdf":
                box = [float(v) for v in a.area.split(",")] if a.area else locmap.figure_area(src, a.page, a.rotate) or [0, 0, 100, 100]
                if len(box) != 4:
                    raise ValueError("--area は 左,上,右,下（％）で書いてください")
                name = locmap.store(p, locmap.NAME, locmap.cut(src, a.page, box, a.rotate), ".png", f"{src.name} p.{a.page}")
            else:
                name = locmap.store(p, locmap.NAME, src.read_bytes(), src.suffix.lower(), src.name)
            print(f"位置図を入れました: figures/{name}")
            if src.suffix.lower() == ".pdf" and not a.area:
                print(f"  切り出した範囲（目安）: {','.join(f'{v:g}' for v in box)}。違うときは --area で指定してください（ページ全体は 0,0,100,100）")
        if not locmap.current(p):
            sys.exit("エラー: 位置図がありません（設計書の PDF か画像を指定してください）")
        done, notes = locmap.place(p)
    except ValueError as e:
        sys.exit(f"エラー: {e}")
    for x in done:
        print(f"  下書きに入れました: {x}")
    for x in notes:
        print(f"  確認: {x}")
    print("Word は「docx」「report」で作り直すと変わります")


def cmd_captions(a):
    from . import captions
    p = _project(a.project)
    try:
        if a.style:
            captions.set_style(p, a.style)
        done = captions.apply(p) if a.apply else []
    except ValueError as e:
        sys.exit(f"エラー: {e}")
    print(f"番号の形: {captions.style(p)}（{captions.STYLES[captions.style(p)][3]}）")
    for x in done:
        print(f"  入れました: {x}")
    for b in captions.books(p):
        print(f"{b.name}: 番号のある図・表 {len(b.numbers)}件、題のない表 {len(b.tables)}件")
        for no, title, token in b.numbers:
            print(f"  {no}　{title}（文の中では {token}）")
        for t in b.tables:
            print(f"  題なし: {t.file}「{t.section}」{t.what} → 候補「{t.title}」")
    for f, line, message in captions.problems(p):
        print(f"  確認: {f} {line}行目 {message}")
    if done or a.style:
        print("Word は「docx」「report」で作り直すと変わります。題は技術者が確かめてください")


def cmd_photos(a):
    res = photobook.run(_project(a.project), draft=not a.final)
    print(f"写真台帳を出力しました: {res.path}（{res.photos}枚）" + ("" if a.final else "（下書き表示つき）"))
    if res.added:
        print(f"  写真一覧（photos/{photobook.LIST_NAME}）に{len(res.added)}枚を追加しました。説明・撮影場所を確かめてください")
    for w in res.notes:
        print(f"  確認: {w}")


def cmd_form(a):
    p = _project(a.project)
    kind = str(ledger.load(p).get("業務区分") or "")
    defs = forms.available(p, kind)
    if not a.definition:
        print("使える様式（差し込み定義）:")
        for key, d, err in defs:
            print(f"  {key}　{d.name if d else '（読み込めません: ' + err + '）'}")
        print("例: python -m kenkon form <業務フォルダ> " + (defs[0][0] if defs else "標準:standards/tochigi/様式/打合せ簿.yaml")
              + " --draft drafts/打合せ記録簿.md")
        return
    path = Path(a.definition)
    def_path = path if path.suffix == ".yaml" and path.exists() else forms.resolve(p, a.definition)
    draft = (p / a.draft) if a.draft else None
    if draft and not draft.is_file():
        raise FileNotFoundError(f"下書きがありません: {a.draft}")
    res = forms.fill(p, def_path, draft, final=a.final)
    print(f"様式に差し込みました: {res.out}（{len(res.records)}箇所）" + ("" if a.final else "（下書き表示つき）"))
    for w in res.warnings:
        print(f"  確認: {w}")


def cmd_check(a):
    out, issues, findings = check.run(_project(a.project))
    print(f"照査チェック結果を出力しました: {out}（台帳 {len(issues)}件、書類 {len(findings)}件）")
    for f in [f for f in findings if f.kind == "値の食い違い"][:10]:
        print(f"  確認: {f.file} {f.line}行目：{f.message}")
    print(f"照査チェックリストを出力しました: {out.parent / '照査チェックリスト.xlsx'}（照査結果の欄は照査技術者が記入）")


def _use_data_dir(a):
    import os
    if getattr(a, "data_dir", None):
        os.environ["KENKON_DATA_DIR"] = a.data_dir


def cmd_serve(a):
    import os
    import uvicorn
    _use_data_dir(a)
    if a.cert:
        os.environ["KENKON_HTTPS"] = "1"  # ログインのクッキーをHTTPSだけで送る
    from .web import store
    print(f"建コンナビ サーバー: http://{a.host}:{a.port}/  データ: {store.data_dir()}")
    if not store.load_users():
        print("利用者が未登録です。先に python -m kenkon adduser <ログイン名> --admin を実行してください。")
    import threading
    threading.Thread(target=_warm, args=(store.projects_dir(),), daemon=True).start()
    uvicorn.run("kenkon.web.app:app", host=a.host, port=a.port, log_level="info",
                ssl_certfile=a.cert, ssl_keyfile=a.key, proxy_headers=False,
                log_config=_log_config(a.log_file) if a.log_file else uvicorn.config.LOGGING_CONFIG)


def _warm(projects: Path) -> None:
    """起動した後、業務一覧で使うまとめを裏で1つずつ作っておく（最初に開いた人を待たせない）。"""
    import time
    from . import agenda, progress, search
    dirs = agenda.project_dirs(projects)
    for p in dirs:
        try:
            progress.overview(p)
        except Exception:  # noqa: BLE001 - 読めない業務は、一覧の画面で知らせる
            pass
        time.sleep(0.05)               # 使っている人の画面を先にする
    for p in dirs:                     # 「言葉でさがす」で読む、作った Word・Excel・PDF
        for f in search.made_files(p):
            try:
                search.office(f)
            except Exception:  # noqa: BLE001 - こわれたファイルは、さがしたときに知らせる
                pass
            time.sleep(0.05)


def _log_config(path: str) -> dict:
    """サーバーのログをファイルに残す（1ファイル5MB、5世代）。自動起動のタスクでは画面に出ないため。"""
    Path(path).parent.mkdir(parents=True, exist_ok=True)
    fmt = {"format": "%(asctime)s %(levelname)s %(name)s %(message)s"}
    handler = {"class": "logging.handlers.RotatingFileHandler", "filename": path, "maxBytes": 5 * 1024 * 1024,
               "backupCount": 5, "encoding": "utf-8", "formatter": "plain"}
    return {"version": 1, "disable_existing_loggers": False, "formatters": {"plain": fmt},
            "handlers": {"file": handler},
            "loggers": {n: {"handlers": ["file"], "level": "INFO", "propagate": False}
                        for n in ("uvicorn", "uvicorn.error", "uvicorn.access")}}


def cmd_adduser(a):
    import getpass
    _use_data_dir(a)
    from .web import store
    pw = getpass.getpass("パスワード（10文字以上）: ")
    if pw != getpass.getpass("もう一度: "):
        raise ValueError("パスワードが一致しません")
    store.add_user(a.username, a.display or a.username, pw, admin=a.admin)
    print(f"{a.username} を登録しました（{'管理者' if a.admin else '一般'}）。データ: {store.data_dir()}")


def main(argv=None):
    ap = argparse.ArgumentParser(prog="kenkon", description="建設コンサルタント業務のAI補助ツール")
    sub = ap.add_subparsers(dest="cmd", required=True)

    s = sub.add_parser("new", help="業務フォルダを作る")
    s.add_argument("number", help="業務番号")
    s.add_argument("name", help="業務名")
    s.add_argument("--type", required=True, choices=ledger.BUSINESS_TYPES, help="業務区分")
    s.set_defaults(func=cmd_new)

    s = sub.add_parser("extract", help="input/ の PDF・Word（.docx）・Excel（.xlsx）からテキストを取り出す")
    s.add_argument("project")
    s.set_defaults(func=cmd_extract)

    s = sub.add_parser("ledger", help="業務台帳を検証する")
    s.add_argument("project")
    s.set_defaults(func=cmd_ledger)

    s = sub.add_parser("ocr", help="文字のないスキャンのページを、このパソコンの Tesseract で読み取る（外に送らない。読み違いがある）")
    s.add_argument("project")
    s.add_argument("--file", default="", help="1つの資料だけ読むとき、業務フォルダからの場所（input/設計書.pdf）")
    s.add_argument("--pages", default="", help="読むページ（1-8,12 など。--file と一緒に使う）")
    s.add_argument("--again", action="store_true", help="読み取り済みのページも読み直す")
    s.set_defaults(func=cmd_ocr)

    s = sub.add_parser("ledgerread", help="設計書・特記仕様書・契約書から業務台帳の値の候補を読み取り、今の台帳と比べる（台帳は書き換えない）")
    s.add_argument("project")
    s.set_defaults(func=cmd_ledgerread)

    s = sub.add_parser("status", help="業務の進み具合（手順ごとの 済／要確認／未）を表示する")
    s.add_argument("project")
    s.set_defaults(func=cmd_status)

    s = sub.add_parser("deadlines", help="すべての業務の期限の一覧（過ぎたもの・近いもの）を表示し、Excel とカレンダーに出す")
    s.add_argument("--root", default="projects", help="業務フォルダの置き場所（既定: projects）")
    s.add_argument("--days", type=int, default=agenda.DAYS, help=f"今日から何日先までの期限を載せるか（既定: {agenda.DAYS}）")
    s.add_argument("--out", help="出力先のフォルダ（既定: --root と同じ）")
    s.set_defaults(func=cmd_deadlines)

    s = sub.add_parser("references", help="参考報告書（過去の業務の報告書 PDF）から章ごとの文字と目次・写さない言葉を作る")
    s.add_argument("--root", default="projects", help="業務フォルダの置き場所（既定: projects。参考報告書は その中の _参考報告書/ に置く）")
    s.add_argument("--force", action="store_true", help="文字を取り出し直す（PDF を差し替えたときは自動で取り出し直す）")
    s.add_argument("--reviewed", default="", help="写さない言葉を見直したと記録する参考報告書（種類/参考業務）。--by に見直した人")
    s.add_argument("--by", default="", help="--reviewed のときの見直した人の氏名")
    s.add_argument("--allow", action="append", default=[], help="写してよい言葉（社内の技術者の氏名など）に足し、各参考報告書の写さない言葉から消す（何度でも指定できる）")
    s.set_defaults(func=cmd_references)

    s = sub.add_parser("staff", help="技術者の配置（業務ごとの体制）と資格の有効期限の一覧を作る（共通仕様書 第1107条〜第1109条）")
    s.add_argument("--root", default="projects", help="業務フォルダの置き場所（既定: projects。技術者名簿.csv もここに置く）")
    s.add_argument("--days", type=int, default=staff.DAYS, help=f"資格の有効期限を何日先まで知らせるか（既定: {staff.DAYS}）")
    s.add_argument("--out", help="出力先のフォルダ（既定: --root と同じ）")
    s.set_defaults(func=cmd_staff)

    s = sub.add_parser("docx", help="Markdownの下書きをWordにする")
    s.add_argument("project")
    s.add_argument("markdown", help="drafts/ 内のMarkdownファイル")
    s.add_argument("--title", help="書類名（表紙と出力ファイル名）")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_docx)

    s = sub.add_parser("quantity", help="数量計算書を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_quantity)

    s = sub.add_parser("parts", help="数量計算の部品（よく使う計算式）の一覧を表示する")
    s.set_defaults(func=cmd_parts)

    s = sub.add_parser("bridge", help="橋梁点検調書（下書き）と国交省の点検記録様式（様式1〜3）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true",
                   help="国交省様式の下書き表示を外す（健全性の診断の区分を技術者が確定した後、技術者の指示があるときだけ）")
    s.set_defaults(func=cmd_bridge)

    s = sub.add_parser("bridgestatus", help="橋ごとの点検の進み具合（予定日・実施日・記録・写真・区分の確定・様式の作成、前回から5年）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_bridgestatus)

    s = sub.add_parser("redlist", help="公表されたレッドリストの Excel から重要種リスト（redlist.csv）を作る")
    s.add_argument("source", help="栃木県版レッドリスト（2023年版）の Excel、またはそれを入れたフォルダ")
    s.add_argument("--out", help="出力先（省略時は standards/environment/redlist.csv）")
    s.set_defaults(func=cmd_redlist)

    s = sub.add_parser("env", help="確認種リスト・重要種一覧を作る")
    s.add_argument("project")
    s.add_argument("--redlist", help="重要種リストCSV（省略時は standards/environment/redlist.csv）")
    s.set_defaults(func=cmd_env)

    s = sub.add_parser("edelivery", help="電子納品の事前確認（栃木県 電子納品運用ガイドライン 第11版、設計業務等。図面の SFC のレイヤ名・禁則文字・表題欄）")
    s.add_argument("project")
    s.set_defaults(func=cmd_edelivery)

    s = sub.add_parser("delivery", help="成果品の構成（delivery/成果品.yaml）を確かめ、指摘がなければ成果品のZIPを作る")
    s.add_argument("project")
    s.set_defaults(func=cmd_delivery)

    s = sub.add_parser("review", help="照査技術者が記入した照査チェックリストから照査報告書（Word）を作る")
    s.add_argument("project")
    s.add_argument("--stage", help="節目ごとの照査報告書にする段階（例: 2）。省略時は全段階（完了時）")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（照査技術者の確認後、未記入がないときだけ）")
    s.set_defaults(func=cmd_review)

    s = sub.add_parser("schedule", help="工程データ（schedule/工程表.yaml）から業務工程表を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_schedule)

    s = sub.add_parser("locmap", help="設計書の PDF のページ（または画像）から業務の位置図を作り、業務計画書・報告書などの下書きに入れる")
    s.add_argument("project")
    s.add_argument("source", nargs="?", help="input/設計書.pdf など（省略時は、いまの位置図を下書きに入れるだけ）")
    s.add_argument("--page", type=int, default=0, help="PDF のページ（省略時はページの候補を出す）")
    s.add_argument("--area", help="切り出す範囲（左,上,右,下。％。例：5,10,95,80。省略時は見出し・ページ番号を除いた図の範囲を探す）")
    s.add_argument("--rotate", type=int, default=0, choices=(0, 90, 180, 270))
    s.set_defaults(func=cmd_locmap)

    s = sub.add_parser("captions", help="図・表の番号の形（図1・図3.1 など）を決め、題のない表に題をつける")
    s.add_argument("project")
    s.add_argument("--style", help="番号の形（図1、図-1、図3.1、図3-1、図-3.1、図3.2.1、図3-2-1、図-3.2.1）")
    s.add_argument("--apply", action="store_true", help="題のない表に、題の候補を入れる")
    s.set_defaults(func=cmd_captions)

    s = sub.add_parser("photos", help="photos/ の写真と写真一覧から写真台帳（Excel、A4に3枚）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_photos)

    s = sub.add_parser("report", help="章ごとの下書き（drafts/報告書_第n章*.md）を順につなぎ、目次つきの報告書（Word）にする")
    s.add_argument("project")
    s.add_argument("--title", help="書名（省略時は業務台帳の成果品の「…報告書」、なければ「報告書」）")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ。[要確認] が残っていると外せない）")
    s.set_defaults(func=cmd_report)

    s = sub.add_parser("outline", help="参考報告書の章・節の見出しから、報告書（または --doc 業務計画書）の章立て（drafts/報告書_章立て.md）と章ごとの下書きのひな形（見出しと [要確認] だけ。本文は写さない）を作る")
    s.add_argument("project")
    s.add_argument("--ref", help="参考報告書（「設計/参考A」か参考業務の名前。省略時は業務区分と同じ種類から選ぶ）")
    s.add_argument("--file", help="参考報告書のファイル名（例 報告書.pdf。省略時は名前に「報告書」を含み章の多いもの）")
    s.add_argument("--force", action="store_true", help="既にある章立て・章の下書きを作り直す（書いた本文も消える）")
    s.add_argument("--doc", choices=outline.KINDS, default="報告書",
                   help="作る書類（報告書：章ごとのひな形、業務計画書：drafts/業務計画書.md。第1112条の記載事項がなければ補う）")
    s.set_defaults(func=cmd_outline)

    s = sub.add_parser("wordstyle", help="参考報告書（Word）から本文を消した書式の見本（書式/<報告書|業務計画書>.docx：用紙・余白・スタイル・ページ番号）を作る。report・docx がその書式で Word を作る")
    s.add_argument("project")
    s.add_argument("--doc", choices=("報告書", "業務計画書"), default="報告書", help="書式の見本の種類")
    s.add_argument("--source", help="書式の Word（.docx）のパス（会社の書式など。省略時は参考報告書の Word から選ぶ）")
    s.add_argument("--ref", help="参考報告書（「設計/参考A」か参考業務の名前）")
    s.add_argument("--file", help="参考報告書のファイル名（.docx）")
    s.add_argument("--force", action="store_true", help="既にある書式の見本を作り直す")
    s.add_argument("--no-cover", action="store_true", help="表紙を残さない（会社の標準の表紙を使う）")
    s.set_defaults(func=cmd_wordstyle)

    s = sub.add_parser("changes", help="業務内容の変更対比表（当初と変更の数量。共通仕様書 第1121条・第1122条）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_changes)

    s = sub.add_parser("extension", help="履行期間の変更（延長理由・延長日数の算定根拠・変更工程表。共通仕様書 第1123条）を整理する")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_extension)

    s = sub.add_parser("sitework", help="現地作業の管理表（休日・夜間作業の届出、身分証明書の返却期限。共通仕様書 第1135条・第1116条）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_sitework)

    s = sub.add_parser("completion", help="完了検査の準備表（成果品と管理状況の記録がそろっているか）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_completion)

    s = sub.add_parser("repairs", help="修補の管理表（検査職員の修補の指示・期限・完了の確認）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_repairs)

    s = sub.add_parser("subcontract", help="再委託の管理表（区分・発注者の承諾・書面の契約・業務委託料に対する割合）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_subcontract)

    s = sub.add_parser("liaison", help="関係官公庁・地元関係者との協議記録（監督職員への報告・承諾）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_liaison)

    s = sub.add_parser("incidents", help="事故・臨機の措置・一時中止・不当介入の記録と屋外作業の安全確認表を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_incidents)

    s = sub.add_parser("privacy", help="個人情報の管理台帳（資料の複製・承諾・返却等、従事者への周知）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_privacy)

    s = sub.add_parser("infosec", help="行政情報の流出防止対策の記録（使うパソコン・記録媒体、重要情報の移送、社員等への周知。共通仕様書 第1136条）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_infosec)

    s = sub.add_parser("plancheck", help="業務計画書の下書きに第1112条の記載事項などがあるかを確かめる")
    s.add_argument("project")
    s.set_defaults(func=cmd_plancheck)

    s = sub.add_parser("submittals", help="提出書類の管理簿（業務計画書・着手・テクリス登録・成果品の期限と提出日）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_submittals)

    s = sub.add_parser("monthly", help="履行状況報告書（月ごとの予定と実績。共通仕様書 第1134条）を作る")
    s.add_argument("project")
    s.add_argument("--month", help="報告月（YYYY-MM）。省略時は今月（履行期間の外なら最初か最後の月）")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_monthly)

    s = sub.add_parser("todo", help="下書きに残っている [要確認] を、業務全体で1枚の一覧表（Excel）にする")
    s.add_argument("project")
    s.set_defaults(func=cmd_todo)

    s = sub.add_parser("tables", help="下書きの表の差し込み（〔設計条件〕〔業務工程表〕など）が Word でどんな表になるかを確かめる")
    s.add_argument("project")
    s.set_defaults(func=cmd_tables)

    s = sub.add_parser("basis", help="使用する技術基準の一覧と監督職員の承諾の記録（共通仕様書 第1201条）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_basis)

    s = sub.add_parser("flow", help="業務のフローチャート（START から納品まで。照査・打合せつき）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_flow)

    s = sub.add_parser("compare", help="比較検討の記録（1案1行）から比較表を作る（工事費の比率を計算する）")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_compare)
    s = sub.add_parser("handover", help="申し送り事項（今後の課題・留意事項）の一覧を作る（終わっていない協議事項・質疑などを候補に足す）")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_handover)
    s = sub.add_parser("estimate", help="概算工事費を作る（数量計算データの数量 × 協議した単価。共通仕様書 第1211条(5)）")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_estimate)
    s = sub.add_parser("construction", help="施工計画書を作る（計画工程表の日数を計算する。共通仕様書 第1211条(6)）")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_construction)
    s = sub.add_parser("obstacles", help="支障物件・埋設物の一覧を作る（支障の有無・対応・管理者との協議の抜けを知らせる）")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_obstacles)
    s = sub.add_parser("recycling", help="リサイクル計画書を作る（利用率・計を計算する。共通仕様書 第1209条第9項）")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_recycling)
    s = sub.add_parser("siteinfo", help="現況・法規制の整理を作る（出典・該当の有無・手続きの抜けを知らせる）")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_siteinfo)
    s = sub.add_parser("specs", help="設計諸元の一覧を作る（採用値と規定値の大小を比べ、理由・協議日の抜けを知らせる）")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_specs)
    s = sub.add_parser("calcs", help="計算結果の一覧を作る（計算値と許容値の大小を比べ、書き漏れを知らせる）")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_calcs)

    s = sub.add_parser("improve", help="コスト縮減・新技術・生産性向上の検討の表を作る（縮減率を計算する。共通仕様書 第1209条第11項・第12項）")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_improve)
    s = sub.add_parser("survey", help="現地踏査の記録から現地踏査報告書を作る（共通仕様書 第1202条）")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_survey)
    s = sub.add_parser("emergency", help="緊急時の連絡体制（連絡先の表と、事故発生からの連絡の順番の図）を作る（共通仕様書 第1132条第8項）")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_emergency)

    s = sub.add_parser("planchange", help="提出した業務計画書から業務台帳が変わった項目を一覧にする（変更業務計画書。共通仕様書 第1112条第3項）")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_planchange)

    s = sub.add_parser("envplan", help="環境調査の調査計画と実施状況（確認記録との突き合わせ）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_envplan)

    s = sub.add_parser("sensitive", help="重要種の位置の確認（公開版の文書に重要種の確認地点・座標が出ていないか。環境調査）")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_sensitive)

    s = sub.add_parser("conditions", help="設計条件（設計業務。第1209条）・調査条件（環境調査・橋梁点検。第1207条）の一覧と監督職員の承諾（現地踏査の調査対象項目、貸与資料との相違、解析方法・新技術など）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_conditions)

    s = sub.add_parser("eco", help="設計業務の環境配慮（エコマテリアル・グリーン購入・建設リサイクル・建設汚泥。第1212条）と維持管理への配慮（第1213条）の検討一覧を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_eco)

    s = sub.add_parser("results", help="環境調査・橋梁点検の報告書の下書きが調査業務の成果（調査項目への対応・現地の写真・文献の明記・成果品の構成。共通仕様書 第1210条）に沿っているかを確かめる")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_results)

    s = sub.add_parser("deliverables", help="設計業務の業務内容から成果品一覧表（道路編 第6433条・第6517条・第6611条・第6716条・第6811条 表6.4.1〜6.4.8・表6.5.1〜6.5.12・表6.6.1・表6.7.1〜6.7.10・表6.8.1〜6.8.3、河川編 第2323条 表2.3.1・2.3.2）の図面・計算書と縮尺を一覧にし、成果品の構成・ファイル名と照らし合わせる")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_deliverables)

    s = sub.add_parser("roadwork", help="業務台帳の業務内容から、設計業務は設計種別ごとの業務内容・設計概要書の項目・標準の貸与資料（道路編 第6403条〜第6432条・第6503条〜第6516条・第6603条〜第6610条・第6703条〜第6715条・第6803条〜第6810条、河川編 第2303条〜第2322条）、環境調査は環境影響評価（道路編 第6101条〜第6110条・河川編 第2102条〜第2110条）と河川水辺環境調査（河川編 第2111条〜第2121条）の調査種別ごとの業務内容と条文が求めることを一覧にし、下書き・記録と照らし合わせる")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_roadwork)

    s = sub.add_parser("inquiries", help="質疑応答の記録（受注者からの質問・発注者からの問合せと回答までの日数。共通仕様書 第1111条）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_inquiries)

    s = sub.add_parser("thirdparty", help="第三者被害のおそれと応急措置の記録（橋梁点検。道路橋定期点検要領 令和6年3月）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_thirdparty)

    s = sub.add_parser("loans", help="貸与資料の管理簿（受領から返却・消去まで、着手後の貸与・損傷・守秘資料の複写。共通仕様書 第1113条・第1130条）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_loans)

    s = sub.add_parser("meetings", help="打合せ記録簿の下書きから協議・指示事項の処理一覧（Excel）を作る")
    s.add_argument("project")
    s.add_argument("--final", action="store_true", help="下書き表示を外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_meetings)

    s = sub.add_parser("check", help="業務台帳と書類の整合をチェックする")
    s.add_argument("project")
    s.set_defaults(func=cmd_check)

    s = sub.add_parser("form", help="発注者指定の様式（Excel）に台帳・数量・下書きの値を差し込む")
    s.add_argument("project")
    s.add_argument("definition", nargs="?", help="差し込み定義（省略すると一覧を表示）")
    s.add_argument("--draft", help="差し込む下書き（drafts/*.md）")
    s.add_argument("--final", action="store_true", help="下書き表示と記録シートを外す（技術者の確認後のみ）")
    s.set_defaults(func=cmd_form)

    s = sub.add_parser("articles", help="共通仕様書の条文ごとに、建コンナビで見ること・コマンド・技術者が行うことの対応表（Excel）を作る")
    s.add_argument("--kind", choices=ledger.BUSINESS_TYPES, help="業務区分に当たる条文だけにする")
    s.add_argument("--out", help=f"出力先（省略時は {articles.OUT_NAME}）")
    s.set_defaults(func=cmd_articles)

    s = sub.add_parser("carry", help="前の業務から、体制・使う機器・技術基準・緊急時の連絡先・発注者の様式を選んで写す（書いてあるものは書き換えない。日付は写さない）")
    s.add_argument("project", help="写す先の業務フォルダ")
    s.add_argument("source", help="前の業務の業務フォルダ")
    s.add_argument("--pick", help="写すものの番号（例: 1,3,4。省略すると一覧だけ）")
    s.set_defaults(func=cmd_carry)

    s = sub.add_parser("search", help="言葉でさがす（業務の発注者資料・台帳・下書き・記録と、基準の要点・原本、参考報告書のどこに書いてあるか）")
    s.add_argument("words", nargs="+", help="さがす言葉（2つ以上書くと、すべてあるページ・行だけ）")
    s.add_argument("--project", help="業務フォルダ（省略すると基準だけ）")
    s.add_argument("--references", action="store_true", help="参考報告書もさがす")
    s.add_argument("--kind", choices=ledger.BUSINESS_TYPES, help="参考報告書を業務区分で絞る")
    s.add_argument("--no-standards", action="store_true", help="基準をさがさない")
    s.set_defaults(func=cmd_search)

    s = sub.add_parser("kinds", help="設計種別・調査種別ごとの業務内容・設計概要書の項目・標準の貸与資料・条文が求めること・成果品一覧表（道路編・河川編の写し）を一覧にする（Excel）")
    s.add_argument("--kind", choices=ledger.BUSINESS_TYPES, help="業務区分で絞る")
    s.add_argument("--out", help=f"出力先（省略時は {kinds.OUT_NAME}）")
    s.set_defaults(func=cmd_kinds)

    s = sub.add_parser("serve", help="社内サーバーとしてブラウザ画面を起動する")
    s.add_argument("--host", default="127.0.0.1", help="待ち受けるアドレス（社内LANに公開するときは 0.0.0.0）")
    s.add_argument("--port", type=int, default=8080)
    s.add_argument("--cert", help="HTTPSの証明書ファイル（PEM）")
    s.add_argument("--key", help="HTTPSの秘密鍵ファイル（PEM）")
    s.add_argument("--data-dir", help="データの保存先（省略時は環境変数 KENKON_DATA_DIR、なければ server-data/）")
    s.add_argument("--log-file", help="ログの保存先（例: D:\\kenkon-data\\logs\\server.log）。省略時は画面に表示")
    s.set_defaults(func=cmd_serve)

    s = sub.add_parser("adduser", help="ブラウザ画面の利用者を登録する")
    s.add_argument("username", help="ログイン名（半角英数字）")
    s.add_argument("--display", help="表示名（例：建設 太郎）")
    s.add_argument("--admin", action="store_true", help="管理者にする")
    s.add_argument("--data-dir", help="データの保存先（serve と同じものを指定する）")
    s.set_defaults(func=cmd_adduser)

    a = ap.parse_args(argv)
    try:
        a.func(a)
    except (ValueError, FileNotFoundError, FileExistsError) as e:
        sys.exit(f"エラー: {e}")


if __name__ == "__main__":
    main()
