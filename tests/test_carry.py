"""前の業務から写す（kenkon/carry.py）。"""

import json

import pytest
from openpyxl import Workbook

from kenkon import basis, carry, emergency, infosec


def _work(base, name, team, **more):
    p = base / name
    (p / "drafts").mkdir(parents=True)
    d = {"業務番号": name, "業務名": f"{name}架空川橋設計業務", "業務区分": "設計", "体制": team, **more}
    (p / "ledger.json").write_text(json.dumps(d, ensure_ascii=False), encoding="utf-8")
    return p


@pytest.fixture
def works(tmp_path):
    src = _work(tmp_path, "R7-901", {"主任技術者": "見本 一郎", "照査技術者": "見本 次郎", "担当技術者": ["見本 三郎", "見本 四郎"]}, 監督職員={"氏名": "監督 花子"})
    dst = _work(tmp_path, "R8-902", {"主任技術者": "[要確認：氏名]", "照査技術者": "見本 五郎", "担当技術者": []}, 特別な項目="残す")
    infosec._write(src / "drafts" / infosec.DEVICE_NAME, infosec.DEVICE_COLUMNS,
                   [["PC-01", "パソコン", "見本 一郎", "暗号化", "2025-06-01", "2026-03-20", "R7-901で使用"]])
    basis.write_list(src / "drafts" / basis.LIST_NAME, [basis.Standard("架空設計基準（令和5年）", "架空協会", "設計", "2025-06-01", "2025-06-05", "打合せ簿1", "")])
    emergency.write_list(src / "drafts" / emergency.LIST_NAME, [
        emergency.Contact(emergency.OWNER, "前の事務所", "監督 花子", "000"), emergency.Contact(emergency.HOSPITAL, "架空病院", "", "0000-00-0000"),
        emergency.Contact(emergency.POLICE, "", "", "110")])
    (src / "forms").mkdir()
    wb = Workbook()
    wb.active["A1"] = "R7-901 着手届"
    wb.save(src / "forms" / "着手届.xlsx")
    (src / "forms" / "着手届.yaml").write_text('名称: 着手届\n様式: 着手届.xlsx\n差し込み:\n  B2: {台帳: 業務名}\n  B3: {値: "決まり"}\n', encoding="utf-8")
    return dst, src


def _by(res):
    return {(x.group, x.title): x for x in res.items}


def test_lists_what_can_be_carried(works):
    dst, src = works
    before = {f: f.read_bytes() for f in dst.rglob("*") if f.is_file()}
    got = _by(carry.run(dst, src))
    assert got[carry.TEAM, "主任技術者"].state == carry.NEW and got[carry.TEAM, "担当技術者"].state == carry.NEW
    assert got[carry.TEAM, "照査技術者"].state == carry.WRITTEN and "見本 五郎" in got[carry.TEAM, "照査技術者"].note
    assert [t for g, t in got if g == carry.CONTACTS] == [f"{emergency.HOSPITAL}　架空病院"]
    form = got[carry.FORMS, "着手届"]
    assert "R7-901" in form.note and "決まり" in form.detail
    shown = json.dumps([[x.title, x.detail, x.data] for x in got.values()], ensure_ascii=False)
    assert not any(w in shown for w in ("2025-06", "2026-03", "打合せ簿1", "監督 花子", "R7-901で使用"))
    assert before == {f: f.read_bytes() for f in dst.rglob("*") if f.is_file()}


def test_apply_only_adds(works):
    dst, src = works
    old = {f: f.read_bytes() for f in src.rglob("*") if f.is_file()}
    infosec._write(dst / "drafts" / infosec.DEVICE_NAME, infosec.DEVICE_COLUMNS, [["PC-09", "パソコン", "見本 五郎", "", "2026-04-01", "", ""]])
    res = carry.run(dst, src)
    assert len(carry.apply(dst, src, [x.key for x in res.new])) == len(res.new) == 6
    led = json.loads((dst / "ledger.json").read_text(encoding="utf-8"))
    assert led["体制"] == {"主任技術者": "見本 一郎", "照査技術者": "見本 五郎", "担当技術者": ["見本 三郎", "見本 四郎"]} and led["特別な項目"] == "残す"
    devices = infosec.load_devices(dst / "drafts" / infosec.DEVICE_NAME)
    assert [d.row()[0] for d in devices] == ["PC-09", "PC-01"] and devices[0].row()[4] == "2026-04-01" and devices[1].row()[4:] == ["", "", ""]
    std = basis.read_list(dst / "drafts" / basis.LIST_NAME)
    assert std[0].row()[3:6] == ["", "", ""] and std[0].state == basis.NOT_YET
    contacts = emergency.read_list(dst / "drafts" / emergency.LIST_NAME)
    assert [c.kind for c in contacts] == [c.kind for c in emergency.default()]      # 標準の行を残し、空欄の病院に入れる
    assert next(c for c in contacts if c.kind == emergency.HOSPITAL).name == "架空病院" and contacts[0].name == ""
    assert (dst / "forms" / "着手届.xlsx").is_file() and (dst / "forms" / "着手届.yaml").is_file()
    assert not carry.run(dst, src).new
    assert old == {f: f.read_bytes() for f in src.rglob("*") if f.is_file()}


def test_nothing_is_written_when_something_changed(works):
    dst, src = works
    keys = [x.key for x in carry.run(dst, src).new]
    infosec._write(src / "drafts" / infosec.DEVICE_NAME, infosec.DEVICE_COLUMNS, [["PC-01", "パソコン", "別の人", "", "", "", ""]])
    before = (dst / "ledger.json").read_bytes()
    with pytest.raises(carry.CarryError):
        carry.apply(dst, src, keys)
    assert (dst / "ledger.json").read_bytes() == before and not (dst / "forms").exists()
    with pytest.raises(carry.CarryError):
        carry.apply(dst, src, [])
    with pytest.raises(carry.CarryError):
        carry.run(dst, dst)


def test_same_name_form_is_kept(works):
    dst, src = works
    (dst / "forms").mkdir()
    (dst / "forms" / "着手届.xlsx").write_bytes(b"mine")
    assert _by(carry.run(dst, src))[carry.FORMS, "着手届"].state == carry.WRITTEN
    (src / "forms" / "壊れた.yaml").write_text("名称: [", encoding="utf-8")
    res = carry.run(dst, src)
    assert any("壊れた.yaml" in n for n in res.notes)
