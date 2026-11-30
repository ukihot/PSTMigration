"""mapilive の統合テスト（実 MAPI。設計書 §16.4〜§16.6）。

PSTM_INTEGRATION=1 のときだけ実行する。使うのは一時フォルダーに新規作成したテスト用PSTだけで、
元・束とも一時プロファイル（PSTMigration-tmp-*。終了時に削除）で開く。ユーザーの Outlook・IMAP・
Legacy には接続も書き込みもしない。
"""

import gc
import os
from collections import Counter
from datetime import UTC, datetime

import pytest

pytestmark = pytest.mark.skipif(os.environ.get("PSTM_INTEGRATION") != "1", reason="PSTM_INTEGRATION=1 で実行")

pythoncom = pytest.importorskip("pythoncom")
pywintypes = pytest.importorskip("pywintypes")

from pstmigration import chunks, config, mapilive, pipeline, transfer  # noqa: E402

CUTOFF = config.Config(cutoff="2016-02-21T00:00:00+09:00").cutoff_utc
BEFORE = datetime(2016, 2, 20, 14, 59, 59, tzinfo=UTC)  # JST 2016-02-20 23:59:59
AFTER = datetime(2016, 2, 20, 15, 0, 0, tzinfo=UTC)
PR_BODY_W, PR_CONTAINER_CLASS_W = 0x1000001F, 0x3613001F
PR_ATTACH_METHOD, PR_ATTACH_LONG_FILENAME_W, PR_ATTACH_DATA_BIN = 0x37050003, 0x3707001F, 0x37010102


def add_message(
    folder,
    *,
    mclass="IPM.Note",
    subject="s",
    delivery=None,
    submit=None,
    headers=None,
    key=None,
    body="本文",
    attach=None,
):
    from win32comext.mapi import mapi

    m = folder.CreateMessage(None, 0)
    props = [(mapilive.PR_MESSAGE_CLASS, mclass), (mapilive.PR_SUBJECT, subject), (PR_BODY_W, body)]
    if delivery:
        props.append((mapilive.PR_DELIVERY_TIME, pywintypes.Time(delivery)))
    if submit:
        props.append((mapilive.PR_SUBMIT_TIME, pywintypes.Time(submit)))
    if headers:
        props.append((mapilive.PR_HEADERS, headers))
    if key:
        props.append((mapilive.PR_SEARCH_KEY, key))
    m.SetProps(props)
    if attach is not None:
        _, a = m.CreateAttach(None, 0)
        a.SetProps([(PR_ATTACH_METHOD, 1), (PR_ATTACH_LONG_FILENAME_W, "a.bin")])
        s = a.OpenProperty(PR_ATTACH_DATA_BIN, pythoncom.IID_IStream, 0, mapi.MAPI_MODIFY | mapi.MAPI_CREATE)
        s.Write(attach)
        s.Commit(0)
        a.SaveChanges(0)
    m.SaveChanges(0)


@pytest.fixture
def mapi_env(tmp_path):
    with mapilive.Mapi():
        before = mapilive.profile_names()
        yield tmp_path
        gc.collect()
        assert mapilive.profile_names() == before, "一時プロファイルが残っている"


def test_unicode_folder_names_roundtrip_in_isolated_pst(mapi_env):
    tp = mapilive.TempProfile(mapi_env / "unicode_folders.pst", create=True)
    names = {"\\⑴相談", "\\㈶テスト", "\\⓪連絡", "\\補助文字📨"}
    try:
        store = tp.open_store(writable=True)
        for path in names:
            folder = store.ensure_folder(path, "IPF.Note")
            del folder
        assert names <= {path for path, _, _, _ in store.walk()}
        del store
    finally:
        tp.close()


@pytest.fixture
def source(mapi_env):
    """テスト用の元PST。受信（旧・新・日付不明・非メール・大きいヘッダー）、送信、空のサブフォルダー、予定表。"""
    path = mapi_env / "src.pst"
    dup = os.urandom(16)
    tp = mapilive.TempProfile(path, create=True)
    try:
        w = tp.open_store(writable=True)
        inbox = w.ensure_folder("\\受信トレイ", "IPF.Note")
        add_message(inbox, subject="旧", delivery=BEFORE, headers="Received: x")
        add_message(inbox, subject="新", delivery=AFTER, headers="Received: x")
        add_message(inbox, subject="大きいヘッダーの新", delivery=AFTER, headers="Received: " + "x" * 70_000)
        add_message(inbox, subject="日付不明")
        add_message(inbox, mclass="IPM.Contact", subject="非メール")
        add_message(inbox, subject="重複A", delivery=AFTER, headers="R", key=dup, body="中身1")
        add_message(
            inbox, subject="重複A", delivery=AFTER, headers="R", key=dup, body="中身2"
        )  # 指紋まで同じ・中身違い
        add_message(inbox, subject="添付", delivery=AFTER, headers="R", attach=os.urandom(300_000))
        sent = w.ensure_folder("\\送信済みアイテム", "IPF.Note")
        add_message(sent, subject="送信", delivery=AFTER, submit=BEFORE)  # 送信は送信日時で判定 → 旧
        w.ensure_folder("\\受信トレイ\\空のサブ", "IPF.Note")
        cal = w.ensure_folder("\\予定表", "IPF.Appointment")
        add_message(cal, mclass="IPM.Appointment", subject="予定")
        del w, inbox, sent, cal
    finally:
        tp.close()
    return path


def open_source(path):
    tp = mapilive.TempProfile(path, create=False)
    return tp, tp.open_store(writable=False)


def test_scan_classifies_like_current_method(source):
    tp, src = open_source(source)
    try:
        s = mapilive.scan(src, CUTOFF)
    finally:
        del src
        tp.close()
    by = {f["path"]: f for f in s["scan"]["folders"]}
    inbox = by["\\受信トレイ"]
    assert (inbox["old"], inbox["new"], inbox["unmigrated"], inbox["non_mail"]) == (1, 5, 1, 1)
    assert (by["\\送信済みアイテム"]["old"], by["\\送信済みアイテム"]["new"]) == (1, 0)
    assert by["\\予定表"]["kind"] == "other" and by["\\予定表"]["non_mail"] == 1
    assert "\\受信トレイ\\空のサブ" in by
    mine = {"\\受信トレイ", "\\受信トレイ\\空のサブ", "\\送信済みアイテム"}
    mail = {p for p, _ in s["mail_folders"]}
    assert mail >= mine
    # 余分は PST が自動で作る既定フォルダー（削除済みアイテム・送信トレイ等。名前は言語で変わる）で、空のもの
    assert all(by[p]["old"] + by[p]["new"] + by[p]["unmigrated"] + by[p]["non_mail"] == 0 for p in mail - mine)
    assert len(s["items"]["old"]) == 2 and len(s["items"]["new"]) == 5


def test_source_opened_read_only_rejects_writes(source):
    from win32comext.mapi import mapi

    tp, src = open_source(source)
    try:
        inbox = src.folder("\\受信トレイ")
        eid = bytes.fromhex(mapilive.scan(src, CUTOFF)["items"]["new"][0]["e"])
        with pytest.raises(pywintypes.com_error):
            src.store.OpenEntry(eid, None, mapi.MAPI_MODIFY)
        with pytest.raises(pywintypes.com_error):
            inbox.DeleteMessages([eid], 0, None, 0)
        assert len(mapilive.scan(src, CUTOFF)["items"]["new"]) == 5  # 消えていない
        del inbox
    finally:
        del src
        tp.close()


def test_copy_to_chunk_then_verify_with_hashes_and_release(source, mapi_env):
    tp, src = open_source(source)
    chunk = mapi_env / "new_mail_from_20160221_PC_001.pst"
    try:
        s = mapilive.scan(src, CUTOFF)
        need = chunks.hash_needed(s["all_rows"])
        assert len(need) == 1  # 「重複A」2通（SearchKey・指紋まで同じ）
        items = s["items"]["new"]
        mapilive.add_hashes(src, items, need)
        w = mapilive.ChunkWriter(chunk, src, s["mail_folders"])  # 最初の束：全階層を作る
        w.copy(items[:2])
        w.copy(items[2:])
        w.close()
    finally:
        del src
        tp.close()
    transfer.open_exclusive(chunk).Close()  # 閉じた直後に解放されている
    got = mapilive.read_chunk(chunk, need)
    assert chunks.mismatches(items, got["rows"], need) == []
    assert {f for f in got["folders"]} >= {"\\受信トレイ", "\\受信トレイ\\空のサブ", "\\送信済みアイテム"}
    transfer.open_exclusive(chunk).Close()
    assert Counter(r.get("h") is not None for r in got["rows"]) == Counter({False: 3, True: 2})


def test_wrong_copy_is_detected_by_hash(source, mapi_env):
    """「重複A」の中身1・中身2 のうち、中身1を2回コピーした束は照合で不一致になる。"""
    tp, src = open_source(source)
    chunk = mapi_env / "new_mail_from_20160221_PC_001.pst"
    try:
        s = mapilive.scan(src, CUTOFF)
        need = chunks.hash_needed(s["all_rows"])
        dups = [i for i in s["items"]["new"] if (i["k"], i["p"]) in need]
        mapilive.add_hashes(src, dups, need)
        w = mapilive.ChunkWriter(chunk, src, None)
        w.copy([dups[0], dups[0]])  # 取り違え：A・B のつもりが A・A
        w.close()
    finally:
        del src
        tp.close()
    assert chunks.mismatches(dups, mapilive.read_chunk(chunk, need)["rows"], need)


@pytest.mark.parametrize("stale, wrong", [("古い", False), (None, False), ("古い", True)])
def test_stale_plan_hash_is_resolved_from_the_real_source_but_wrong_copy_is_not(source, mapi_env, stale, wrong):
    """§22：計画のハッシュが古い・無いときは元を読み直して合格。取り違えは読み直しても不合格。"""
    tp, src = open_source(source)
    chunk = mapi_env / "new_mail_from_20160221_PC_001.pst"
    ops = None
    try:
        s = mapilive.scan(src, CUTOFF)
        need = chunks.hash_needed(s["all_rows"])
        dups = [i for i in s["items"]["new"] if (i["k"], i["p"]) in need]
        mapilive.add_hashes(src, dups, need)
        dups[0]["h"] = stale
        w = mapilive.ChunkWriter(chunk, src, None)
        w.copy([dups[0], dups[0] if wrong else dups[1]])
        w.close()
        ops = pipeline.LiveOps(config.Config(release_wait_sec=30), src, mapi_env, mapi_env, [])
        twins = chunks.subject_twins(s["all_rows"])
        side = chunks._Side("new", dups, [], ops, None, mapi_env, "p", need, twins, {}, None)
        bad, info = side.check([0, 2], chunk)
        assert bool(bad) is wrong, bad
        assert info.get("rehashed") == (None if wrong else 2)
    finally:
        del src, ops
        tp.close()


def test_every_kind_of_mail_can_be_hashed_and_keeps_its_hash_when_copied(mapi_env):
    """値の無いプロパティを読み取り失敗と取り違えると、正しいコピーまで不一致になる（§22.2）。"""
    from win32comext.mapi import mapi

    create = mapi.MAPI_MODIFY | mapi.MAPI_CREATE

    def attach(m, method, data=None, embedded=False):
        _, a = m.CreateAttach(None, 0)
        a.SetProps([(PR_ATTACH_METHOD, method), (PR_ATTACH_LONG_FILENAME_W, "添付.bin")])
        if data is not None:
            s = a.OpenProperty(PR_ATTACH_DATA_BIN, pythoncom.IID_IStream, 0, create)
            s.Write(data)
            s.Commit(0)
        if embedded:
            inner = a.OpenProperty(mapilive.PR_ATTACH_DATA_OBJ, mapi.IID_IMessage, 0, create)
            inner.SetProps([(mapilive.PR_MESSAGE_CLASS, "IPM.Note"), (PR_BODY_W, "中のメール")])
            inner.SaveChanges(0)
        a.SaveChanges(0)

    kinds = {
        "本文なし": lambda m: None,
        "HTMLだけ": lambda m: m.SetProps([(mapilive.PR_HTML, b"<html><body>HTML</body></html>")]),
        "長い本文": lambda m: m.SetProps([(PR_BODY_W, "長" * 100_000)]),
        "ファイル添付": lambda m: attach(m, 1, os.urandom(200_000)),
        "空の添付": lambda m: attach(m, 1, b""),
        "中身の無い添付": lambda m: attach(m, 0),
        "リンク添付": lambda m: attach(m, 4),
        "OLE添付（中身なし）": lambda m: attach(m, 6),
        "メールを添付": lambda m: attach(m, mapilive.ATTACH_EMBEDDED_MSG, embedded=True),
    }
    path, chunk = mapi_env / "kinds.pst", mapi_env / "copy.pst"
    tp = mapilive.TempProfile(path, create=True)
    try:
        w = tp.open_store(writable=True)
        f = w.ensure_folder("\\受信トレイ", "IPF.Note")
        for subject, fill in kinds.items():
            m = f.CreateMessage(None, 0)
            props = [(mapilive.PR_MESSAGE_CLASS, "IPM.Note"), (mapilive.PR_SUBJECT, subject)]
            m.SetProps([*props, (mapilive.PR_DELIVERY_TIME, pywintypes.Time(AFTER)), (mapilive.PR_HEADERS, "R")])
            fill(m)
            m.SaveChanges(0)
            del m
        del w, f
    finally:
        tp.close()
    tp, src = open_source(path)
    try:
        items = mapilive.scan(src, CUTOFF)["items"]["new"]
        need = {(i["k"], i["p"]) for i in items}
        mapilive.add_hashes(src, items, need)
        failed = {i["p"].split("|")[0]: i["hp"] for i in items if i["h"] is None}
        assert not failed and len(items) == len(kinds)
        w = mapilive.ChunkWriter(chunk, src, None)
        w.copy(items)
        w.close()
    finally:
        del src
        tp.close()
    assert chunks.mismatches(items, mapilive.read_chunk(chunk, need)["rows"], need) == []


def test_leftover_temp_profiles_are_cleaned_up(mapi_env):
    before = mapilive.profile_names()
    tp = mapilive.TempProfile(mapi_env / "x.pst", create=True)
    tp.abandon()  # 異常終了を模す：ログオフもプロファイル削除もしない
    assert any(n.startswith(mapilive.TEMP_PREFIX) for n in mapilive.profile_names())
    removed = mapilive.cleanup_temp_profiles()
    assert removed and all(n.startswith(mapilive.TEMP_PREFIX) for n in removed)
    assert mapilive.profile_names() == before


@pytest.mark.parametrize("failure", [None, "source", "folder"])
def test_contacts_export_releases_pst_while_source_session_stays_open(mapi_env, monkeypatch, failure):
    """元セッションを開いたまま、連絡先・配布リスト・子階層を別PSTへコピーする。"""
    tp = mapilive.TempProfile(mapi_env / "contacts_source.pst", create=True)
    pst = mapi_env / "contacts_backup.pst"
    try:
        w = tp.open_store(writable=True)
        for path, cc, mclass, subject in [
            ("\\連絡先", "IPF.Contact", "IPM.Contact", "田中"),
            ("\\連絡先", "IPF.Contact", "IPM.DistList", "営業部"),
            ("\\連絡先\\メモ", "IPF.Note", "IPM.Note", "補足"),
            ("\\別の親\\連絡先", "IPF.Contact", "IPM.Contact", "鈴木"),
        ]:
            f = w.ensure_folder(path, cc)
            add_message(f, mclass=mclass, subject=subject, attach=b"contact attachment")
        w.ensure_folder("\\連絡先\\空", "IPF.Contact")
        del w, f
        sid = mapilive._query(tp.session.GetMsgStoresTable(0), (mapilive.PR_ENTRYID,))[0][0][1].hex()
        sources = [{"store_id": sid, "name": "1. Legacy"}]
        if failure == "source":
            sources.append({"store_id": "invalid", "name": "2. Broken"})
            with pytest.raises(ValueError):
                mapilive.export_contacts(pst, tp.name, sources)
        elif failure == "folder":
            original = mapilive.MapiStore.ensure_folder

            def broken(self, path, cc):
                folder = original(self, path, cc)
                if path.startswith("\\1. Legacy\\") and cc == "IPF.Note":
                    raise RuntimeError("folder failure")
                return folder

            monkeypatch.setattr(mapilive.MapiStore, "ensure_folder", broken)
            with pytest.raises(RuntimeError, match="folder failure"):
                mapilive.export_contacts(pst, tp.name, sources)
        else:
            assert mapilive.export_contacts(pst, tp.name, sources) == 4
        transfer.open_exclusive(pst).Close()
        if failure is None:
            got = mapilive.read_chunk(pst, set())
            assert len(got["rows"]) == 4
            assert "\\1. Legacy\\連絡先\\空" in got["folders"]
            assert "\\1. Legacy\\連絡先 (2)" in got["folders"]
            assert {r["p"].split("|")[0] for r in got["rows"]} == {"田中", "営業部", "補足", "鈴木"}
        src = mapilive.open_user_store(tp.session, sid)
        assert sum(len(src.rows(src.open(e))) for _, e, _, _ in src.walk()) == 4
        del src
    finally:
        tp.close()
