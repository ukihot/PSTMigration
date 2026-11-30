"""mapilive の Outlook・MAPI に依存しない部分（設計書 §16.4、§16.6）。MAPI 本体は tests/integration で確認する。"""

from datetime import UTC, datetime

import pytest
import pywintypes
from hypothesis import given
from hypothesis import strategies as st

from pstmigration import config, mapilive

CUTOFF = config.Config(cutoff="2016-02-21T00:00:00+09:00").cutoff_utc
PT_ERROR = 0x000A
E_OUTOFMEMORY = -2147024882  # MAPI_E_NOT_ENOUGH_MEMORY：値はあるが大きすぎてテーブルに載らない
E_NOT_FOUND = -2147221233  # MAPI_E_NOT_FOUND：値が無い


@pytest.mark.parametrize(
    "container_class, folder_type, kind",
    [
        (None, 1, "mail"),  # クラス無し（Outlook はメールフォルダー扱い）
        ("IPF.Note", 1, "mail"),
        ("IPF.Note.OutlookHomepage", 1, "mail"),
        ("ipf.note", 1, "mail"),
        ("IPF.Imap", 1, "mail"),
        ("IPF.Appointment", 1, "other"),
        ("IPF.Contact", 1, "other"),
        ("IPF.Task", 1, "other"),
        ("IPF.StickyNote", 1, "other"),
        ("IPF.Note", 2, "search"),  # 検索フォルダー
    ],
)
def test_folder_kind_matches_outlook_default_item_type(container_class, folder_type, kind):
    assert mapilive.folder_kind(container_class, folder_type) == kind


def test_fingerprint_is_stable_and_distinguishes_fields():
    t = datetime(2016, 2, 20, 15, 0, 0, tzinfo=UTC)
    a = mapilive.fingerprint("件名", t, t, "IPM.Note", True)
    assert a == mapilive.fingerprint("件名", t, t, "IPM.Note", True)
    for other in (
        mapilive.fingerprint("件名2", t, t, "IPM.Note", True),
        mapilive.fingerprint("件名", None, t, "IPM.Note", True),
        mapilive.fingerprint("件名", t, None, "IPM.Note", True),
        mapilive.fingerprint("件名", t, t, "IPM.Note.SMIME", True),
        mapilive.fingerprint("件名", t, t, "IPM.Note", False),
    ):
        assert other != a


def test_table_value_errors():
    """内容テーブルの値。無い列は PT_ERROR で返る。大きすぎる値は『ある』のにエラーで返る。"""
    tag = 0x007D001F  # PR_TRANSPORT_MESSAGE_HEADERS
    err_tag = (tag & 0xFFFF0000) | PT_ERROR
    assert mapilive.present((tag, "Received: ..."))
    assert mapilive.present((err_tag, E_OUTOFMEMORY))  # ヘッダーはある（受信メール）
    assert not mapilive.present((err_tag, E_NOT_FOUND))
    assert mapilive.value((err_tag, E_NOT_FOUND)) is None
    assert mapilive.value((tag, "x")) == "x"


def test_classify_folder_rows_into_plan_items_and_report():
    def raw(eid, mclass, delivery, submit, headers, size=10, key=b"K", subject="s", att=False):
        cols = {
            mapilive.PR_ENTRYID: eid,
            mapilive.PR_SEARCH_KEY: key,
            mapilive.PR_MESSAGE_CLASS: mclass,
            mapilive.PR_SUBJECT: subject,
            mapilive.PR_DELIVERY_TIME: delivery,
            mapilive.PR_SUBMIT_TIME: submit,
            mapilive.PR_HEADERS: headers,
            mapilive.PR_SIZE: size,
            mapilive.PR_HASATTACH: att,
        }
        return [(tag, v) if v is not None else ((tag & 0xFFFF0000) | PT_ERROR, E_NOT_FOUND) for tag, v in cols.items()]

    just_before = datetime(2016, 2, 20, 14, 59, 59, tzinfo=UTC)  # JST 2016-02-20 23:59:59
    just_after = datetime(2016, 2, 20, 15, 0, 0, tzinfo=UTC)
    rows = [
        raw(b"\x01", "IPM.Note", just_before, None, "Received: x"),
        raw(b"\x02", "IPM.Note", just_after, None, "Received: x"),
        raw(b"\x03", "IPM.Note", None, None, None),  # 日付不明
        raw(b"\x04", "IPM.Contact", None, None, None),  # メールフォルダー内の非メール
        raw(b"\x05", "IPM.Note", just_after, just_before, None, size=99),  # 送信：送信日時で判定 → 旧
    ]
    rec, items, all_rows, problems = mapilive.classify_rows("\\受信トレイ", rows, CUTOFF)
    assert (rec["old"], rec["new"], rec["unmigrated"], rec["non_mail"]) == (2, 1, 1, 1)
    assert rec["old_bytes"] == 10 + 99 and rec["new_bytes"] == 10
    assert [i["e"] for i in items["old"]] == ["01", "05"] and [i["e"] for i in items["new"]] == ["02"]
    assert {i["f"] for b in items.values() for i in b} == {"\\受信トレイ"}
    assert len(all_rows) == 5  # ハッシュ対象の判定（hash_needed）には計画外の行も入れる
    assert problems == [{"code": "NO_DATE", "folder": "\\受信トレイ", "message_class": "IPM.Note"}]


def test_digest_is_unambiguous_about_part_boundaries():
    assert mapilive.digest([b"ab", b"c"]) != mapilive.digest([b"a", b"bc"])
    assert mapilive.digest([b"ab", b"c"]) == mapilive.digest([b"ab", b"c"])


@pytest.mark.parametrize("name", ["⑴相談", "㈶テスト", "⓪連絡", "補助文字📨"])
def test_create_folder_uses_unicode_without_ansi_conversion(name):
    from win32comext.mapi import mapi

    calls = []

    class Folder:
        def CreateFolder(self, kind, folder_name, comment, iid, flags):
            assert flags & mapi.MAPI_UNICODE
            calls.append(folder_name)
            return self

        def SetProps(self, props):
            pass

        def SaveChanges(self, flags):
            pass

    store = object.__new__(mapilive.MapiStore)
    store._folders = {}
    store._root_eid = b"root"
    store.open = lambda eid: Folder()
    store.ensure_folder("\\" + name, "IPF.Note")
    assert calls == [name]


def test_folder_lookup_follows_same_named_siblings_and_reports_missing_as_source_change():
    # ルートに「受信トレイ」が2つ。探すフォルダーは2つ目の配下にだけある
    tree = {b"root": [b"in1", b"in2"], b"in1": [], b"in2": [b"t"], b"t": []}
    names = {b"in1": "受信トレイ", b"in2": "受信トレイ", b"t": "【　取引先　】"}
    store = object.__new__(mapilive.MapiStore)
    store._folders, store._root_eid = {}, b"root"
    store.open = lambda eid: eid
    store._children = lambda f: [(c, names[c], None, 1) for c in tree[f]]
    assert store.folder("\\受信トレイ\\【　取引先　】") == b"t"
    with pytest.raises(mapilive.StepError) as ei:
        store.folder("\\受信トレイ\\改名済み")
    assert ei.value.code == "SOURCE_CHANGED_DURING_COPY" and ei.value.final


# ---- 連絡先バックアップのコピー計画（どのフォルダーを、どこへ） --------------------------------


def test_contact_folders_are_copied_with_their_subfolders_under_one_box_per_store():
    walk = [  # MapiStore.walk() の形：(パス, EntryID, 種類, コンテナークラス)
        (r"\受信トレイ", b"1", "mail", "IPF.Note"),
        (r"\連絡先", b"2", "other", "IPF.Contact"),
        (r"\連絡先\取引先", b"3", "other", "IPF.Contact"),
        (r"\連絡先\取引先\古い", b"4", "other", "IPF.Contact"),
        (r"\予定表", b"5", "other", "IPF.Appointment"),
        (r"\受信トレイ\社内アドレス帳", b"6", "other", "IPF.Contact"),  # メールフォルダーの下の連絡先
        (r"\受信トレイ\社内アドレス帳\メモ", b"7", "mail", "IPF.Note"),  # 連絡先の下はメールでもコピー
    ]
    plan = mapilive.contact_copy_plan(walk, box="1. Legacy")
    assert plan == [
        (r"\連絡先", b"2", r"\1. Legacy\連絡先", "IPF.Contact"),
        (r"\連絡先\取引先", b"3", r"\1. Legacy\連絡先\取引先", "IPF.Contact"),
        (r"\連絡先\取引先\古い", b"4", r"\1. Legacy\連絡先\取引先\古い", "IPF.Contact"),
        (r"\受信トレイ\社内アドレス帳", b"6", r"\1. Legacy\社内アドレス帳", "IPF.Contact"),
        (r"\受信トレイ\社内アドレス帳\メモ", b"7", r"\1. Legacy\社内アドレス帳\メモ", "IPF.Note"),
    ]


def test_store_without_contact_folders_has_empty_plan():
    assert mapilive.contact_copy_plan([(r"\受信トレイ", b"1", "mail", "IPF.Note")], box="2. IMAP") == []


# ---- §22 本文・添付のハッシュ：読み取りに失敗した値を「空」とみなさない -----------------------------


def com_error(code):
    return pywintypes.com_error(code - (1 << 32), "MAPI", None, None)


NOT_FOUND, CALL_FAILED = 0x8004010F, 0x80004005


class FakeStream:
    def __init__(self, data, error=None):
        self.chunks, self.error = [data[:3], data[3:]], error

    def Read(self, n):
        chunk = next((c for c in self.chunks if c), b"")
        if chunk:
            self.chunks.remove(chunk)
            return chunk
        if self.error:
            raise self.error  # 途中まで読めてから失敗する
        return b""


class FakeProps:
    """メール・添付。values：タグ→bytes・例外（開けない）・(bytes, 例外)（途中で失敗）・FakeProps（埋め込み）。"""

    def __init__(self, values=None, attachments=(), method=1, name="a.pdf"):
        self.values, self.attachments, self.method, self.name = values or {}, attachments, method, name

    def OpenProperty(self, tag, iid, flags, access):
        v = self.values.get(tag, com_error(NOT_FOUND))
        if isinstance(v, Exception):
            raise v
        if isinstance(v, FakeProps):
            return v
        return FakeStream(*v) if isinstance(v, tuple) else FakeStream(v)

    def GetAttachmentTable(self, flags):
        return FakeTable([[(mapilive.PR_ATTACH_NUM, n)] for n in range(len(self.attachments))])

    def OpenAttach(self, n, iid, flags):
        return self.attachments[n]

    def GetProps(self, tags, flags):
        return 0, [(tags[0], self.method), (tags[1], self.name)]


class FakeTable:
    def __init__(self, rows):
        self.rows = rows

    def SetColumns(self, cols, flags):
        pass

    def QueryRows(self, n, flags):
        rows, self.rows = self.rows, []
        return rows


def hashes(msg):
    store = object.__new__(mapilive.MapiStore)
    store.store = type("S", (), {"OpenEntry": lambda self, *a: msg})()
    return store.hashes(b"\x01")


TAGS = [mapilive.PR_BODY_W, mapilive.PR_HTML, mapilive.PR_RTF_COMPRESSED]
_part = st.none() | st.binary(max_size=6)  # None：値が無い
_file = st.builds(lambda data, name: ("file", data, name), st.binary(max_size=6), st.sampled_from(["a", "b", "\udf38"]))
_message = st.recursive(
    st.tuples(st.tuples(_part, _part, _part), st.lists(_file, max_size=2)),
    lambda m: st.tuples(st.tuples(_part, _part, _part), st.lists(_file | m.map(lambda x: ("msg", x, "m")), max_size=2)),
    max_leaves=3,
)


def build(message):
    parts, attachments = message
    files = []
    for kind, body, name in attachments:
        if kind == "msg":
            files.append(FakeProps({mapilive.PR_ATTACH_DATA_OBJ: build(body)}, (), mapilive.ATTACH_EMBEDDED_MSG, name))
        else:
            files.append(FakeProps({mapilive.PR_ATTACH_DATA_BIN: body}, (), 1, name))
    return FakeProps({t: p for t, p in zip(TAGS, parts, strict=True) if p is not None}, files)


def visible(message):
    """中身として区別すべきもの。値が無いことと、空の値は区別しない。"""
    parts, attachments = message
    return [p or b"" for p in parts], [(k, visible(b) if k == "msg" else b, n) for k, b, n in attachments]


@given(_message, _message)
def test_hash_is_equal_exactly_when_body_and_attachments_are_equal(a, b):
    (ha, sa), (hb, sb) = hashes(build(a)), hashes(build(b))
    assert hashes(build(a)) == (ha, sa)  # 何度読んでも同じ
    assert (ha == hb) == (visible(a) == visible(b))
    assert (sa == sb) == (ha == hb)  # 診断用の要約も、判定と食い違わない（「部分は同じ」は読む時期の違いだけ）


@pytest.mark.parametrize("code", sorted(mapilive.ABSENT))
def test_absent_value_is_empty_but_still_hashed(code):
    h, parts = hashes(FakeProps({mapilive.PR_BODY_W: b"text", mapilive.PR_HTML: com_error(code)}))
    assert h == hashes(FakeProps({mapilive.PR_BODY_W: b"text"}))[0] and parts["HTML"][0] == 0


@pytest.mark.parametrize("partial", [False, True])
@pytest.mark.parametrize("where", ["body", "attachment", "embedded"])
def test_failed_read_gives_no_hash_instead_of_an_empty_value(where, partial):
    """失敗を空とみなすと、本文を読めない別々のメールが同じハッシュになり、取り違えを見逃す。"""
    error = com_error(CALL_FAILED)
    broken = (b"abcdef", error) if partial else error
    if where == "body":
        msg = FakeProps({mapilive.PR_BODY_W: broken})
    elif where == "attachment":
        msg = FakeProps({}, [FakeProps({mapilive.PR_ATTACH_DATA_BIN: broken})])
    else:
        inner = FakeProps({mapilive.PR_BODY_W: broken})
        msg = FakeProps({}, [FakeProps({mapilive.PR_ATTACH_DATA_OBJ: inner}, (), mapilive.ATTACH_EMBEDDED_MSG)])
    assert hashes(msg) == (None, {"エラー": "0x80004005"})


def test_reread_finds_planned_mails_in_same_named_folders_and_skips_moved_ones(monkeypatch):
    def props(eid):
        values = {mapilive.PR_ENTRYID: eid, mapilive.PR_SEARCH_KEY: b"K", mapilive.PR_SUBJECT: "件名"}
        return [
            (t, values[t]) if t in values else ((t & 0xFFFF0000) | PT_ERROR, E_NOT_FOUND) for t in mapilive.MSG_COLUMNS
        ]

    folders = {b"in1": [b"\x01"], b"in2": [b"\x02", b"\x09"], b"del": [b"\x03"]}
    store = object.__new__(mapilive.MapiStore)
    store.walk = lambda: [
        ("\\受信", b"in1", "mail", None),
        ("\\受信", b"in2", "mail", None),
        ("\\削除", b"del", "mail", None),
    ]
    store.open = lambda eid: eid
    store.rows = lambda f: [props(e) for e in folders[f]]
    store.hashes = lambda eid: ("h" + eid.hex(), {})
    got = mapilive.reread(store, [{"e": e, "f": "\\受信"} for e in ("01", "02", "03")])
    assert [(r["e"], r["f"], r["k"], r["h"]) for r in got] == [
        ("01", "\\受信", "4b", "h01"),
        ("02", "\\受信", "4b", "h02"),
    ]
