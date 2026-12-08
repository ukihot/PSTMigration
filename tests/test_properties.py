"""入力の組み合わせを hypothesis で広げる性質テスト（設計書 §22）。

正解は、テスト側の単純な計算（総当たり・仕様の言い換え）で求め、実装の関数は使わない。
"""

import builtins
import contextlib
import csv
import hashlib
import json
import os
import tempfile
from collections import Counter
from datetime import UTC, datetime, timedelta, timezone
from pathlib import Path

import pytest
from hypothesis import event, example, given, settings
from hypothesis import strategies as st

from pstmigration import chunks, mapilive, pipeline, report, rules, transfer
from pstmigration.state import StepError, apply_error, new_entry, read_json, write_json

JST = timezone(timedelta(hours=9))
CUTOFF = datetime(2016, 2, 21, tzinfo=JST).astimezone(UTC)


@contextlib.contextmanager
def workdir():
    """@given の1例ごとに新しいフォルダー（tmp_path は例の間で使い回される）。"""
    with tempfile.TemporaryDirectory(prefix="pstm_prop_", ignore_cleanup_errors=True) as d:
        yield Path(d)


# MAPI は孤立サロゲートを返すことがある（TYCO238 は調査の保存で UNEXPECTED になった）
mapi_text = st.text(st.characters(exclude_categories=()) | st.sampled_from("\udf38\ud83d|\\\"'\r\n\0"), max_size=12)
# 上位・下位サロゲートが並ぶと1文字と区別できない。pywin32 は並びを1文字にして返すので、起きない
mapi_text = mapi_text.map(lambda s: s.encode("utf-16", "surrogatepass").decode("utf-16", "surrogatepass"))


# ---- 束の範囲・大きさ・空き容量 -----------------------------------------------------


@given(st.lists(st.integers(0, 50), min_size=1, max_size=30), st.integers(1, 100), st.integers(1, 8))
def test_batches_cover_every_mail_once_within_limits(sizes, target, max_items):
    items, pos = [{"s": s} for s in sizes], 0
    while pos < len(items):
        end = chunks.next_batch(items, pos, target, max_items)
        assert pos < end <= len(items) and end - pos <= max_items  # 必ず進む（進まないと無限ループ）
        assert end - pos == 1 or sum(sizes[pos:end]) <= target  # 目標を超えるのは1通だけのとき
        if end < len(items) and end - pos < max_items:
            assert sum(sizes[pos : end + 1]) > target  # まだ入るのに切り上げない
        pos = end


@given(
    free=st.integers(0, 10**6),
    sizes=st.tuples(st.integers(1, 10**5), st.integers(1, 10**5)).map(sorted),
    reserve=st.integers(0, 10**5),
    factor=st.sampled_from([1, 1.5, 2.5, 4]),
)
def test_chunk_target_never_eats_into_the_reserve(free, sizes, reserve, factor):
    low, high = sizes
    target = chunks.chunk_target(free, max_bytes=high, min_bytes=low, reserve_bytes=reserve, factor=factor)
    if target is None:
        assert (free - reserve) / factor < low  # 下限の束が作れるのに止めない（DISK_SPACE は本番で最多級）
    else:
        assert low <= target <= high and target * factor + reserve <= free
        assert target == high or (target + 1) * factor + reserve > free  # 使える分は使う


_record = st.builds(
    lambda b, s, n, stat, i: {"bucket": b, "seq": i, "range": [s, s + n], "status": stat},
    st.sampled_from(["new", "old"]),
    st.integers(0, 5),
    st.integers(0, 4),
    st.sampled_from(["UPLOADED", "UPLOADED", "UPLOADED", "BUILT", "VERIFIED"]),
    st.integers(1, 9),
)


@st.composite
def _records(draw):
    """隙間なく覆う束の並び（正解）か、その一部を変えたもの・でたらめなもの。"""
    if draw(st.booleans()):
        return draw(st.lists(_record, max_size=5)), {"new": draw(st.integers(0, 6)), "old": draw(st.integers(0, 6))}
    counts, records = {}, []
    for b in ("new", "old"):
        cuts = [0, *sorted(draw(st.sets(st.integers(1, 8), max_size=4)))]
        counts[b] = cuts[-1]
        records += [
            {"bucket": b, "seq": i, "range": [s, e], "status": "UPLOADED"}
            for i, (s, e) in enumerate(zip(cuts, cuts[1:], strict=False), 1)
        ]
    if records and draw(st.booleans()):
        records[draw(st.integers(0, len(records) - 1))] = draw(_record)
    return draw(st.permutations(records)), counts


@settings(max_examples=500)
@given(_records())
def test_completion_is_claimed_only_for_an_exact_cover(case):
    records, counts = case
    truth = all(r["status"] == "UPLOADED" and r["range"][0] < r["range"][1] for r in records) and all(
        Counter(i for r in records if r["bucket"] == b for i in range(*r["range"])) == Counter(range(counts[b]))
        for b in counts
    )
    event(f"完了={truth}")
    assert (chunks.completion_problems(records, counts) == []) == truth


_rows = st.dictionaries(
    st.sampled_from("abcdef"), st.tuples(st.sampled_from(["受信", "送信"]), st.sampled_from("XY")), max_size=6
).map(lambda d: {e: {"e": e, "f": f, "k": k, "p": "P"} for e, (f, k) in d.items()})


@given(_rows, _rows, st.data())
def test_source_changes_agree_with_a_per_mail_comparison(before, now, data):
    """計画のメールが消えた・移された・別物になったら必ず止め、それ以外では止めない。"""
    plan = [r for r in before.values() if data.draw(st.booleans())]
    failures, added = chunks.source_changes(plan, set(before), list(now.values()))
    assert len(failures) == sum(now.get(r["e"]) != r for r in plan)
    assert added == Counter(r["f"] for e, r in now.items() if e not in before)


# ---- 日付の判定・指紋 -------------------------------------------------------------------

_dates = st.none() | st.datetimes(datetime(1970, 1, 1), datetime(2110, 1, 1), timezones=st.just(UTC))
_dates |= st.integers(-2, 2).map(lambda s: CUTOFF + timedelta(seconds=s))
_dates |= st.sampled_from([datetime(1601, 1, 1, tzinfo=UTC), datetime(4501, 1, 1, tzinfo=UTC)])  # 値なしの印


@settings(max_examples=500)
@given(
    st.sampled_from([None, "", "IPM.Note", "IPM.Note.SMIME", "ipm.contact", "IPM.Task.X"]),
    _dates,
    _dates,
    st.booleans(),
)
@example("IPM.Note", CUTOFF, None, True)
@example("IPM.Note", CUTOFF - timedelta(seconds=1), None, True)
def test_every_mail_goes_to_exactly_one_side_by_its_date(mclass, delivery, submit, received):
    bucket, used = rules.classify(mclass, delivery, submit, received, CUTOFF)
    order = (delivery, submit) if received else (submit, delivery)
    valid = [d for d in order if d and 1980 <= d.year <= 2100]
    if mclass and mclass.upper().startswith(("IPM.CONTACT", "IPM.TASK")):
        assert (bucket, used) == ("non_mail", None)
    elif not valid:
        assert (bucket, used) == ("unmigrated", None)  # 日付が無いメールは、勝手にどちらかへ入れない
    else:
        local = valid[0].astimezone(JST)
        assert (bucket, used) == ("old" if local < datetime(2016, 2, 21, tzinfo=JST) else "new", valid[0])


@given(mapi_text, _dates, _dates, st.sampled_from(["IPM.Note", "IPM.Note.SMIME", None]), st.booleans())
def test_fingerprint_fields_can_always_be_split_back(subject, delivery, submit, mclass, att):
    """件名に | や改行・サロゲートが入っていても、件名とほかの4項目に分けられる（件名の許容 §19 の前提）。"""
    p = mapilive.fingerprint(subject, delivery, submit, mclass, att)
    s, d, t, c, a = p.rsplit("|", 4)
    assert (s, c, a) == (subject, mclass or "", "1" if att else "0")
    for text, value in ((d, delivery), (t, submit)):
        assert (datetime.fromisoformat(text) if text else None) == (value.replace(microsecond=0) if value else None)


@settings(max_examples=300)
@given(
    st.recursive(
        st.none() | st.booleans() | st.integers() | mapi_text,
        lambda x: st.lists(x, max_size=3) | st.dictionaries(mapi_text, x, max_size=3),
    )
)
def test_plan_and_state_survive_saving_exactly(data):
    """保存し直した計画の指紋が1文字でも変わると、再開後の照合がすべて不一致になる。"""
    with workdir() as d:
        write_json(d / "plan.json", data)
        assert read_json(d / "plan.json", None) == data


def test_interrupted_save_keeps_the_previous_file(tmp_path, monkeypatch):
    write_json(tmp_path / "state.json", {"n": 1})
    monkeypatch.setattr(os, "replace", lambda *a: (_ for _ in ()).throw(OSError("電源断の直前")))
    with pytest.raises(OSError):
        write_json(tmp_path / "state.json", {"n": 2})
    assert read_json(tmp_path / "state.json", None) == {"n": 1}


# ---- NAS の読み取り・転送の途中切断（TYCO263 は WinError 59 で照合を完了できなかった） --------------


class Flaky:
    """ファイルを開く・読む・書く操作を、指定した回で失敗させる。対象は NAS 側のファイルだけ。

    faults：操作ごとに None（成功）か例外を順に取り出す。使い切ったら以後は成功。
    """

    def __init__(self, monkeypatch, nas, faults):
        self.nas, self.faults, self.real = str(nas), list(faults), builtins.open
        monkeypatch.setattr(builtins, "open", self.open)

    def step(self):
        err = self.faults.pop(0) if self.faults else None
        if err:
            raise err

    def open(self, file, mode="r", *a, **k):
        if not str(file).startswith(self.nas) or mode not in ("rb", "ab"):
            return self.real(file, mode, *a, **k)
        if mode == "rb":
            self.step()
        return FlakyFile(self, self.real(file, mode, *a, **k))


class FlakyFile:
    def __init__(self, flaky, f):
        self.flaky, self.f = flaky, f
        self.seek, self.close = f.seek, f.close

    def __enter__(self):
        return self

    def __exit__(self, *a):
        self.close()

    def read(self, n):
        self.flaky.step()
        return self.f.read(n)

    def write(self, b):
        self.flaky.step()
        return self.f.write(b)


def net_error():
    return OSError(22, "Invalid argument")  # 本番の WinError 59・1231 は、Python では errno 22 になる


def missing_path():
    return FileNotFoundError(2, "ネットワーク パスが見つかりません")  # 切断直後に開き直すと WinError 53 になる


_faults = st.lists(st.sampled_from([None, None, net_error, missing_path]), max_size=25)


@settings(max_examples=400, deadline=None)
@given(st.binary(max_size=40), _faults, st.integers(0, 3))
@example(b"x" * 40, [None, None, net_error, missing_path, None, None], 2)  # 切断→開き直しも失敗→続きから
@example(b"x" * 40, [None, net_error, None, net_error, None, net_error], 1)  # 進むたびに数え直す
def test_hash_with_reconnects_is_either_correct_or_an_error(content, faults, allowed):
    """途中で何度切れても、結果は正しいハッシュか例外のどちらか。続けて失敗した回数が上限以内なら必ず完了する。"""
    with workdir() as d, pytest.MonkeyPatch.context() as mp:
        path = d / "a.pst"
        path.write_bytes(content)
        mp.setattr(transfer, "CHUNK", 8)
        waits = []
        mp.setattr(transfer.time, "sleep", waits.append)
        # 操作は「開く→読む→読む…」。失敗したら「開く→読む」からやり直すので、成功する操作列を先に求める
        stuck = worst = 0
        opened = first_open_failed = False
        pos, need_open, i = 0, True, 0
        while True:
            fault = faults[i] if i < len(faults) else None
            i += 1
            if fault:
                if need_open and not opened:
                    first_open_failed = True
                    break
                stuck, need_open = stuck + 1, True
                worst = max(worst, stuck)
                if stuck > allowed:
                    break
            elif need_open:
                opened, need_open = True, False
            else:
                stuck = 0
                if pos >= len(content):
                    break
                pos += 8
        Flaky(mp, d, [f and f() for f in faults])
        ok = not first_open_failed and worst <= allowed
        event(f"成功={ok} 途中で切れた={bool(waits) or worst > 0}")
        if ok:
            got = transfer.sha256_file(path, retry_waits=(1, 2, 3)[:allowed])
            assert got == hashlib.sha256(content).hexdigest()
            assert max(waits, default=0) <= worst
        else:
            with pytest.raises(OSError) as ex:
                transfer.sha256_file(path, retry_waits=(1, 2, 3)[:allowed])
            assert ex.value.io_details["read_offset"] == min(pos, len(content))
        assert all(w in (1, 2, 3)[:allowed] for w in waits)


def test_access_denied_while_reading_nas_is_not_retried(tmp_path, monkeypatch):
    path = tmp_path / "a.pst"
    path.write_bytes(b"abc")
    monkeypatch.setattr(transfer.time, "sleep", lambda s: pytest.fail("待たずに止まるべき"))
    Flaky(monkeypatch, tmp_path, [None, PermissionError(13, "アクセスが拒否されました")])
    with pytest.raises(PermissionError):
        transfer.sha256_nas(path)


def test_local_hash_is_not_continued_after_an_error(tmp_path, monkeypatch):
    """ローカルの成果物は途中で書き換えられうるので、続きからではなく呼び出し側が先頭からやり直す（§20）。"""
    path = tmp_path / "a.pst"
    path.write_bytes(b"abc")
    Flaky(monkeypatch, tmp_path, [None, net_error()])
    with pytest.raises(OSError):
        transfer.sha256_file(path)


@settings(max_examples=300, deadline=None)
@given(
    content=st.binary(min_size=1, max_size=60),
    runs=st.lists(st.tuples(_faults, st.integers(0, 16), st.sampled_from(["ok", "ok", "before", "after"])), max_size=4),
)
def test_upload_survives_any_sequence_of_disconnects(content, runs):
    """切断・書けたはずの末尾の欠け・改名の失敗が何度あっても、正式名のファイルは常に正しく、必ず完了できる。"""
    with workdir() as d, pytest.MonkeyPatch.context() as mp:
        src, dst = d / "src.pst", d / "nas" / "out.pst"
        part = dst.with_name("out.pst.partial")
        src.write_bytes(content)
        sha = hashlib.sha256(content).hexdigest()
        mp.setattr(transfer, "CHUNK", 8)
        mp.setattr(transfer, "RESUME_BACKOFF", 16)
        mp.setattr(transfer, "NAS_RETRY_WAITS", (0,))
        mp.setattr(transfer.time, "sleep", lambda s: None)
        real_rename = os.rename
        for faults, lost_tail, rename in runs:
            with pytest.MonkeyPatch.context() as run:

                def rename_with_fault(a, b, how=rename):
                    if how == "before":
                        raise net_error()
                    real_rename(a, b)
                    if how == "after":  # NAS では改名できたが、応答が届く前に切れた
                        raise net_error()

                run.setattr(os, "rename", rename_with_fault)
                Flaky(run, d / "nas", [f and f() for f in faults])
                try:
                    transfer.upload(src, dst, sha, 0)
                except StepError as e:
                    assert (e.code, e.transient, e.final) == ("NETWORK", True, False)  # 通信エラーで回数を消費しない
                    event(f"失敗した段階={e.details['stage']}")
            assert not dst.exists() or dst.read_bytes() == content
            if part.exists():  # 書けたと報告された末尾が、実は NAS に残っていない（長さは同じで中身がゼロ）
                b = part.read_bytes()
                keep = max(0, len(b) - lost_tail)
                part.write_bytes(b[:keep] + bytes(len(b) - keep))
        transfer.upload(src, dst, sha, 0)  # 通信が戻れば、1回で完了する
        assert dst.read_bytes() == content and not part.exists()


# ---- 状態遷移・reset.json・集計 -------------------------------------------------------------


@given(st.lists(st.sampled_from(["transient", "final", "counted"]), max_size=8), st.integers(1, 4))
def test_only_counted_errors_use_up_attempts(kinds, limit):
    """通信・容量・ロックなどの一時エラーは、何百回続いても FAILED にしない（本番で NETWORK だけで188回）。"""
    e, counted = new_entry("k", "p", False), 0
    for kind in kinds:
        apply_error(e, StepError("X", transient=kind == "transient", final=kind == "final"), limit)
        counted += kind == "counted"
        assert e["attempts"] == counted
        failed = kind == "final" or (kind == "counted" and counted >= limit)
        assert e["status"] == ("FAILED" if failed else "RETRY_PENDING")
        assert e["last_error"]["retryable"] is not failed


_json = st.recursive(
    st.none() | st.booleans() | st.integers() | st.text(max_size=8),
    lambda x: st.lists(x, max_size=3) | st.dictionaries(st.text(max_size=5), x, max_size=3),
    max_leaves=6,
)
_stamp = st.sampled_from(["2026-11-24T14:59:29+09:00", "2026-11-24T14:59:29", "2026-11-24", "", "x"]) | _json
_targets = st.lists(st.sampled_from(["PC1/k1", "pc1/k2", "PC2/k1", "PC1/none", "PC1", "/k1", ""]) | _json, max_size=5)


@settings(max_examples=500, deadline=None)
@given(
    req=st.fixed_dictionaries({}, optional={"before": _stamp, "targets": _targets | _json, "skip": _targets | _json})
    | _json,
    bom=st.booleans(),
    cut=st.integers(0, 12),
)
@example({"before": "2026-11-24T14:59:29+09:00", "targets": ["PC1/k1", "pc1/k2", "PC2/k3"]}, True, 0)
def test_reset_json_never_stops_the_run_and_resets_only_listed_old_failures(req, bom, cut):
    """手で書くファイルなので、どんな間違い（BOM・途中で切れた保存・型違い）でも処理を止めない。"""
    old, new = "2026-11-20T10:00:00+09:00", "2026-11-25T10:00:00+09:00"
    psts = {}
    for key, status, at in (
        ("k1", "FAILED", old),
        ("k2", "FAILED", new),
        ("k3", "FAILED", old),
        ("k4", "COMPLETED", old),
    ):
        psts[key] = new_entry(key, "p", False) | {"status": status, "last_error": {"code": "X", "at": at}}
    text = json.dumps(req, ensure_ascii=False)
    text = text[: len(text) - cut]
    with workdir() as d:
        (d / "reset.json").write_text(text, encoding="utf-8-sig" if bom else "utf-8")
        done = pipeline.apply_resets(psts, d / "reset.json", "PC1")
        skipped = pipeline.apply_skips(psts, d / "reset.json", "PC1")
    event(f"戻した={done} 除外={skipped}")
    if skipped:
        assert cut == 0 and all(f"PC1/{k}" in req["skip"] or f"pc1/{k}" in req["skip"] for k in skipped)
        assert "k4" not in skipped  # 完了済みは変えない
    if done:
        assert done == ["k1"] and cut == 0 and "PC1/k1" in req["targets"]
    changed = {k for k, e in psts.items() if e["status"] == "PENDING"}
    assert changed == set(done) - set(skipped)
    assert {k for k, e in psts.items() if e["status"] == "SKIPPED"} == set(skipped)


_version = st.sampled_from(["1.0.1", "1.1.2", "1.2.3", "1.2.8"])
_chunk = st.fixed_dictionaries(
    {
        "bucket": st.sampled_from(["new", "old"]),
        "seq": st.integers(1, 9),
        "name": mapi_text,
        "range": st.just([0, 5]),
        "status": st.sampled_from(["VERIFIED", "BUILT", "UPLOADED"]),
    },
    optional={"size": st.integers(0, 10**10), "sha256": st.just("aa")},
).map(lambda c: c | ({"size": 1, "sha256": "aa"} if c["status"] != "VERIFIED" or "size" in c else {}))
_output = st.fixed_dictionaries({"name": mapi_text, "size": st.integers(0, 10**10), "sha256": st.just("bb")})
# status.json に必ずあるのは key・source_path・status。ほかは版によって無い・null のことがある
_pst = st.fixed_dictionaries(
    {
        "key": st.text("0123456789abcdef", min_size=12, max_size=12),
        "source_path": mapi_text.map(lambda s: "C:\\" + s + ".pst"),
        "status": st.sampled_from(["PENDING", "RETRY_PENDING", "FAILED", "COMPLETED", "SKIPPED"]),
        "remote_dir": st.just("users\\a\\PC\\unit"),
    },
    optional={
        "source_size": st.none() | st.integers(0, 10**12),
        "checkpoint": st.sampled_from([None, "SPLIT", "ARCHIVED", "TRANSFERRED"]),
        "counts": st.none() | st.just({}) | st.just({"mail": 3, "old": 1, "new": 2, "unmigrated": 0}),
        "outputs": st.none() | st.dictionaries(st.sampled_from(["new_pst", "old_7z"]), _output),
        "chunks": st.none() | st.lists(_chunk, max_size=3),
        "warnings": st.none() | st.lists(st.sampled_from(["SOURCE_CHANGED", "SNAPSHOT_OVER_BUDGET"]), max_size=2),
        "last_error": st.none()
        | st.fixed_dictionaries({"code": st.just("X")}, optional={"message": mapi_text, "phase": st.none()}),
        "source_added": st.none() | st.dictionaries(mapi_text, st.integers(1, 9), max_size=2),
    },
)
_status = st.fixed_dictionaries(
    {
        "user": st.just("taro"),
        "computer": st.sampled_from(["PC1", "PC2"]),
        "tool_version": _version,
        "updated_at": st.just("2026-11-30T09:00:00+09:00"),
        "psts": st.lists(_pst, max_size=3),
    },
    optional={
        "mailbox": st.sampled_from([None, "", "a@x.jp", "iga.d"]),
        "env": st.none() | st.dictionaries(st.sampled_from(["free_gb", "mapi_error"]), mapi_text),
        "contacts": st.none() | st.fixed_dictionaries({}, optional={"last_error": st.none()}),
        "last_run_error": st.none() | st.fixed_dictionaries({"code": st.just("OUTLOOK_COM"), "message": mapi_text}),
    },
)
BROKEN = [b"", b"{", b"\0" * 20, b"\xff\xfe{\x00", b"[1,"]


@settings(max_examples=200, deadline=None)
@given(st.lists(_status | st.sampled_from(BROKEN), max_size=4))
def test_aggregate_lists_every_readable_pst_whatever_the_version_or_state(statuses):
    """1台・1件の想定外で、全PCの集計が止まらない（VERIFIED の束1つで何も出力されなかった。1.2.2）。"""
    with workdir() as d:
        for i, s in enumerate(statuses):
            path = d / "users" / f"u{i}" / "PC" / "status.json"
            path.parent.mkdir(parents=True)
            if isinstance(s, bytes):
                path.write_bytes(s)
            else:
                write_json(path, s)
        out = report.aggregate(d)

        def rows(name):
            with open(out / name, encoding="utf-8-sig", newline="") as f:
                return list(csv.DictReader(f))

        good = [s for s in statuses if isinstance(s, dict)]
        psts = [(s, p) for s in good for p in s["psts"]]
        assert [r["pst_key"] for r in rows("ledger.csv")] == [p["key"] for _, p in psts]
        assert len(rows("pcs.csv")) == len(good)
        errors = read_json(out / "errors.json", None)
        assert sum(e["error"]["code"] == "STATUS_UNREADABLE" for e in errors) == len(statuses) - len(good)
        assert sum(e["error"]["code"] == "X" for e in errors) == sum(bool(p.get("last_error")) for _, p in psts)
        # 転送まで終わった収集単位の新側だけを Purview に出す。宛先の不明なものに宛先を書かない
        files = 0
        for _, p in psts:
            if p.get("checkpoint") == "TRANSFERRED":
                if p.get("chunks"):
                    files += sum(c["bucket"] == "new" and "size" in c for c in p["chunks"])
                else:
                    files += "new_pst" in (p.get("outputs") or {})
        purview = rows("purview_mapping_draft.csv")
        assert len(purview) == files
        assert all((r["Mailbox"] == "") == ("MAILBOX_UNKNOWN" in r["Note"]) for r in purview)


# ---- 連絡先バックアップ ---------------------------------------------------------------------


@st.composite
def _folders(draw):
    """walk() と同じ、親から順のフォルダー一覧。同じ階層には同名を作らない（別の親の下なら同名もある）。"""
    out = []

    def visit(path, depth):
        names = st.sampled_from(["連絡先", "連絡先 (2)", "取引先", "a", "A"])
        for name in draw(st.lists(names, max_size=3 if depth < 2 else 0, unique_by=str.casefold)):
            p = path + "\\" + name
            cc = draw(st.sampled_from(["IPF.Contact", "ipf.contact.x", "IPF.Note", None]))
            out.append((p, str(len(out)).encode(), "mail", cc))
            visit(p, depth + 1)

    visit("", 0)
    return out


@given(_folders())
def test_every_contact_folder_is_backed_up_once_without_merging_different_folders(walk):
    plan = mapilive.contact_copy_plan(walk, box="受信者")
    contacts = {p for p, _, _, cc in walk if (cc or "").upper().startswith("IPF.CONTACT")}
    assert {p for p, _, _, _ in walk if any(p == c or p.startswith(c + "\\") for c in contacts)} == {
        p for p, *_ in plan
    }
    eids = [e for _, e, _, _ in plan]
    assert len(eids) == len(set(eids))
    dests = {}
    for src, _, dst, _ in plan:
        assert dst.startswith("\\受信者\\")
        dests.setdefault(dst.casefold(), set()).add(src.casefold())
    assert all(len(v) == 1 for v in dests.values()), dests  # 別のパスのフォルダーを1つに混ぜない
