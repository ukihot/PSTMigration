"""ライブ分割方式の pipeline への組み込み（設計書 §16.3、§16.7〜§16.9）。

MAPI（mapilive）と 7z だけ偽物にする。NAS はローカルフォルダーで、転送は本物の transfer を使う。
"""

import contextlib
import dataclasses
import json
import os
import threading
from collections import Counter
from pathlib import Path

import pytest

from pstmigration import chunks, config, mapilive, pipeline, rules
from pstmigration.state import StepError, new_entry, read_json, write_json

GB = 1024**3


class Crash(BaseException):
    pass


class FakeSource:
    """元PST。メールは {e, f, k, p, c, s, bucket}（c は本文）。テスト中に削除・追加・本文の変更ができる。

    n0 と n1 は SearchKey＋指紋が同じで本文が違う（ハッシュで区別する組）。全部別々にすると、
    ハッシュの計算・照合・読み直しが一度も動かないテストになる（§22）。
    """

    def __init__(self, n_new, n_old):
        self.mails = [self.mail(f"n{i}", "new") for i in range(n_new)] + [
            self.mail(f"o{i}", "old") for i in range(n_old)
        ]
        self.mails[1].update({c: self.mails[0][c] for c in ("k", "p")})
        self.scans = 0
        self.on_copy = None  # コピーのたびに呼ぶ（処理中の変更を模す）

    @staticmethod
    def mail(e, bucket, f="\\受信トレイ"):
        p = f"件名{e}|2020-01-01T00:00:00+00:00|2020-01-01T00:00:00+00:00|IPM.Note|0"
        return {"e": e, "f": f, "k": f"K{e}", "p": p, "c": f"本文{e}", "s": 300, "bucket": bucket}

    def find(self, e):
        return next(m for m in self.mails if m["e"] == e)

    def add_hashes(self, store, items, need):
        for i in items:
            if (i["k"], i["p"]) in need:
                i["h"] = self.find(i["e"])["c"]

    def reread(self, store, items):
        eids = {i["e"] for i in items}
        return [{**m, "h": m["c"]} for m in self.mails if m["e"] in eids]

    def scan(self, store, cutoff, log_subject=False):
        self.scans += 1
        row = lambda m: {k: m[k] for k in ("e", "f", "k", "p", "s")}  # noqa: E731
        items = {b: [row(m) for m in self.mails if m["bucket"] == b] for b in ("new", "old")}
        rec = {
            "path": "\\受信トレイ",
            "kind": "mail",
            "old": len(items["old"]),
            "new": len(items["new"]),
            "unmigrated": sum(m["bucket"] == "unmigrated" for m in self.mails),
            "non_mail": 0,
            "near_cutoff": 0,
            "old_bytes": 0,
            "new_bytes": 0,
        }
        return {
            "scan": {"folders": [rec], "problems": []},
            "items": items,
            "all_rows": [row(m) for m in self.mails],
            "mail_folders": [("\\受信トレイ", "IPF.Note")],
        }


class FakeWriter:
    def __init__(self, src, pst, source, folders, pause_ms=0):
        assert not pst.exists()
        self.src, self.pst = src, pst
        pst.write_text(json.dumps({"nonce": os.urandom(4).hex(), "rows": []}))

    def copy(self, items):
        if self.src.on_copy:
            self.src.on_copy()
        d = json.loads(self.pst.read_text())
        # 本物と同じく、計画の行ではなく元PSTの今のメールをコピーする。PST はメールのサイズ分増える
        d["rows"] += [{**self.src.find(i["e"]), "pad": "x" * i["s"]} for i in items]
        self.pst.write_text(json.dumps(d))

    def close(self):
        pass


def read_chunk(pst, need):
    rows = json.loads(pst.read_text())["rows"]
    return {"rows": [{**r, "h": r["c"] if (r["k"], r["p"]) in need else None} for r in rows], "folders": []}


def fake_7z(args, cwd, code):
    if args[0] == "a":
        (cwd / args[-2]).write_bytes(b"7z:" + (cwd / args[-1]).read_bytes())


@pytest.fixture
def env(tmp_path, monkeypatch):
    monkeypatch.setenv("COMPUTERNAME", "PC1")
    src = FakeSource(5, 4)
    monkeypatch.setattr(mapilive, "Mapi", contextlib.nullcontext)
    monkeypatch.setattr(
        mapilive, "logon", lambda profile: type("S", (), {"OpenMsgStore": lambda *a: None, "Logoff": lambda *a: None})()
    )
    monkeypatch.setattr(mapilive, "open_user_store", lambda session, store_id: object())
    monkeypatch.setattr(mapilive, "scan", src.scan)
    monkeypatch.setattr(mapilive, "add_hashes", src.add_hashes)
    monkeypatch.setattr(mapilive, "reread", src.reread)
    monkeypatch.setattr(
        mapilive, "ChunkWriter", lambda pst, source, folders, pause_ms=0: FakeWriter(src, pst, source, folders)
    )
    monkeypatch.setattr(mapilive, "read_chunk", read_chunk)
    monkeypatch.setattr(pipeline, "_run_7z", fake_7z)
    cfg = config.Config(
        cutoff="2016-02-21T00:00:00+09:00",
        server_root=str(tmp_path / "nas"),
        server_user="",
        work_dir=str(tmp_path / "work"),
        disk_reserve_gb=0,
        chunk_max_gb=1000 / GB,  # 束の目標 1000 バイト（メール3通ほど）
        chunk_min_gb=10 / GB,
        batch_target_mb=600 / 1024**2,
        split_pause_ms=0,
    )
    (tmp_path / "nas").mkdir()
    r = pipeline.Runner(cfg, tmp_path / "home")
    r.profile = "Outlook"
    e = new_entry("key1", str(tmp_path / "big.pst"), False)
    e.update(split_mode="live", store_id="00", source_size=47 * GB, cutoff=cfg.cutoff)
    r.st.psts["key1"] = e
    r.st.data["mailbox"] = "a@x.jp"
    return r, e, src, tmp_path


def nas_files(tmp_path):
    return sorted(p.name for p in (tmp_path / "nas").rglob("*") if p.is_file())


def test_live_split_completes_with_chunks_on_nas_and_report(env):
    r, e, src, tmp = env
    r._process_live(e)
    assert e["status"] == "COMPLETED", e.get("last_error")
    assert chunks.completion_problems(e["chunks"], {"new": 5, "old": 4}) == []
    names = nas_files(tmp)
    assert sum(n.startswith("new_mail_from_20160221_PC1_") and n.endswith(".pst") for n in names) >= 2
    assert sum(n.startswith("old_mail_before_20160221_PC1_") and n.endswith(".7z") for n in names) >= 2
    assert "report.json" in names
    assert not (r.cfg.work_path / "key1").exists()  # 完了後はローカルを片付ける
    assert e["counts"]["new"] == 5 and e["counts"]["old"] == 4


def test_mail_deleted_during_copy_fails_and_keeps_uploaded_chunks(env):
    r, e, src, tmp = env
    copies = Counter()

    def delete_planned_mail_on_second_copy():
        copies["n"] += 1
        if copies["n"] == 2:
            src.mails = [m for m in src.mails if m["e"] != "o3"]  # まだコピーしていない旧メールが消えた

    src.on_copy = delete_planned_mail_on_second_copy
    r._process_live(e)
    assert e["status"] == "FAILED" and e["last_error"]["code"] == "SOURCE_CHANGED_DURING_COPY"
    assert any(c["status"] == "UPLOADED" for c in e["chunks"])  # 送り終えた束の記録は残す


def test_mail_added_after_scan_is_reported_not_failed(env):
    r, e, src, tmp = env

    def add_once():
        if not any(m["e"] == "late" for m in src.mails):
            src.mails.append(FakeSource.mail("late", "new"))

    src.on_copy = add_once
    r._process_live(e)
    assert e["status"] == "COMPLETED"
    assert e["source_added"] == {"\\受信トレイ": 1} and "SOURCE_CHANGED" in e["warnings"]


def test_interrupted_live_split_resumes_from_saved_plan_without_duplicates(env):
    r, e, src, tmp = env
    copies = Counter()

    def crash_on_fourth_copy():
        copies["n"] += 1
        if copies["n"] == 4:
            raise Crash

    src.on_copy = crash_on_fourth_copy
    with pytest.raises(Crash):
        r._process_live(e)
    src.on_copy = None
    r2 = pipeline.Runner(r.cfg, tmp / "home")  # プロセスを作り直す（state.json から）
    r2.profile = "Outlook"
    e2 = r2.st.psts["key1"]
    r2._process_live(e2)
    assert e2["status"] == "COMPLETED"
    assert src.scans >= 2 and read_json(tmp / "home" / "state.json", {})  # 調査は計画作成の1回＋再調査
    assert len([n for n in nas_files(tmp) if n.endswith((".pst", ".7z"))]) == len(e2["chunks"])


def test_snapshot_at_logoff_skips_live_psts(env, monkeypatch):
    r, e, src, tmp = env
    Path(e["source_path"]).write_bytes(b"x")
    r.st.save()
    monkeypatch.setattr(pipeline, "copy_snapshot", lambda *a: pytest.fail("ライブ分割のPSTはログオフ時にコピーしない"))
    pipeline.run_snapshot(r.cfg, tmp / "home")


@pytest.mark.parametrize("mapi_ok, expected", [(True, "live"), (False, None)])
def test_mode_is_decided_once_before_any_progress(env, monkeypatch, mapi_ok, expected):
    r, e, src, tmp = env
    e.pop("split_mode")
    monkeypatch.setattr(r, "_mapi_ok", lambda: mapi_ok)
    assert r._wants_live(e) is (expected == "live")
    assert e.get("split_mode") == expected
    if not mapi_ok:
        assert e["status"] == "RETRY_PENDING" and e["last_error"]["code"] == "LIVE_SPLIT_UNAVAILABLE"


def test_snapshot_psts_in_progress_stay_on_snapshot_method(env, monkeypatch):
    r, e, src, tmp = env
    e.update(split_mode=None, snapshot_at="2026-10-22T00:00:00+09:00")
    monkeypatch.setattr(r, "_mapi_ok", lambda: pytest.fail("判定しない"))
    assert r._wants_live(e) is False


def test_reset_of_failed_live_pst_starts_new_generation(env):
    r, e, src, tmp = env
    e.update(status="FAILED", remote_dir="users\\a@x.jp\\PC1\\big_key1_1", chunks=[{"bucket": "new", "seq": 1}])
    r.st.save()
    assert pipeline.reset(tmp / "home", "key1")
    e2 = read_json(tmp / "home" / "state.json", {})["psts"]["key1"]
    assert (e2["status"], e2["chunks"], e2["remote_dir"], e2["generation"]) == ("PENDING", [], None, 2)
    assert e2["stale_remote_dirs"] == ["users\\a@x.jp\\PC1\\big_key1_1"]


@pytest.mark.parametrize("corrupt", [False, True])
def test_live_finalization_resumes_without_mapi_and_checks_nas(env, monkeypatch, corrupt):
    r, e, src, tmp = env

    def disconnect(*args):
        # 実際の _finish と同様にチェックポイントを先に永続化して失敗する。
        r.st.save()
        raise StepError("NETWORK", "report unavailable", transient=True)

    monkeypatch.setattr(r, "_finish", disconnect)
    r._process_live(e)
    assert e["checkpoint"] == "TRANSFERRED" and e["status"] == "RETRY_PENDING"
    work = r.cfg.work_path / "key1"
    assert work.exists()
    remote = r.cfg.server_path / e["remote_dir"]
    if corrupt:
        path = remote / e["chunks"][0]["name"]
        content = bytearray(path.read_bytes())
        content[-1] ^= 1  # サイズを変えずに壊す。サイズ確認だけでは検知できない。
        path.write_bytes(content)
    r.st.save()
    monkeypatch.setattr(mapilive, "logon", lambda *a: pytest.fail("完了登録に MAPI は不要"))
    monkeypatch.setattr(pipeline.LiveOps, "upload", lambda *a: pytest.fail("完了登録で再転送した"))
    scans = src.scans
    resumed = pipeline.Runner(r.cfg, r.home)
    e = resumed.st.psts["key1"]
    resumed._process_live(e)
    assert src.scans == scans and e["checkpoint"] == "TRANSFERRED"
    if corrupt:
        assert e["status"] == "FAILED" and e["last_error"]["code"] == "ARTIFACT_MISMATCH"
        assert work.exists() and not (remote / "report.json").exists()
    else:
        assert e["status"] == "COMPLETED" and e["last_error"] is None
        assert not work.exists() and read_json(remote / "report.json", {})["errors"] == []


@pytest.mark.parametrize("counts", [{"old": -1, "new": 0}, {"old": True, "new": 0}, {"old": 0.0, "new": 0}, [0, 0]])
def test_live_transferred_rejects_invalid_counts_before_checking_chunks(env, monkeypatch, counts):
    r, e, src, tmp = env
    e.update(checkpoint="TRANSFERRED", remote_dir="unit", counts=counts, chunks=[])
    r.st.save()
    monkeypatch.setattr(mapilive, "logon", lambda *a: pytest.fail("不正な状態から MAPI を開いた"))
    resumed = pipeline.Runner(r.cfg, r.home)
    e = resumed.st.psts["key1"]
    resumed._process_live(e)
    assert (e["status"], e["checkpoint"]) == ("FAILED", "TRANSFERRED")
    assert e["last_error"]["code"] == "ARTIFACT_METADATA" and not e["last_error"]["retryable"]
    assert not nas_files(tmp)


def test_live_transferred_missing_chunk_is_not_completed(env, monkeypatch):
    r, e, src, tmp = env

    def crash(*args):
        r.st.save()
        raise Crash

    monkeypatch.setattr(r, "_finish", crash)
    with pytest.raises(Crash):
        r._process_live(e)
    remote = r.cfg.server_path / e["remote_dir"] / e["chunks"][0]["name"]
    remote.unlink()
    resumed = pipeline.Runner(r.cfg, r.home)
    e2 = resumed.st.psts[e["key"]]
    resumed._process_live(e2)
    assert e2["status"] == "FAILED" and e2["last_error"]["code"] == "ARTIFACT_MISMATCH"
    assert not list(r.cfg.server_path.rglob("report.json"))


def test_live_preflight_low_disk_stops_before_mapi_scan(env, monkeypatch):
    r, e, src, tmp = env
    free = type("Usage", (), {"free": 0})()
    monkeypatch.setattr(pipeline.shutil, "disk_usage", lambda *a: free)
    monkeypatch.setattr(mapilive, "logon", lambda *a: pytest.fail("容量不足なのに MAPI を開いた"))
    r._process_live(e)
    assert e["status"] == "RETRY_PENDING" and e["last_error"]["code"] == "DISK_SPACE"
    assert src.scans == 0 and e.get("chunks", []) == []


def test_split_mode_rule_is_used_for_decision():
    assert (
        rules.split_mode("auto", 47 * GB, 200 * GB, True, budget_bytes=10 * GB, disk_factor=2.5, reserve_bytes=5 * GB)
        == "live"
    )


def test_step_error_is_not_swallowed_as_unexpected(env):
    r, e, src, tmp = env

    def boom():
        raise StepError("DISK_SPACE", "x", transient=True)

    src.on_copy = boom
    r._process_live(e)
    assert e["status"] == "RETRY_PENDING" and e["last_error"]["code"] == "DISK_SPACE"


@pytest.mark.parametrize("bucket", ["new", "old"])
def test_locked_verified_chunk_is_retained_and_resumed_without_recopy(env, monkeypatch, bucket):
    r, e, src, tmp = env
    src.mails = [m for m in src.mails if m["bucket"] == bucket]
    waits = []

    def locked(path, seconds, **k):
        waits.append(path)
        return len(waits) == 1  # 照合後に検索インデックス処理が開く

    monkeypatch.setattr(pipeline, "wait_released", locked)
    r._process_live(e)
    assert e["status"] == "RETRY_PENDING" and e["last_error"]["code"] == "PST_LOCKED"
    assert waits
    assert e["chunks"][0]["status"] == "VERIFIED"
    assert waits[0].exists() and not nas_files(tmp)
    first = e["chunks"][0].copy()
    monkeypatch.setattr(pipeline, "wait_released", lambda *a, **k: True)
    copies = []
    src.on_copy = lambda: copies.append(1)
    r._process_live(e)
    assert e["status"] == "COMPLETED"
    assert e["chunks"][0]["range"] == first["range"]
    assert len(copies) == len(e["chunks"]) - 1


def test_live_hash_retries_if_file_is_locked_again_after_release(env, monkeypatch):
    r, _, _, tmp = env
    r.cfg = dataclasses.replace(r.cfg, release_wait_sec=5)
    ops = pipeline.LiveOps(r.cfg, None, tmp, tmp / "nas", [])
    pst = tmp / "test.pst"
    pst.write_bytes(b"pst")
    original = pipeline.transfer.sha256_file
    calls = []

    def hash_file(path, **_):
        calls.append(path)
        if len(calls) == 1:
            raise PermissionError(13, "locked again")
        return original(path)

    monkeypatch.setattr(pipeline, "wait_released", lambda *a, **k: True)
    monkeypatch.setattr(pipeline.transfer, "sha256_file", hash_file)
    assert ops.local_sha(pst) == original(pst)
    assert len(calls) == 2


def test_built_chunk_keeps_state_when_locked_during_resume(env, monkeypatch):
    r, e, src, tmp = env
    original = pipeline.LiveOps.upload
    monkeypatch.setattr(pipeline.LiveOps, "upload", lambda *a: (_ for _ in ()).throw(Crash()))
    with pytest.raises(Crash):
        r._process_live(e)
    assert e["chunks"][0]["status"] == "BUILT"
    monkeypatch.setattr(pipeline.LiveOps, "upload", original)
    monkeypatch.setattr(pipeline, "wait_released", lambda *a, **k: False)
    r._process_live(e)
    assert e["status"] == "RETRY_PENDING" and e["last_error"]["code"] == "PST_LOCKED"
    assert e["chunks"][0]["status"] == "BUILT"
    monkeypatch.setattr(pipeline, "wait_released", lambda *a, **k: True)
    r._process_live(e)
    assert e["status"] == "COMPLETED"


@pytest.mark.parametrize("release", [True, False])
def test_live_hash_handles_real_windows_sharing_lock(env, monkeypatch, release):
    r, _, _, tmp = env
    r.cfg = dataclasses.replace(r.cfg, release_wait_sec=3 if release else 0)
    ops = pipeline.LiveOps(r.cfg, None, tmp, tmp / "nas", [])
    pst = tmp / "externally_locked.pst"
    pst.write_bytes(b"external process")
    expected = pipeline.transfer.sha256_file(pst)
    handle = pipeline.transfer.open_exclusive(pst)
    timer = threading.Timer(0.1, handle.Close) if release else None
    attempts = []
    original = pipeline.transfer.open_exclusive

    def open_file(path, **k):
        attempts.append(path)
        return original(path, **k)

    monkeypatch.setattr(pipeline.transfer, "open_exclusive", open_file)
    try:
        if timer:
            timer.start()
            assert ops.local_sha(pst) == expected
            assert len(attempts) >= 2
        else:
            with pytest.raises(StepError) as ex:
                ops.local_sha(pst)
            assert ex.value.code == "PST_LOCKED" and ex.value.transient
            assert pst.exists()
    finally:
        if timer:
            timer.join()
        else:
            handle.Close()


def test_live_upload_waits_after_taking_transfer_slot(env, monkeypatch):
    r, _, _, tmp = env
    ops = pipeline.LiveOps(r.cfg, None, tmp, tmp / "nas", [])
    pst = tmp / "locked.pst"
    pst.write_bytes(b"pst")
    monkeypatch.setattr(pipeline, "wait_released", lambda *a, **k: False)
    monkeypatch.setattr(pipeline.transfer, "upload", lambda *a: pytest.fail("ロック中に転送してはいけない"))
    with pytest.raises(StepError) as ex:
        ops.upload(pst, pst.name, "sha")
    assert ex.value.code == "PST_LOCKED"


def test_scan_only_never_runs_live_split(env, monkeypatch):
    """--scan-only（パイロットの調査）で束の作成・転送が走ってはいけない。"""
    r, e, src, tmp = env
    r.scan_only = True
    monkeypatch.setattr(r, "_process_live", lambda e: pytest.fail("調査のみなのにライブ分割した"))
    r._process_entry(e)


def test_entry_dispatch(env, monkeypatch):
    r, e, src, tmp = env
    called = []
    monkeypatch.setattr(r, "_process_live", lambda e: called.append("live"))
    monkeypatch.setattr(r, "_process", lambda e: called.append("snapshot"))
    r._process_entry(e)  # split_mode=live
    e.update(split_mode="snapshot", snapshot_at="2026-10-22T00:00:00+09:00")
    r._process_entry(e)
    e.update(status="COMPLETED")
    r._process_entry(e)  # 完了済みは何もしない
    assert called == ["live", "snapshot"]


def test_off_setting_holds_large_pst_with_a_message_that_says_so(env, monkeypatch):
    r, e, src, tmp = env
    e.pop("split_mode")
    r.cfg = config.Config(**{**r.cfg.__dict__, "live_split": "off"})
    monkeypatch.setattr(r, "_mapi_ok", lambda: True)
    assert r._wants_live(e) is False
    assert e["last_error"]["code"] == "LIVE_SPLIT_UNAVAILABLE" and "live_split" in e["last_error"]["message"]


# ---- §19 成果物の封印と、書き換えられた束の作り直し ----------------------------------------------


def test_built_chunk_is_sealed_against_writers(env, monkeypatch):
    r, e, src, tmp = env
    monkeypatch.setattr(pipeline.LiveOps, "upload", lambda *a: (_ for _ in ()).throw(Crash()))
    with pytest.raises(Crash):
        r._process_live(e)
    built = r.cfg.work_path / "key1" / e["chunks"][0]["name"]
    assert e["chunks"][0]["status"] == "BUILT" and not os.access(built, os.W_OK)
    with pytest.raises(PermissionError), open(built, "r+b"):  # Windows Search 等の書き込み
        pass
    pipeline.transfer.rmtree(r.cfg.work_path / "key1")  # 封印されていても作業フォルダーは消せる
    assert not (r.cfg.work_path / "key1").exists()


def test_chunk_changed_after_hashing_is_rebuilt_not_failed(env, monkeypatch):
    """1.2.4 までの束（未封印）が、記録した SHA-256 の後で書き換えられていた（wada.m 等）。"""
    r, e, src, tmp = env
    original = pipeline.LiveOps.upload
    monkeypatch.setattr(pipeline.LiveOps, "upload", lambda *a: (_ for _ in ()).throw(Crash()))
    with pytest.raises(Crash):
        r._process_live(e)
    monkeypatch.setattr(pipeline.LiveOps, "upload", original)
    built = r.cfg.work_path / "key1" / e["chunks"][0]["name"]
    pipeline.transfer.unseal(built)
    built.write_bytes(built.read_bytes() + b"indexed")
    r._process_live(e)
    assert e["status"] == "COMPLETED" and [c["status"] for c in e["chunks"]] == ["UPLOADED"] * len(e["chunks"])
    assert all(transfer_sha(tmp, c) == c["sha256"] for c in e["chunks"])


def transfer_sha(tmp, chunk):
    return pipeline.transfer.sha256_file(next((tmp / "nas").rglob(chunk["name"])))


@pytest.mark.parametrize("code", ["HASH_MISMATCH", "CHUNK_MISMATCH"])
def test_reset_after_chunk_level_failure_keeps_plan_and_uploaded_chunks(env, code):
    r, e, src, tmp = env
    remote = "users/a@x.jp/PC1/big_key1_1"
    e.update(status="FAILED", remote_dir=remote, chunks=[{"bucket": "new", "seq": 1}])
    e["last_error"] = {"code": code, "at": "2026-11-16T10:00:00+09:00"}
    r.st.save()
    assert pipeline.reset(tmp / "home", "key1")
    e2 = read_json(tmp / "home" / "state.json", {})["psts"]["key1"]
    assert (e2["status"], e2["remote_dir"], e2["generation"], len(e2["chunks"])) == ("PENDING", remote, 1, 1)


# ---- §22：TYCO264 などで FAILED を繰り返した流れ ---------------------------------------


@pytest.fixture
def stale_plan(env, monkeypatch):
    """1束目を送った後、次の束に入る「ハッシュで区別する組」のハッシュが計画から変わり、CHUNK_MISMATCH で FAILED。

    計画は 1.2.6 以前のもの（hp・twins が無い）。読み直せない（＝読み直しの無い版と同じ）状態で失敗させておく。
    """
    r, e, src, tmp = env
    src.mails = [*src.mails[2:5], *src.mails[:2], *src.mails[5:]]  # 組（n0・n1）を2束目に置く

    def unavailable(*a):
        raise RuntimeError("読み直しの無い版")

    def change_body():
        if e.get("chunks"):
            src.find("n0")["c"] = "計画の後に変わった本文"

    src.on_copy = change_body
    monkeypatch.setattr(mapilive, "reread", unavailable)
    r._process_live(e)
    assert e["status"] == "FAILED" and e["last_error"]["code"] == "CHUNK_MISMATCH"
    assert [c["status"] for c in e["chunks"]] == ["UPLOADED"]
    src.on_copy = None
    plan_path = r.cfg.work_path / "key1" / pipeline.PLAN
    plan = read_json(plan_path, None)
    del plan["twins"]
    write_json(plan_path, plan)
    r.st.save()
    reset = tmp / "nas" / "_admin" / "reset.json"
    write_json(reset, {"before": "2099-01-01T00:00:00+09:00", "targets": ["pc1/key1"]})
    return r, e, src, reset


def reset_and_run(r, reset):
    r2 = pipeline.Runner(r.cfg, r.home)
    r2.profile = "Outlook"
    assert pipeline.apply_resets(r2.st.psts, reset, "PC1") == ["key1"]
    r2._process_live(r2.st.psts["key1"])
    return r2.st.psts["key1"]


def test_reset_with_old_plan_whose_hash_is_stale_completes_and_keeps_uploaded_chunk(stale_plan, monkeypatch):
    r, e, src, reset = stale_plan
    first = e["chunks"][0]
    monkeypatch.setattr(mapilive, "reread", src.reread)
    e2 = reset_and_run(r, reset)
    assert e2["status"] == "COMPLETED", e2["last_error"]
    assert e2["chunks"][0]["sha256"] == first["sha256"]  # 送り済みの束は作り直さない
    # 組の相手（n1）は次の束にいる。読み直すのは、この束に入る1通だけ
    assert [c.get("rehashed") for c in e2["chunks"] if c["bucket"] == "new"] == [None, 1, None]
    remote = r.cfg.server_path / e2["remote_dir"]
    sent = [m for c in e2["chunks"] if c["bucket"] == "new" for m in read_chunk(remote / c["name"], set())["rows"]]
    assert sorted((m["e"], m["c"]) for m in sent) == sorted((m["e"], m["c"]) for m in src.mails if m["bucket"] == "new")


def test_reset_does_not_accept_a_mixed_up_copy_even_with_a_stale_plan(stale_plan, monkeypatch):
    r, e, src, reset = stale_plan
    monkeypatch.setattr(mapilive, "reread", src.reread)
    find = src.find
    monkeypatch.setattr(src, "find", lambda eid: find("n1" if eid == "n0" else eid))  # A・B のつもりが B・B
    e2 = reset_and_run(r, reset)
    assert e2["status"] == "FAILED" and e2["last_error"]["code"] == "CHUNK_MISMATCH"
    assert "読み直しても一致しない" in e2["last_error"]["details"]["mismatches"][0]
    assert [c["status"] for c in e2["chunks"]] == ["UPLOADED"]


def test_new_plan_records_subject_twins_of_the_whole_store(env):
    """件名だけ違う相手が計画外（日付不明など）にいても、計画に残す。"""
    r, e, src, tmp = env
    twin = FakeSource.mail("x0", "unmigrated")
    twin.update(k="Kn3", p=src.find("n3")["p"].replace("件名n3", "編集した件名"))
    src.mails.append(twin)
    plan = r._live_plan(e, r.cfg.work_path / "key1", None, r.cfg.cutoff_utc)
    assert ["Kn3", src.find("n3")["p"].split("|", 1)[1]] in plan["twins"]
