"""11/20 に確認した削除ロック・ハッシュ読取ロック・NAS診断の回帰。実Windowsロック、偽MAPI。"""

import builtins
import dataclasses
import hashlib
import threading

import pytest
import pywintypes
import test_live_pipeline
import win32con
import win32file
from test_live_pipeline import Crash

from pstmigration import config, mapilive, pipeline, report, transfer
from pstmigration.state import StepError, new_entry, read_json

env = test_live_pipeline.env


def hold_reader(path):
    return win32file.CreateFile(
        str(path),
        win32con.GENERIC_READ,
        win32con.FILE_SHARE_READ | win32con.FILE_SHARE_WRITE,
        None,
        win32con.OPEN_EXISTING,
        0,
        None,
    )


def test_bad_chunk_cleanup_lock_keeps_mismatch_and_reset_cannot_reuse_bad_pst(env, monkeypatch):
    r, e, _, tmp = env
    r.cfg = dataclasses.replace(r.cfg, release_wait_sec=0)
    handles = []

    def bad_rows(path, need):
        handles.append(hold_reader(path))
        return {"rows": [], "folders": []}

    monkeypatch.setattr(mapilive, "read_chunk", bad_rows)
    original_writer = mapilive.ChunkWriter
    r._process_live(e)
    try:
        err = e["last_error"]
        assert e["status"] == "FAILED" and err["code"] == "CHUNK_MISMATCH"
        assert err["details"]["cleanup_pending"]
        assert err["details"]["cleanup_error"]["winerror"] == 32
        assert not e["chunks"]
        # 原因と後始末の診断が NAS 状態・errors.json まで残る。
        report.publish_status(r.cfg.server_path, r.st.data, "a", "PC1")
        aggregated = read_json(report.aggregate(r.cfg.server_path) / "errors.json", [])
        assert aggregated[0]["error"]["details"] == err["details"]
        assert pipeline.reset(r.home, e["key"])
        resumed = pipeline.Runner(r.cfg, r.home)
        resumed.profile = r.profile
        pending = resumed.st.psts[e["key"]]
        monkeypatch.setattr(mapilive, "ChunkWriter", lambda *a, **k: pytest.fail("ロック中の残骸を再利用した"))
        resumed._process_live(pending)
        assert pending["status"] == "RETRY_PENDING" and pending["last_error"]["code"] == "PST_LOCKED"
        assert pending["last_error"]["details"]["operation"] == "delete"
    finally:
        for h in handles:
            h.Close()
    monkeypatch.setattr(mapilive, "ChunkWriter", original_writer)
    monkeypatch.setattr(mapilive, "read_chunk", lambda *a: {"rows": [], "folders": []})
    resumed._process_live(pending)
    assert pending["status"] == "FAILED" and pending["last_error"]["code"] == "CHUNK_MISMATCH"
    assert not list(r.cfg.work_path.rglob("*.pst"))
    assert not list((tmp / "nas").rglob("*.pst"))


def test_unrecorded_chunk_waits_for_delete_then_rebuilds(env, monkeypatch):
    r, e, _, _ = env
    r.cfg = dataclasses.replace(r.cfg, release_wait_sec=0)
    upload = pipeline.LiveOps.upload
    monkeypatch.setattr(pipeline.LiveOps, "upload", lambda *a: (_ for _ in ()).throw(Crash()))
    with pytest.raises(Crash):
        r._process_live(e)
    monkeypatch.setattr(pipeline.LiveOps, "upload", upload)
    e["chunks"].clear()  # 異常終了で記録されなかった束を模す
    pst = next((r.cfg.work_path / e["key"]).glob("*.pst"))
    handle = hold_reader(pst)
    try:
        r._process_live(e)
        assert e["last_error"]["code"] == "PST_LOCKED"
        assert e["last_error"]["details"]["operation"] == "delete"
        assert pst.exists() and not e["chunks"]
    finally:
        handle.Close()
    r._process_live(e)
    assert e["status"] == "COMPLETED"


@pytest.mark.parametrize("release", [False, True])
def test_delete_retries_real_reader_without_delete_sharing(tmp_path, release):
    pst = tmp_path / "stale.pst"
    pst.write_bytes(b"synthetic")
    handle = hold_reader(pst)
    timer = threading.Timer(0.1, handle.Close) if release else None
    try:
        if timer:
            timer.start()
            transfer.unlink(pst, wait_sec=2)
            assert not pst.exists()
        else:
            with pytest.raises(PermissionError) as exc:
                transfer.unlink(pst, wait_sec=0)
            assert exc.value.io_details["winerror"] == 32 and pst.exists()
    finally:
        if timer:
            timer.join()
        else:
            handle.Close()


@pytest.mark.parametrize("release", [False, True])
def test_snapshot_hash_read_range_lock_has_native_error_and_retries_from_start(tmp_path, monkeypatch, release):
    cfg = config.Config(
        server_root=str(tmp_path / "nas"), work_dir=str(tmp_path / "work"), release_wait_sec=3 if release else 0
    )
    runner = pipeline.Runner(cfg, tmp_path / "home")
    work = cfg.work_path / "key1"
    work.mkdir(parents=True)
    pst = work / runner.names.new_pst
    block = 8192
    content = b"a" * block + b"b" * block
    pst.write_bytes(content)
    (work / runner.names.old_pst).write_bytes(b"empty old")
    e = new_entry("key1", str(tmp_path / "source.pst"), False)
    e.update(checkpoint="SPLIT", remote_dir="users/a@x.jp/PC1/unit", counts={"new": 1, "old": 0})
    runner.st.psts[e["key"]] = e
    monkeypatch.setattr(runner, "_let_go", lambda: None)
    real_seal = transfer.seal
    handles, timers = [], []
    monkeypatch.setattr(transfer, "CHUNK", block)

    def relock_after_checks(path):
        real_seal(path)
        if handles:
            return
        handle = hold_reader(path)
        handles.append(handle)
        overlapped = pywintypes.OVERLAPPED()
        overlapped.Offset = block
        win32file.LockFileEx(
            handle, win32con.LOCKFILE_EXCLUSIVE_LOCK | win32con.LOCKFILE_FAIL_IMMEDIATELY, 1, 0, overlapped
        )
        if release:
            timer = threading.Timer(0.1, handle.Close)
            timers.append(timer)
            timer.start()

    monkeypatch.setattr(transfer, "seal", relock_after_checks)
    try:
        runner._process(e)
        if release:
            assert e["status"] == "COMPLETED"
            output = e["outputs"]["new_pst"]
            assert output["sha256"] == hashlib.sha256(content).hexdigest()
        else:
            assert e["status"] == "RETRY_PENDING" and e["checkpoint"] == "SPLIT"
            err = e["last_error"]
            assert err["code"] == "PST_LOCKED"
            assert err["details"]["operation"] == "hash_read"
            assert err["details"]["read_path"] == str(pst)
            assert err["details"]["read_offset"] == block  # 1ブロックを計算済みでも再試行は先頭から
            assert err["details"]["winerror"] == 33 and err["details"]["winerror_source"] == "ucrt"
            assert pst.exists()
    finally:
        if timers:
            for timer in timers:
                timer.join()
        else:
            for handle in handles:
                handle.Close()
    if not release:
        runner._process(e)
        assert e["status"] == "COMPLETED"


def test_nas_verify_error_records_read_offset_separately_and_does_not_guess_winerror(tmp_path, monkeypatch):
    src, dst = tmp_path / "src.pst", tmp_path / "nas" / "dst.pst"
    content = b"a" * 1024 + b"b" * 1024
    src.write_bytes(content)
    expected = transfer.sha256_file(src)
    monkeypatch.setattr(transfer, "CHUNK", 1024)
    monkeypatch.setattr(transfer, "NAS_RETRY_WAITS", (0, 0))  # 開き直しても同じ位置で失敗し続ける
    real_open = builtins.open

    class BrokenRead:
        def __init__(self, file):
            self.file = file
            self.seek, self.close = file.seek, file.close

        def read(self, size):
            if self.file.tell() == 1024:
                raise OSError(22, "Invalid argument")
            return self.file.read(size)

    def failing_open(file, mode="r", *args, **kwargs):
        stream = real_open(file, mode, *args, **kwargs)
        return BrokenRead(stream) if str(file).endswith(".partial") and mode == "rb" else stream

    monkeypatch.setattr(builtins, "open", failing_open)
    transfer._crt._set_doserrno(123)  # 過去の無関係なエラー番号を誤記録しない
    with pytest.raises(StepError) as exc:
        transfer.upload(src, dst, expected, 0)
    diag = exc.value.details
    assert exc.value.code == "NETWORK"
    assert (diag["stage"], diag["offset"], diag["verify_read_offset"]) == ("verify", 0, 1024)
    assert diag["read_block_size"] == 1024 and diag["errno"] == 22 and diag["retry_count"] == 2
    assert diag["winerror"] is None and diag["winerror_source"] == "unavailable"
    assert diag["read_path"] == str(dst.with_name(dst.name + ".partial"))
    assert not dst.exists() and dst.with_name(dst.name + ".partial").read_bytes() == content


def test_non_permission_local_hash_error_is_retryable_read_failure(tmp_path, monkeypatch):
    pst = tmp_path / "sample.pst"
    pst.write_bytes(b"x")
    monkeypatch.setattr(transfer, "sha256_file", lambda *a: (_ for _ in ()).throw(OSError(22, "Invalid argument")))
    with pytest.raises(StepError) as exc:
        pipeline.local_sha(pst, 0)
    assert exc.value.code == "HASH_READ_FAILED" and exc.value.transient
    assert exc.value.details["operation"] == "hash_read" and pst.exists()
