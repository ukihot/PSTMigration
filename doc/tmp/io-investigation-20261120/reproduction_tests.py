"""Reproduce observed 1.2.5 failure paths with real Windows sharing locks.

These assertions document v1.2.5 defects, not the desired fixed behaviour.
For v1.2.6, use tests/test_io_recovery.py instead.
Only temporary synthetic data is used. No Outlook or NAS writes are performed.
"""

import dataclasses
import hashlib
import sys
from pathlib import Path

import pytest
import pywintypes
import win32con
import win32file

ROOT = next((p for p in Path(__file__).resolve().parents if (p / "src" / "pstmigration").is_dir()), Path.cwd())
sys.path.insert(0, str(ROOT / "tests"))
sys.path.insert(0, str(ROOT / "src"))
import test_live_pipeline  # noqa: E402

from pstmigration import __version__, config, mapilive, pipeline, transfer  # noqa: E402
from pstmigration.state import StepError, new_entry  # noqa: E402

env = test_live_pipeline.env
pytestmark = pytest.mark.skipif(__version__ != "1.2.5", reason="v1.2.5 baseline; use tests/test_io_recovery.py")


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


def test_reader_blocks_deletion_after_bad_chunk_and_masks_mismatch(env, monkeypatch):
    r, e, _, tmp = env
    handles = []

    def bad_rows(path, need):
        # MAPI validation completed with a mismatch; an external reader holds the PST.
        handles.append(hold_reader(path))
        return {"rows": [], "folders": []}

    monkeypatch.setattr(mapilive, "read_chunk", bad_rows)
    try:
        r._process_live(e)
        assert e["status"] == "RETRY_PENDING"
        assert e["last_error"]["code"] == "PST_LOCKED"
        assert "CHUNK_MISMATCH" not in e["last_error"]["traceback"]
        assert not e["chunks"]
        assert list((r.cfg.work_path / "key1").glob("*.pst"))
    finally:
        for h in handles:
            h.Close()
    monkeypatch.setattr(mapilive, "read_chunk", lambda *a: {"rows": [], "folders": []})
    r._process_live(e)
    assert e["last_error"]["code"] == "CHUNK_MISMATCH"
    assert e["status"] == "FAILED"


def test_same_bad_chunk_without_reader_reports_primary_mismatch(env, monkeypatch):
    r, e, _, _ = env
    monkeypatch.setattr(mapilive, "read_chunk", lambda *a: {"rows": [], "folders": []})
    r._process_live(e)
    assert e["status"] == "FAILED"
    assert e["last_error"]["code"] == "CHUNK_MISMATCH"


def test_stale_partial_chunk_reader_fails_before_rebuild(env):
    r, e, _, _ = env
    r.cfg = dataclasses.replace(r.cfg, release_wait_sec=0)
    # Crash left an unrecorded chunk but a valid plan; no real MAPI is used.
    original = pipeline.LiveOps.upload

    class Stop(BaseException):
        pass

    pipeline.LiveOps.upload = lambda *a: (_ for _ in ()).throw(Stop())
    try:
        with pytest.raises(Stop):
            r._process_live(e)
    finally:
        pipeline.LiveOps.upload = original
    e["chunks"].clear()
    pst = next((r.cfg.work_path / "key1").glob("*.pst"))
    h = hold_reader(pst)
    try:
        r._process_live(e)
        assert e["last_error"]["code"] == "PST_LOCKED"
        assert "build" in e["last_error"]["traceback"]
        assert "unlink" in e["last_error"]["traceback"]
    finally:
        h.Close()


def test_snapshot_can_be_relocked_after_initial_release_check(tmp_path, monkeypatch):
    cfg = config.Config(server_root=str(tmp_path / "nas"), work_dir=str(tmp_path / "work"), release_wait_sec=0)
    runner = pipeline.Runner(cfg, tmp_path / "home")
    work = cfg.work_path / "key1"
    work.mkdir(parents=True)
    pst = work / runner.names.new_pst
    pst.write_bytes(b"synthetic pst")
    e = new_entry("key1", str(tmp_path / "source.pst"), False)
    e.update(checkpoint="SPLIT", counts={"new": 1, "old": 0})
    runner.st.psts["key1"] = e
    handles = []
    real_seal = transfer.seal

    def relock_after_checks(path):
        real_seal(path)
        handle = hold_reader(path)
        handles.append(handle)
        win32file.LockFileEx(
            handle, win32con.LOCKFILE_EXCLUSIVE_LOCK | win32con.LOCKFILE_FAIL_IMMEDIATELY, 1, 0, pywintypes.OVERLAPPED()
        )

    monkeypatch.setattr(transfer, "seal", relock_after_checks)
    try:
        with pytest.raises(PermissionError) as exc:
            runner._archive(e, work)
        # Opening the path succeeds; reading the locked range fails with no filename,
        # matching the shape of TYCO124N / TYCO246's recorded exception.
        assert exc.value.filename is None
        assert e["checkpoint"] == "SPLIT"
        assert pst.exists()
    finally:
        for h in handles:
            h.Close()
    monkeypatch.setattr(transfer, "seal", real_seal)
    runner._archive(e, work)
    assert e["checkpoint"] == "ARCHIVED"
    assert e["outputs"]["new_pst"]["sha256"] == hashlib.sha256(b"synthetic pst").hexdigest()


def test_read_sharing_suffices_for_hash_but_not_delete_or_mapi(tmp_path):
    pst = tmp_path / "sample.pst"
    pst.write_bytes(b"synthetic pst")
    h = hold_reader(pst)
    try:
        assert pipeline.wait_released(pst, 0, readers_ok=True)
        assert not pipeline.wait_released(pst, 0)
        assert transfer.sha256_file(pst) == hashlib.sha256(b"synthetic pst").hexdigest()
        with pytest.raises(PermissionError):
            transfer.unlink(pst)
    finally:
        h.Close()


def test_verify_read_error_keeps_full_partial_but_loses_read_offset(tmp_path, monkeypatch):
    src, dst = tmp_path / "src.pst", tmp_path / "nas" / "dst.pst"
    src.write_bytes(b"synthetic pst")
    expected = transfer.sha256_file(src)

    class BrokenRead:
        def __enter__(self):
            return self

        def __exit__(self, *args):
            pass

        def read(self, size):
            raise OSError(22, "Invalid argument")

    import builtins

    real_open = builtins.open

    def failing_open(file, mode="r", *args, **kwargs):
        if str(file).endswith(".partial") and mode == "rb":
            return BrokenRead()
        return real_open(file, mode, *args, **kwargs)

    monkeypatch.setattr(builtins, "open", failing_open)
    with pytest.raises(StepError) as exc:
        transfer.upload(src, dst, expected, 0)
    assert exc.value.code == "NETWORK"
    assert exc.value.details["stage"] == "verify"
    assert exc.value.details["sent"] == src.stat().st_size
    assert dst.with_name(dst.name + ".partial").read_bytes() == src.read_bytes()
    assert "read_offset" not in exc.value.details
    assert not dst.exists()
