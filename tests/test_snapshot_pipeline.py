"""ARCHIVED / TRANSFERRED で中断したスナップショットの復旧。NAS は一時フォルダーを使う。"""

import csv
import json

import pytest

from pstmigration import config, pipeline, report, transfer
from pstmigration.state import StepError, new_entry, read_json, write_json


class Crash(BaseException):
    pass


@pytest.fixture
def archived(tmp_path, monkeypatch):
    monkeypatch.setenv("COMPUTERNAME", "PC1")
    cfg = config.Config(server_root=str(tmp_path / "nas"), work_dir=str(tmp_path / "work"), release_wait_sec=0)
    r = pipeline.Runner(cfg, tmp_path / "home")
    e = new_entry("key1", str(tmp_path / "original.pst"), False)
    e.update(checkpoint="ARCHIVED", remote_dir=r"users\a@x.jp\PC1\unit", counts={"old": 1, "new": 2, "unmigrated": 0})
    r.st.psts[e["key"]] = e
    r.st.data["mailbox"] = "a@x.jp"
    work = cfg.work_path / e["key"]
    work.mkdir(parents=True)
    for kind, name, content in (("new_pst", r.names.new_pst, b"new mail"), ("old_7z", r.names.old_7z, b"old mail")):
        path = work / name
        path.write_bytes(content)
        e["outputs"][kind] = {"name": name, "size": len(content), "sha256": transfer.sha256_file(path)}
    r.st.save()
    monkeypatch.setattr(r, "_split", lambda *a: pytest.fail("検証済みの分割をやり直した"))
    monkeypatch.setattr(r, "_archive", lambda *a: pytest.fail("検証済みの7zを再生成した"))
    return r, e, work


def reload_runner(r):
    resumed = pipeline.Runner(r.cfg, r.home)
    return resumed, resumed.st.psts["key1"]


def test_archived_crash_resumes_without_rebuilding(archived, monkeypatch):
    r, e, work = archived

    def crash(*a):
        raise Crash

    monkeypatch.setattr(r, "_transfer", crash)
    with pytest.raises(Crash):
        r._process(e)
    resumed, e = reload_runner(r)
    resumed._process(e)
    assert e["status"] == "COMPLETED"
    remote = r.cfg.server_path / e["remote_dir"]
    assert sorted(p.suffix for p in remote.iterdir()) == [".7z", ".json", ".pst"]
    assert not work.exists()


def test_transfer_disconnect_reuses_already_uploaded_files(archived, monkeypatch):
    r, e, work = archived
    upload = transfer.upload

    def disconnect(src, dst, *args):
        upload(src, dst, *args)
        raise StepError("NETWORK", "転送後に切断", transient=True)

    monkeypatch.setattr(transfer, "upload", disconnect)
    r._process(e)
    assert (e["status"], e["checkpoint"]) == ("RETRY_PENDING", "ARCHIVED")
    r.st.save()
    remote = r.cfg.server_path / e["remote_dir"] / e["outputs"]["new_pst"]["name"]
    before = remote.stat().st_mtime_ns
    monkeypatch.setattr(transfer, "upload", upload)
    resumed, e = reload_runner(r)
    resumed._process(e)
    assert e["status"] == "COMPLETED" and remote.stat().st_mtime_ns == before
    assert read_json(remote.parent / "report.json", {})["errors"] == []


def test_archived_pst_changed_after_hashing_is_taken_again_from_snapshot(archived):
    """封印前の版で Windows Search 等が成果物PSTを書き換えた（11/13〜17 の ARTIFACT_MISMATCH）。§19

    元PSTは手元にあるので FAILED にせず、次のログオフでスナップショットから取り直す。
    """
    r, e, work = archived
    local = work / e["outputs"]["new_pst"]["name"]
    transfer.unseal(local)
    local.write_bytes(b"bad mail")
    old_remote = e["remote_dir"]
    r._process(e)
    assert (e["status"], e["checkpoint"], e["snapshot_at"]) == ("PENDING", None, None)
    assert "ARTIFACT_CHANGED" in e["warnings"] and e["stale_remote_dirs"] == [old_remote]
    assert not work.exists() and not list(r.cfg.server_path.rglob("report.json"))


@pytest.mark.parametrize("damage", ["missing", "metadata"])
def test_invalid_archived_artifacts_are_preserved_and_not_completed(archived, damage):
    r, e, work = archived
    local = work / e["outputs"]["new_pst"]["name"]
    if damage == "missing":
        local.unlink()
    else:
        e["outputs"] = {}
    r._process(e)
    assert e["status"] == "FAILED" and e["checkpoint"] == "ARCHIVED"
    assert e["last_error"]["code"].startswith("ARTIFACT_")
    assert work.exists() and (work / r.names.old_7z).read_bytes() == b"old mail"
    assert not list(r.cfg.server_path.rglob("report.json"))


def test_archived_missing_local_copy_can_use_verified_nas_copy(archived):
    r, e, work = archived
    o = e["outputs"]["new_pst"]
    local, remote = work / o["name"], r.cfg.server_path / e["remote_dir"] / o["name"]
    transfer.upload(local, remote, o["sha256"], 0)
    local.unlink()
    r._process(e)
    assert e["status"] == "COMPLETED" and remote.read_bytes() == b"new mail"


@pytest.mark.parametrize("checkpoint", ["ARCHIVED", "TRANSFERRED"])
@pytest.mark.parametrize(
    "counts",
    [
        {"old": -1, "new": 2},
        {"old": 1, "new": -1},
        {"old": True, "new": 2},
        {"old": 1.0, "new": 2},
        {"old": "1", "new": 2},
        {"old": None, "new": 2},
        {"old": 1, "new": 2, "unmigrated": -1},
        {"old": 1},
        [1, 2],
        None,
    ],
)
def test_resume_rejects_invalid_counts_without_removing_artifacts(archived, checkpoint, counts):
    r, e, work = archived
    if checkpoint == "TRANSFERRED":
        r._transfer(e, work)
    e["counts"] = counts
    r.st.save()
    resumed, e = reload_runner(r)
    resumed._process(e)
    assert (e["status"], e["checkpoint"]) == ("FAILED", checkpoint)
    assert e["last_error"]["code"] == "ARTIFACT_METADATA" and not e["last_error"]["retryable"]
    assert work.exists() and (work / r.names.old_7z).read_bytes() == b"old mail"
    assert not list(r.cfg.server_path.rglob("report.json"))


@pytest.mark.parametrize("old,new", [(0, 2), (1, 0), (0, 0)])
def test_resume_accepts_zero_counts_without_an_output_for_that_side(archived, old, new):
    r, e, work = archived
    e["counts"].update(old=old, new=new)
    for kind, count in (("old_7z", old), ("new_pst", new)):
        if not count:
            del e["outputs"][kind]
    r._process(e)
    assert e["status"] == "COMPLETED" and not work.exists()


def test_failed_report_write_resumes_without_outlook_or_retransfer(archived, monkeypatch):
    r, e, work = archived
    write = pipeline.write_json

    def disconnect(path, data):
        if path.name == "report.json":
            raise OSError("NAS unavailable")
        write(path, data)

    monkeypatch.setattr(pipeline, "write_json", disconnect)
    r._process(e)
    assert (e["status"], e["checkpoint"]) == ("RETRY_PENDING", "TRANSFERRED")
    assert e["last_error"]["phase"] == "FINALIZING"
    r.st.save()
    report.publish_status(r.cfg.server_path, r.st.data, "a", "PC1")
    out = report.aggregate(r.cfg.server_path)
    assert read_json(out / "errors.json", [])[0]["error"]["code"] == "NETWORK"
    monkeypatch.setattr(pipeline, "write_json", write)
    monkeypatch.setattr(transfer, "upload", lambda *a: pytest.fail("完了登録の再開で再転送した"))
    resumed, e = reload_runner(r)
    resumed._process(e)
    assert e["status"] == "COMPLETED" and not work.exists()
    assert read_json(r.cfg.server_path / e["remote_dir"] / "report.json", {})["errors"] == []
    resumed.st.save()
    persisted = read_json(resumed.st.path, {})["psts"][e["key"]]
    assert persisted["status"] == "COMPLETED" and persisted["last_error"] is None
    report.publish_status(resumed.cfg.server_path, resumed.st.data, "a", "PC1")
    status = read_json(resumed.cfg.server_path / "users" / "a@x.jp" / "PC1" / "status.json", {})
    assert status["psts"][0]["status"] == "COMPLETED" and status["psts"][0]["last_error"] is None
    assert read_json(report.aggregate(resumed.cfg.server_path) / "errors.json", None) == []


@pytest.mark.parametrize("damage", ["same_size", "different_size", "missing"])
def test_transferred_remote_corruption_is_not_completed(archived, monkeypatch, damage):
    r, e, work = archived
    r._transfer(e, work)
    o = e["outputs"]["new_pst"]
    remote = r.cfg.server_path / e["remote_dir"] / o["name"]
    if damage == "missing":
        remote.unlink()
    else:
        remote.write_bytes(b"bad mail" if damage == "same_size" else b"bad")
    r.st.save()
    monkeypatch.setattr(transfer, "upload", lambda *a: pytest.fail("不一致を再転送で隠した"))
    resumed, e = reload_runner(r)
    resumed._process(e)
    assert e["status"] == "FAILED" and e["last_error"]["code"] == "ARTIFACT_MISMATCH"
    assert work.exists() and not list(r.cfg.server_path.rglob("report.json"))


def test_unknown_exception_is_terminal_and_published_with_cause(archived, monkeypatch):
    r, e, work = archived

    def boom(*a):
        try:
            raise ValueError("inner failure")
        except ValueError as ex:
            raise RuntimeError("outer failure") from ex

    monkeypatch.setattr(r, "_transfer", boom)
    r._process(e)
    err = e["last_error"]
    assert e["status"] == "FAILED" and e["attempts"] == 0 and not err["retryable"]
    assert err["exception_type"] == "builtins.RuntimeError" and err["checkpoint"] == "ARCHIVED"
    assert "ValueError: inner failure" in err["traceback"] and "RuntimeError: outer failure" in err["traceback"]
    report.publish_status(r.cfg.server_path, r.st.data, "a", "PC1")
    out = report.aggregate(r.cfg.server_path)
    assert read_json(out / "errors.json", [])[0]["error"] == err
    with (out / "ledger.csv").open(encoding="utf-8-sig", newline="") as f:
        row = next(csv.DictReader(f))
    assert row["last_error_message"] == "RuntimeError('outer failure')"
    assert row["last_error_exception_type"] == "builtins.RuntimeError"


def test_reset_json_on_nas_resets_only_this_pcs_old_failures_once(archived, tmp_path):
    r, e, work = archived
    e.update(status="FAILED", last_error={"code": "UNEXPECTED", "at": "2026-10-28T08:50:29+09:00"})
    other = {"status": "FAILED", "last_error": {"at": "2026-10-28T00:00:00+09:00"}}
    later = {"status": "FAILED", "last_error": {"at": "2026-11-13T00:00:00+09:00"}}  # 一覧を書いた後の失敗
    psts = {"key1": e, "key2": other, "key3": later}
    req = tmp_path / "reset.json"
    req.write_text(
        json.dumps({"before": "2026-11-12T18:00:00+09:00", "targets": ["pc1/key1", "PC2/key2", "PC1/key3"]}),
        encoding="utf-8",
    )
    assert pipeline.apply_resets(psts, req, "PC1") == ["key1"]
    assert (e["status"], e["last_error"], other["status"], later["status"]) == ("PENDING", None, "FAILED", "FAILED")
    r._process(e)  # ARCHIVED から転送だけやり直す
    assert e["status"] == "COMPLETED" and e["generation"] == 1
    e.update(status="FAILED", last_error={"at": "2026-11-13T09:00:00+09:00"})  # 戻した後の再失敗は戻さない
    assert pipeline.apply_resets(psts, req, "PC1") == []
    assert pipeline.apply_resets(psts, tmp_path / "none.json", "PC1") == []
    req.write_text("{broken", encoding="utf-8")
    assert pipeline.apply_resets(psts, req, "PC1") == []


def test_snapshot_reset_keeps_checkpoint_and_artifacts(archived):
    r, e, work = archived
    e["status"] = "FAILED"
    r.st.save()
    assert pipeline.reset(r.home, "key1")
    resumed, e = reload_runner(r)
    assert e["checkpoint"] == "ARCHIVED" and work.exists()
    resumed._process(e)
    assert e["status"] == "COMPLETED" and e["generation"] == 1


# ---- §21 前回の分割の出力PSTを使い回さない -----------------------------------------------------------


class FakeSplitOutlook:
    """_split が使う Outlook の偽物。出力PSTを開くとき、そのファイルが既にあったかを記録する。"""

    def __init__(self):
        self.opened = {}

    def mount(self, path, create=False, label=None):
        self.opened[path.name] = (create, path.exists() and path.stat().st_size > 0)
        return path.name

    def scan(self, store, cutoff, log_subject=False):
        rec = {"path": r"\受信トレイ", "kind": "mail", "old": 0, "new": 1, "unmigrated": 0, "non_mail": 0}
        return {"folders": [{**rec, "near_cutoff": 0, "old_bytes": 0, "new_bytes": 0}], "problems": []}, {}

    def split(self, *a):
        pass

    def verify(self, *a):
        return []

    def unmount(self, store):
        pass


@pytest.fixture
def fresh_split(tmp_path, monkeypatch):
    monkeypatch.setenv("COMPUTERNAME", "PC1")
    cfg = config.Config(server_root=str(tmp_path / "nas"), work_dir=str(tmp_path / "work"), release_wait_sec=0)
    r = pipeline.Runner(cfg, tmp_path / "home")
    e = new_entry("key1", str(tmp_path / "original.pst"), False)
    r.st.psts["key1"] = e
    work = cfg.work_path / "key1"
    work.mkdir(parents=True)
    (work / pipeline.SNAPSHOT).write_bytes(b"!BDN" + b"\0" * 4 + b"SM" + (23).to_bytes(2, "little"))
    stale = work / r.names.new_pst
    stale.write_bytes(b"previous attempt")  # 前回の COUNT_MISMATCH 後に消せず残った出力PST
    ol = FakeSplitOutlook()
    monkeypatch.setattr(r, "_outlook", lambda: ol)
    return r, e, work, stale, ol


def test_fresh_split_deletes_outputs_left_by_previous_attempt(fresh_split):
    r, e, work, stale, ol = fresh_split
    assert r._split(e, work)
    assert ol.opened[r.names.new_pst] == (True, False)  # 空のPSTとして新しく作った（前回分を積み増さない）
    assert e["checkpoint"] == "SPLIT"


def test_fresh_split_stops_if_previous_output_cannot_be_deleted(fresh_split):
    r, e, work, stale, ol = fresh_split
    h = transfer.open_exclusive(stale)
    try:
        with pytest.raises(StepError) as ex:
            r._split(e, work)
    finally:
        h.Close()
    assert ex.value.code == "PST_LOCKED" and ex.value.transient
    assert r.names.new_pst not in ol.opened and stale.read_bytes() == b"previous attempt"


def test_resumed_split_keeps_outputs(fresh_split):
    """scan.json がある＝途中まで移した分割の再開。出力PSTは消さない（件数の検証で確かめる）。"""
    r, e, work, stale, ol = fresh_split
    write_json(work / pipeline.SCAN, ol.scan(None, None)[0])
    assert r._split(e, work)
    assert ol.opened[r.names.new_pst] == (False, True)


def test_skip_in_reset_json_stops_only_this_pcs_listed_psts_and_cleans_their_work(archived, tmp_path):
    """同じPSTを別のPCでも回収したとき、残さない側を止める（TYCO188・TYCO213 は再試行待ちで、また送り直す）。§23"""
    from pstmigration import pipeline
    from pstmigration.state import new_entry

    req = tmp_path / "reset.json"
    write_json(req, {"skip": ["pc1/k1", "PC1/k2", "PC1/k3", "PC2/k4"]})
    psts = {
        k: new_entry(k, "p", False) | {"status": s}
        for k, s in (("k1", "RETRY_PENDING"), ("k2", "COMPLETED"), ("k3", "FAILED"), ("k4", "PENDING"))
    }
    assert pipeline.apply_skips(psts, req, "PC1") == ["k1", "k3"]
    assert [psts[k]["status"] for k in ("k1", "k2", "k3", "k4")] == ["SKIPPED", "COMPLETED", "SKIPPED", "PENDING"]
    assert pipeline.apply_skips(psts, req, "PC1") == []  # 繰り返し置いても同じ
    assert pipeline.apply_resets(psts, req, "PC1") == []  # skip だけのファイルでも reset は何もしない
    work = tmp_path / "work"
    (work / "k1").mkdir(parents=True)
    pipeline.purge_orphan_work(work, psts)
    assert not (work / "k1").exists()
