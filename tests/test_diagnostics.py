"""v1.2.4 の診断情報と 32ビット版 Outlook への委譲（設計書 §18.5、§18.6）。"""

import csv
import json
import logging
import subprocess
import sys

import pytest

from pstmigration import __main__ as entry
from pstmigration import config, pipeline, report, transfer, winenv
from pstmigration.state import StepError, new_entry, read_json


def test_holders_names_the_process_that_locks_the_file(tmp_path):
    f = tmp_path / "a.pst"
    f.write_bytes(b"x")
    h = transfer.open_exclusive(f)
    try:
        who = winenv.holders(f)
        err = pipeline.locked_error(f, "解放しません")
    finally:
        h.Close()
    assert any(w.lower().startswith("python") for w in who)
    assert err.code == "PST_LOCKED" and err.transient and "使用中: python" in err.message.lower()
    assert winenv.holders(f) == [] and winenv.holders(tmp_path / "none.pst") == []


def test_snapshot_reports_bitness_and_disk(tmp_path):
    (tmp_path / "w").mkdir()
    (tmp_path / "w" / "b.bin").write_bytes(b"0" * 1024)
    env = winenv.snapshot(tmp_path / "w")
    assert env["tool_bits"] in (32, 64) and env["free_gb"] > 0 and env["work_gb"] >= 0
    assert {"outlook_bitness", "office_version", "windows"} <= env.keys()


@pytest.fixture
def frozen64(tmp_path, monkeypatch):
    exe = tmp_path / "PSTMigration.exe"
    monkeypatch.setattr(sys, "frozen", True, raising=False)
    monkeypatch.setattr(sys, "executable", str(exe))
    monkeypatch.setattr(winenv, "TOOL_BITS", 64)
    monkeypatch.setattr(winenv, "outlook", lambda: {"bitness": "x86", "version": "16.0"})
    calls = []

    def run(args, **kw):
        calls.append(args)
        return subprocess.CompletedProcess(args, 7)

    monkeypatch.setattr(subprocess, "run", run)
    return tmp_path, calls


def test_64bit_exe_hands_over_to_32bit_exe_for_32bit_outlook(frozen64, monkeypatch):
    tmp, calls = frozen64
    assert entry.delegate_to_32bit(["--scan-only"]) is None  # 32ビット版が無ければ自分で続ける
    (tmp / "PSTMigration32.exe").write_bytes(b"")
    assert entry.delegate_to_32bit(["--scan-only"]) == 7
    assert calls == [[str(tmp / "PSTMigration32.exe"), "--scan-only"]]
    monkeypatch.setattr(winenv, "outlook", lambda: {"bitness": "x64", "version": "16.0"})
    assert entry.delegate_to_32bit([]) is None
    monkeypatch.setattr(winenv, "TOOL_BITS", 32)  # 32ビット版自身は再委譲しない
    monkeypatch.setattr(winenv, "outlook", lambda: {"bitness": "x86", "version": "16.0"})
    assert entry.delegate_to_32bit([]) is None


def test_transfer_network_error_records_stage_and_progress(tmp_path, monkeypatch):
    src, dst = tmp_path / "a.pst", tmp_path / "nas" / "a.pst"
    src.write_bytes(b"abc" * 1000)
    real = transfer.sha256_file

    def sha(p, **_):
        if p != src:  # NAS 上の .partial の読み直しで切断
            raise OSError(22, "Invalid argument")
        return real(p)

    monkeypatch.setattr(transfer, "sha256_file", sha)
    with pytest.raises(StepError) as ex:
        transfer.upload(src, dst, real(src), 0)
    d = ex.value.details
    assert ex.value.code == "NETWORK" and ex.value.transient
    assert (d["stage"], d["sent"], d["size"], d["offset"]) == ("verify", 3000, 3000, 0)


def test_status_carries_env_and_own_log_only_and_aggregate_lists_pcs(tmp_path, monkeypatch):
    logs = tmp_path / "logs"
    logs.mkdir()
    monkeypatch.setattr(report.os, "getpid", lambda: 12584)
    # 過去の実行（PID の再利用を含む）と、同じ秒に始まった別プロセス。名前順では 2104 が最後になる
    mine = "run-20261201-133225-12584.jsonl"
    for name in (
        "run-20261120-000000-12584.jsonl",
        "run-20261130-000000-1.jsonl",
        mine,
        "run-20261201-133225-2104.jsonl",
    ):
        (logs / name).write_text(name, encoding="utf-8")
    data = {
        "mailbox": "a@x.jp",
        "env": {"tool_bits": 32, "outlook_bitness": "x86", "free_gb": 4.7, "mapi_error": None},
        "contacts": {"last_error": {"code": "OUTLOOK_COM", "message": "E_FAIL"}},
        "psts": {},
    }
    nas = tmp_path / "nas"
    remote = nas / "users" / "a@x.jp" / "PC1" / "logs"
    remote.mkdir(parents=True)
    for name in ("run-20261101-000000-9.jsonl", "run-20261102-000000-9.jsonl"):  # 1.2.8 までに置いた分
        (remote / name).write_text("{}", encoding="utf-8")
    with monkeypatch.context() as m:  # コピーに失敗したら（NAS の満杯など）、以前の分を消さない
        m.setattr(report.shutil, "copyfile", lambda *a: (_ for _ in ()).throw(OSError(22, "Invalid argument")))
        report.publish_status(nas, data, "a", "PC1", logs)
    assert len(list(remote.iterdir())) == 2
    report.publish_status(nas, data, "a", "PC1", logs)
    st = json.loads((nas / "users" / "a@x.jp" / "PC1" / "status.json").read_text(encoding="utf-8"))
    assert st["env"]["outlook_bitness"] == "x86"
    assert [(p.name, p.read_text(encoding="utf-8")) for p in remote.iterdir()] == [(mine, mine)]
    assert len(list(logs.iterdir())) == 4  # PC 側のログは消さない（30日で自動削除）
    out = report.aggregate(nas)
    with open(out / "pcs.csv", encoding="utf-8-sig") as f:
        row = next(csv.DictReader(f))
    assert (row["computer"], row["outlook_bitness"], row["free_gb"], row["contacts_error_code"]) == (
        "PC1",
        "x86",
        "4.7",
        "OUTLOOK_COM",
    )


def test_orphan_work_folders_of_completed_or_unknown_psts_are_removed(tmp_path):
    for name in ("done", "failed", "gone", "contacts"):
        (tmp_path / name).mkdir()
        (tmp_path / name / "x.pst").write_bytes(b"x")
    psts = {"done": {"status": "COMPLETED"}, "failed": {"status": "FAILED"}}
    pipeline.purge_orphan_work(tmp_path, psts)
    assert sorted(p.name for p in tmp_path.iterdir()) == ["contacts", "failed"]
    pipeline.purge_orphan_work(tmp_path / "none", psts)  # 作業フォルダーがまだ無い


def test_readers_do_not_block_sealed_artifact_but_writers_do(tmp_path):
    """封印済みの成果物は、読むだけのプロセス（Windows Search 等）がいてもハッシュ・転送できる（§19）。"""
    f = tmp_path / "a.pst"
    f.write_bytes(b"x")
    with open(f, "rb"):  # 読み取りのみ（共有あり）
        assert pipeline.wait_released(f, 0, readers_ok=True)
        assert not pipeline.wait_released(f, 0)  # 従来の排他待ちでは待たされる
    with open(f, "r+b"):  # 書き込み用に開いている
        assert not pipeline.wait_released(f, 0, readers_ok=True)
    transfer.seal(f)
    with pytest.raises(PermissionError), open(f, "r+b"):
        pass
    transfer.unlink(f)
    assert not f.exists()


def test_work_folder_is_excluded_from_content_indexing_and_new_files_inherit(tmp_path):
    import ctypes

    attrs = ctypes.windll.kernel32.GetFileAttributesW
    winenv.no_index(tmp_path)
    (tmp_path / "key1").mkdir()
    (tmp_path / "key1" / "chunk.pst").write_bytes(b"x")
    for p in (tmp_path, tmp_path / "key1", tmp_path / "key1" / "chunk.pst"):
        assert attrs(str(p)) & winenv.FILE_ATTRIBUTE_NOT_CONTENT_INDEXED


def test_run_continues_in_64bit_when_the_32bit_exe_cannot_be_started(frozen64, monkeypatch):
    """TYCO136N・TYCO067N（11/23）：起動を拒否されて全体が異常終了し、状態が NAS に出なかった。§22"""
    tmp, _ = frozen64
    (tmp / "PSTMigration32.exe").write_bytes(b"")

    def denied(*a, **k):
        raise PermissionError(13, "アクセスが拒否されました。", None, 5)

    monkeypatch.setattr(subprocess, "run", denied)
    assert entry.delegate_to_32bit([]) is None


@pytest.mark.parametrize("step", ["cleanup", "smtp_addresses", "detect"])
def test_unresponsive_outlook_during_startup_is_reported_instead_of_crashing(tmp_path, monkeypatch, step):
    """TYCO264 など4回：Outlook が応答せず COM のメンバーが AttributeError になり、状態が NAS に出なかった。§22"""

    class Unresponsive:
        ns = type("NS", (), {"CurrentProfileName": "Outlook"})()

        def __getattr__(self, name):
            def call(*a):
                if name == step:
                    raise AttributeError("GetNamespace.Accounts")
                return []

            return call

    monkeypatch.setenv("COMPUTERNAME", "PC1")
    (tmp_path / "nas").mkdir()
    cfg = config.Config(server_root=str(tmp_path / "nas"), work_dir=str(tmp_path / "work"))
    r = pipeline.Runner(cfg, tmp_path / "home")
    r.st.data["mailbox"] = "a@x.jp"
    r.st.psts["k"] = new_entry("k", "C:\\a.pst", False)
    monkeypatch.setattr(r, "_outlook", lambda: setattr(r, "ol", Unresponsive()) or r.ol)
    monkeypatch.setattr(r, "_cleanup_temp_profiles", lambda: None)
    monkeypatch.setattr(r, "_process_entry", lambda e: pytest.fail("準備できていないのに処理した"))
    monkeypatch.setattr(pipeline, "_ad_mail", lambda: None)
    r.run()
    (status,) = (tmp_path / "nas").rglob("status.json")
    s = read_json(status, None)
    assert s["last_run_error"]["code"] == "OUTLOOK_COM" and "Accounts" in s["last_run_error"]["message"]
    assert [p["key"] for p in s["psts"]] == ["k"]  # 台帳の内容は失わない


def test_log_line_with_lone_surrogate_is_not_lost(tmp_path):
    """孤立サロゲートを含むフォルダー名のエラー（原因の記録）が、書き込み時に丸ごと捨てられないこと。"""
    root = logging.getLogger()
    before, level = list(root.handlers), root.level
    try:
        entry.setup_logging(tmp_path)
        logging.getLogger("pstmigration").error("壊れた名前 %s", "\udf38")
    finally:
        for h in set(root.handlers) - set(before):
            root.removeHandler(h)
            h.close()
        root.setLevel(level)
    (f,) = tmp_path.glob("run-*.jsonl")
    assert json.loads(f.read_text(encoding="utf-8").splitlines()[-1])["msg"] == "壊れた名前 \udf38"
