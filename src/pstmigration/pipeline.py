"""ログオン時・ログオフ時の処理本体（設計書 §2.3、§4、§6〜§9）。"""

from __future__ import annotations

import contextlib
import gc
import json
import logging
import msvcrt
import os
import shutil
import subprocess
import sys
import time
from datetime import datetime
from pathlib import Path, PureWindowsPath

import pywintypes
import win32con
import win32file

from pstmigration import chunks, mapilive, report, rules, transfer, winenv
from pstmigration.config import Config
from pstmigration.state import (
    TERMINAL,
    State,
    StepError,
    apply_error,
    new_entry,
    now_iso,
    read_json,
    warn,
    write_json,
)

log = logging.getLogger(__name__)

GB = 1024**3
SNAPSHOT = "snapshot.pst"
SCAN = "scan.json"
PLAN = "plan.json"  # ライブ分割の計画（§16.4）。その世代のあいだ変えない
LEGACY_CUTOFF = "2021-01-01T00:00:00+09:00"  # 1.0.1 までは PST ごとに記録していない。当時配布した config の値
CONTACTS_DIR = "contacts"  # 作業フォルダー内。PSTごとのフォルダー名（12桁の16進）とは重ならない
SNAPSHOT_LABEL = "PSTMigration作業中（操作しないでください）"


def _user() -> str:
    return os.environ.get("USERNAME", "unknown")


def _computer() -> str:
    return os.environ.get("COMPUTERNAME", "unknown")


def _owner(data: dict) -> str:
    """NAS 上のユーザーフォルダー名。メールアドレスが分かればそれ、なければ Windows ユーザー名。"""
    return data.get("mailbox") or _user()


def _ad_mail() -> str | None:
    """ログオンユーザーの AD の mail 属性（DCに届かない・未設定なら None）。"""
    import win32com.client

    try:
        dn = win32com.client.Dispatch("ADSystemInfo").UserName
        return win32com.client.GetObject("LDAP://" + dn.replace("/", "\\/")).Get("mail")
    except (pywintypes.com_error, AttributeError):
        return None


def _check_disk(path: Path, need: int) -> None:
    free = shutil.disk_usage(path).free
    if free < need:
        raise StepError("DISK_SPACE", f"必要 {need / GB:.1f}GB / 空き {free / GB:.1f}GB", transient=True)


def _add_duration(entry: dict, phase: str, started: float) -> None:
    d = entry.setdefault("durations", {})
    d[f"{phase}_sec"] = round(d.get(f"{phase}_sec", 0) + time.monotonic() - started, 1)


class ArtifactChanged(Exception):
    """成果物が書き換えられていたため、スナップショットから取り直す（エラーではない）。"""


def _reset_to_snapshot(entry: dict, work: Path, code: str) -> None:
    """作業ファイルを捨て、次回ログオフでスナップショットを取り直す。"""
    transfer.rmtree(work)
    entry.update(checkpoint=None, snapshot_at=None, outputs={}, status="PENDING")
    warn(entry, code)
    log.warning("PST %s: %s のためスナップショットから再取得します", entry["key"], code)


def _restart(entry: dict, work: Path) -> None:
    """ログオフ時のスナップショットから全部やり直す（新しい世代として別フォルダーに出す）。"""
    transfer.rmtree(work)
    entry.update(
        status="PENDING",
        checkpoint=None,
        snapshot_at=None,
        outputs={},
        counts={},
        attempts=0,
        last_error=None,
        warnings=[],
        generation=entry.get("generation", 1) + 1,
        chunks=[],
        split_mode=None,  # 次回の判定で決め直す
    )


def _retire_remote_dir(entry: dict) -> None:
    """今の転送先を「消す」一覧に移す。次のログオン時の実行の最初に消す（_purge_stale）。

    NAS には1世代だけ置く。古い世代は容量を使い、復元のときに取り違えるもとになる。元PSTは PC に残っている（§23）。
    """
    d = entry.get("remote_dir")
    if d and d not in (stale := entry.setdefault("stale_remote_dirs", [])):
        stale.append(d)
    entry["remote_dir"] = None


def _new_live_generation(entry: dict) -> None:
    """ライブ分割を新しい世代でやり直す。前世代の NAS 上の束は、次のログオン時の実行の最初に消す（_purge_stale）。"""
    _retire_remote_dir(entry)
    entry.update(chunks=[], checkpoint=None, generation=entry.get("generation", 1) + 1)


def locked_error(path: Path, msg: str, *, details: dict | None = None) -> StepError:
    """PST_LOCKED。どのプロセスが掴んでいるか（Restart Manager）も載せる（設計書 §18.5）。"""
    who = winenv.holders(path)
    if who:
        log.warning("使用中のプロセス %s: %s", path, ", ".join(who))
    return StepError(
        "PST_LOCKED",
        f"{msg}: {path}" + (f"（使用中: {', '.join(who)}）" if who else ""),
        transient=True,
        details={"path": str(path), "holders": who, **(details or {})},
    )


def wait_released(path: Path, seconds: float, *, readers_ok: bool = False) -> bool:
    """Outlook・Windows Search 等がファイルを手放すまで待つ（設計書 §5.5）。

    readers_ok=True：読むだけのプロセスは待たない（封印済みの成果物のハッシュ計算・転送用。§19）。
    """
    deadline = time.monotonic() + seconds
    logged = False
    while True:
        try:
            transfer.open_exclusive(path, readers_ok=readers_ok).Close()
            return True
        except pywintypes.error as e:
            if e.winerror in (2, 3):  # ファイルなし・フォルダーなし
                return True
            if not logged:
                log.info(
                    "ファイルの解放待ち（上限 %.0f 秒、readers_ok=%s、WinError=%s）: %s",
                    seconds,
                    readers_ok,
                    e.winerror,
                    path,
                )
                logged = True
            if time.monotonic() > deadline:
                return False
            time.sleep(2)


def local_sha(path: Path, seconds: float) -> str:
    """封印済み成果物の読取ロックを待つ。失敗したハッシュ状態は捨て、必ず先頭から再計算。"""
    transfer.seal(path)
    deadline = time.monotonic() + seconds
    retries = 0
    while True:
        if not wait_released(path, max(0, deadline - time.monotonic()), readers_ok=True):
            raise locked_error(
                path,
                "SHA-256 計算前にファイルを解放しません",
                details={"operation": "hash_wait", "retry_count": retries},
            )
        try:
            return transfer.sha256_file(path)
        except OSError as ex:
            details = {**transfer.read_error_details(ex), "operation": "hash_read", "retry_count": retries}
            if not isinstance(ex, PermissionError):
                raise StepError(
                    "HASH_READ_FAILED", f"SHA-256 計算中に読み取れません: {path}: {ex}", transient=True, details=details
                ) from ex
            if time.monotonic() >= deadline:
                raise locked_error(path, "SHA-256 計算中に読み取れません", details=details) from ex
            retries += 1
            log.info("SHA-256 読み取りロックのため先頭から再試行（%d 回目）: %s", retries, path)
            time.sleep(min(0.2, max(0, deadline - time.monotonic())))


# ---------------------------------------------------------------------------
# ログオフ時：スナップショット（設計書 §4.2）
# ---------------------------------------------------------------------------


def copy_snapshot(src: Path, dst: Path) -> None:
    """書き込み拒否で開いてコピーする。開けない＝誰かが使用中。"""
    before = src.stat()
    try:
        handle = win32file.CreateFile(
            str(src),
            win32con.GENERIC_READ,
            win32con.FILE_SHARE_READ,
            None,
            win32con.OPEN_EXISTING,
            win32con.FILE_FLAG_SEQUENTIAL_SCAN,
            None,
        )
    except pywintypes.error as e:
        raise StepError("SOURCE_LOCKED", f"{src}: {e.strerror}", transient=True) from e
    partial = dst.with_name(dst.name + ".partial")
    fd = msvcrt.open_osfhandle(handle.Detach(), os.O_RDONLY)
    with os.fdopen(fd, "rb") as fi, open(partial, "wb") as fo:
        shutil.copyfileobj(fi, fo, transfer.CHUNK)
    after = src.stat()
    if (before.st_size, before.st_mtime_ns) != (after.st_size, after.st_mtime_ns):
        partial.unlink()
        raise StepError("SOURCE_CHANGED_DURING_COPY", str(src), transient=True)
    os.replace(partial, dst)


def run_snapshot(cfg: Config, home: Path) -> None:
    st = State(home / "state.json")
    budget_total = cfg.logoff_snapshot_budget_gb * GB
    budget = budget_total
    for e in st.psts.values():
        if e["status"] in TERMINAL or e.get("snapshot_at") or e.get("checkpoint"):
            continue
        if e.get("split_mode") == "live":
            continue  # ライブ分割（§16）はスナップショットを使わない
        src = Path(e["source_path"])
        try:
            size = src.stat().st_size
            if size > budget_total:
                warn(e, "SNAPSHOT_OVER_BUDGET")  # 管理者が予算を上げるまで取らない
                log.warning(
                    "PST %s: %.1fGB が上限 %gGB を超えるためコピーしません",
                    e["key"],
                    size / GB,
                    cfg.logoff_snapshot_budget_gb,
                )
                continue
            if size > budget:
                log.info("PST %s: 今回の上限を使い切ったため次回ログオフへ", e["key"])
                continue
            work = cfg.work_path / e["key"]
            transfer.rmtree(work)  # 新しい世代の始まり。前の世代の scan.json 等を使わせない
            work.mkdir(parents=True, exist_ok=True)
            winenv.no_index(work)
            _check_disk(work, rules.disk_needed(size, cfg.disk_factor, cfg.disk_reserve_gb))
            t0 = time.monotonic()
            copy_snapshot(src, work / SNAPSHOT)
            budget -= size
            stamp = datetime.now().strftime("%Y%m%d%H%M%S")
            _retire_remote_dir(e)  # 取り直し（再収集・成果物の書き換え・件数不一致など）の前の世代（§23）
            e.update(
                status="PENDING",
                snapshot_at=now_iso(),
                source_size=size,
                remote_dir=str(
                    PureWindowsPath("users", _owner(st.data), _computer(), f"{src.stem}_{e['key']}_{stamp}")
                ),
            )
            _add_duration(e, "snapshot", t0)
            log.info("スナップショット取得: %s (%.1fGB)", src, size / GB)
        except FileNotFoundError:
            apply_error(e, StepError("SOURCE_MISSING", str(src), transient=True), cfg.max_attempts)
        except StepError as err:
            apply_error(e, err, cfg.max_attempts, cause=err)
        except OSError as ex:
            apply_error(e, StepError("SNAPSHOT_IO", str(ex), transient=True), cfg.max_attempts, cause=ex)
        finally:
            st.save()  # continue でも警告を残す


# ---------------------------------------------------------------------------
# ログオン時：検出〜転送
# ---------------------------------------------------------------------------


def _sevenzip() -> str:
    """EXE に同梱した 7z.exe（実行時に展開される _MEIPASS 内）。開発時は PATH 上の 7z。"""
    if getattr(sys, "frozen", False):
        bundled = Path(sys._MEIPASS) / "7z.exe"
        if bundled.exists():
            return str(bundled)
    found = shutil.which("7z")
    if not found:
        raise StepError("SEVENZIP_MISSING", "7z.exe が見つかりません", transient=True)
    return found


def _run_7z(args: list[str], cwd: Path, code: str) -> None:
    r = subprocess.run(
        [_sevenzip(), *args, "-bso0", "-bsp0"],
        cwd=cwd,
        capture_output=True,
        text=True,
        encoding="oem",
        errors="replace",
        creationflags=subprocess.CREATE_NO_WINDOW | subprocess.BELOW_NORMAL_PRIORITY_CLASS,
    )
    if r.returncode == 1:
        # 7z の「警告」終了＝ファイルを開けなかった（使用中）。PSTの問題ではないので回数に数えない
        raise StepError("PST_LOCKED", f"7z exit=1 {r.stderr.strip()[-500:]}", transient=True)
    if r.returncode != 0:
        raise StepError(code, f"7z exit={r.returncode} {r.stderr.strip()[-500:]}")


class LiveOps:
    """ライブ分割（§16）で chunks.run_bucket に渡す本番の操作。束PST（mapilive）・7z・NAS（transfer）。"""

    def __init__(self, cfg: Config, source, work: Path, remote: Path, mail_folders: list):
        self.cfg, self.source, self.work, self.remote, self.mail_folders = cfg, source, work, remote, mail_folders

    def free_bytes(self) -> int:
        return shutil.disk_usage(self.work).free

    def file_size(self, path: Path) -> int:
        return path.stat().st_size if path.exists() else 0

    def open_chunk(self, path: Path, first: bool):
        folders = self.mail_folders if first else None  # 最初の束に空フォルダーを含む全階層
        return mapilive.ChunkWriter(path, self.source, folders, pause_ms=self.cfg.split_pause_ms)

    def rows(self, path: Path, need: set) -> list[dict]:
        transfer.unseal(path)  # 封印後に落ちて VERIFIED から照合し直す場合（MAPI で開くため）
        self._wait_local(path)
        return mapilive.read_chunk(path, need)["rows"]

    def _wait_local(self, path: Path, seconds: float | None = None, *, readers_ok: bool = False) -> None:
        wait = self.cfg.release_wait_sec if seconds is None else seconds
        if not wait_released(path, wait, readers_ok=readers_ok):
            raise locked_error(
                path,
                "他のプロセスがファイルを解放しません",
                details={"operation": "release_wait", "readers_ok": readers_ok},
            )

    def local_sha(self, path: Path) -> str:
        return local_sha(path, self.cfg.release_wait_sec)

    def reread(self, items: list[dict]) -> list[dict]:
        return mapilive.reread(self.source, items)

    def unlink(self, path: Path) -> None:
        transfer.unlink(path, wait_sec=self.cfg.release_wait_sec)

    def pack(self, pst: Path) -> Path:
        """7z にして 7z t に合格したら束PSTを消す（現行 §6 と同じ手順）。"""
        self._wait_local(pst)
        c, archive = self.cfg, pst.with_suffix(".7z")
        self.unlink(archive)
        args = ["a", "-t7z", "-m0=lzma2", f"-mx={c.sevenzip_level}", f"-mmt={c.sevenzip_threads}", "-y"]
        _run_7z([*args, archive.name, pst.name], pst.parent, "ARCHIVE_FAILED")
        try:
            _run_7z(["t", archive.name], pst.parent, "ARCHIVE_TEST_FAILED")
        except StepError:
            self.unlink(archive)
            raise
        self.unlink(pst)
        return archive

    def _nas(self, fn):
        try:
            return fn()
        except OSError as e:
            raise StepError("NETWORK", str(e), transient=True, details=transfer.read_error_details(e)) from e

    def remote_exists(self, name: str) -> bool:
        return self._nas(lambda: (self.remote / name).exists())

    def remote_sha(self, name: str) -> str | None:
        p = self.remote / name
        return self._nas(lambda: transfer.sha256_nas(p) if p.exists() else None)

    def remote_delete(self, name: str) -> None:
        for p in (self.remote / name, self.remote / (name + ".partial")):
            self._nas(lambda p=p: p.unlink(missing_ok=True))

    def upload(self, local: Path, name: str, sha: str) -> None:
        with transfer.slot(self.cfg.server_path, self.cfg.slot_wait_min):  # 束ごとに枠を取る（§16.11）
            self._wait_local(local, readers_ok=True)
            transfer.upload(local, self.remote / name, sha, self.cfg.transfer_max_mbps)


class Runner:
    def __init__(self, cfg: Config, home: Path, scan_only: bool = False):
        self.cfg = cfg
        self.home = home
        self.scan_only = scan_only
        self.names = rules.output_names(cfg.cutoff_local, _computer())
        self.st = State(home / "state.json")
        self.ol = None  # 裏起動の Outlook を終了させた後は None（必要になったら _outlook() で起動し直す）
        self.ol_lost = False  # 処理中に Outlook が落ちた。残りは次回ログオンで
        self.profile = None  # Outlook のプロファイル名（ライブ分割で元PSTを開くセッション用）
        self._mapi_checked = None

    def _outlook(self):
        from pstmigration.outlook import Outlook  # COM はログオン時のみ

        if self.ol is None:
            self.ol = Outlook()
        return self.ol

    def _let_go(self) -> None:
        """切り離したPSTを Outlook に手放させる（裏起動の Outlook なら終了させる）。"""
        if self.ol is not None and self.ol.quit_if_headless():
            log.info("裏で起動した Outlook を終了しました（PSTを手放させるため）")
            self.ol = None
            gc.collect()  # 残っている COM 参照を解放し、Outlook のプロセスを終わらせる

    def _ol_died(self) -> bool:
        if self.ol is not None and not self.ol.alive():
            self.ol, self.ol_lost = None, True
        return self.ol_lost

    def run(self) -> None:
        connected = transfer.connect(self.cfg.server_root, self.cfg.server_user, self.cfg.server_password)
        self.st.data["env"] = winenv.snapshot(self.cfg.work_path) | {"nas_connected": connected}
        ready = False
        try:
            self._outlook().cleanup(self.cfg.work_path)
            self.profile = self.ol.ns.CurrentProfileName
            self._cleanup_temp_profiles()
            self._resolve_mailbox()
            self._sync()
            self._apply_cutoff()
            self.st.data["last_run_error"] = None
            ready = True
            if not self.scan_only:
                self._backup_contacts()  # 小さいので、時間のかかる分割より先に
        except (StepError, pywintypes.com_error, AttributeError) as e:
            # Outlook が応答しないと、COM のメンバーが AttributeError になる（例 GetNamespace.Accounts。§22）
            log.error("Outlook を利用できません: %s", e, exc_info=isinstance(e, AttributeError))
            self.st.data["last_run_error"] = {
                "code": getattr(e, "code", "OUTLOOK_COM"),
                "message": str(e)[:500],
                "at": now_iso(),
            }
        self.st.save()

        if ready:
            admin = self.cfg.server_path / "_admin" / "reset.json"
            if apply_skips(self.st.psts, admin, _computer()) + apply_resets(self.st.psts, admin, _computer()):
                self.st.save()
            purge_orphan_work(self.cfg.work_path, self.st.psts)
            if self.cfg.work_path.is_dir():
                winenv.no_index(self.cfg.work_path)  # 以後に作るフォルダー・束も引き継ぐ
            for e in list(self.st.psts.values()):
                if self.ol_lost:
                    break
                self._purge_stale(e)  # 前の世代は新しい世代を待たずに消す（1世代だけ。§23）
                self._process_entry(e)
                self.st.save()

        report.publish_status(self.cfg.server_path, self.st.data, _user(), _computer(), self.home / "logs")

    # ---- 検出 ------------------------------------------------------------

    def _resolve_mailbox(self) -> None:
        """NAS のフォルダー名・Purview の Mailbox に使うメールアドレスを決める（設計書 §8.2）。"""
        mailbox, source = rules.pick_mailbox(self.ol.smtp_addresses(), _ad_mail, _user())
        if source == "USERNAME" and "@" in (self.st.data.get("mailbox") or ""):
            return  # 今回たまたま取れなかっただけなら、前回のアドレスを使い続ける
        if mailbox != self.st.data.get("mailbox"):
            log.info("メールアドレス: %s（%s）", mailbox, source)
        self.st.data["mailbox"] = mailbox
        self.st.data["mailbox_source"] = source

    def _sync(self) -> None:
        for d in self.ol.detect(self.cfg.work_path):
            e = self.st.psts.get(d["key"])
            if e is None:
                e = new_entry(d["key"], d["path"], d["is_default"])
                if d["skip"]:
                    e["status"] = "SKIPPED"
                    e["skip_reason"] = d["skip"]
                self.st.psts[d["key"]] = e
                log.info("PST検出: %s (%s)", d["path"], d["skip"] or "対象")
            with contextlib.suppress(OSError):  # 毎回更新（上限超えで止まっているPSTを台帳で見つけるため）
                e["source_size"] = os.stat(d["path"]).st_size
            e["is_default_store"] = d["is_default"]
            with contextlib.suppress(pywintypes.com_error, AttributeError):
                e["store_id"] = d["store"].StoreID  # ライブ分割で元PSTを MAPI で開くため
            if e["status"] == "COMPLETED" and self.ol.live_counts(d["store"]) != e.get("folder_counts"):
                if self.cfg.recollect_on_change:
                    log.info("PST %s: 完了後に変更あり。再収集します", e["key"])
                    _restart(e, self.cfg.work_path / e["key"])
                else:
                    warn(e, "SOURCE_CHANGED")

    def _apply_cutoff(self) -> None:
        """config の cutoff が変わったら、旧 cutoff で分けたPSTを作り直す。

        旧世代の NAS フォルダーは、新世代の転送が済んだ時点で消す（_finish）。それまでは残すので、
        NAS 上に何もない期間はできない。
        """
        for e in self.st.psts.values():
            if e["status"] == "SKIPPED":
                continue
            started = e.get("snapshot_at") or e.get("checkpoint") or e.get("chunks") or e["status"] in TERMINAL
            same = datetime.fromisoformat(e.get("cutoff") or LEGACY_CUTOFF) == self.cfg.cutoff_local
            if started and not same:
                log.info("PST %s: cutoff が %s に変わったため作り直します", e["key"], self.cfg.cutoff)
                _retire_remote_dir(e)
                _restart(e, self.cfg.work_path / e["key"])
            e["cutoff"] = self.cfg.cutoff

    def _purge_stale(self, e: dict) -> None:
        for d in list(e.get("stale_remote_dirs") or []):
            try:
                shutil.rmtree(self.cfg.server_path / d)
            except FileNotFoundError:
                pass
            except OSError as ex:
                log.warning("PST %s: 前の世代のフォルダーを消せません（手で削除）: %s", e["key"], ex)
                warn(e, "STALE_REMOTE_LEFT")
                continue
            log.info("PST %s: 前の世代のフォルダーを削除: %s", e["key"], d)
            e["stale_remote_dirs"].remove(d)

    def _process_entry(self, e: dict) -> None:
        """PST 1件を、方式（スナップショット / ライブ分割）に応じて進める。"""
        if e["status"] in TERMINAL:
            return
        if not self.scan_only and self._wants_live(e):  # 調査のみ（--scan-only）では束を作らない
            self._process_live(e)
        elif e.get("checkpoint") or e.get("snapshot_at"):
            self._process(e)
        # それ以外はログオフ時のスナップショット待ち、または保留

    # ---- ライブ分割（設計書 §16） ------------------------------------------------

    def _cleanup_temp_profiles(self) -> None:
        """前回の異常終了で残った一時プロファイル（PSTMigration-tmp-*）を消す（§16.5.1）。"""
        try:
            with mapilive.Mapi():
                removed = mapilive.cleanup_temp_profiles()
        except Exception as ex:  # MAPI が使えない端末では何もしない
            log.info("一時プロファイルの確認をスキップ: %r", ex)
            return
        if removed:
            log.info("残っていた一時プロファイルを削除: %s", removed)

    def _mapi_ok(self) -> bool:
        """ユーザーのプロファイルへ MAPI の別セッションを張れるか（Office とビット数が合うか等）。"""
        if self._mapi_checked is None:
            try:
                with mapilive.Mapi():
                    mapilive.logon(self.profile).Logoff(0, 0, 0)
                self._mapi_checked = True
            except Exception as ex:
                log.warning("MAPI のセッションを張れないため、ライブ分割を使えません: %r", ex, exc_info=True)
                self.st.data.setdefault("env", {})["mapi_error"] = repr(ex)[:500]
                self._mapi_checked = False
        return self._mapi_checked

    def _wants_live(self, e: dict) -> bool:
        """このPSTをライブ分割で処理するか（§16.3）。スナップショット方式で進み始めたものは変えない。"""
        if e.get("split_mode") == "live":
            return True
        if e.get("snapshot_at") or e.get("checkpoint"):
            return False
        c = self.cfg
        self.cfg.work_path.mkdir(parents=True, exist_ok=True)
        mode = rules.split_mode(
            c.live_split,
            int(e.get("source_size") or 0),
            shutil.disk_usage(c.work_path).free,
            self._mapi_ok(),
            budget_bytes=int(c.logoff_snapshot_budget_gb * GB),
            disk_factor=c.disk_factor,
            reserve_bytes=int(c.disk_reserve_gb * GB),
        )
        if mode == "wait":
            e["split_mode"] = None
            env = self.st.data.get("env") or {}
            why = (
                "live_split=off"
                if c.live_split == "off"
                else f"MAPI のセッションを張れない（Outlook {env.get('outlook_bitness')}"
                f" / ツール {winenv.TOOL_BITS}bit: "
                f"{env.get('mapi_error')}）"
            )
            apply_error(
                e,
                StepError("LIVE_SPLIT_UNAVAILABLE", f"現行方式では処理できず、{why}", transient=True),
                c.max_attempts,
            )
            return False
        e["split_mode"] = mode
        return mode == "live"

    def _limits(self) -> dict:
        c = self.cfg
        return {
            "max": int(c.chunk_max_gb * GB),
            "min": int(c.chunk_min_gb * GB),
            "reserve": int(c.disk_reserve_gb * GB),
            "factor": c.chunk_disk_factor,
            "batch": int(c.batch_target_mb * 1024**2),
            "batch_items": c.batch_items,
            "plan_factor": c.plan_size_factor,
        }

    def _process_live(self, e: dict) -> None:
        try:
            self._live(e)
        except Exception as ex:  # 想定外でも他のPSTの処理は続ける
            apply_error(e, self._classify(e, ex), self.cfg.max_attempts, cause=ex)

    def _live(self, e: dict) -> None:
        work = self.cfg.work_path / e["key"]
        if e.get("checkpoint") == "TRANSFERRED":
            self._verify_transferred(e)
            self._finish(e, work)
            return
        plan = read_json(work / PLAN, None)
        if plan is not None and plan.get("generation") != e.get("generation", 1):
            plan = None  # --reset・cutoff 変更で世代が変わった
        if plan is None:
            if e.get("chunks"):  # 計画が失われたのに束の記録がある：新しい世代として別フォルダーに作り直す
                _new_live_generation(e)
            transfer.rmtree(work)
        work.mkdir(parents=True, exist_ok=True)
        winenv.no_index(work)
        if plan is None:
            limits = self._limits()
            free = shutil.disk_usage(work).free
            if (
                chunks.chunk_target(
                    free,
                    max_bytes=limits["max"],
                    min_bytes=limits["min"],
                    reserve_bytes=limits["reserve"],
                    factor=limits["factor"],
                )
                is None
            ):
                raise StepError("DISK_SPACE", f"空き {free / GB:.1f}GB ではライブ分割を開始できない", transient=True)
        if not e.get("remote_dir"):
            stamp = datetime.now().strftime("%Y%m%d%H%M%S")
            stem = Path(e["source_path"]).stem
            e["remote_dir"] = str(
                PureWindowsPath("users", _owner(self.st.data), _computer(), f"{stem}_{e['key']}_{stamp}")
            )
        cutoff = self.cfg.cutoff_utc
        t0 = time.monotonic()
        with mapilive.Mapi():
            session = mapilive.logon(self.profile)
            src = ops = None
            try:
                src = mapilive.open_user_store(session, e["store_id"])  # 読み取り専用（MDB_WRITE を付けない）
                if plan is None:
                    plan = self._live_plan(e, work, src, cutoff)
                scan = read_json(work / SCAN, {"folders": [], "problems": []})
                e["counts"] = rules.totals(scan["folders"])
                e["folder_counts"] = rules.folder_counts(scan["folders"])
                e["problems"] = scan["problems"]
                e["status"] = "SPLITTING"
                self.st.save()

                planned = plan["items"]["old"] + plan["items"]["new"]
                scanned = set(plan["scanned"])

                def check_source(_chunk=None):
                    """束を送り終えるたびと最後に、元PSTを調べ直す（§16.7）。"""
                    failures, added = chunks.source_changes(planned, scanned, mapilive.scan(src, cutoff)["all_rows"])
                    if failures:
                        raise StepError("SOURCE_CHANGED_DURING_COPY", " / ".join(failures[:5]), final=True)
                    return added

                ops = LiveOps(self.cfg, src, work, self.cfg.server_path / e["remote_dir"], plan["mail_folders"])
                records = e.setdefault("chunks", [])
                need = {tuple(x) for x in plan["need"]}
                # 1.2.7 以前の計画には無いので、計画した全メール（旧・新）から求める
                twins = {tuple(x) for x in plan["twins"]} if "twins" in plan else chunks.subject_twins(planned)
                prefixes = {"new": Path(self.names.new_pst).stem, "old": Path(self.names.old_pst).stem}
                for b in ("new", "old"):
                    chunks.run_bucket(
                        b,
                        plan["items"][b],
                        records,
                        ops,
                        self.st.save,
                        work=work,
                        prefix=prefixes[b],
                        need=need,
                        twins=twins,
                        limits=self._limits(),
                        on_uploaded=check_source,
                    )
                problems = chunks.completion_problems(records, {b: len(plan["items"][b]) for b in ("new", "old")})
                if problems:
                    raise StepError("CHUNKS_INCOMPLETE", " / ".join(problems[:5]), final=True)
                added = check_source()
            finally:
                src = ops = None  # MAPI オブジェクトを手放してからログオフ
                with contextlib.suppress(Exception):
                    session.Logoff(0, 0, 0)
                session = None
        if added:
            e["source_added"] = added
            warn(e, "SOURCE_CHANGED")  # 調査後に増えたメールは移行対象外。台帳で再回収の候補にする
        _add_duration(e, "live", t0)
        e["checkpoint"] = "TRANSFERRED"
        self._finish(e, work)

    def _live_plan(self, e: dict, work: Path, src, cutoff) -> dict:
        """元PSTを調査して計画を固定する（§16.4）。計画とその調査結果は原子的に保存する。"""
        e["status"] = "SCANNING"
        e["chunks"] = []
        self.st.save()
        t0 = time.monotonic()
        s = mapilive.scan(src, cutoff, log_subject=self.cfg.log_subject)
        need = chunks.hash_needed(s["all_rows"])
        for b in ("new", "old"):
            mapilive.add_hashes(src, s["items"][b], need)
        plan = {
            "generation": e.get("generation", 1),
            "cutoff": self.cfg.cutoff,
            "items": s["items"],
            "need": sorted(list(x) for x in need),
            "twins": sorted(list(x) for x in chunks.subject_twins(s["all_rows"])),
            "scanned": [r["e"] for r in s["all_rows"]],
            "mail_folders": s["mail_folders"],
        }
        write_json(work / SCAN, s["scan"])
        write_json(work / PLAN, plan)
        _add_duration(e, "scan", t0)
        return plan

    # ---- 連絡先バックアップ（日付で分けず、毎回作り直して NAS 上を置き換える） ----

    def _backup_contacts(self) -> None:
        c = self.st.data.setdefault("contacts", {})
        work = self.cfg.work_path / CONTACTS_DIR
        pst = work / f"contacts_{_computer()}.pst"
        try:
            # 前回の残りは cleanup() で切り離し済み。Outlook が手放すのを待って作り直す
            if not wait_released(pst, self.cfg.release_wait_sec):
                raise locked_error(pst, "Outlook がファイルを解放しません")
            transfer.rmtree(work)
            work.mkdir(parents=True, exist_ok=True)
            winenv.no_index(work)
            sources = self._outlook().contact_sources(self.cfg.work_path)
            count = mapilive.export_contacts(pst, self.profile, sources)
            if count:
                if not wait_released(pst, self.cfg.release_wait_sec):
                    raise locked_error(pst, "Outlook がファイルを解放しません")
                remote = PureWindowsPath("users", _owner(self.st.data), _computer(), pst.name)
                transfer.upload(
                    pst,
                    self.cfg.server_path / remote,
                    transfer.sha256_file(pst),
                    self.cfg.transfer_max_mbps,
                    overwrite=True,
                )
                c.update(remote_path=str(remote), size=pst.stat().st_size)
            c.update(backup_at=now_iso(), count=count, last_error=None)
            log.info("連絡先バックアップ: %d 件", count)
            transfer.rmtree(work)
        except Exception as ex:  # 連絡先が失敗してもメール移行は続ける
            self._ol_died()
            code = getattr(ex, "code", "OUTLOOK_COM" if isinstance(ex, pywintypes.com_error) else "UNEXPECTED")
            log.warning("連絡先バックアップに失敗: %s", ex, exc_info=code == "UNEXPECTED")
            c["last_error"] = {"code": code, "message": str(ex)[:500], "at": now_iso()}
        self.st.save()

    # ---- PST 1件 ---------------------------------------------------------

    def _process(self, e: dict) -> None:
        work = self.cfg.work_path / e["key"]
        try:
            if not self._artifacts_ok(e, work):
                _reset_to_snapshot(e, work, "ARTIFACT_MISSING")
                return
            if self.scan_only:
                if e.get("checkpoint") is None:
                    self._split(e, work)
                return
            if e.get("checkpoint") is None and not self._split(e, work):
                return
            self._let_go()  # 以降（7z・転送）は Outlook を使わない。分割したPSTを手放させる
            if e["checkpoint"] == "SPLIT":
                self._archive(e, work)
                self.st.save()
            if e["checkpoint"] == "ARCHIVED":
                self._transfer(e, work)
                self.st.save()
            if e["checkpoint"] == "TRANSFERRED":
                self._finish(e, work)
        except ArtifactChanged:
            return  # スナップショットから取り直す（PENDING に戻し済み）
        except Exception as ex:  # 想定外でも他のPSTの処理は続ける
            apply_error(e, self._classify(e, ex), self.cfg.max_attempts, cause=ex)

    def _classify(self, e: dict, ex: Exception) -> StepError:
        if isinstance(ex, StepError):
            self._ol_died()
            return ex  # 検証失敗等の確定した原因を Outlook の状態で上書きしない
        if self._ol_died():
            # 処理中に Outlook が終了・クラッシュした。PST側の問題ではないので回数に数えない
            return StepError("OUTLOOK_LOST", repr(ex), transient=True)
        if isinstance(ex, PermissionError):
            # 切り離し直後の Outlook やウイルス対策ソフトがファイルを掴んでいる（共有違反）
            details = transfer.read_error_details(ex)
            path = ex.filename or details.get("read_path") or details.get("path")
            if path:
                return locked_error(Path(path), repr(ex), details=details)
            return StepError("PST_LOCKED", repr(ex), transient=True, details=details)
        if isinstance(ex, pywintypes.com_error):
            return StepError("OUTLOOK_COM", str(ex), transient=True)
        log.exception("PST %s: 想定外のエラー", e["key"])
        return StepError("UNEXPECTED", repr(ex), final=True)

    def _artifacts_ok(self, e: dict, work: Path) -> bool:
        """出力ファイルが欠けていたら完了扱いにしない（FR-08）。"""
        cp = e.get("checkpoint")
        if cp == "SPLIT":
            return (work / self.names.old_pst).exists() and (work / self.names.new_pst).exists()
        if cp == "ARCHIVED":
            self._verify_archived(e, work)
        if cp == "TRANSFERRED":
            self._verify_transferred(e)
        return True

    def _artifact_counts(self, e: dict) -> dict[str, int]:
        """再開用の件数。JSON の真偽値や小数を整数として受け入れない。"""
        counts = e.get("counts")
        if (
            not isinstance(counts, dict)
            or not {"new", "old"} <= counts.keys()
            or any(type(n) is not int or n < 0 for n in counts.values())
        ):
            raise StepError("ARTIFACT_METADATA", "件数には old・new と非負の整数が必要です", final=True)
        return counts

    def _snapshot_outputs(self, e: dict) -> list[dict]:
        outputs = e.get("outputs") or {}
        counts = self._artifact_counts(e)
        required = {k for k, b in (("new_pst", "new"), ("old_7z", "old")) if counts.get(b, 0)}
        if set(outputs) != required or not e.get("remote_dir"):
            raise StepError("ARTIFACT_METADATA", "件数・成果物一覧・転送先が不整合です", final=True)
        for o in outputs.values():
            if not o.get("sha256") or not o.get("name") or o.get("size") is None:
                raise StepError("ARTIFACT_METADATA", "成果物の検証情報が不足しています", final=True)
        return list(outputs.values())

    def _verify_archived(self, e: dict, work: Path) -> None:
        """検証済みの成果物だけ再利用する。不正・欠落時も作業フォルダーは保持する。"""
        e["status"] = "VERIFYING"
        self.st.save()
        for o in self._snapshot_outputs(e):
            local = work / o["name"]
            if local.exists():
                if local.stat().st_size != o["size"] or local_sha(local, self.cfg.release_wait_sec) != o["sha256"]:
                    # 元PSTは手元に残っている。成果物だけが（封印前の版で Windows Search 等に）書き換えられたので、
                    # 次のログオフでスナップショットから取り直す。途中まで送った NAS のフォルダーは後で消す（§19）
                    log.warning("PST %s: ローカル成果物が記録と違うため取り直します: %s", e["key"], local)
                    _retire_remote_dir(e)
                    _reset_to_snapshot(e, work, "ARTIFACT_CHANGED")
                    raise ArtifactChanged
                continue
            # 正式名への転送後、チェックポイント保存前に落ちた場合は NAS の検証済みコピーを再利用。
            remote = self.cfg.server_path / e["remote_dir"] / o["name"]
            try:
                valid = (
                    remote.exists()
                    and remote.stat().st_size == o["size"]
                    and transfer.sha256_nas(remote) == o["sha256"]
                )
            except OSError as ex:
                raise StepError("NETWORK", str(ex), transient=True, details=transfer.read_error_details(ex)) from ex
            if not valid:
                raise StepError("ARTIFACT_MISSING", f"検証可能な成果物がありません: {local}", final=True)

    def _verify_transferred(self, e: dict) -> None:
        """完了登録の再開前に、NAS の正式名ファイルを記録と照合する。"""
        e["status"] = "VERIFYING"
        self.st.save()
        if e.get("split_mode") == "live":
            outputs = e.get("chunks") or []
            counts = self._artifact_counts(e)
            if not e.get("remote_dir"):
                raise StepError("ARTIFACT_METADATA", "件数・転送先が不明です", final=True)
            problems = chunks.completion_problems(outputs, counts)
            if problems:
                raise StepError("CHUNKS_INCOMPLETE", " / ".join(problems[:5]), final=True)
        else:
            outputs = self._snapshot_outputs(e)
        for o in outputs:
            if not o.get("sha256") or not o.get("name") or o.get("size") is None:
                raise StepError("ARTIFACT_METADATA", "成果物の検証情報が不足しています", final=True)
            remote = self.cfg.server_path / e["remote_dir"] / o["name"]
            try:
                valid = (
                    remote.exists()
                    and remote.stat().st_size == o["size"]
                    and transfer.sha256_nas(remote) == o["sha256"]
                )
            except OSError as ex:
                raise StepError("NETWORK", str(ex), transient=True, details=transfer.read_error_details(ex)) from ex
            if not valid:
                raise StepError("ARTIFACT_MISMATCH", f"NAS 成果物が検証記録と違います: {remote}", final=True)

    def _drop_stale_outputs(self, paths) -> None:
        """前回の分割の出力PSTを消す。残したまま開くと、前回分に今回分が積み増される（§21）。

        COUNT_MISMATCH 後の削除がロックで失敗し、取り直したスナップショットの分割で再利用されていた
        （TYCO230：PST全体 4,680 通に対し 1 フォルダーが 7,369 通）。消せなければ分割しない。
        """
        for p in paths:
            if not p.exists():
                continue
            log.warning("前回の分割で残った出力PSTを消してから始めます: %s", p)
            try:
                transfer.unlink(p, wait_sec=self.cfg.release_wait_sec)
            except PermissionError as ex:
                raise locked_error(p, "前回の出力PSTを消せません", details={"operation": "stale_output_delete"}) from ex

    def _split(self, e: dict, work: Path) -> bool:
        """スナップショットの調査・分割・検証（設計書 §5）。"""
        snap = work / SNAPSHOT
        if not snap.exists():
            _reset_to_snapshot(e, work, "SNAPSHOT_MISSING")
            return False
        # 前回の異常終了で残った接続を cleanup() で外した直後は、まだ Outlook が掴んでいる
        if not wait_released(snap, self.cfg.release_wait_sec):
            raise locked_error(snap, "Outlook がファイルを解放しません")
        kind, fmt = rules.pst_header(snap)
        if kind != "PST":
            raise StepError("NOT_PST", f"ヘッダー判定={kind}", final=True)
        e["pst_format"] = fmt

        old_path, new_path = work / self.names.old_pst, work / self.names.new_pst
        if not (work / SCAN).exists():  # 新しく分割を始める。残っている出力PSTは前回の残り
            self._drop_stale_outputs((old_path, new_path))
        existing = sum(p.stat().st_size for p in (old_path, new_path) if p.exists())
        size = snap.stat().st_size
        _check_disk(work, rules.disk_needed(size, self.cfg.disk_factor - 1, self.cfg.disk_reserve_gb) - existing)

        cutoff = self.cfg.cutoff_utc
        label_date = self.cfg.cutoff_local.strftime("%Y-%m-%d")
        e["status"] = "SCANNING"
        self.st.save()
        t0 = time.monotonic()
        ol = self._outlook()
        snap_store = old_store = new_store = None
        bad: list[str] = []
        try:
            snap_store = ol.mount(snap, label=SNAPSHOT_LABEL)
            scan = read_json(work / SCAN, None)
            ids = None  # 途中再開なら split() がスナップショットの残りを調べ直す
            if scan is None:  # 分割開始前の値を正解として固定する
                scan, ids = ol.scan(snap_store, cutoff, log_subject=self.cfg.log_subject)
                write_json(work / SCAN, scan)
            e["counts"] = rules.totals(scan["folders"])
            e["folder_counts"] = rules.folder_counts(scan["folders"])
            e["problems"] = scan["problems"]
            _add_duration(e, "scan", t0)
            if self.scan_only:
                write_json(
                    self.home / "reports" / f"{e['key']}.scan.json",
                    report.build(e, "SCANNED", self.st.data, _user(), _computer(), scan["folders"]),
                )
                return True

            e["status"] = "SPLITTING"
            self.st.save()
            t0 = time.monotonic()
            old_store = ol.mount(old_path, create=not old_path.exists(), label=f"旧メール（{label_date}より前）")
            new_store = ol.mount(new_path, create=not new_path.exists(), label=f"新メール（{label_date}以降）")
            ol.split(snap_store, old_store, new_store, cutoff, self.cfg.split_pause_ms, ids)
            del ids
            e["status"] = "VERIFYING"
            self.st.save()
            bad = ol.verify(snap_store, old_store, new_store, scan["folders"])
            _add_duration(e, "split", t0)
        finally:
            for s in (new_store, old_store, snap_store):
                if s is not None:
                    ol.unmount(s)

        del ol, s, snap_store, old_store, new_store  # 参照が残っていると Outlook が終了できない
        if bad:
            self._let_go()
            for p in (snap, old_path, new_path):
                wait_released(p, self.cfg.release_wait_sec)
            transfer.rmtree(work)
            e.update(snapshot_at=None, outputs={})
            raise StepError("COUNT_MISMATCH", " / ".join(bad[:5]))
        e["checkpoint"] = "SPLIT"
        self.st.save()
        return True

    def _archive(self, e: dict, work: Path) -> None:
        """設計書 §6。"""
        e["status"] = "COMPRESSING"
        self.st.save()
        t0 = time.monotonic()
        old_pst, new_pst, archive = (work / n for n in (self.names.old_pst, self.names.new_pst, self.names.old_7z))
        for p in (old_pst, new_pst, work / SNAPSHOT):
            if not wait_released(p, self.cfg.release_wait_sec):
                raise locked_error(p, "Outlook がファイルを解放しません")
        (work / SNAPSHOT).unlink(missing_ok=True)
        transfer.unlink(archive)

        # 0件の側はファイルを作らない（空のPST・7zを置いても後続作業の邪魔になるだけ）
        c = self.cfg
        counts = e.get("counts") or {}
        e["outputs"] = {}
        if counts.get("new", 0):
            e["outputs"]["new_pst"] = {
                "name": new_pst.name,
                "size": new_pst.stat().st_size,
                "sha256": local_sha(new_pst, c.release_wait_sec),
            }
            if e["outputs"]["new_pst"]["size"] > c.new_pst_warn_gb * GB:
                warn(e, "NEW_PST_OVER_LIMIT")
        else:
            transfer.unlink(new_pst)
        if not counts.get("old", 0):
            transfer.unlink(old_pst)
            e["checkpoint"] = "ARCHIVED"
            _add_duration(e, "compress", t0)
            self.st.save()
            return

        # 上の SHA-256 計算（数GBで数分）の間に、ウイルス対策ソフト等が旧PSTを開くことがあるので直前にもう一度待つ
        if not wait_released(old_pst, c.release_wait_sec):
            raise locked_error(old_pst, "ファイルが使用中のままです")
        _run_7z(
            [
                "a",
                "-t7z",
                "-m0=lzma2",
                f"-mx={c.sevenzip_level}",
                f"-mmt={c.sevenzip_threads}",
                "-y",
                archive.name,
                old_pst.name,
            ],
            work,
            "ARCHIVE_FAILED",
        )
        e["status"] = "VERIFYING"
        self.st.save()
        try:
            _run_7z(["t", archive.name], work, "ARCHIVE_TEST_FAILED")
        except StepError:
            transfer.unlink(archive)
            raise

        pst_size, zip_size = old_pst.stat().st_size, archive.stat().st_size
        e["archive"] = {
            "pst_size": pst_size,
            "size": zip_size,
            "ratio": round(zip_size / pst_size, 4) if pst_size else None,
        }
        e["outputs"]["old_7z"] = {
            "name": archive.name,
            "size": zip_size,
            "sha256": local_sha(archive, c.release_wait_sec),
        }
        e["checkpoint"] = "ARCHIVED"
        _add_duration(e, "compress", t0)
        self.st.save()
        transfer.unlink(old_pst)  # 7z テスト合格後のみ削除（設計書 §7.3）

    def _transfer(self, e: dict, work: Path) -> None:
        """設計書 §8.3。"""
        e["status"] = "TRANSFERRING"
        self.st.save()
        t0 = time.monotonic()
        root = self.cfg.server_path
        remote = root / e["remote_dir"]
        with transfer.slot(root, self.cfg.slot_wait_min):
            for o in e["outputs"].values():
                transfer.upload(work / o["name"], remote / o["name"], o["sha256"], self.cfg.transfer_max_mbps)
        e["checkpoint"] = "TRANSFERRED"
        _add_duration(e, "transfer", t0)

    def _finish(self, e: dict, work: Path) -> None:
        e["status"] = "FINALIZING"
        self.st.save()  # ライブ分割でも TRANSFERRED を完了レポート出力前に確定する
        unmigrated = e["counts"].get("unmigrated", 0)
        status = "COMPLETED" if unmigrated == 0 else "FAILED"
        if unmigrated:
            e["last_error"] = {
                "code": "UNMIGRATED_ITEMS",
                "message": f"未移行 {unmigrated} 件（元PSTに残存）",
                "at": now_iso(),
                "retryable": False,
            }
        folders = (read_json(work / SCAN, None) or {}).get("folders", [])
        report_entry = e if unmigrated else e | {"last_error": None}
        rep = report.build(report_entry, status, self.st.data, _user(), _computer(), folders)
        write_json(self.home / "reports" / f"{e['key']}.json", rep)
        try:
            write_json(self.cfg.server_path / e["remote_dir"] / "report.json", rep)
        except OSError as ex:
            raise StepError("NETWORK", str(ex), transient=True) from ex
        e["status"] = status
        self._purge_stale(e)  # 消し残し（使用中だった等）があれば、もう一度
        if status == "COMPLETED":
            e["last_error"] = None  # 途中で再試行した名残を台帳に残さない
        e["finished_at"] = rep["finished_at"]
        transfer.rmtree(work)
        log.info("PST %s: %s", e["key"], status)


def reset(home: Path, key: str) -> bool:
    """管理者用：FAILED 等を PENDING に戻す。

    スナップショット方式は checkpoint を保持して続きから。ライブ分割は計画を捨てて新しい世代で作り直す（§16.7）。
    """
    st = State(home / "state.json")
    e = st.psts.get(key)
    if e is None:
        return False
    _reset_entry(e)
    st.save()
    return True


# ライブ分割で、計画は正しく束だけが駄目だった失敗。reset 後も計画と送り済みの束を使い、続きから再開する（§19）
KEEP_PLAN_ON_RESET = {"HASH_MISMATCH", "CHUNK_MISMATCH"}


def _reset_entry(e: dict) -> None:
    if e.get("split_mode") == "live" and (e.get("last_error") or {}).get("code") not in KEEP_PLAN_ON_RESET:
        _new_live_generation(e)
    e.update(status="PENDING", attempts=0, last_error=None)


def purge_orphan_work(work_root: Path, psts: dict) -> None:
    """完了済み・除外・台帳に無いPSTの作業フォルダーを消す（空き不足の PC で残骸が場所を取らないように。§18.6）。

    FAILED・処理中のものは reset 後の再開に使うので残す。
    """
    if not work_root.is_dir():
        return
    for d in work_root.iterdir():
        e = psts.get(d.name)
        if d.is_dir() and d.name != CONTACTS_DIR and (e is None or e["status"] in ("COMPLETED", "SKIPPED")):
            log.info("残っていた作業フォルダーを消します: %s", d)
            transfer.rmtree(d)


def _admin_keys(path: Path, field: str, computer: str) -> tuple[dict, set[str]] | None:
    """管理者が NAS に置く reset.json の field（["PC名/pst_key", ...]）のうち、このPCの分。読めなければ None。"""
    try:
        req = json.loads(path.read_text(encoding="utf-8-sig"))
        items = req.get(field) or []
        if isinstance(items, str) or not isinstance(items, list):
            raise TypeError(f"{field} はリストで書きます")
        return req, {k for c, _, k in (t.partition("/") for t in items) if c.upper() == computer.upper() and k}
    except FileNotFoundError:
        return None
    except (OSError, ValueError, KeyError, TypeError, AttributeError) as ex:
        log.warning("reset.json を読めません: %s", ex)
        return None


def apply_skips(psts: dict, path: Path, computer: str) -> list[str]:
    """reset.json の "skip" に書かれたこのPCのPSTを除外（SKIPPED）にし、以後処理しない（設計書 §23）。

    同じPSTを別のPCでも回収したときに、残さない側を止めるため。完了済みは変えない（NAS の扱いは管理者が決める）。
    """
    got = _admin_keys(path, "skip", computer)
    done = []
    for key in sorted(got[1] if got else ()):
        e = psts.get(key)
        if e and e["status"] not in ("SKIPPED", "COMPLETED"):
            e.update(status="SKIPPED", skip_reason="ADMIN")
            done.append(key)
            log.info("PST %s: reset.json の skip により除外しました", key)
    return done


def apply_resets(psts: dict, path: Path, computer: str) -> list[str]:
    """管理者が NAS に置いた reset.json に従い、このPCの FAILED を --reset と同じく戻す（設計書 §18）。

    {"before": "2026-11-12T18:00:00+09:00", "targets": ["TYCO054N/8ab754353bb7", ...]}
    before より前に FAILED になったものだけ戻す。戻した後にまた失敗したものは繰り返し戻さない。
    """
    try:
        req = json.loads(path.read_text(encoding="utf-8-sig"))
        before = datetime.fromisoformat(req["before"])
        if before.tzinfo is None:
            raise ValueError("before にはタイムゾーンが必要です")
        keys = {k for c, _, k in (t.partition("/") for t in req["targets"]) if c.upper() == computer.upper()}
    except FileNotFoundError:
        return []
    except (OSError, ValueError, KeyError, TypeError, AttributeError) as ex:
        log.warning("reset.json を読めません: %s", ex)
        return []
    done = []
    for key in sorted(keys):
        e = psts.get(key)
        at = ((e or {}).get("last_error") or {}).get("at")
        if e and e["status"] == "FAILED" and at and datetime.fromisoformat(at) < before:
            _reset_entry(e)
            done.append(key)
            log.info("PST %s: reset.json により PENDING に戻しました（%s の FAILED）", key, at)
    return done
