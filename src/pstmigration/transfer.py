"""ファイルサーバ転送（設計書 §8.3、§8.4）。"""

from __future__ import annotations

import contextlib
import ctypes
import hashlib
import logging
import os
import shutil
import stat
import time
from collections.abc import Iterator
from contextlib import contextmanager
from pathlib import Path

import pywintypes
import win32con
import win32file
import win32netcon
import win32wnet

from pstmigration import winenv
from pstmigration.state import StepError

log = logging.getLogger(__name__)

CHUNK = 4 * 1024 * 1024
RESUME_BACKOFF = 64 * 1024 * 1024  # 再開時に捨てる .partial の末尾
ERROR_SESSION_CREDENTIAL_CONFLICT = 1219
# NAS の読み取りが切れたとき、開き直して続きから読むまでの待ち（秒）。読めたら最初の待ちに戻す（§22）
NAS_RETRY_WAITS = (5, 15, 30, 60, 120)

# Python の read() は WinError を errno に変換して落とすことがある。
# 同じスレッドの UCRT 値を I/O 直前に消し、失敗直後（close・ログ出力より前）に取得する。
# 絶対パスでシステムの DLL を使う。32bit EXE は WOW64 が同じビット数の DLL に振り分ける。
# PyInstaller の展開先に拡張子なしの "ucrtbase" として解決されるのを避ける。
_crt = ctypes.CDLL(os.path.join(os.environ.get("SYSTEMROOT", r"C:\Windows"), "System32", "ucrtbase.dll"))
_crt._set_doserrno.argtypes = [ctypes.c_ulong]
_crt._set_doserrno.restype = ctypes.c_int
_crt._get_doserrno.argtypes = [ctypes.POINTER(ctypes.c_ulong)]
_crt._get_doserrno.restype = ctypes.c_int


def _hash_error(ex: OSError, path: Path, operation: str, offset: int, retries: int) -> None:
    native = ctypes.c_ulong()
    got_native = _crt._get_doserrno(ctypes.byref(native)) == 0
    winerror = getattr(ex, "winerror", None)
    source = "exception" if winerror is not None else "unavailable"
    if winerror is None and got_native and native.value:
        winerror, source = native.value, "ucrt"
    ex.io_details = {
        "read_path": str(path),
        "read_operation": operation,
        "read_offset": offset,
        "read_block_size": CHUNK,
        "errno": ex.errno,
        "winerror": winerror,
        "winerror_source": source,
        "retry_count": retries,
    }
    log.warning("SHA-256 読み取り失敗: %s", ex.io_details)


def read_error_details(ex: OSError) -> dict:
    """元例外を変えずに付加した読取診断。errno から WinError を推測しない。"""
    return dict(getattr(ex, "io_details", {}))


def connect(server_root: str, user: str, password: str) -> bool:
    """NAS のローカルアカウントで共有に接続する（ドライブ文字なし・非永続）。

    失敗してもここでは止めない（ローカルの分割・圧縮は進められるため）。転送時に NETWORK エラーになる。
    """
    if not user:
        return True
    try:
        win32wnet.WNetAddConnection2(win32netcon.RESOURCETYPE_DISK, None, server_root, None, user, password, 0)
        return True
    except pywintypes.error as e:
        if e.winerror == ERROR_SESSION_CREDENTIAL_CONFLICT:
            # 同じNASに別の資格情報で接続済み（ユーザーが手でつないでいる等）。その接続で試す
            log.warning("NAS には別の資格情報で接続済みのため、そのまま使います: %s", server_root)
            return True
        log.warning("NAS に接続できません: %s (%s)", server_root, e.strerror)
        return False


def sha256_file(path: Path, *, retry_waits: tuple[float, ...] = ()) -> str:
    """retry_waits を渡すと（NAS 用）、読み取りが途中で切れても開き直して続きから計算する。

    途中で中身が変わっても、つなぎ合わせた全体のハッシュが記録と一致しない限り合格にならない。
    最初に開けないときとアクセス拒否は、待たずにそのまま失敗する。
    """
    h, offset = hashlib.sha256(), 0
    f, opened, retries, stuck = None, False, 0, 0  # stuck：続きを読めないまま失敗した回数
    try:
        while True:
            operation = "open"
            _crt._set_doserrno(0)
            try:
                if f is None:
                    f = open(path, "rb")  # noqa: SIM115 -- open の失敗直後に CRT エラーを取得する
                    opened = True
                    f.seek(offset)
                    _crt._set_doserrno(0)
                operation = "read"
                chunk = f.read(CHUNK)
            except OSError as ex:
                _hash_error(ex, path, operation, offset, retries)
                if not opened or isinstance(ex, PermissionError) or stuck >= len(retry_waits):
                    raise
                if f is not None:
                    with contextlib.suppress(OSError):  # 切れた接続のハンドルは閉じられないことがある
                        f.close()
                    f = None
                log.info("%.0f 秒後に %d バイト目から読み直します: %s", retry_waits[stuck], offset, path)
                time.sleep(retry_waits[stuck])
                retries, stuck = retries + 1, stuck + 1
                continue
            stuck = 0
            if not chunk:
                return h.hexdigest()
            h.update(chunk)
            offset += len(chunk)
    finally:
        if f is not None:
            f.close()


def sha256_nas(path: Path) -> str:
    return sha256_file(path, retry_waits=NAS_RETRY_WAITS)


def open_exclusive(path: Path, *, readers_ok: bool = False):
    """共有なしで開く。他プロセスが開いていれば pywintypes.error。

    readers_ok=True なら読み取りだけは共有する（書き込み用に開いているプロセスがいれば失敗）。
    """
    share = win32con.FILE_SHARE_READ if readers_ok else 0
    return win32file.CreateFile(str(path), win32con.GENERIC_READ, share, None, win32con.OPEN_EXISTING, 0, None)


def seal(path: Path) -> None:
    """読み取り専用にする。SHA-256 を記録した成果物を Windows Search 等に書き換えさせない（設計書 §19）。"""
    os.chmod(path, stat.S_IREAD)
    winenv.no_index(path)


def unseal(path: Path) -> None:
    with contextlib.suppress(FileNotFoundError):
        os.chmod(path, stat.S_IREAD | stat.S_IWRITE)


def unlink(path: Path, *, wait_sec: float = 0) -> None:
    """読み取り専用でも消す。使用中なら期限内で削除自体を再試行する。"""
    deadline = time.monotonic() + wait_sec
    retries = 0
    while True:
        try:
            unseal(path)
            path.unlink(missing_ok=True)
            return
        except PermissionError as ex:
            if time.monotonic() >= deadline:
                ex.io_details = {
                    "operation": "delete",
                    "path": str(path),
                    "retry_count": retries,
                    "errno": ex.errno,
                    "winerror": getattr(ex, "winerror", None),
                }
                raise
            if not retries:
                log.info("削除の解放待ち（上限 %.0f 秒）: %s", wait_sec, path)
            retries += 1
            time.sleep(min(0.2, max(0, deadline - time.monotonic())))


def rmtree(path: Path) -> None:
    """読み取り専用のファイルを含むフォルダーも消す。消せないもの（使用中）は残して続ける。"""

    def force(func, p, _exc):
        with contextlib.suppress(OSError):
            os.chmod(p, stat.S_IREAD | stat.S_IWRITE)
            func(p)

    shutil.rmtree(path, onexc=force)


@contextmanager
def slot(server_root: Path, wait_min: float) -> Iterator[None]:
    """_slots\\slot*.lock のどれかを排他オープンして保持する。_slots が無ければ制限なし。"""
    try:
        slots = sorted((server_root / "_slots").glob("slot*.lock"))
    except OSError as ex:
        raise StepError("NETWORK", str(ex), transient=True) from ex
    if not slots:
        yield
        return
    deadline = time.monotonic() + wait_min * 60
    while True:
        for s in slots:
            try:
                handle = open_exclusive(s)
            except pywintypes.error as ex:
                if ex.winerror in (32, 33):  # 共有違反・ロック違反だけを「枠が使用中」と扱う
                    continue
                code = "ACCESS_DENIED" if ex.winerror == 5 else "NETWORK"
                raise StepError(code, str(ex), transient=True) from ex
            log.info("転送枠を取得: %s", s.name)
            try:
                yield
            finally:
                handle.Close()
            return
        if time.monotonic() > deadline:
            raise StepError("SLOT_BUSY", "転送枠が空きません", transient=True)
        time.sleep(30)


def upload(src: Path, dst: Path, sha256: str, max_mbps: float, *, overwrite: bool = False) -> None:
    """一時名で転送→読み直してSHA-256照合→正式名へ。

    既存の正式名ファイルは上書きしない。overwrite=True（毎回作り直すバックアップ用）なら置き換える。
    """
    # 失敗時の診断用（設計書 §18.5）：どの段階で、何バイト目で、何秒後に
    diag = {"stage": "prepare", "destination": str(dst), "offset": 0, "sent": 0, "size": None}
    t0 = time.monotonic()
    try:
        dst.parent.mkdir(parents=True, exist_ok=True)
        part = dst.with_name(dst.name + ".partial")
        if overwrite:
            part.unlink(missing_ok=True)  # 前回の残りは中身が違うので続きからにしない
        elif dst.exists():
            diag["stage"] = "verify_existing"
            if sha256_nas(dst) == sha256:
                log.info("転送済み: %s", dst)
                return
            raise StepError("REMOTE_CONFLICT", f"同名で内容の異なるファイルがあります: {dst}", final=True)

        size = diag["size"] = src.stat().st_size
        offset = part.stat().st_size if part.exists() else 0
        if offset > size:
            part.unlink()
            offset = 0
        if offset:
            # 前回が通信エラーで途切れていると、末尾は NAS に書けたと報告されただけで中身が欠けていることがある。
            # 少し戻して書き直す。ponytail: 戻し幅は固定。途中まで壊れていれば照合で全体をやり直す
            offset = max(0, offset - RESUME_BACKOFF)
            os.truncate(part, offset)
            log.info("転送再開: %s (%d / %d bytes)", dst.name, offset, size)
        diag.update(stage="write", offset=offset)

        rate = max_mbps * 125_000  # Mbps → bytes/sec
        start, sent = time.monotonic(), 0
        with open(src, "rb") as fi, open(part, "ab") as fo:
            fi.seek(offset)
            while chunk := fi.read(CHUNK):
                fo.write(chunk)
                sent += len(chunk)
                diag["sent"] = sent
                if rate > 0:
                    ahead = sent / rate - (time.monotonic() - start)
                    if ahead > 0:
                        time.sleep(ahead)

        diag["stage"] = "verify"
        remote_sha = sha256_nas(part)
        if remote_sha != sha256:
            remote_size = part.stat().st_size
            try:
                local_sha = sha256_file(src)
            except OSError:  # Windows Search 等が掴んでいる。ローカルの変化は断定せず再試行に回す
                local_sha = None
            part.unlink()
            raise StepError(
                "HASH_MISMATCH",
                f"転送後のSHA-256が一致しません: {dst}",
                # ローカルが記録と違う（他プロセスが書き換えた）・読めないときは、回数に数えず次回に回す。
                # 呼び出し側が再開時にローカルを照合し直し、束の作り直し・スナップショットの取り直しをする
                transient=local_sha != sha256,
                details={
                    "stage": "transfer_verify",
                    "source": str(src),
                    "destination": str(dst),
                    "expected_sha256": sha256,
                    "remote_sha256": remote_sha,
                    "local_sha256": local_sha,
                    "local_matches_expected": local_sha == sha256,
                    "remote_size": remote_size,
                    "size": size,
                    "resumed_from": offset,
                    "elapsed_s": round(time.monotonic() - t0),
                },
            )
        diag["stage"] = "rename"
        if overwrite:
            os.replace(part, dst)
        else:
            os.rename(part, dst)  # Windows の rename は既存ファイルを上書きしない
        secs = time.monotonic() - t0
        log.info(
            "転送完了: %s (%d bytes, 再開位置 %d, %.0f 秒, %.1f Mbps)",
            dst,
            size,
            offset,
            secs,
            sent * 8 / 1e6 / max(secs, 1e-3),
        )
    except StepError:
        raise
    except OSError as e:
        diag.update(
            elapsed_s=round(time.monotonic() - t0),
            errno=e.errno,
            winerror=getattr(e, "winerror", None),
            file=e.filename,
        )
        diag.update(read_error_details(e))
        if diag["stage"] in ("verify", "verify_existing"):
            diag["verify_read_offset"] = diag.get("read_offset")
        code = "ACCESS_DENIED" if isinstance(e, PermissionError) else "NETWORK"
        raise StepError(code, str(e), transient=True, details=diag) from e
