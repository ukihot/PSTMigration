"""ライブ分割方式の束（チャンク）管理（設計書 §16）。Outlook に依存しない部分。"""

from __future__ import annotations

import logging
from collections import Counter, defaultdict
from collections.abc import Callable
from pathlib import Path

from pstmigration import transfer
from pstmigration.state import StepError

log = logging.getLogger(__name__)

GB = 1024**3
BUCKETS = ("new", "old")
VERIFIED, BUILT, UPLOADED = "VERIFIED", "BUILT", "UPLOADED"
SEVENZIP_ROOM = 1.01  # 7z を作るのに要る空き（束PSTの何倍）


def chunk_name(prefix: str, seq: int, ext: str) -> str:
    return f"{prefix}_{seq:03d}{ext}"


def chunk_target(free: int, *, max_bytes: int, min_bytes: int, reserve_bytes: int, factor: float) -> int | None:
    """束の目標サイズ（§16.5）。空きが足りず下限を割るなら None（始めない）。"""
    target = min(max_bytes, int((free - reserve_bytes) / factor))
    return target if target >= min_bytes else None


def next_batch(items: list[dict], start: int, target_bytes: int, max_items: int) -> int:
    """1回の CopyMessages に入れる範囲の終端。PR_MESSAGE_SIZE の合計で目標を超えない所まで（最低1通）。"""
    end, total = start, 0
    while end < len(items) and end - start < max_items:
        size = items[end]["s"]
        if end > start and total + size > target_bytes:
            break
        total += size
        end += 1
    return end


def uploaded_until(records: list[dict], bucket: str) -> int:
    """先頭から隙間なく UPLOADED が続く所の終端（＝次の束の開始位置）。"""
    pos = 0
    for r in sorted((r for r in records if r["bucket"] == bucket and r["status"] == UPLOADED), key=_start):
        if r["range"][0] != pos:
            break
        pos = r["range"][1]
    return pos


def completion_problems(records: list[dict], counts: dict[str, int]) -> list[str]:
    """§16.9 の1・2：各側の束が計画を重複なく・漏れなく覆い、全部 UPLOADED か。空なら合格。"""
    problems = []
    for bucket in BUCKETS:
        rs = sorted((r for r in records if r["bucket"] == bucket), key=_start)
        pos = 0
        for r in rs:
            start, end = r["range"]
            if r["status"] != UPLOADED:
                problems.append(f"{bucket} #{r['seq']} が未転送（{r['status']}）")
            if end <= start:
                problems.append(f"{bucket} #{r['seq']} が空")
            if start != pos:
                problems.append(f"{bucket} {'欠落' if start > pos else '重複'}: {min(start, pos)}〜{max(start, pos)}")
            pos = max(pos, end)
        if pos != counts.get(bucket, 0):
            problems.append(f"{bucket} 範囲の終端 {pos} が計画の件数 {counts.get(bucket, 0)} と違う")
    return problems


def _start(r: dict) -> int:
    return r["range"][0]


# ---- 照合（§16.6） ----------------------------------------------------------------
# 行は {"f": フォルダー, "k": SearchKey, "p": 指紋（件名・日時・クラス・添付有無）, "h": 本文・添付のハッシュ}


def hash_needed(source_rows: list[dict]) -> set[tuple]:
    """本文・添付のハッシュで区別する組（SearchKey＋指紋）。元ストアの全行（全フォルダー・計画外も含む）から求める。

    指紋が完全に同じ組だけでなく、件名だけが違うメールがある組（subject_twins）も入れる。計画の後に件名が
    編集されて同じ指紋になると、指紋だけでは取り違えを見つけられないため（§22.3）。
    フォルダーは見ない。PST の EntryID はストア全体で一意で、別フォルダーのメールも計画したフォルダーへ
    コピーされうるため（取り違えの相手はどのフォルダーからでも来る）。
    """
    twins = subject_twins(source_rows)
    return {(r["k"], r["p"]) for r in source_rows if _twin_key(r["k"], r["p"]) in twins}


def _twin_key(k: str, p: str) -> tuple[str, str]:
    """SearchKey＋件名以外の指紋。件名に | が入っていても、後ろの4項目で切る。"""
    return k, "|".join(p.rsplit("|", len(_FP_FIELDS) - 1)[1:])


def subject_twins(source_rows: list[dict]) -> set[tuple]:
    """「SearchKey＋件名以外の指紋」が同じメールが2通以上ある組。件名だけの違いを許してはいけない（§22）。

    メールを複製して件名を編集すると、SearchKey・日時・クラスは同じまま件名だけが違うメールになる。
    この組で件名の違いを許すと、「A・B のつもりが A・A」の A を B とみなして見逃す。
    """
    counts = Counter(_twin_key(r["k"], r["p"]) for r in source_rows)
    return {i for i, n in counts.items() if n > 1}


def _match_key(r: dict, need: set[tuple]) -> tuple:
    return r["f"], r["k"], r["p"], r.get("h") if (r["k"], r["p"]) in need else None


def size_deltas(expected: list[dict], actual: list[dict], need: set[tuple]) -> dict[str, int]:
    """PR_MESSAGE_SIZE の差（束 − 元）の分布。照合キーが同じものどうしを小さい順に組にする。

    合否には使わず記録する（§16.6）。
    """
    want, got = defaultdict(list), defaultdict(list)
    for r in expected:
        want[_match_key(r, need)].append(r["s"])
    for r in actual:
        got[_match_key(r, need)].append(r["s"])
    c = Counter()
    for k, sizes in want.items():
        for a, b in zip(sorted(sizes), sorted(got.get(k, [])), strict=False):
            c[str(b - a)] += 1
    return dict(c)


_FP_FIELDS = ("件名", "配信日時", "送信日時", "クラス", "添付")


def _part_diff(a: dict | None, b: dict | None) -> str:
    """本文・添付の部分ごとの要約（hp）の差。どちらかが無ければ空（§21）。"""
    if not a or not b or "エラー" in a or "エラー" in b:
        return ""
    diffs = [f"{n} {a[n][0]}→{b[n][0]}B" for n in a if n in b and a[n] != b[n]]
    return f"（{'・'.join(diffs)}）" if diffs else "（部分は同じ）"


def _fingerprint_diffs(missing: Counter, extra: Counter, rows: dict | None = None) -> list[str]:
    """欠落と余計に同じフォルダー＋SearchKey があれば、指紋のどの項目が違うかを示す（診断用）。

    件名は値を出さない（log_subject と同じ扱い）。日時・クラス・添付有無は値を出す。
    rows（照合キー→行）があれば、本文・添付の違いを部分ごと（本文・HTML・RTF・添付の長さ）に示す。
    """
    rows = rows or {}
    out = []
    for f, k, p, h in missing:
        q = next((x for x in extra if x[:2] == (f, k)), None)
        if q is None:
            continue
        a, b = p.rsplit("|", 4), q[2].rsplit("|", 4)
        if len(a) != len(b) or len(a) != len(_FP_FIELDS):
            what = ["指紋"] if p != q[2] else []
        else:
            what = [
                n if n == "件名" else f"{n} {x or '-'}→{y or '-'}"
                for n, x, y in zip(_FP_FIELDS, a, b, strict=True)
                if x != y
            ]
        if h != q[3]:
            hp = _part_diff((rows.get((f, k, p, h)) or {}).get("hp"), (rows.get(q) or {}).get("hp"))
            what.append("本文・添付" + hp)
        out.append(f"差分 {f} key={k}: {', '.join(what) or '不明'}")
    return out


def mismatches(
    expected: list[dict], actual: list[dict], need: set[tuple], twins: set[tuple] | None = None
) -> list[str]:
    """期待した行と束の中の行の「フォルダー＋SearchKey＋指紋（＋必要ならハッシュ）」の多重集合の差。空なら一致。

    ハッシュが要る組でハッシュが無い行は一致しない扱い（計算できなかったものを合格にしない）。
    twins（subject_twins）の組には、件名だけの違いを許さない。省略時は expected から求める
    （取り違えの相手は束の外にもいるため、束の照合では必ず元ストア全体から求めたものを渡す）。
    """
    if twins is None:
        twins = subject_twins(expected)

    def key(r: dict) -> tuple:
        return _match_key(r, need)

    no_hash = [
        f"ハッシュ未取得（{side}） {r['f']} key={r['k']} {(r.get('hp') or {}).get('エラー', '')}".rstrip()
        for side, rows in (("期待", expected), ("束", actual))
        for r in rows
        if (r["k"], r["p"]) in need and r.get("h") is None
    ]
    want, got = Counter(map(key, expected)), Counter(map(key, actual))
    missing, extra = _pair_subject_only(want - got, got - want, twins)
    rows = {key(r): r for r in (*expected, *actual) if r.get("hp")}
    return (
        no_hash
        + _fingerprint_diffs(missing, extra, rows)
        + [f"欠落 {k[0]} key={k[1]} ×{n}" for k, n in missing.items()]
        + [f"余計 {k[0]} key={k[1]} ×{n}" for k, n in extra.items()]
    )


def _pair_subject_only(missing: Counter, extra: Counter, twins: set[tuple]) -> tuple[Counter, Counter]:
    """件名だけが違う欠落と余計を、同じメールとして打ち消す（設計書 §19、§22）。

    CopyMessages で件名（PR_SUBJECT）の表現が変わるメールが実在する（別の日に同じ key で再発）。
    フォルダー・SearchKey・配信日時・送信日時・クラス・添付有無がすべて同じで、どちらも本文ハッシュでの区別が
    要らない組（h が無い）に限る。ハッシュが要る組（同じ SearchKey＋指紋が複数）は従来どおり不一致にする。
    件名以外が同じメールが元ストアに複数ある組（twins）も、どれのコピーか決められないので不一致にする。
    """
    missing, extra = Counter(missing), Counter(extra)
    for m in list(missing):
        f, k, p, h = m
        a = p.rsplit("|", 4)
        if h is not None or len(a) != len(_FP_FIELDS) or _twin_key(k, p) in twins:
            continue
        for x in list(extra):
            b = x[2].rsplit("|", 4)
            if x[:2] == (f, k) and x[3] is None and len(b) == len(a) and a[1:] == b[1:] and a[0] != b[0]:
                n = min(missing[m], extra[x])
                missing[m] -= n
                extra[x] -= n
                log.warning("件名だけが違うため同じメールとみなします: %s key=%s ×%d", f, k, n)
                if not missing[m]:
                    break
    return +missing, +extra


def _groups_to_reread(expected: list[dict], actual: list[dict], need: set[tuple]) -> set[tuple]:
    """ハッシュで区別する組（SearchKey＋指紋）のうち、照合が合わない・ハッシュが無い組。"""
    want = Counter(_match_key(r, need) for r in expected)
    got = Counter(_match_key(r, need) for r in actual)
    bad = {(k, p) for _, k, p, _ in (want - got) + (got - want)}
    return need & (bad | {(r["k"], r["p"]) for r in (*expected, *actual) if r.get("h") is None})


# ---- 束の作成・転送・再開（§16.5、§16.8） ------------------------------------------
#
# ops は次を持つオブジェクト（本番は MAPI・7z・NAS、テストは偽物）:
#   free_bytes() / file_size(path) / open_chunk(path, first) -> writer(.copy(items), .close())
#     first は各側の最初の束（_001）。空フォルダーを含む全階層をそこに作る
#   rows(path, need) -> 束の中の行 / pack(pst) -> 7z（7z t 合格後に pst を消す）
#   reread(items) -> 計画の行のうち今も元PSTにあるメールの、今の行（ハッシュ付き。§22）
#   local_sha(path) / unlink(path) -> ロックの解放を待ってハッシュ計算・削除
#   remote_exists(name) / remote_sha(name) / remote_delete(name)（正式名と .partial）/ upload(local, name, sha)
# limits は bytes: max / min / reserve、比率: factor / plan_factor、1回のコピー: batch（bytes）/ batch_items


def run_bucket(
    bucket: str,
    items: list[dict],
    records: list[dict],
    ops,
    save: Callable[[], None],
    *,
    work: Path,
    prefix: str,
    need: set[tuple],
    twins: set[tuple],
    limits: dict,
    on_uploaded: Callable[[dict], None] | None = None,
) -> None:
    """1つの側（new / old）を、束ごとに 作成→照合→（旧側は7z）→転送 まで進める。

    束は1つずつ仕上げる（UPLOADED になるまで次を作らない）ので、未完了の束は各側に高々1つ。
    中断後は、その束を §16.8 の判定順で再開する。
    on_uploaded は束を UPLOADED として保存した後に呼ぶ（元PSTの変更検知。例外を投げれば以降を止める）。
    """
    side = _Side(bucket, items, records, ops, save, work, prefix, need, twins, limits, on_uploaded)
    for r in side.mine():
        if r["status"] == UPLOADED:
            side.remove_local(r)  # 前回、ローカルを消す前に落ちた分
    while True:
        pending = [r for r in side.mine() if r["status"] != UPLOADED]
        if len(pending) > 1:
            raise StepError("STATE_CORRUPT", f"{bucket} に未完了の束が複数ある", final=True)
        if pending:
            side.resume(pending[0])
            continue
        start = uploaded_until(records, bucket)
        if start >= len(items):
            return
        side.build(start)


class _Side:
    def __init__(self, bucket, items, records, ops, save, work, prefix, need, twins, limits, on_uploaded):
        self.bucket, self.items, self.records, self.ops, self.save = bucket, items, records, ops, save
        self.work, self.prefix, self.need, self.twins, self.limits = work, prefix, need, twins, limits
        self.on_uploaded = on_uploaded

    def mine(self) -> list[dict]:
        return [r for r in self.records if r["bucket"] == self.bucket]

    def pst(self, seq: int) -> Path:
        return self.work / chunk_name(self.prefix, seq, ".pst")

    def upload_name(self, seq: int) -> str:
        return chunk_name(self.prefix, seq, ".7z" if self.bucket == "old" else ".pst")

    def remove_local(self, r: dict) -> None:
        for p in (self.pst(r["seq"]), self.work / r["name"]):
            self.ops.unlink(p)  # 消せなければ束の記録を維持。未検証ファイルを再利用しない

    def check(self, r_range: list[int], pst: Path) -> tuple[list[str], dict]:
        """束PSTの中身を計画の範囲と照合する。戻り値: (不一致の説明, 束の記録に足す情報)。"""
        a, b = r_range
        items, info = self.items[a:b], {}
        rows = self.ops.rows(pst, self.need)
        bad = mismatches(items, rows, self.need, self.twins)
        if bad and (todo := self._to_reread(items, rows)):
            current, problem = self._reread(todo)
            if problem:
                bad = [problem, *bad]
            else:
                items = [current.get(i["e"], i) for i in items]
                bad = mismatches(items, rows, self.need, self.twins)
                if bad:
                    bad = [f"元のメール {len(todo)} 通を読み直しても一致しない", *bad]
                else:
                    info["rehashed"] = len(todo)
                    log.warning(
                        "計画のハッシュが古いため、元のメール %d 通を読み直して照合しました: %s", len(todo), pst
                    )
        return bad, info | {"size_delta": size_deltas(items, rows, self.need)}

    def _to_reread(self, items: list[dict], rows: list[dict]) -> list[dict]:
        """計画のハッシュを読み直す行。組のうち合わない行だけでなく、その組の全部（§22）。"""
        groups = _groups_to_reread(items, rows, self.need)
        return [i for i in items if (i["k"], i["p"]) in groups]

    def _reread(self, todo: list[dict]) -> tuple[dict[str, dict], str | None]:
        """計画の EntryID のメールを今の元PSTから読み直す。戻り値: (EntryID→今の行, 読み直した値を使えない理由)。

        EntryID ごとに読むので、「A・B のつもりが A・A」の取り違えは読み直した後も一致しない。
        フォルダー・SearchKey・指紋のどれかが計画と違えば、計画したメールだと言えないので使わない。
        """
        try:
            current = {r["e"]: r for r in self.ops.reread(todo)}
        except Exception as ex:  # 読み直せなくても、元の不一致のまま止める
            log.warning("元のメールを読み直せません: %r", ex)
            return {}, f"元のメールを読み直せない: {ex!r}"
        same = ("f", "k", "p")
        changed = [i for i in todo if i["e"] not in current or any(current[i["e"]][c] != i[c] for c in same)]
        return current, f"元のメール {len(changed)} 通が計画と違う・見つからない" if changed else None

    # §16.8 の判定順
    def resume(self, r: dict) -> None:
        ops, name = self.ops, r["name"]
        if r.get("sha256") and ops.remote_sha(name) == r["sha256"]:  # 2
            self.done(r)
            return
        if ops.remote_exists(name):  # 3
            ops.remote_delete(name)
        local = self.work / name
        if r["status"] == BUILT and local.exists() and ops.local_sha(local) == r["sha256"]:  # 4
            self.upload(r)
            return
        pst = self.pst(r["seq"])
        if r["status"] == VERIFIED and pst.exists() and not self.check(r["range"], pst)[0]:  # 5
            self.finish(r)
            return
        self.discard(r)  # 6：捨てて作り直す（次のループで同じ位置から）

    def discard(self, r: dict) -> None:
        self.ops.remote_delete(r["name"])
        self.remove_local(r)
        self.records.remove(r)
        self.save()

    def build(self, start: int) -> None:
        ops, lim = self.ops, self.limits
        target = chunk_target(
            ops.free_bytes(),
            max_bytes=lim["max"],
            min_bytes=lim["min"],
            reserve_bytes=lim["reserve"],
            factor=lim["factor"],
        )
        if target is None:
            raise StepError("DISK_SPACE", f"空き {ops.free_bytes() / GB:.1f}GB では束を作れない", transient=True)
        seq = max((r["seq"] for r in self.mine()), default=0) + 1
        pst = self.pst(seq)
        for stale in (pst, pst.with_suffix(".7z")):  # 記録の無い作りかけ（前回この束の途中で落ちた）
            ops.unlink(stale)
        end = self.copy_until_full(pst, start, target, first=seq == 1)
        # 閉じると実ファイルサイズが増えうるので、閉じた後の最終サイズで空きを確かめ直す
        pst_size = ops.file_size(pst)
        if ops.free_bytes() < lim["reserve"]:
            ops.unlink(pst)
            raise StepError(
                "DISK_SPACE",
                f"{pst.name} を閉じた後の空き {ops.free_bytes() / GB:.1f}GB が予備を下回ったため捨てた",
                transient=True,
            )
        bad, info = self.check([start, end], pst)
        if bad:
            error = StepError(
                "CHUNK_MISMATCH",
                f"{pst.name}: " + " / ".join(bad[:5]),
                final=True,
                details={"path": str(pst), "operation": "chunk_verify", "mismatches": bad[:30]},
            )
            log.error("%s", error)  # 後始末より先に元の原因を残す
            try:
                transfer.unlink(pst)  # 待たない。失敗しても元の照合不一致を維持する
            except OSError as ex:
                error.details["cleanup_pending"] = True
                error.details["cleanup_error"] = {
                    "message": str(ex)[:500],
                    "errno": ex.errno,
                    "winerror": getattr(ex, "winerror", None),
                }
                log.warning("照合不一致の束を削除できません（次回作成前に削除を再試行）: %s: %s", pst, ex)
            raise error
        r = {
            "bucket": self.bucket,
            "seq": seq,
            "name": self.upload_name(seq),
            "range": [start, end],
            "status": VERIFIED,
            "pst_size": pst_size,
            **info,
        }
        self.records.append(r)
        self.save()
        self.finish(r)

    def copy_until_full(self, pst: Path, start: int, target: int, *, first: bool) -> int:
        """束の実ファイルサイズと空き容量を見ながらコピーし、閉じる位置（終端）を返す。最低1回はコピーする。"""
        ops, lim, items = self.ops, self.limits, self.items
        end = start
        writer = ops.open_chunk(pst, first)
        try:
            while end < len(items):
                stop = next_batch(items, end, lim["batch"], lim["batch_items"])
                est = int(sum(i["s"] for i in items[end:stop]) * lim["plan_factor"])
                if end > start and ops.file_size(pst) + est > target:
                    break
                if ops.free_bytes() - est < lim["reserve"]:
                    if end == start:
                        raise StepError("DISK_SPACE", f"空き {ops.free_bytes() / GB:.1f}GB", transient=True)
                    break
                writer.copy(items[end:stop])
                end = stop
                if ops.file_size(pst) >= target:
                    break
        finally:
            writer.close()
        return end

    def finish(self, r: dict) -> None:
        """照合済み（VERIFIED）の束を、転送するファイルにして（旧側は7z）SHA-256 を記録し、転送する。"""
        ops, pst, old = self.ops, self.pst(r["seq"]), self.bucket == "old"
        # 旧側：7z（束PSTと同程度。圧縮できないデータでもわずかに大きい程度）を作る空きがなければ、束を捨てて空ける
        if old and ops.free_bytes() - int(ops.file_size(pst) * SEVENZIP_ROOM) < self.limits["reserve"]:
            self.discard(r)
            raise StepError(
                "DISK_SPACE",
                f"{pst.name} を 7z にする空きが無いため捨てた（次回小さい束で作り直す）",
                transient=True,
            )
        local = ops.pack(pst) if old else pst
        r.update(status=BUILT, sha256=ops.local_sha(local), size=local.stat().st_size)
        self.save()
        self.upload(r)

    def upload(self, r: dict) -> None:
        self.ops.upload(self.work / r["name"], r["name"], r["sha256"])
        self.done(r)

    def done(self, r: dict) -> None:
        r["status"] = UPLOADED
        self.save()
        self.remove_local(r)
        if self.on_uploaded:
            self.on_uploaded(r)


# ---- 元PSTの変更検知（§16.7） ------------------------------------------------------------


def source_changes(plan: list[dict], scanned_eids: set[str], current: list[dict]) -> tuple[list[str], dict[str, int]]:
    """計画（旧・新の全メール）と、いま元PSTを調べ直した全行を比べる。

    戻り値: (FAILED にする変化, 調査後に増えたメールのフォルダー別件数)
    計画したメールが計画したフォルダーに無い（削除・移動）、SearchKey が変わった → FAILED。
    既読・フラグ・分類の変更は SearchKey にも指紋にも入らないので、ここには出ない（許容）。
    調査時点に無かったメールは移行対象外。件数だけ返す（SOURCE_CHANGED 警告・再回収の候補）。
    """
    now = {r["e"]: r for r in current}
    failures = []
    for i in plan:
        r = now.get(i["e"])
        if r is None:
            failures.append(f"消えた {i['f']} e={i['e'][:16]}")
        elif r["f"] != i["f"]:
            failures.append(f"移された {i['f']} → {r['f']} e={i['e'][:16]}")
        elif r["k"] != i["k"]:
            failures.append(f"SearchKey が変わった {i['f']} e={i['e'][:16]}")
    added = Counter(r["f"] for r in current if r["e"] not in scanned_eids)
    return failures, dict(added)
