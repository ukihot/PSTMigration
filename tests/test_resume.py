"""束の状態遷移・中断・再開（設計書 §16.8、§16.9）。

MAPI は偽物（束PSTを JSON で表す。作り直すたびに乱数が入り、SHA-256 が変わる＝本物の PST と同じ性質）。
元PSTは計画とは別に持ち、計画した後に本文・件名が変わる。コピーは本物の CopyMessages と同じく、計画の行ではなく
元PSTの EntryID から読む。計画のハッシュは古かったり、計算に失敗して無かったりする（§22。本番で起きたこと）。
正しさは、計画した各メールに、束の中のメールを1通ずつ対応させられるかで判定する。対応してよいのは、
そのメール自身の「計画時の中身」か「コピーを頼んだ時点の中身」だけ（World.truth）。実装の照合関数は使わない。
NAS はローカルフォルダーで、転送は本物の transfer.upload を使う。
「中断」は BaseException を投げて表す（except Exception では捕まらない）。finally は走るので、
finally が走らない本当のプロセス強制終了は、隔離PSTの統合試験で別に確かめる。
"""

import json
import os
import shutil
import tempfile
from collections import Counter
from pathlib import Path

import pytest
from hypothesis import HealthCheck, settings
from hypothesis import strategies as st
from hypothesis.stateful import RuleBasedStateMachine, initialize, invariant, precondition, rule

from pstmigration import chunks, transfer
from pstmigration.state import StepError, read_json, write_json

LIMITS = {"max": 600, "min": 50, "reserve": 1000, "factor": 2.5, "batch": 120, "batch_items": 3, "plan_factor": 1.15}
PREFIX = {"new": "new_mail_from_20160221_PC", "old": "old_mail_before_20160221_PC"}
BIG_DISK = 10**9


class Crash(BaseException):
    """プロセスが落ちた。"""


def decode(path: Path) -> list[tuple]:
    """オラクル用：偽PST・偽7zに入っているメールの中身（実装の照合関数は使わない）。"""
    b = path.read_bytes()
    if b.startswith(b"7z:"):
        b = b[3:]
    return [(r["f"], r["k"], r["p"], r["c"]) for r in json.loads(b)["rows"]]


def content(m: dict) -> tuple:
    return m["f"], m["k"], m["p"], m["c"]


def matched(rows: list[tuple], asked: list[tuple[str, set]]) -> int:
    """束の中のメールを、計画したメールに1通ずつ対応させられる最大の数（二部マッチング）。

    単純な多重集合の比較では、正しい中身が2通り（計画時・コピー時）あるメールを判定できない。
    """
    owner: dict[int, int] = {}

    def assign(i: int, seen: set[int]) -> bool:
        for j, (_, valid) in enumerate(asked):
            if rows[i] in valid and j not in seen:
                seen.add(j)
                if j not in owner or assign(owner[j], seen):
                    owner[j] = i
                    return True
        return False

    return sum(assign(i, set()) for i in range(len(rows)))


class World:
    """偽の元PST・MAPI・7z・NAS と state.json。ops として chunks.run_bucket に渡す。

    unplanned は計画外のメール（日付不明など）。コピーの取り違えの相手にはなりうる。
    """

    def __init__(self, root: Path, plan: dict[str, list[dict]], unplanned: list[dict] = ()):
        self.work, self.nas, self.state = root / "work", root / "nas", root / "state.json"
        self.work.mkdir()
        self.nas.mkdir()
        self.source = {m["e"]: dict(m) for m in (*plan["new"], *plan["old"], *unplanned)}
        self.planned = {e: content(m) for e, m in self.source.items()}  # 計画時の中身
        self.truth: dict[str, list[tuple]] = {}  # 束の名前（拡張子なし）→ コピーを頼んだ (EntryID, 正しい中身の集合)
        rows = list(self.source.values())
        self.need, self.twins = chunks.hash_needed(rows), chunks.subject_twins(rows)
        self.plan = {b: [{k: v for k, v in m.items() if k != "c"} for m in items] for b, items in plan.items()}
        for it in (*self.plan["new"], *self.plan["old"]):
            it["h"] = self.source[it["e"]]["c"] if (it["k"], it["p"]) in self.need else None
        self.reread_error = None
        self.countdown = None  # 設定してから n 回目の操作で落ちる
        self.crash_on = None  # (操作名, n)：設定してからその操作の n 回目で落ちる
        self.capacity = BIG_DISK  # 空き容量 = 容量 − 作業フォルダーの使用量
        self.close_growth = 0  # 束PSTを閉じたときに増えるバイト数
        self.glitch = None  # 次のコピーで起こす間違い（GLITCHES）
        self.glitched = False  # 間違いを実際に起こしたか
        self.rename_next = False  # 次のコピーで、最後のメールの件名の表現が変わる（正しいコピー。§19）
        self.ambiguous_subject = False  # 区別できない組のメールの件名が変わったか（不一致で止まってよい）
        self.calls = Counter()
        self.opened = []  # (束PST名, 最初の束か)
        self.on_uploaded = None  # 束を送り終えるたびに呼ぶ

    def tick(self, what: str) -> None:
        self.calls[what] += 1
        if self.countdown is not None:
            self.countdown -= 1
            if self.countdown <= 0:
                self.countdown = None
                raise Crash(what)
        if self.crash_on and self.crash_on[0] == what:
            name, n = self.crash_on
            self.crash_on = (name, n - 1) if n > 1 else None
            if n <= 1:
                raise Crash(what)

    # ---- ops ----
    def free_bytes(self) -> int:
        return self.capacity - sum(p.stat().st_size for p in self.work.iterdir())

    def file_size(self, path: Path) -> int:
        return path.stat().st_size if path.exists() else 0

    def local_sha(self, path: Path) -> str:
        return transfer.sha256_file(path)

    def unlink(self, path: Path) -> None:
        transfer.unlink(path)

    def open_chunk(self, path: Path, first: bool):
        self.opened.append((path.name, first))
        return Writer(self, path)

    def rows(self, path: Path, need: set) -> list[dict]:
        self.tick("rows")
        data = json.loads(path.read_bytes())
        return [{**r, "h": r["c"] if (r["k"], r["p"]) in need else None} for r in data["rows"]]

    def reread(self, items: list[dict]) -> list[dict]:
        self.tick("reread")
        if self.reread_error:
            raise self.reread_error
        return [{**self.source[i["e"]], "h": self.source[i["e"]]["c"]} for i in items if i["e"] in self.source]

    def rename(self, m: dict, subject: str) -> dict:
        """件名だけが違うメール。区別できない組なら、照合が不一致になることを許す。"""
        rest = "|".join(m["p"].rsplit("|", 4)[1:])
        new = {**m, "p": f"{subject}|{rest}"}
        if new["p"] != m["p"] and ((m["k"], m["p"]) in self.need or (m["k"], rest) in self.twins):
            self.ambiguous_subject = True
        return new

    def pack(self, pst: Path) -> Path:
        self.tick("pack")
        arc = pst.with_suffix(".7z")
        arc.write_bytes(b"7z:" + pst.read_bytes())
        self.tick("pack-written")
        pst.unlink()
        return arc

    def remote_exists(self, name: str) -> bool:
        return (self.nas / name).exists()

    def remote_sha(self, name: str) -> str | None:
        p = self.nas / name
        return transfer.sha256_file(p) if p.exists() else None

    def remote_delete(self, name: str) -> None:
        self.tick("remote_delete")
        for p in (self.nas / name, self.nas / (name + ".partial")):
            p.unlink(missing_ok=True)

    def upload(self, local: Path, name: str, sha: str) -> None:
        self.tick("upload")
        part = self.nas / (name + ".partial")
        if not part.exists():  # 途中まで書いたところで落ちうる
            data = local.read_bytes()
            part.write_bytes(data[: len(data) // 2])
        self.tick("upload-partial")
        transfer.upload(local, self.nas / name, sha, 0)
        self.tick("upload-renamed")  # 正式名にした直後（state 保存前）

    def save(self, records: list[dict]) -> None:
        self.tick("save")
        write_json(self.state, {"chunks": records})
        self.tick("saved")

    def load(self) -> list[dict]:
        return read_json(self.state, {"chunks": []})["chunks"]

    def run(self) -> list[dict]:
        """プロセス1回分。state.json から作り直す（メモリ上の状態は持ち越さない）。"""
        records = self.load()
        for b in ("new", "old"):
            chunks.run_bucket(
                b,
                self.plan[b],
                records,
                self,
                lambda r=records: self.save(r),
                work=self.work,
                prefix=PREFIX[b],
                need=self.need,
                twins=self.twins,
                limits=LIMITS,
                on_uploaded=self.on_uploaded,
            )
        return records

    # ---- オラクル（実装の判定を使わない） ----
    def nas_files(self) -> list[Path]:
        return [p for b in PREFIX.values() for p in self.nas.glob(b + "_*") if not p.name.endswith(".partial")]

    def assert_uploaded_is_faithful(self, r: dict) -> None:
        """転送済みの束：計画の範囲の EntryID を1回ずつコピーし、中身が1通ずつ元のメールに対応する。"""
        asked, got = self.truth[Path(r["name"]).stem], decode(self.nas / r["name"])
        assert [e for e, _ in asked] == [i["e"] for i in self.plan[r["bucket"]][slice(*r["range"])]]
        assert len(got) == len(asked) == matched(got, asked), f"{r['name']} の中身が元と違う: {got} / {asked}"
        assert transfer.sha256_file(self.nas / r["name"]) == r["sha256"]

    def assert_completed_correctly(self, records: list[dict]) -> None:
        assert sorted(p.name for p in self.nas_files()) == sorted(r["name"] for r in records)
        for r in records:
            self.assert_uploaded_is_faithful(r)
        for b, items in self.plan.items():  # 全部の束を合わせて、計画のメールを漏れなく1回ずつ
            copied = [e for r in records if r["bucket"] == b for e, _ in self.truth[Path(r["name"]).stem]]
            assert sorted(copied) == sorted(i["e"] for i in items)
        assert not list(self.work.glob("*_mail_*")), "完了後にローカルの束が残っている"


# CopyMessages の間違い：A・B のつもりが A・A／欠落／重複／別フォルダー／ストアの別のメール（計画外も）
GLITCHES = ["swap", "drop", "dup", "folder", "foreign"]


class Writer:
    def __init__(self, world: World, path: Path):
        self.w, self.path = world, path
        world.tick("open")
        assert not path.exists(), "作りかけの束に書き足そうとした"  # 本物（TempProfile create）も拒否する
        path.write_text(json.dumps({"nonce": os.urandom(8).hex(), "rows": []}))
        world.truth[path.stem] = []

    def copy(self, batch: list[dict]) -> None:
        w = self.w
        w.tick("copy")
        rows = [dict(w.source[i["e"]]) for i in batch]  # 計画の行ではなく、元PSTの今の中身
        valid = [{w.planned[m["e"]], content(m)} for m in rows]
        if w.rename_next:
            rows[-1] = w.rename(rows[-1], "表現が変わった件名")
            valid[-1].add(content(rows[-1]))
            w.rename_next = False
        w.truth[self.path.stem] += [(m["e"], v) for m, v in zip(rows, valid, strict=True)]
        before = Counter(map(content, rows))
        if w.glitch:
            last, f = rows[-1], rows[-1]["f"]
            if w.glitch == "swap":
                rows[-1] = {**rows[0], "f": f}
            elif w.glitch == "drop":
                rows.pop()
            elif w.glitch == "dup":
                rows.append(last)
            elif w.glitch == "folder":
                rows[-1] = {**last, "f": f + "2"}
            else:
                rows[-1] = {**next(reversed(w.source.values())), "f": f}
            w.glitch = None
        w.glitched |= Counter(map(content, rows)) != before  # 中身まで同じなら、間違いではない
        rows = [{k: m[k] for k in ("f", "k", "p", "c", "s")} for m in rows]  # 束の中では EntryID が変わる
        data = json.loads(self.path.read_text())
        half = len(rows) // 2
        data["rows"] += rows[:half]
        self.path.write_text(json.dumps(data))
        w.tick("copy-half")  # 一部だけコピーしたところで落ちうる
        data["rows"] += rows[half:]
        self.path.write_text(json.dumps(data))

    def close(self) -> None:
        if self.w.close_growth:  # 閉じたときに実ファイルサイズが増える
            data = json.loads(self.path.read_text())
            data["pad"] = data.get("pad", "") + "x" * self.w.close_growth
            self.path.write_text(json.dumps(data))


def fp(subject: str, day: int = 1) -> str:
    """本番と同じ5項目の指紋（件名・配信日時・送信日時・クラス・添付）。"""
    t = f"2020-01-{day:02d}T00:00:00+00:00"
    return f"{subject}|{t}|{t}|IPM.Note|0"


def mail(e: str, f: str, k: str, p: str, c: str, s: int = 40) -> dict:
    return {"e": e, "f": f, "k": k, "p": p, "c": c, "s": s}


def make_plan(n_new: int, n_old: int) -> dict[str, list[dict]]:
    def items(b, n):
        return [mail(f"{b}{i}", "受信", f"K{b}{i}", fp("P"), f"c{i}") for i in range(n)]

    return {"new": items("new", n_new), "old": items("old", n_old)}


@pytest.fixture
def world(tmp_path):
    return World(tmp_path, make_plan(7, 7))


# ---- §16.8 の判定表を1行ずつ（決まった位置で中断してから再開） ----------------------


def resume(world: World) -> list[dict]:
    world.calls.clear()
    records = world.run()
    assert chunks.completion_problems(records, {b: len(v) for b, v in world.plan.items()}) == []
    world.assert_completed_correctly(records)
    return records


def interrupt(world: World, op: str, n: int = 1) -> None:
    world.crash_on = (op, n)
    with pytest.raises(Crash):
        world.run()


def test_happy_path_makes_multiple_chunks_per_side(world):
    records = resume(world)
    assert sum(r["bucket"] == "new" for r in records) >= 2  # 束が複数に分かれている
    assert all(r["name"].endswith(".7z") for r in records if r["bucket"] == "old")


def test_only_first_chunk_of_each_side_is_opened_as_first(world):
    """空フォルダーを含む全階層は各側の最初の束（_001）に作る（§16.5）。作り直しても _001 は first。"""
    interrupt(world, "copy-half")  # new_001 の途中で落ちる → 作り直し
    resume(world)
    assert world.opened and all(first == name.endswith("_001.pst") for name, first in world.opened)
    assert {n for n, f in world.opened if f} == {chunks.chunk_name(PREFIX[b], 1, ".pst") for b in ("new", "old")}


def test_row1_uploaded_chunks_are_not_redone(world):
    resume(world)
    resume(world)
    assert world.calls["copy"] == 0 and world.calls["upload"] == 0


def test_row2_built_and_correct_file_on_nas_is_promoted_even_if_local_is_lost(world):
    interrupt(world, "upload-renamed")  # NAS に正式名で置いた直後、UPLOADED を記録する前に落ちた
    (rec,) = [r for r in world.load() if r["status"] == "BUILT"]
    (world.work / rec["name"]).unlink()  # ローカルの束も消えた
    resume(world)
    assert world.calls["upload"] == len(world.load()) - 1  # その束は送り直していない
    assert world.calls["open"] == len(world.load()) - 1  # 作り直してもいない


def test_row3_unconfirmed_file_on_nas_is_replaced(world):
    interrupt(world, "upload-renamed")
    (rec,) = [r for r in world.load() if r["status"] == "BUILT"]
    (world.nas / rec["name"]).write_bytes(b"not ours")  # 記録と違う同名ファイル
    resume(world)


def test_row4_built_with_local_file_is_uploaded_without_rebuilding(world):
    interrupt(world, "upload-partial")  # .partial を半分書いたところで落ちた
    resume(world)
    assert world.calls["open"] == len(world.load()) - 1


def uploaded(records):
    return [r for r in records if r["status"] == "UPLOADED"]


def test_row5_verified_old_chunk_is_reverified_then_packed(world):
    interrupt(world, "pack")  # 旧側：照合（VERIFIED）の後、7z の前に落ちた
    before = world.load()
    (rec,) = [r for r in before if r["status"] == "VERIFIED"]
    assert rec["bucket"] == "old"
    after = resume(world)
    assert world.calls["rows"] >= 1  # 前回の VERIFIED を信用せず再照合した
    # 作ったのは、中断時に UPLOADED でも VERIFIED でもなかった束だけ（VERIFIED の束は作り直していない）
    assert world.calls["open"] == len(after) - len(uploaded(before)) - 1
    assert any(r["seq"] == rec["seq"] and r["range"] == rec["range"] for r in after)


def test_row5_to_6_verified_chunk_that_fails_reverification_is_rebuilt(world):
    interrupt(world, "pack")
    before = world.load()
    (rec,) = [r for r in before if r["status"] == "VERIFIED"]
    pst = world.work / chunks.chunk_name(PREFIX["old"], rec["seq"], ".pst")
    data = json.loads(pst.read_text())
    data["rows"].pop()  # 照合後に壊れた
    pst.write_text(json.dumps(data))
    after = resume(world)
    # VERIFIED だった束も作り直した（中断時に UPLOADED でなかった束は全部作った）
    assert world.calls["open"] == len(after) - len(uploaded(before))


def test_row6_built_chunk_lost_locally_with_partial_on_nas_is_rebuilt_cleanly(world):
    """NAS に前の束の .partial が残ったまま作り直すと、次の転送が HASH_MISMATCH で回数を消費する。"""
    interrupt(world, "upload-partial")  # BUILT、NAS には .partial が半分
    (rec,) = [r for r in world.load() if r["status"] == "BUILT"]
    (world.work / rec["name"]).unlink()  # ローカルの束が消えた → 作り直し
    resume(world)  # HASH_MISMATCH などのエラーなしで完了すること


def test_row6_verified_chunk_without_local_file_is_rebuilt(world):
    interrupt(world, "pack")
    for p in world.work.iterdir():
        p.unlink()
    resume(world)


def test_partial_copy_crash_leaves_no_duplicates(world):
    interrupt(world, "copy-half", 2)  # 束の途中、一部だけコピーしたところで落ちた
    resume(world)


@pytest.mark.parametrize("glitch", GLITCHES)
def test_wrong_copy_is_failed_not_completed(world, glitch):
    world.glitch = glitch
    with pytest.raises(StepError) as e:
        world.run()
    assert world.glitched
    assert e.value.code == "CHUNK_MISMATCH" and e.value.final
    assert not list(world.nas.glob("*_mail_*"))  # 取り違えた束は NAS に送らない


# ---- §22：計画のハッシュが元PSTの今の中身と違う（TYCO264・265・204 など5台で FAILED を繰り返した） ----------


def same_key_world(root: Path) -> World:
    """SearchKey＋指紋が同じで中身が違う2通（ハッシュで区別する組）と、ほかのメール1通。"""
    new = [mail(f"n{i}", "受信", "X", fp("同じ"), c) for i, c in enumerate(("c1", "c2"))]
    return World(root, {"new": [*new, mail("n2", "受信", "Y", fp("別"), "c3")], "old": []})


@pytest.mark.parametrize("stale", ["古いハッシュ", None])  # None：計画のときに本文を読み取れなかった
def test_stale_plan_hash_is_resolved_by_rereading_the_source(tmp_path, stale):
    w = same_key_world(tmp_path)
    w.plan["new"][0]["h"] = stale
    (r,) = resume(w)
    assert r["rehashed"] == 2  # 合わない1通だけでなく、区別が必要な組を全部読み直した
    assert w.calls["reread"] == 1


def test_source_is_not_reread_when_the_plan_already_matches(tmp_path):
    w = same_key_world(tmp_path)
    (r,) = resume(w)
    assert "rehashed" not in r and w.calls["reread"] == 0


def failed_mismatch(w: World) -> str:
    with pytest.raises(StepError) as e:
        w.run()
    assert (e.value.code, e.value.final) == ("CHUNK_MISMATCH", True)
    assert not w.nas_files()
    return e.value.details["mismatches"][0]


@pytest.mark.parametrize("glitch", ["swap", "drop", "dup", "folder"])
def test_rereading_never_hides_a_wrong_copy(tmp_path, glitch):
    """計画のハッシュが古くても、取り違え・欠落・重複は読み直した後も不一致のまま。"""
    w = same_key_world(tmp_path)
    w.plan["new"] = w.plan["new"][:2]
    for i in w.plan["new"]:
        i["h"] = "古いハッシュ"
    w.glitch = glitch
    assert "読み直しても一致しない" in failed_mismatch(w)


@pytest.mark.parametrize("change", [{"f": "削除済み"}, {"k": "Z"}, {"p": fp("同じ", day=9)}, None])
def test_reread_mail_that_is_no_longer_the_planned_one_is_not_accepted(tmp_path, change):
    """EntryID が同じでも、フォルダー・SearchKey・指紋が計画と違うか、もう無ければ、計画したメールとみなさない。"""
    w = same_key_world(tmp_path)
    w.plan["new"][0]["h"] = "古いハッシュ"
    real = w.reread

    def reread(items):
        rows = real(items)
        return rows[1:] if change is None else [{**rows[0], **change}, *rows[1:]]

    w.reread = reread
    assert "1 通が計画と違う・見つからない" in failed_mismatch(w)


def test_reread_failure_keeps_the_original_mismatch(tmp_path):
    w = same_key_world(tmp_path)
    w.plan["new"][0]["h"] = "古いハッシュ"
    w.reread_error = RuntimeError("MAPI session lost")
    assert "読み直せない" in failed_mismatch(w)


def test_body_changed_again_during_verification_is_not_accepted(tmp_path):
    """コピーの後・読み直しの前に本文がまた変わった。束は元の今の中身ではないので合格にしない。"""
    w = same_key_world(tmp_path)
    w.plan["new"][0]["h"] = "古いハッシュ"
    real = w.reread

    def reread(items):
        w.source["n0"]["c"] = "コピー後に変わった本文"
        return real(items)

    w.reread = reread
    assert "読み直しても一致しない" in failed_mismatch(w)


def test_copying_one_of_two_mails_that_differ_only_in_subject_is_detected(tmp_path):
    """複製して件名を編集したメール（SearchKey・日時は同じ）。B の代わりに A が入った束を合格にしない。"""
    new = [mail("a", "受信", "X", fp("A"), "c"), mail("b", "受信", "X", fp("B"), "c")]
    w = World(tmp_path, {"new": new, "old": []})
    w.glitch = "swap"
    failed_mismatch(w)


def test_subject_twin_outside_the_chunk_is_detected(tmp_path):
    """取り違えの相手は、束の外・計画外（日付不明など）のメールのこともある。"""
    w = World(
        tmp_path,
        {"new": [mail("a", "受信", "X", fp("A"), "c")], "old": []},
        unplanned=[mail("b", "削除済み", "X", fp("B"), "c")],
    )
    w.glitch = "foreign"
    failed_mismatch(w)


def test_subject_edited_to_match_its_twin_after_planning_does_not_hide_a_wrong_copy(tmp_path):
    """計画の後に相手の件名が B と同じになり、B の代わりに相手がコピーされた。指紋は同じでも中身が違う（§22.3）。"""
    w = World(
        tmp_path,
        {"new": [mail("b", "受信", "X", fp("B"), "本文B")], "old": []},
        unplanned=[mail("x", "削除済み", "X", fp("A"), "本文X")],
    )
    w.source["x"] = w.rename(w.source["x"], "B")
    w.glitch = "foreign"
    failed_mismatch(w)


def test_oracle_matches_each_mail_to_its_own_valid_contents():
    """テストの正解そのものの確認：取り違えは通さず、正しいコピーを間違いとしない。"""
    a, b, c = ("f", "k", "A", "1"), ("f", "k", "B", "2"), ("f", "k", "C", "3")
    assert matched([a, b], [("1", {a}), ("2", {b})]) == 2
    assert matched([a, a], [("1", {a}), ("2", {b})]) == 1  # A・B のつもりが A・A
    assert matched([a, a], [("1", {a}), ("2", {a, c})]) == 2  # 中身が同じ2通。片方だけ件名の表現が変わりうる
    assert matched([a, b], [("1", {a, b}), ("2", {a})]) == 2  # 先に決めた組を付け替える
    assert matched([a, b, b], [("1", {a}), ("2", {b})]) == 2  # 余計な1通


def test_changed_subject_of_a_unique_mail_is_accepted(world):
    world.rename_next = True
    resume(world)
    assert not world.ambiguous_subject


def test_disk_shortage_is_transient_and_resumable(world):
    world.capacity = LIMITS["reserve"] + 10
    with pytest.raises(StepError) as e:
        world.run()
    assert e.value.code == "DISK_SPACE" and e.value.transient
    world.capacity = BIG_DISK
    resume(world)


def test_final_pst_size_after_close_is_recorded(world):
    world.close_growth = 50
    records = resume(world)
    for r in records:  # 閉じた後（増えた後）の実サイズ。新側はそのまま送り、旧側は偽7z（3バイトの見出し付き）
        assert r["pst_size"] >= 50
        assert r["size"] == r["pst_size"] + (3 if r["bucket"] == "old" else 0)


@pytest.mark.parametrize("bucket", ["new", "old"])
def test_chunk_that_leaves_disk_below_reserve_after_close_is_discarded(tmp_path, bucket):
    # 束の目標 600B が取れる空き（1000 + 2.5×600）。閉じたときに 1000B 増えて、空きが予備（1000B）を割る
    w = World(tmp_path, make_plan(7, 0) if bucket == "new" else make_plan(0, 7))
    w.capacity, w.close_growth = LIMITS["reserve"] + int(LIMITS["factor"] * LIMITS["max"]), 1000
    with pytest.raises(StepError) as e:
        w.run()
    assert e.value.code == "DISK_SPACE" and e.value.transient
    assert not list(w.work.iterdir()), "空きを割った束はローカルから消して、領域を空ける"
    assert not [r for r in w.load() if r["status"] != "UPLOADED"]
    w.capacity, w.close_growth = BIG_DISK, 0
    resume(w)


def test_old_chunk_without_room_for_7z_is_discarded_before_packing(tmp_path):
    # 閉じた後の空きは予備を割らないが、7z（束PST 1個分）を作る空きは無い
    w = World(tmp_path, make_plan(0, 7))
    w.capacity, w.close_growth = LIMITS["reserve"] + int(LIMITS["factor"] * LIMITS["max"]), 300
    with pytest.raises(StepError) as e:
        w.run()
    assert e.value.code == "DISK_SPACE"
    assert w.calls["pack"] == 0, "7z を作り始めない"
    assert not list(w.work.iterdir())
    w.capacity, w.close_growth = BIG_DISK, 0
    resume(w)


def test_single_mail_larger_than_target_gets_its_own_chunk(tmp_path):
    plan = make_plan(3, 0)
    plan["new"][1]["s"] = 10_000  # 1通で束の目標を超える
    plan["new"][1]["c"] = "x" * 2000  # 中身は元PSTに入る（World が source に写す）
    w = World(tmp_path, plan)
    records = resume(w)
    assert [r["range"] for r in records] == [[0, 1], [1, 2], [2, 3]]


# ---- Hypothesis：中断・消失・破損・容量不足・取り違えを任意の順で ----------------------

CRASH_POINTS = [
    "open",
    "copy",
    "copy-half",
    "rows",
    "reread",
    "pack",
    "pack-written",
    "remote_delete",
    "upload",
    "upload-partial",
    "upload-renamed",
    "save",
    "saved",
]

SUBJECTS = ["A", "B", "A|B"]  # 区切り文字と同じ | を含む件名もある

# 衝突しやすいよう値の種類を少なくする：同じ SearchKey で、件名だけ・中身だけが違うメールを作る
_mails = st.lists(
    st.tuples(
        st.sampled_from(["受信", "送信"]),
        st.sampled_from(["X", "Y", "Z"]),
        st.builds(fp, st.sampled_from(SUBJECTS), st.integers(1, 2)),
        st.sampled_from(["c1", "c2", "c3"]),
        st.integers(20, 80),
    ),
    max_size=16,
)


class ResumeMachine(RuleBasedStateMachine):
    @initialize(new=_mails, old=_mails, unplanned=_mails)
    def setup(self, new, old, unplanned):
        self.root = Path(tempfile.mkdtemp(prefix="pstm_resume_"))
        new, old, unplanned = (
            [mail(f"{b}{i}", *m) for i, m in enumerate(ms)]
            for b, ms in (("new", new), ("old", old), ("x", unplanned[:3]))
        )
        self.w = World(self.root, {"new": new, "old": old}, unplanned)
        self.counts = {b: len(v) for b, v in self.w.plan.items()}
        self.failed = False
        self.damaged = False  # NAS の .partial を壊した（次の転送で HASH_MISMATCH になりうる）

    def teardown(self):
        shutil.rmtree(getattr(self, "root", ""), ignore_errors=True)

    @precondition(lambda self: not self.failed)
    @rule(
        crash_after=st.none() | st.integers(1, 40),
        crash_on=st.none() | st.tuples(st.sampled_from(CRASH_POINTS), st.integers(1, 3)),
    )
    def run_process(self, crash_after, crash_on):
        self.w.countdown = crash_after
        self.w.crash_on = crash_on
        try:
            records = self.w.run()
        except Crash:
            return
        except StepError as e:
            # エラーは、それを起こす操作をした後でしか許さない（原因の無い失敗・回数の消費は不具合）
            allowed = set()
            if self.w.capacity < BIG_DISK or self.w.close_growth:
                allowed.add("DISK_SPACE")
            if self.damaged:
                allowed.add("HASH_MISMATCH")
            if self.w.glitched or self.w.ambiguous_subject:
                allowed.add("CHUNK_MISMATCH")  # 本文の変化・計画のハッシュの欠落だけでは、ここに入らない
            assert e.code in allowed, f"原因の無いエラー {e.code}: {e}"
            if e.code == "HASH_MISMATCH":
                self.damaged = False  # 壊れた .partial は消されている
            self.failed = e.final  # 取り違えは FAILED（以後は自動で再実行しない）
            return
        finally:
            self.w.countdown = self.w.crash_on = None
        # 例外なく戻ったなら完了している（進行性）。正しさはオラクルで確かめる
        assert chunks.completion_problems(records, self.counts) == []
        self.w.assert_completed_correctly(records)

    @rule(data=st.data())
    def lose_local_file(self, data):
        files = sorted(self.w.work.iterdir())
        if files:
            data.draw(st.sampled_from(files)).unlink()

    @rule(data=st.data())
    def damage_nas_partial(self, data):
        parts = sorted(self.w.nas.glob("*.partial"))
        if parts:
            data.draw(st.sampled_from(parts)).write_bytes(b"garbage")
            self.damaged = True

    @rule(data=st.data())
    def damage_local_chunk(self, data):
        """照合の後にローカルの束PSTが壊れた（1通欠ける）。"""
        psts = [p for p in sorted(self.w.work.glob("*.pst")) if json.loads(p.read_text())["rows"]]
        if psts:
            p = data.draw(st.sampled_from(psts))
            d = json.loads(p.read_text())
            d["rows"].pop()
            p.write_text(json.dumps(d))

    @rule(data=st.data())
    def tamper_unconfirmed_nas_file(self, data):
        """UPLOADED と記録されていない束と同名の、中身の違う正式ファイルが NAS にある。"""
        names = sorted(r["name"] for r in self.w.load() if r["status"] != "UPLOADED")
        if names:
            name = data.draw(st.sampled_from(names))
            (self.w.nas / name).write_text(json.dumps({"nonce": "other", "rows": []}))

    @rule(low=st.booleans())
    def disk(self, low):
        self.w.capacity = LIMITS["reserve"] + int(LIMITS["factor"] * LIMITS["max"]) if low else BIG_DISK

    @rule(growth=st.sampled_from([0, 0, 300, 1000]))
    def pst_grows_on_close(self, growth):
        self.w.close_growth = growth

    @rule(glitch=st.sampled_from(GLITCHES))
    def glitch_next_copy(self, glitch):
        self.w.glitch = glitch

    @rule()
    def subject_changes_while_copying(self):
        self.w.rename_next = True

    @precondition(lambda self: self.w.source)
    @rule(data=st.data(), c=st.sampled_from(["c1", "c2", "c3", "c4"]))
    def edit_body_in_source(self, data, c):
        """計画の後に元PSTの本文・添付が変わる（SearchKey・指紋は変わらない）。"""
        self.w.source[data.draw(st.sampled_from(sorted(self.w.source)))]["c"] = c

    @precondition(lambda self: self.w.source)
    @rule(data=st.data(), subject=st.sampled_from(SUBJECTS))
    def edit_subject_in_source(self, data, subject):
        e = data.draw(st.sampled_from(sorted(self.w.source)))
        self.w.source[e] = self.w.rename(self.w.source[e], subject)

    @precondition(lambda self: self.w.plan["new"] or self.w.plan["old"])
    @rule(data=st.data())
    def plan_hash_was_not_readable(self, data):
        """計画のときに本文を読み取れず、ハッシュが無い。"""
        data.draw(st.sampled_from(self.w.plan["new"] + self.w.plan["old"]))["h"] = None

    @invariant()
    def nas_never_holds_wrong_or_duplicated_mail(self):
        for p in self.w.nas_files():
            got, asked = decode(p), self.w.truth.get(p.stem, [])
            assert matched(got, asked) == len(got), f"{p.name}: 頼んでいない・多すぎるメールが NAS にある: {got}"

    @invariant()
    def every_uploaded_chunk_is_a_faithful_copy(self):
        for r in self.w.load():
            if r["status"] == "UPLOADED":
                self.w.assert_uploaded_is_faithful(r)

    @invariant()
    def uploaded_ranges_never_overlap_and_stay_in_plan(self):
        for b in ("new", "old"):
            covered = Counter(
                i
                for r in self.w.load()
                if r["bucket"] == b and r["status"] == "UPLOADED"
                for i in range(r["range"][0], r["range"][1])
            )
            assert all(n == 1 for n in covered.values())
            assert all(0 <= i < self.counts[b] for i in covered)

    @invariant()
    def completion_claim_is_true(self):
        records = self.w.load()
        if chunks.completion_problems(records, self.counts) == []:
            copied = [e for r in records for e, _ in self.w.truth[Path(r["name"]).stem]]
            assert sorted(copied) == sorted(i["e"] for items in self.w.plan.values() for i in items)


ResumeMachine.TestCase.settings = settings(
    max_examples=300,
    stateful_step_count=30,
    deadline=None,
    suppress_health_check=[HealthCheck.too_slow],
)
TestResumeMachine = ResumeMachine.TestCase


# ---- 束ごとの後処理（元PSTの変更検知に使う。§16.7） ----------------------------------------


def test_on_uploaded_is_called_after_each_chunk_is_saved_as_uploaded(world):
    seen = []

    def check(r):
        assert r["status"] == "UPLOADED"
        assert any(
            x["seq"] == r["seq"] and x["status"] == "UPLOADED" for x in world.load() if x["bucket"] == r["bucket"]
        )
        seen.append(r["name"])

    world.on_uploaded = check
    records = resume(world)
    assert seen == [r["name"] for r in records]


def test_failure_raised_after_a_chunk_stops_processing_and_keeps_its_record(world):
    def stop(r):
        raise StepError("SOURCE_CHANGED_DURING_COPY", "消えた", final=True)

    world.on_uploaded = stop
    with pytest.raises(StepError):
        world.run()
    assert [r["status"] for r in world.load()] == ["UPLOADED"]  # 1束目は送信済みとして残り、2束目は作らない


def test_each_chunk_records_size_delta_distribution(world):
    """§16.6：サイズ差（束 − 元）の分布を束ごとに記録する。偽の束はサイズをそのまま写すので差は 0。"""
    for r in resume(world):
        assert r["size_delta"] == {"0": r["range"][1] - r["range"][0]}


def test_row4_to_6_built_chunk_damaged_locally_is_rebuilt_not_sent(world):
    """BUILT の束が、SHA-256 を記録した後にローカルで壊れた。そのまま送らず作り直す。"""
    interrupt(world, "upload")  # BUILT を保存した直後、送る前に落ちた
    before = world.load()
    (rec,) = [r for r in before if r["status"] == "BUILT"]
    (world.work / rec["name"]).write_bytes(b"damaged")
    after = resume(world)
    assert world.calls["open"] == len(after) - len(uploaded(before))  # BUILT だった束も作り直した
