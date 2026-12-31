#!/usr/bin/env python3
"""Rehearse Studio 49 (0037, v35) -> Core (0040) and rollback on private copies.

Requires an offline plaintext SQLite directory, never the active Studio or Core data.
No account or service credentials from the environment are inherited by either server.
"""
import argparse
from contextlib import closing, contextmanager
import hashlib
import http.client
import json
import os
from pathlib import Path
import runpy
import secrets
import shutil
import socket
import sqlite3
import subprocess
import tempfile
import time
from urllib.parse import quote

support = runpy.run_path(str(Path(__file__).with_name("upgrade-studio-docs.py")))
DB = "open-office.db"
SCOPED = ("artifacts", "artifact_folders", "artifact_spaces")


def require(ok, why):
    if not ok:
        raise SystemExit(why)


def digest(path):
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def cold(data):
    require((data / DB).is_file() and (data / "blobs").is_dir(), "missing database or blob directory")
    status = subprocess.run(["lsof", "-nP", "-t", str(data / DB)], capture_output=True)
    require(status.returncode == 1 and not status.stdout and not status.stderr, "need offline source")
    for ext in ("-wal", "-journal"):
        p = data / (DB + ext)
        require(not p.exists() or p.stat().st_size == 0, "use a cleanly checkpointed offline backup")
    return support["cold_state"](data)


def clone(src, dst):
    dst.mkdir()
    shutil.copyfile(src / DB, dst / DB)
    shutil.copytree(src / "blobs", dst / "blobs", copy_function=shutil.copyfile)
    require(digest(src / DB) == digest(dst / DB), "database copy mismatch")
    return dst


def connect(data, write=False):
    uri = (data / DB).as_uri() + ("?mode=rw" if write else "?mode=ro")
    db = sqlite3.connect(uri, uri=True)
    db.execute("PRAGMA foreign_keys=ON")
    return db


def inspect(data, version):
    """Hash complete rows, ignoring only new tenant columns checked separately and SQLx metadata."""
    support["verify_objects"](data, 35)
    n = support["snapshot_count"](data, 35)
    blobs = {str(p.relative_to(data / "blobs")): digest(p)
             for p in (data / "blobs").rglob("*") if p.is_file()}
    with closing(connect(data)) as db:
        require(db.execute("PRAGMA integrity_check").fetchall() == [("ok",)], "SQLite integrity check failed")
        require(not db.execute("PRAGMA foreign_key_check").fetchone(), "broken foreign keys")
        versions = dict(db.execute("SELECT version,success FROM _sqlx_migrations"))
        require(versions == {v: 1 for v in range(1, version+1) if v != 7}, "unexpected SQLx migrations")
        if version == 40:
            for table in SCOPED:
                require(not db.execute(f"SELECT 1 FROM {table} WHERE tenant_id IS NOT ''").fetchone(),
                        "legacy ownership assigned without a verified mapping")
        tables = {}
        for (name,) in db.execute("""SELECT name FROM sqlite_master
                WHERE type='table' AND name NOT LIKE 'sqlite_%' AND name<>'_sqlx_migrations'"""):
            require(name.replace("_", "").isalnum(), "unexpected table identifier")
            cols = [c[1] for c in db.execute(f"PRAGMA table_info({name})")
                    if name not in SCOPED or c[1] != "tenant_id"]
            select = ",".join('"' + col.replace('"', '""') + '"' for col in cols)
            rows = db.execute(f"SELECT {select} FROM {name}")
            checks = sorted(hashlib.sha256(repr(row).encode()).hexdigest() for row in rows)
            tables[name] = [len(checks), hashlib.sha256(repr((cols, checks)).encode()).hexdigest()]
        if version == 40:
            require(tables.pop("spreadsheet_filter_views")[0] == 0, "new filter view table not empty")
        require(n == tables["artifact_snapshots"][0], "snapshot inventory mismatch")
        for name in ["artifacts", "artifact_history", "artifact_locations", "artifact_assets"]:
            require(tables[name][0], "empty fixture table: " + name)
        counts = dict(db.execute("SELECT object_kind,count(*) FROM artifact_blob_integrity GROUP BY object_kind"))
    return {
        "counts": {k: v[0] for k, v in tables.items() if v[0]},
        "objects": counts,
        "rows_sha256": hashlib.sha256(json.dumps(tables, sort_keys=True).encode()).hexdigest(),
        "blobs_sha256": hashlib.sha256(json.dumps(blobs, sort_keys=True).encode()).hexdigest(),
    }


@contextmanager
def serve(binary, data, legacy=False, directory=None):
    with socket.socket() as sock:
        sock.bind(("127.0.0.1", 0))
        port = sock.getsockname()[1]
    env = dict(PATH=os.environ["PATH"], OO_DATA_DIR=str(data), OO_BIND=f"127.0.0.1:{port}",
               OO_SQLITE_JOURNAL_MODE="delete", CORE_ISSUER="http://127.0.0.1:1")
    if legacy:
        env["OO_STUDIO_SECRET"] = secrets.token_hex(32)
    if directory:
        env["OO_DIRECTORY_FILE"] = str(directory)

    def fetch(path, owner=None):
        headers = {}
        if owner is not None:
            require(legacy and owner.startswith("studio-") and owner[7:].isdecimal(),
                    "expected Studio-owned legacy fixture")
            headers = {"authorization": "Bearer " + env["OO_STUDIO_SECRET"], "x-studio-user": owner[7:]}
        with closing(http.client.HTTPConnection("127.0.0.1", port, timeout=8)) as conn:
            conn.request("GET", path, headers=headers)
            res = conn.getresponse()
            return res.status, res.read()

    proc = subprocess.Popen([str(binary)], cwd=data, env=env, stdin=subprocess.DEVNULL,
                            stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    try:
        deadline = time.monotonic()+40
        while time.monotonic() < deadline:
            require(proc.poll() is None, f"isolated {'Studio' if legacy else 'Core'} server exited")
            try:
                if fetch("/api/health")[0] == 200:
                    break
            except OSError:
                pass
            time.sleep(.1)
        else:
            raise SystemExit("isolated server startup timeout")
        require(fetch("/api/artifacts")[0] == 401, "anonymous access not rejected")
        if not legacy:
            require(fetch("/api/auth/config")[0] == 200, "expected Core OIDC runtime")
        yield fetch
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.wait()


def read_legacy(binary, copy):
    """Use only the temporary replica's ephemeral service key, never an online identity."""
    with serve(binary, copy, legacy=True) as fetch, closing(connect(copy)) as db:
        count = 0
        for aid, owner, version, source in db.execute("SELECT id,owner_id,version,source_key FROM artifacts"):
            root = "/api/artifacts/" + quote(aid, safe="")
            status, raw = fetch(root + "/source", owner)
            require(status == 200 and digest(copy / "blobs" / source) == hashlib.sha256(raw).hexdigest(),
                    f"source readback failed ({status})")
            status, raw = fetch(root + "/snapshot", owner)
            require(status == 200, f"snapshot readback failed ({status})")
            artifact = json.loads(raw)["artifact"]
            require((artifact["artifactId"], artifact["revision"]) == (aid, version), "wrong restored revision")
            for rev, in db.execute("SELECT version FROM artifact_snapshots WHERE artifact_id=?", (aid,)):
                status, raw = fetch(root + "/revisions/" + str(rev), owner)
                require(status == 200, f"historical revision readback failed ({status})")
                record = json.loads(raw)["artifact"]
                require((record["artifactId"], record["revision"]) == (aid, rev), "wrong historical revision")
            for asset, key in db.execute("SELECT asset_id,object_key FROM artifact_assets WHERE artifact_id=?", (aid,)):
                status, raw = fetch(root + "/assets/" + quote(asset, safe=""), owner)
                require(status == 200 and digest(copy / "blobs" / key) == hashlib.sha256(raw).hexdigest(),
                        f"attachment readback failed ({status})")
            count += 1
    return count


def directory_check(binary, data):
    """Exercise a nonempty space even if the cold backup has only personal folders."""
    actor = "studio-900000000"
    directory = data / "synthetic-directory.json"
    directory.write_text(json.dumps([dict(userId=actor, displayName="QA", organizationId="qa",
                                          organizationName="QA", departmentId="q", departmentName="Q")]))
    with closing(connect(data, True)) as db, db:
        require(db.execute("SELECT count(*) FROM organization_directory").fetchone()[0] == 0,
                "use a fixture without a deployment-owned directory for this synthetic case")
        aid, owner = db.execute("SELECT id,owner_id FROM artifacts LIMIT 1").fetchone()
        db.execute("INSERT INTO artifact_spaces(id,name,owner_id) VALUES ('o03','O03',?)", (owner,))
        db.execute("INSERT INTO artifact_space_members VALUES ('o03',?,'editor')", (actor,))
        db.execute("INSERT INTO artifact_space_files VALUES ('o03',?,NULL)", (aid,))
        db.execute("INSERT INTO organization_directory VALUES (?,'QA','qa','QA','q','Q',0)", (actor,))
        db.execute("INSERT INTO organization_memberships VALUES (?,'qa','q','Q',NULL)", (actor,))
        access = "SELECT role FROM artifact_effective_collaborators WHERE artifact_id=? AND user_id=?"
        require(db.execute(access, (aid, actor)).fetchone() == ("editor",), "invalid space fixture")
    before = inspect(data, 37)
    with serve(binary, data, directory=directory):
        pass
    require(before == inspect(data, 40), "space/directory changed during migration")
    with closing(connect(data, True)) as db:
        # Only in this disposable copy. No inferred ownership is ever persisted.
        require(not db.execute(access, (aid, actor)).fetchone(), "unassigned placement grants access")
        db.execute("UPDATE artifacts SET tenant_id='qa-a' WHERE id=?", (aid,))
        for scope in ("", "qa-b", "qa-a"):
            db.execute("UPDATE artifact_spaces SET tenant_id=? WHERE id='o03'", (scope,))
            require(bool(db.execute(access, (aid, actor)).fetchone()) == (scope == "qa-a"),
                    "incorrect tenant scope for inherited access")
        db.rollback()


def drill(args, tmp):
    original = cold(args.source)
    core_sha, legacy_sha = digest(args.core), digest(args.legacy)
    require(legacy_sha == "f91ad8d1d631d896439520ccca8754d6b5a2b3e6e2fae246663a965796cd0ee1",
            "expected the pinned Studio Docs 49 server")
    backup = clone(args.source, tmp / "backup")
    require(cold(args.source) == original, "source changed during copy")
    before = inspect(backup, 37)
    started = time.monotonic()
    upgrade = clone(backup, tmp / "upgrade")
    with serve(args.core, upgrade):
        pass
    require(before == inspect(upgrade, 40), "data changed during migration")
    elapsed = round(time.monotonic() - started, 3)
    directory_check(args.core, clone(backup, tmp / "directory"))
    damaged = clone(backup, tmp / "damaged")
    with closing(connect(damaged, True)) as db:
        key = db.execute("SELECT source_key FROM artifacts LIMIT 1").fetchone()[0]
    with (damaged / "blobs" / key).open("ab") as out:
        out.write(b"invalid")
    try:
        inspect(damaged, 37)
    except SystemExit:
        pass
    else:
        raise SystemExit("corrupt original accepted")
    started = time.monotonic()
    restored = clone(backup, tmp / "restored")
    require(before == inspect(restored, 37), "restored copy failed preflight")
    restored_count = read_legacy(args.legacy, restored)
    require(before == inspect(restored, 37), "legacy readback altered data")
    rollback = round(time.monotonic() - started, 3)
    require(cold(args.source) == original, "source changed during drill")
    require(core_sha == digest(args.core) and legacy_sha == digest(args.legacy), "binaries changed during drill")
    print(json.dumps(dict(before, core_sha256=core_sha, legacy_sha256=legacy_sha,
                          migrated_seconds=elapsed, rollback_seconds=rollback, restored_count=restored_count,
                          space_isolation=True, corruption_rejected=True), indent=2, sort_keys=True))


if __name__ == "__main__":
    os.umask(0o077)
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--source", required=True, type=Path)
    parser.add_argument("--legacy", required=True, type=Path)
    parser.add_argument("--core", required=True, type=Path)
    args = parser.parse_args()
    require(not args.source.is_symlink(), "use a physical offline source")
    for attr in ("source", "legacy", "core"):
        setattr(args, attr, getattr(args, attr).resolve(strict=True))
    require(not args.core.samefile(args.legacy), "two distinct binaries required")
    with tempfile.TemporaryDirectory(prefix="office-o03-") as name:
        tmp = Path(name).resolve()
        require(args.source not in tmp.parents, "temporary directory inside source")
        drill(args, tmp)
