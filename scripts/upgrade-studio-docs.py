#!/usr/bin/env python3
"""Stage a Studio Docs directory for a specific snapshot schema. Never start, stop or authenticate a server."""
import argparse
from contextlib import closing
import hashlib
import json
import os
from pathlib import Path
import shutil
import sqlite3
import subprocess
import tempfile
from datetime import datetime, timezone


def check_stopped(data, port):
    if not shutil.which("lsof"):
        raise SystemExit("需要 lsof 确认服务已停机")
    for args in [["-iTCP:" + str(port), "-sTCP:LISTEN"], [str(data / "open-office.db")]]:
        check = subprocess.run(["lsof", "-nP", "-t", *args], capture_output=True,
                               env={"PATH": os.environ["PATH"]})
        if check.returncode != 1 or check.stdout or check.stderr:
            raise SystemExit("联调端口或数据库仍被占用，或无法确认停机。未切换目录。")


def cold_state(data):
    # lsof alone misses a writer that opens and closes the database while
    # the staged copy is migrating. Include WAL files and immutable objects.
    state = {}
    for path in data.rglob("*"):
        stat = path.lstat()
        if path.is_symlink():
            raise SystemExit("数据目录出现符号链接，未切换目录")
        state[path.relative_to(data)] = (stat.st_dev, stat.st_ino, stat.st_size,
                                         stat.st_mtime_ns, stat.st_ctime_ns)
    return state


def snapshot_count(data, version=None):
    files = list((data / "blobs").glob("*/artifacts/*.json"))
    if version is not None:
        for path in files:
            artifact = json.loads(path.read_bytes())
            if artifact.get("schemaVersion") != version:
                raise SystemExit(f"仍有非 v{version} 快照，未切换目录")
            if (artifact.get("artifactId") != path.parent.parent.name or
                    type(artifact.get("revision")) is not int or artifact["revision"] < 1 or
                    str(artifact["revision"]) != path.stem):
                raise SystemExit("快照归属或版本与文件路径不一致，未切换目录")
    return len(files)


def verify_registry(db, version):
    # SQL foreign keys alone cannot detect two valid rows pointing at objects
    # in different artifacts. Check them together before trusting any bytes.
    def reject(sql, problem):
        if db.execute(sql + " LIMIT 1").fetchone():
            raise SystemExit(problem + "，未切换目录")

    reject("""
        SELECT 1 FROM artifacts a
        LEFT JOIN artifact_blob_integrity b ON b.object_key=a.source_key
        WHERE a.source_key NOT GLOB a.id||'/source.*'
           OR b.artifact_id IS NOT a.id OR b.object_kind IS NOT 'source'
    """, "原件归属或校验登记不一致")
    reject("""
        SELECT 1 FROM artifacts a LEFT JOIN artifact_snapshots s
          ON s.artifact_id=a.id AND s.version=a.version
        WHERE a.snapshot_key IS NOT s.snapshot_key
    """, "当前版本与快照登记不一致")
    reject("""
        SELECT 1 FROM artifact_history h
        LEFT JOIN artifact_snapshots p ON p.snapshot_key=h.before_snapshot_key
        LEFT JOIN artifact_snapshots n ON n.snapshot_key=h.after_snapshot_key
        LEFT JOIN artifact_transactions t
          ON t.artifact_id=h.artifact_id AND t.transaction_id=h.transaction_id
        WHERE h.artifact_id IS NOT p.artifact_id OR h.artifact_id IS NOT n.artifact_id
           OR t.base_version IS NOT p.version OR t.version IS NOT n.version
    """, "历史记录与事务版本不一致")
    reject("""
        SELECT 1 FROM artifact_assets a
        LEFT JOIN artifact_blob_integrity b ON b.object_key=a.object_key
        WHERE b.artifact_id IS NOT a.artifact_id OR b.object_kind IS NOT 'asset'
           OR a.object_key NOT GLOB a.artifact_id||'/assets/*'
           OR a.size IS NOT b.size OR a.checksum IS NOT b.checksum
    """, "附件登记与文件归属或校验信息不一致")
    # Older writers didn't register every edit. The v34 migration registers
    # the converted bytes. Never require a v34 digest on the v33 input.
    if db.execute("""
        SELECT 1 FROM artifact_snapshots s
        JOIN artifacts a ON a.id=s.artifact_id
        LEFT JOIN artifact_blob_integrity b ON b.object_key=s.snapshot_key
        WHERE s.version < 1 OR s.version > a.version
           OR s.snapshot_key != s.artifact_id||'/artifacts/'||s.version||'.json'
           OR ((b.object_key IS NOT NULL OR ?>=34) AND
               (b.artifact_id IS NOT s.artifact_id OR b.object_kind IS NOT 'snapshot'))
        LIMIT 1
    """, (version,)).fetchone():
        raise SystemExit("快照归属或校验登记不一致，未切换目录")
    if version is None:
        return  # staging will rebuild missing reference indexes
    reject("""
        SELECT 1 FROM artifact_snapshots s
        LEFT JOIN artifact_snapshot_asset_indexes i ON i.snapshot_key=s.snapshot_key
        LEFT JOIN artifact_snapshot_asset_references r ON r.snapshot_key=s.snapshot_key
        WHERE i.artifact_id IS NOT s.artifact_id
           OR (r.snapshot_key IS NOT NULL AND r.artifact_id IS NOT s.artifact_id)
    """, "资源索引缺失或归属不一致")
    reject("""
        SELECT 1 FROM artifact_assets a LEFT JOIN (
            SELECT artifact_id,asset_id,sum(reference_count) AS total
            FROM artifact_snapshot_asset_references GROUP BY artifact_id,asset_id
        ) r ON r.artifact_id=a.artifact_id AND r.asset_id=a.asset_id
        WHERE a.ref_count!=coalesce(r.total,0)
    """, "附件引用计数与历史快照不一致")


def verify_objects(data, version=None):
    root = data / "blobs"
    with closing(sqlite3.connect((data / "open-office.db").as_uri() + "?mode=rw", uri=True)) as db:
        db.execute("PRAGMA query_only = ON")
        keys = db.execute("""
            SELECT snapshot_key FROM artifacts UNION SELECT source_key FROM artifacts
            UNION SELECT snapshot_key FROM artifact_snapshots
            UNION SELECT before_snapshot_key FROM artifact_history
            UNION SELECT after_snapshot_key FROM artifact_history
        """)
        for (key,) in keys:
            if not key or Path(key).is_absolute() or ".." in Path(key).parts or not (root / key).is_file():
                raise SystemExit("缺少原件或历史快照，未切换目录")
        verify_registry(db, version)
        if version is None:
            # Staging must not bless unverified v34 history with a new v35 digest.
            for (key,) in db.execute("""
                SELECT s.snapshot_key FROM artifact_snapshots s
                LEFT JOIN artifact_blob_integrity b ON b.object_key=s.snapshot_key
                WHERE b.object_key IS NULL
            """):
                with (root / key).open("rb") as source:
                    if json.load(source).get("schemaVersion", 34) >= 34:
                        raise SystemExit("快照归属或校验登记不一致，请提供独立可信备份，未切换目录")
        for key, size, checksum in db.execute("SELECT object_key, size, checksum FROM artifact_blob_integrity"):
            path = root / key
            if Path(key).is_absolute() or ".." in Path(key).parts or not path.is_file() or path.stat().st_size != size:
                raise SystemExit("资源缺失或大小不符，未切换目录")
            digest = hashlib.sha256()
            with path.open("rb") as source:
                for chunk in iter(lambda: source.read(1024 * 1024), b""):
                    digest.update(chunk)
            if digest.hexdigest() != checksum:
                raise SystemExit("资源校验值不符，未切换目录")


def recover_unregistered(data, backup, original):
    """Early v34 builds omitted edit digests. Only a trusted copy can supply them."""
    with closing(sqlite3.connect((data / "open-office.db").as_uri() + "?mode=rw", uri=True)) as db, db:
        missing = db.execute("""
            SELECT a.id, a.source_key, 'source', NULL FROM artifacts a
            LEFT JOIN artifact_blob_integrity b ON b.object_key=a.source_key
            WHERE b.object_key IS NULL
            UNION ALL
            SELECT s.artifact_id, s.snapshot_key, 'snapshot', s.version FROM artifact_snapshots s
            LEFT JOIN artifact_blob_integrity b ON b.object_key=s.snapshot_key
            WHERE b.object_key IS NULL
        """).fetchall()
        restored = 0
        for owner, key, kind, revision in missing:
            parts = key.split("/")
            if (parts[0] != owner or any(p in ("", ".", "..") for p in parts) or
                    (kind == "source" and (len(parts) != 2 or not parts[1].startswith("source."))) or
                    (kind == "snapshot" and key != f"{owner}/artifacts/{revision}.json")):
                raise SystemExit("缺失校验记录的对象路径不一致")
            local = data / "blobs" / key
            trusted = backup / "blobs" / key
            if not local.is_file() or not trusted.is_file() or (original / "blobs" / key).samefile(trusted):
                raise SystemExit("缺少独立备份中的对应文件，未切换目录")
            size = local.stat().st_size
            if size != trusted.stat().st_size:
                raise SystemExit("与可信备份内容不符，未切换目录")
            digest = hashlib.sha256()
            with local.open("rb") as current, trusted.open("rb") as saved:
                for chunk in iter(lambda: current.read(1024 * 1024), b""):
                    if saved.read(len(chunk)) != chunk:
                        raise SystemExit("与可信备份内容不符，未切换目录")
                    digest.update(chunk)
            db.execute("""
                INSERT INTO artifact_blob_integrity
                (object_key, artifact_id, object_kind, checksum, size, verified_at)
                VALUES (?,?,?,?,?,?)
            """, (key, owner, kind, digest.hexdigest(), size, datetime.now(timezone.utc).isoformat()))
            restored += 1
        print(f"从可信备份核对并补齐 {restored} 条校验记录")


def stage(data, destination, binaries, version, offline, backup):
    database = "open-office.db"
    if offline:
        shutil.copytree(data, destination)
    else:
        # Online rehearsals use a private SQLite backup and immutable blob copies.
        # They must never be promoted to an active directory.
        destination.mkdir()
        with closing(sqlite3.connect((data / database).as_uri() + "?mode=ro", uri=True)) as src:
            with closing(sqlite3.connect(destination / database)) as dst:
                src.backup(dst)
        shutil.copytree(data / "blobs", destination / "blobs")
    if backup is not None:
        recover_unregistered(destination, backup, data)
    # Never let a rebuild tool implicitly migrate an old unbound directory
    # to Core tenant storage. Only rehearse/switch an existing v36 + 0040 pair.
    if version == 36:
        verify_directory(destination, version)
    else:
        verify_objects(destination)
    before = snapshot_count(destination)
    for name, args in [("migrate-artifact-schema", ["--apply"]),
                       ("rebuild-asset-references", ["--apply"]),
                       ("migrate-artifact-schema", [])]:
        subprocess.run([str(binaries / name), str(destination), *args], check=True,
                       env={"PATH": os.environ["PATH"]})
    verify_directory(destination, version, before)


def verify_directory(data, version, expected_count=None):
    verify_objects(data, version)
    count = snapshot_count(data, version)
    if expected_count is not None and expected_count != count:
        raise SystemExit("快照数量变化，未切换目录")
    with closing(sqlite3.connect((data / "open-office.db").as_uri() + "?mode=rw", uri=True)) as db:
        db.execute("PRAGMA query_only = ON")
        if db.execute("PRAGMA quick_check").fetchall() != [("ok",)] or db.execute("PRAGMA foreign_key_check").fetchone():
            raise SystemExit("数据库校验失败，未切换目录")
        # The repository skips 0007. max(version) alone misses gaps.
        migrations = dict(db.execute("SELECT version,success FROM _sqlx_migrations"))
        last = 40 if version == 36 else 37
        if migrations != {n: 1 for n in range(1, last + 1) if n != 7}:
            raise SystemExit(f"需要配套的数据库迁移 {last:04d}")
        if version == 36:
            for table in ("artifacts", "artifact_folders", "artifact_spaces"):
                if db.execute(f"SELECT 1 FROM {table} WHERE tenant_id IS NULL OR trim(tenant_id)='' LIMIT 1").fetchone():
                    raise SystemExit("存在未绑定租户的记录，未切换目录")
    print(f"校验完成，{count} 个 v{version} 快照，数据库 {last:04d}")


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("data", type=Path, help="Docs 数据目录（非 Studio 数据库）")
    parser.add_argument("--bin-dir", type=Path, required=True)
    parser.add_argument("--schema-version", type=int, choices=(33, 34, 35, 36), default=33,
                        help="目标快照版本。默认 33，34 或 35 须显式指定，36 仅接受现有 v36 和 0040 的配套目录")
    parser.add_argument("--port", type=int, default=18787)
    parser.add_argument("--trusted-backup", type=Path,
                        help="仅对缺少校验登记的历史数据，用独立可信冷备逐字节核对后在副本补登记")
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--apply", action="store_true", help="仅限停机后执行，原目录保留为回退副本")
    mode.add_argument("--verify", action="store_true", help="停机校验目标版本目录，不执行迁移或替换")
    args = parser.parse_args()
    if not 1 <= args.port <= 65535:
        parser.error("端口号无效")
    os.umask(0o077)
    data = args.data.absolute()
    if data.is_symlink() or not (data / "open-office.db").is_file() or not (data / "blobs").is_dir():
        parser.error("需要普通目录中的 open-office.db 和 blobs")
    if any(p.is_symlink() for p in data.rglob("*")):
        parser.error("请先独立备份并处理符号链接")
    trusted = args.trusted_backup
    if trusted is not None:
        if args.verify or args.schema_version not in (34, 35, 36):
            parser.error("可信备份补登记仅用于 v34、v35 或 v36 演练或切换")
        if trusted.is_symlink() or not (trusted / "blobs").is_dir() or any(p.is_symlink() for p in trusted.rglob("*")):
            parser.error("可信备份需要独立的普通数据目录，不能含有符号链接")
        trusted = trusted.resolve()
        if trusted.is_relative_to(data.resolve()) or data.resolve().is_relative_to(trusted):
            parser.error("可信备份与待迁移目录必须独立")
    binaries = args.bin_dir.resolve()
    version = args.schema_version
    metadata = binaries / "BUILD.txt"
    if metadata.is_file() or args.bin_dir.name.startswith("docs-v"):
        lines = metadata.read_text().splitlines() if metadata.is_file() else []
        if [line for line in lines if line.startswith("snapshot=")] != [f"snapshot={version}"]:
            parser.error("制品快照版本与目标版本不符")
    if args.verify:
        check_stopped(data, args.port)
        verify_directory(data, version)
        return
    for name in ["oo-server", "migrate-artifact-schema", "rebuild-asset-references"]:
        if not os.access(binaries / name, os.X_OK):
            parser.error("缺少配套程序 " + name)
    if not args.apply:
        with tempfile.TemporaryDirectory() as tmp:
            stage(data, Path(tmp) / "docs", binaries, version, False, trusted)
        print("仅演练，原目录未替换")
        return
    check_stopped(data, args.port)
    original = cold_state(data)
    backup = data.with_name(data.name + f".before-v{version}-" + datetime.now(timezone.utc).strftime("%Y%m%dT%H%M%S%fZ"))
    if backup.exists():
        raise SystemExit("备份目录已存在")
    with tempfile.TemporaryDirectory(dir=data.parent, prefix=".docs-upgrade-") as tmp:
        destination = Path(tmp) / "docs"
        stage(data, destination, binaries, version, True, trusted)
        if cold_state(data) != original:
            raise SystemExit("迁移期间原目录发生变化，未切换目录")
        check_stopped(data, args.port)
        data.rename(backup)
        try:
            destination.rename(data)
        except BaseException:
            if not data.exists():
                backup.rename(data)
            raise
    print(f"已切换数据目录。原目录完整保留在 {backup}。请用原 Studio 配置和配套 oo-server 启动。")


if __name__ == "__main__":
    main()
