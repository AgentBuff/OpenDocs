#!/usr/bin/env python3
"""Bind v35 directories on a fresh offline copy. Never start a server or modify the input."""
import argparse
from contextlib import closing
import hashlib
import importlib.util
import json
import os
from pathlib import Path
import shutil
import sqlite3
import subprocess
import tempfile


def load_checks():
    spec = importlib.util.spec_from_file_location(
        "studio_checks", Path(__file__).with_name("upgrade-studio-docs.py"))
    checks = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(checks)
    return checks


checks = load_checks()
TABLES = ("artifacts", "artifact_folders", "artifact_spaces")
DB = "open-office.db"


def require(condition, message):
    if not condition:
        raise ValueError(message)


def pairs(entries):
    result = {}
    for key, value in entries:
        require(key not in result, "重复的映射键")
        result[key] = value
    return result


def valid(value):
    return isinstance(value, str) and value and value == value.strip() and value.isprintable()


def digest(path):
    h = hashlib.sha256()
    with path.open("rb") as stream:
        for block in iter(lambda: stream.read(1024 * 1024), b""):
            h.update(block)
    return h.hexdigest()


def verify_database(db, versions):
    require(db.execute("PRAGMA quick_check").fetchall() == [("ok",)], "数据库完整性检查失败")
    require(not db.execute("PRAGMA foreign_key_check").fetchone(), "数据库外键检查失败")
    rows = dict(db.execute("SELECT version,success FROM _sqlx_migrations"))
    require(any(rows == {i: 1 for i in range(1, v+1) if i != 7} for v in versions),
            "数据库迁移版本不符或有缺失")


def validate(db, plan):
    require(set(plan) == {"databaseSha256", "verifiedSubjects", *TABLES}, "归属清单字段不完整")
    subjects = plan["verifiedSubjects"]
    require(isinstance(subjects, dict) and subjects, "缺少已核实的 Core 账号清单")
    for tenant, users in subjects.items():
        require(valid(tenant) and isinstance(users, list) and users and all(map(valid, users))
                and len(set(users)) == len(users), "租户或账号未填写、重复或格式无效")
    used = set()
    for table in TABLES:
        assignments = plan[table]
        require(isinstance(assignments, dict), "归属清单格式错误")
        seen = set()
        for key, owner, bound in db.execute(f"SELECT id,owner_id,tenant_id FROM {table}"):
            tid = assignments.get(key)
            require(valid(tid) and tid in subjects, "归属清单遗漏对象或租户尚未核实")
            require(not bound or bound == tid, "不允许改变已绑定的租户")
            require(owner in subjects[tid], "所有者未获核实")
            seen.add(key)
            used.add(tid)
        require(seen == set(assignments), "归属清单含未知对象")

    # Existing organization_directory is one global roster. Never infer a
    # second tenant's department assignments from the same user identifier.
    if db.execute("SELECT 1 FROM organization_directory LIMIT 1").fetchone():
        require(len(used) == 1, "全局组织目录不能用于多个租户")
        tenant = next(iter(used))
        require(all(row[0] in subjects[tenant] for row in db.execute("SELECT user_id FROM organization_directory")),
                "组织目录存在未核实账号")
    require(not db.execute("SELECT 1 FROM ownership_requests LIMIT 1").fetchone(),
            "须先处理未完成的转交审批")

    files, folders, spaces = (plan[t] for t in TABLES)
    for key, parent in db.execute("SELECT id,parent_id FROM artifact_folders WHERE parent_id IS NOT NULL"):
        require(folders[key] == folders[parent], "父子目录租户不一致")
    for file, folder, same_owner in db.execute("""
            SELECT a.id,f.id,a.owner_id=f.owner_id FROM artifact_locations l
            JOIN artifacts a ON a.id=l.artifact_id JOIN artifact_folders f ON f.id=l.folder_id"""):
        require(same_owner and files[file] == folders[folder], "私人文件位置或所有者冲突")
    for file, space in db.execute("SELECT artifact_id,space_id FROM artifact_space_files"):
        require(files[file] == spaces[space], "共享空间与文件租户不一致")

    # The operation only binds tenants. It never rewrites subject IDs,
    # immutable history, privacy policies or ACLs.
    for scope, query in [
        (spaces, "SELECT space_id,user_id FROM artifact_space_members"),
        (files, "SELECT artifact_id,user_id FROM artifact_collaborators"),
        (files, "SELECT artifact_id,user_id FROM document_edit_grants"),
        (files, "SELECT artifact_id,recipient FROM artifact_notifications"),
        (files, "SELECT artifact_id,recipient FROM smart_due"),
        (files, "SELECT c.artifact_id,r.user_id FROM collection_receipts r JOIN spreadsheet_collections c ON c.id=r.form_id"),
        (files, "SELECT t.artifact_id,t.author_id FROM artifact_review_threads t"),
        (files, "SELECT t.artifact_id,m.author_id FROM artifact_review_messages m JOIN artifact_review_threads t ON t.thread_id=m.thread_id"),
    ]:
        for key, user in db.execute(query):
            require(user in subjects[scope[key]], "协作或收件账号未获核实")
    for key, rules, privacy in db.execute("SELECT artifact_id,rules_json,privacy_json FROM spreadsheet_protections"):
        for rule in json.loads(rules):
            require(set(rule["members"]).issubset(subjects[files[key]]), "表格保护成员未获核实")
        for col in json.loads(privacy):
            require(set(col["writers"].values()).issubset(subjects[files[key]]), "隐私列账号未获核实")
    for key, policy in db.execute("SELECT artifact_id,access_json FROM spreadsheet_collections"):
        require(set(json.loads(policy)["allowed"]).issubset(subjects[files[key]]), "收集表账号未获核实")


def stage(source, destination, manifest, migrator):
    require(not source.is_symlink() and source.is_dir(), "须使用独立的冷备目录")
    source = source.resolve()
    dest = destination.parent.resolve() / destination.name
    require(source != dest and source not in dest.parents and not os.path.lexists(dest), "目标必须是源目录外的新路径")
    plan = json.loads(manifest.read_text(), object_pairs_hook=pairs)
    before = checks.cold_state(source)
    require(all(p.is_file() or p.is_dir() for p in source.rglob("*")), "源目录含特殊文件")
    for suffix in ("-wal", "-journal"):
        path = source / (DB + suffix)
        require(not path.exists() or not path.stat().st_size, "请使用已完成检查点的独立冷备")
    with tempfile.TemporaryDirectory(dir=dest.parent, prefix=".core-stage-") as tmp:
        work = Path(tmp) / "store"
        shutil.copytree(source, work)
        database = work / DB
        require(digest(database) == plan["databaseSha256"], "归属清单与数据库摘要不一致")
        with closing(sqlite3.connect(database)) as db:
            verify_database(db, (37, 38, 39))
        checks.verify_objects(work, 35)
        snapshots = checks.snapshot_count(work, 35)
        subprocess.run([str(migrator.resolve()), str(work), "--apply"], check=True,
                       env={"PATH": os.environ["PATH"]}, stdout=subprocess.DEVNULL)
        with closing(sqlite3.connect(database)) as db:
            db.execute("PRAGMA foreign_keys=ON")
            verify_database(db, (39,))
            with db:
                db.execute("BEGIN IMMEDIATE")
                validate(db, plan)
                for table in TABLES:
                    db.executemany(f"UPDATE {table} SET tenant_id=? WHERE id=? AND tenant_id=''",
                                   ((tenant, key) for key, tenant in plan[table].items()))
                validate(db, plan)
                for table in TABLES:
                    require(dict(db.execute(f"SELECT id,tenant_id FROM {table}")) == plan[table],
                            "写入归属与清单不符")
                verify_database(db, (39,))
        checks.verify_objects(work, 35)
        require(checks.snapshot_count(work, 35) == snapshots, "快照数量发生变化")
        require(checks.cold_state(source) == before, "源目录在演练期间发生变化")
        require(not os.path.lexists(dest), "目标已存在")
        work.chmod(0o700)
        work.rename(dest)
    print(f"已生成隔离副本，{len(plan['artifacts'])} 个文件，{snapshots} 个 v35 快照。未启动或切换服务。")


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("source", type=Path)
    parser.add_argument("destination", type=Path)
    parser.add_argument("--manifest", type=Path, required=True)
    parser.add_argument("--migrator", type=Path, required=True)
    args = parser.parse_args()
    try:
        stage(args.source, args.destination, args.manifest, args.migrator)
    except (OSError, sqlite3.Error, ValueError, KeyError, TypeError, AttributeError, subprocess.CalledProcessError) as exc:
        raise SystemExit(f"无法生成租户副本，{exc}") from exc
