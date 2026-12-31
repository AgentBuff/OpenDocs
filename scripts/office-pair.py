#!/usr/bin/env python3
"""Install and verify the two incompatible local Office delivery variants."""
import argparse
import hashlib
import http.client
import socket
import time
import json
import os
from pathlib import Path
import shutil
import sqlite3
import subprocess
import tempfile

ARCHIVE = "9af90f27ec96f138c401083890430d82de0430238bcd55dae327e6af3f896eec"
DOCS_MANIFEST = "6b7d84d4bce221d7583c898e95105639bd83ee104f12a1b5dcb9bb8f27ee53cb"
PACKAGE = "AgentBuff-Docs-0.1.0-Studio-49"
OFFICE = Path(__file__).resolve().parent.parent


def require(condition, message):
    if not condition:
        raise ValueError(message)


def sha(path):
    require(path.is_file() and not path.is_symlink(), f"missing or linked file: {path}")
    h = hashlib.sha256()
    with path.open("rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def files(root):
    require(root.is_dir() and not root.is_symlink(), f"invalid runtime: {root}")
    entries = {}
    for path in sorted(root.rglob("*")):
        require(not path.is_symlink(), f"linked runtime asset: {path}")
        if path.is_file() and path != root / "SHA256SUMS":
            entries[str(path.relative_to(root))] = sha(path)
    return entries


def verify(kind, root, pin=None):
    manifest = root / "SHA256SUMS"
    expected = DOCS_MANIFEST if kind == "studio" else pin
    require(expected and sha(manifest) == expected, "wrong Office release manifest or missing Core pin")
    entries = {name: digest for digest, name in
               (line.split("  ", 1) for line in manifest.read_text().splitlines())}
    require(files(root) == entries, "Office runtime differs from the pinned binary or frontend")
    require("oo-server" in entries and os.access(root / "oo-server", os.X_OK)
            and "dist/index.html" in entries, "incomplete Office runtime")
    if kind == "core":
        require(json.loads((root / "variant.json").read_text()) == CORE, "expected Core 0040")
    print(kind, "verified", len(entries), expected)


CORE = dict(identity="core-oidc", client="agentbuff-office", database=40, web=5174, api=8787)


def install(kind, dest, archive):
    require(not dest.exists() and not dest.is_symlink(), "choose a new directory for this build")
    dest.parent.mkdir(parents=True, exist_ok=True)
    with tempfile.TemporaryDirectory(dir=dest.parent) as tmp:
        root = Path(tmp) / "runtime"
        if kind == "studio":
            require(archive is not None, "provide the Studio 49 archive")
            # Extract only the exact release pinned in release/0.1.0-studio.
            with archive.open("rb") as src:
                require(sha(archive) == ARCHIVE and os.path.samestat(os.fstat(src.fileno()), archive.stat()),
                        "expected AgentBuff Docs Studio build 49")
                subprocess.run(["tar", "-xzf", "-", "-C", tmp, PACKAGE+"/runtime"], stdin=src, check=True)
            root = Path(tmp) / PACKAGE / "runtime"
            pin = DOCS_MANIFEST
        else:
            require(archive is None, "Core is built from this checkout")
            root.mkdir()
            # Never copy the Studio branch, local stores or ambient service credentials.
            require((OFFICE/"crates/oo-server/migrations/0040_spreadsheet_filter_views.sql").is_file(),
                    "expected Core sources")
            target = Path(os.environ.get("CARGO_TARGET_DIR", OFFICE/"target")).resolve()
            subprocess.run(["cargo", "build", "--locked", "-p", "oo-server", "--bin", "oo-server"],
                           cwd=OFFICE, env={**os.environ, "CARGO_TARGET_DIR":str(target)}, check=True)
            web_env = {k:v for k,v in os.environ.items() if k != "CARGO_TARGET_DIR"}
            subprocess.run(["pnpm", "build:wasm"], cwd=OFFICE/"web", env=web_env, check=True)
            subprocess.run(["pnpm", "--filter", "@open-office/editor", "build", "--outDir", str(root/"dist")],
                           cwd=OFFICE/"web", check=True)
            shutil.copy2(target/"debug/oo-server", root/"oo-server")
            require("AgentBuff Office" in (root/"dist/index.html").read_text(), "unexpected frontend")
            (root/"variant.json").write_text(json.dumps(CORE, sort_keys=True)+"\n")
            (root/"SHA256SUMS").write_text("".join(f"{digest}  {name}\n" for name, digest in files(root).items()))
            pin = sha(root/"SHA256SUMS")
        if kind == "core":
            probe_core(root/"oo-server")
        verify(kind, root, pin)
        root.rename(dest)
        print("installed", dest)


def check_store(kind, data, other):
    require(not data.is_symlink() and not other.is_symlink(), "linked Office store")
    a, b = data.resolve(), other.resolve()
    require(a != b and a not in b.parents and b not in a.parents, "Office data directories overlap")
    db = a / "open-office.db"
    require(not db.is_symlink() and not (a/"blobs").is_symlink(), "linked Office data")
    if not db.exists():
        require(not a.exists() or not any(a.iterdir()), "nonempty Office store has no database")
        return
    require(db.stat().st_nlink == 1, "shared Office database")
    con = sqlite3.connect(db.as_uri()+"?mode=ro", uri=True)
    try:
        version, failed = con.execute("SELECT max(version),sum(NOT success) FROM _sqlx_migrations").fetchone()
        columns = {r[1] for r in con.execute("PRAGMA table_info(artifacts)")}
        require(not failed and version == (40 if kind == "core" else 37)
                and ("tenant_id" in columns) == (kind == "core"),
                f"refusing {kind} startup on migration {version}, use offline migration")
    finally:
        con.close()


def probe_core(binary):
    """Prove which schema this local development binary creates, away from user files."""
    require(not binary.is_symlink() and binary.is_file(), "expected a local Core binary")
    with tempfile.TemporaryDirectory() as tmp:
        data = Path(tmp)/"probe"
        with socket.socket() as sock:
            sock.bind(("127.0.0.1", 0))
            port = sock.getsockname()[1]
        env = {"PATH": os.environ["PATH"], "OO_DATA_DIR": str(data),
               "OO_BIND": f"127.0.0.1:{port}", "CORE_ISSUER": "http://127.0.0.1:18000"}
        process = subprocess.Popen([str(binary.resolve())], cwd=tmp, env=env,
                                   stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
        try:
            # First launch of a freshly copied Core binary can take over 25s
            # on an external volume. Still fail immediately on process exit.
            deadline = time.monotonic() + 90
            while process.poll() is None and time.monotonic()<deadline:
                conn = http.client.HTTPConnection("127.0.0.1", port, timeout=1)
                try:
                    conn.request("GET", "/api/auth/config")
                    response = conn.getresponse()
                    require(response.status == 200 and json.loads(response.read()).get("clientId") == CORE["client"],
                            "unexpected Office auth scheme")
                    require((data/"open-office.db").is_file(), "probe database missing")
                    check_store("core", data, Path(tmp)/"other")
                    return
                except (OSError, http.client.HTTPException):
                    time.sleep(.1)
                finally:
                    conn.close()
            raise ValueError("expected a working Core OIDC 0040 server")
        finally:
            process.terminate()
            try:
                process.wait(timeout=3)
            except subprocess.TimeoutExpired:
                process.kill()
                process.wait()


if __name__ == "__main__":
    os.umask(0o077)
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("action", choices=("install","verify","store","probe"))
    parser.add_argument("variant", choices=("studio","core"))
    parser.add_argument("directory", type=Path)
    parser.add_argument("--archive", type=Path)
    parser.add_argument("--pin")
    parser.add_argument("--other", type=Path)
    args = parser.parse_args()
    try:
        if args.action == "install":
            install(args.variant, args.directory, args.archive)
        elif args.action == "probe":
            require(args.variant == "core", "only the development Core binary needs a probe")
            probe_core(args.directory)
        elif args.action == "verify":
            verify(args.variant, args.directory, args.pin)
        else:
            require(args.other, "provide the other data directory")
            check_store(args.variant, args.directory, args.other)
    except (ValueError, OSError, sqlite3.Error, subprocess.CalledProcessError) as exc:
        parser.error(str(exc))
