#!/usr/bin/env python3
"""Read Studio system APIs into a dedicated OO_DIRECTORY_FILE. Dry run by default."""
import argparse
import fcntl
import http.client
import json
import os
from pathlib import Path
import re
import signal
import stat
import time
import sys
import tempfile
from urllib.parse import urlsplit


class DirectoryError(Exception):
    pass


def check(condition, message="Studio 目录字段或数据类型无效"):
    if not condition:
        raise DirectoryError(message)


def number(value, minimum=1):
    if isinstance(value, str) and re.fullmatch(r"0|[1-9][0-9]{0,18}", value):
        value = int(value)
    check(type(value) is int and minimum <= value < 2**63)
    return value


def name(value):
    check(isinstance(value, str) and value.strip() == value and value
          and len(value.encode()) <= 128 and all(c.isprintable() for c in value),
          "目录名称为空、过长或包含控制字符")
    return value


def index(rows):
    check(isinstance(rows, list))
    result = {}
    for row in rows:
        check(isinstance(row, dict))
        key = number(row["id"])
        check(key not in result, "Studio 返回了重复 ID")
        result[key] = row
    return result


def client(origin, token_file):
    url = urlsplit(origin)
    check(url.hostname and not url.username and not url.password and url.path in ("", "/")
          and not url.query and not url.fragment and
          (url.scheme == "https" or (url.scheme == "http" and url.hostname in ("127.0.0.1", "::1"))),
          "请指定 HTTPS Studio 地址，本机开发也可使用 HTTP 回环地址")
    connection = http.client.HTTPSConnection if url.scheme == "https" else http.client.HTTPConnection
    with os.fdopen(os.open(token_file, os.O_RDONLY | os.O_NOFOLLOW | os.O_NONBLOCK), "rb") as f:
        meta = os.fstat(f.fileno())
        check(stat.S_ISREG(meta.st_mode) and not meta.st_mode & 0o077 and meta.st_uid == os.geteuid(),
              "令牌文件须归当前用户且仅本人可读")
        token = f.read(4097).rstrip(b"\r\n")
        check(re.fullmatch(rb"[!-~]{1,4096}", token), "Studio 令牌格式无效")

    def read(path):
        # Fixed read-only endpoints. Never forward the token on a redirect.
        conn = connection(url.hostname, url.port, timeout=15)
        try:
            conn.request("GET", "/api/system/" + path, headers={"satoken": token, "Accept": "application/json"})
            res = conn.getresponse()
            check(res.status == 200, f"Studio 返回 HTTP {res.status}")
            body = res.read(8 * 1024 * 1024 + 1)
            check(len(body) <= 8 * 1024 * 1024, "Studio 单页响应超限")
            envelope = json.loads(body)
            check(isinstance(envelope, dict) and type(envelope.get("code")) is int and envelope["code"] == 0,
                  "Studio 拒绝查询或返回业务错误")
            return envelope["data"]
        finally:
            conn.close()
    return read


def users(read):
    total, records = None, []
    while True:
        page = len(records) // 200 + 1
        data = read(f"users?pageNo={page}&pageSize=200")
        check(isinstance(data, dict) and number(data["pageNo"]) == page and number(data["pageSize"]) == 200)
        count = number(data["total"], 0)
        if total is None:
            total = count
        items = data["records"]
        check(count == total and count <= 100000 and isinstance(items, list)
              and len(items) == min(200, total - len(records)), "Studio 用户分页不完整、数量变动或超过十万")
        records.extend(items)
        if len(records) == total:
            return index(records)


def snapshot(read, roots):
    orgs = index(read("orgs"))
    tenants = index(read("tenants/all"))
    selected = {}
    for key in roots:
        check(key in orgs and (orgs[key]["parentId"] is None or number(orgs[key]["parentId"], 0) == 0),
              "未找到指定的 Studio 根组织")
        tenant = orgs[key]["tenantId"]
        if tenant is not None:
            tenant = number(tenant)
            check(tenant in tenants and number(tenants[tenant]["orgId"]) == key, "租户与根组织不匹配")
            if number(tenants[tenant]["status"], 0) != 1:
                continue
        selected[key] = tenant

    result = []
    for uid, user in sorted(users(read).items()):
        if number(user["status"], 0) != 1 or user.get("orgId") is None:
            continue
        current = number(user["orgId"])
        path = []
        while current:
            check(current in orgs and current not in path and len(path) <= 16,
                  "部门路径缺失、循环或超过 16 级")
            path.append(current)
            parent = orgs[current]["parentId"]
            current = number(parent, 0) if parent is not None else 0
        root = path.pop()
        if root not in selected:
            continue
        # A stale membership during a tenant transfer must never grant access.
        def tenant_id(row):
            return number(row["tenantId"]) if row["tenantId"] is not None else None
        if tenant_id(user) != selected[root] or any(tenant_id(orgs[k]) != selected[root] for k in path):
            continue
        chain = [{"id": f"studio-dept-{k}", "name": name(orgs[k]["orgName"])} for k in reversed(path)]
        # Root-only members must not implicitly belong to a child department.
        department = chain.pop() if chain else {"id": f"studio-dept-{root}", "name": "直属成员"}
        scope = selected[root] or "local"
        result.append(dict(userId=f"studio-{uid}", displayName=name(user.get("nickname") or user["username"]),
                           organizationId=f"studio-org-{scope}-{root}", organizationName=name(orgs[root]["orgName"]),
                           departmentId=department["id"], departmentName=department["name"], ancestors=chain))
    return result


def publish(path, rows, renew):
    payload = (json.dumps(rows, ensure_ascii=False, separators=(",", ":")) + "\n").encode()
    check(not path.is_symlink(), "目标不可为符号链接")
    if path.exists():
        check(path.is_file(), "目录输出必须为普通文件")
        old = path.read_bytes()
        if not renew and payload == old and not path.stat().st_mode & 0o077:
            return False
        previous = json.loads(old)
        check(isinstance(previous, list) and all(
            isinstance(row, dict) and re.fullmatch(r"studio-org-(local|[1-9][0-9]*)-[1-9][0-9]*", row.get("organizationId", ""))
            and not row.get("transferApprover") for row in previous
        ), "检测到其他来源目录或独立审批人，请指定新的专用文件")
    with tempfile.NamedTemporaryFile(dir=path.parent, delete=False) as temp:
        try:
            temp.write(payload)
            temp.flush()
            os.fsync(temp.fileno())
            temp.close()
            os.replace(temp.name, path)
        finally:
            Path(temp.name).unlink(missing_ok=True)
    return True


SYNC_ERRORS = (OSError, http.client.HTTPException, KeyError, TypeError, ValueError, RecursionError)


def timed_out(*_):
    raise DirectoryError("本轮读取超时，未更新目录")


def sync_once(args, roots):
    # Limit both complete reads together. Never interrupt atomic publication.
    if args.timeout_seconds:
        signal.setitimer(signal.ITIMER_REAL, args.timeout_seconds)
    try:
        read = client(args.origin, args.token_file)
        rows = snapshot(read, roots)
        check(rows == snapshot(read, roots), "两次读取结果不一致，未更新目录")
        check(rows or args.allow_empty, "空名单会撤销全部组织授权，需明确指定 --allow-empty")
    finally:
        if args.timeout_seconds:
            signal.setitimer(signal.ITIMER_REAL, 0)
    action = "核验通过，未写入"
    if args.output:
        renew = args.renew_unchanged or args.interval_seconds is not None
        action = "已更新" if publish(args.output, rows, renew) else "无变化"
    print(f"{action}，共 {len(rows)} 位成员", flush=True)


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--origin", required=True)
    parser.add_argument("--token-file", type=Path, required=True)
    parser.add_argument("--root", action="append", required=True, help="Studio 根组织数字 ID，可重复")
    parser.add_argument("--output", type=Path, help="指定专用文件才会写入，省略则仅核验")
    parser.add_argument("--allow-empty", action="store_true", help="允许停用整个目录和现有组织授权")
    parser.add_argument("--renew-unchanged", action="store_true", help="核验成功且内容相同时也原子发布，以续期目录")
    parser.add_argument("--interval-seconds", type=int, help="持续运行，每轮结束后等待 1 到 86400 秒。成功时自动续期")
    parser.add_argument("--timeout-seconds", type=int, help="两次完整读取的总时限，1 到 3600 秒。持续模式默认 60 秒")
    args = parser.parse_args()
    if args.interval_seconds is not None:
        check(args.output and 1 <= args.interval_seconds <= 86400, "持续模式需指定 --output，间隔须为 1 到 86400 秒")
        if args.timeout_seconds is None:
            args.timeout_seconds = 60
    if args.timeout_seconds is not None:
        check(1 <= args.timeout_seconds <= 3600, "读取时限须为 1 到 3600 秒")
        signal.signal(signal.SIGALRM, timed_out)
    check(not args.renew_unchanged or args.output, "续期需指定 --output")
    roots = {number(k) for k in args.root}
    lock = None
    try:
        if args.output:
            check(args.output.resolve() != args.token_file.resolve(), "目录与令牌文件必须分开")
            lock = os.open(args.output.parent, os.O_RDONLY | os.O_DIRECTORY)
            fcntl.flock(lock, fcntl.LOCK_EX | fcntl.LOCK_NB)
        if args.interval_seconds is None:
            return sync_once(args, roots)
        while True:
            try:
                sync_once(args, roots)
            except DirectoryError as exc:
                print(f"同步失败，旧目录权限可能仍有效。{exc}", file=sys.stderr, flush=True)
            except SYNC_ERRORS:
                print("同步失败，旧目录权限可能仍有效。连接、文件或 Studio 数据异常", file=sys.stderr, flush=True)
            time.sleep(args.interval_seconds)
    finally:
        if lock is not None:
            os.close(lock)


if __name__ == "__main__":
    try:
        main()
    except DirectoryError as exc:
        sys.exit(f"同步失败，旧目录权限可能仍有效。{exc}")
    except SYNC_ERRORS:
        # Never echo response bodies, personal details or the authorization header.
        sys.exit("同步失败，旧目录权限可能仍有效。连接、文件或 Studio 数据异常")
