#!/usr/bin/env bash
# Studio owns sign-in. Keep this Office artifact store separate from Studio file-library drafts.
set -euo pipefail
cd "$(dirname "$0")/.."
# Do not launch a Core binary against the standalone Studio store if the
# paired Studio gateway is absent. Starting the server applies DB migrations.
if [[ ! -f web/scripts/office-oauth.mjs || -f crates/oo-server/migrations/0038_artifact_tenant_isolation.sql ]]; then
    echo '当前源码与 Studio 网关不配套，未启动服务。请使用冻结包配套源码，Core 请使用独立数据目录。' >&2
    exit 1
fi
port="${OFFICE_PORT:-15176}"
backend="${OFFICE_API_PORT:-18789}"
export OFFICE_ORIGIN="${OFFICE_ORIGIN:-http://127.0.0.1:$port}"
export STUDIO_PUBLIC_ORIGIN="${STUDIO_PUBLIC_ORIGIN:-http://127.0.0.1:5175}"
export OFFICE_PORT="$port" OO_API="http://127.0.0.1:$backend"
binary="${OO_SERVER_BIN:-${CARGO_TARGET_DIR:-target}/debug/oo-server}"
unset OO_DATABASE_URL OO_TRUST_USER_HEADER OO_STUDIO_SECRET OO_DIRECTORY_FILE OO_DIRECTORY_REFRESH_SECONDS OO_DIRECTORY_MAX_AGE_SECONDS OO_DIRECTORY_MEMBERS_ONLY OO_ENFORCE_WATERMARK
# The standalone Office deployment must not inherit the Studio draft roster.
if [[ -n "${OFFICE_DIRECTORY_FILE:-}" ]]; then export OO_DIRECTORY_FILE="$OFFICE_DIRECTORY_FILE"; fi
if [[ -n "${OFFICE_DIRECTORY_REFRESH_SECONDS:-}" ]]; then export OO_DIRECTORY_REFRESH_SECONDS="$OFFICE_DIRECTORY_REFRESH_SECONDS"; fi
if [[ -n "${OFFICE_DIRECTORY_MAX_AGE_SECONDS:-}" ]]; then export OO_DIRECTORY_MAX_AGE_SECONDS="$OFFICE_DIRECTORY_MAX_AGE_SECONDS"; fi
export OO_DIRECTORY_MEMBERS_ONLY="${OFFICE_DIRECTORY_MEMBERS_ONLY-0}" OO_ENFORCE_WATERMARK="${OFFICE_ENFORCE_WATERMARK-0}"
if [[ "${1:-}" != --no-build ]]; then
    cargo build --locked -p oo-server --bin oo-server
    (cd web && pnpm build)
fi
export OFFICE_DIST="${OFFICE_DIST:-$PWD/web/apps/editor/dist}"
[[ -x "$binary" && -f "$OFFICE_DIST/index.html" ]] || { echo '缺少构建产物'; exit 1; }
if curl -q -s --max-time 2 "$OO_API/api/health" >/dev/null; then
    echo "请检查 Office 后端端口 $backend 是否被占用"; exit 1
fi
export OO_STUDIO_SECRET="$(openssl rand -hex 32)"
pids=()
paste_dir=""
cleanup() {
    for pid in "${pids[@]}"; do kill "$pid" 2>/dev/null || true; done
    wait || true
    if [[ -n "$paste_dir" ]]; then
        rm -f "$paste_dir/office-paste"
        rmdir "$paste_dir" || true
    fi
}
trap cleanup EXIT
trap 'exit 130' INT TERM
unset OFFICE_WPS_READER
if [[ "$(uname -s)" == Darwin && "$OFFICE_ORIGIN" =~ ^http://(127\.0\.0\.1|localhost):[0-9]+$ && "${OFFICE_WPS_PASTE:-1}" == 1 ]]; then
    paste_dir="$(mktemp -d "${TMPDIR:-/tmp}/office-paste.XXXXXXXX")"
    if swiftc -D OFFICE_PASTE scripts/wps-clipboard.swift -o "$paste_dir/office-paste"; then
        export OFFICE_WPS_READER="$paste_dir/office-paste"
    else
        echo "本机 WPS 图文粘贴不可用，仍可直接导入 DOCX。" >&2
    fi
fi
OO_BIND="127.0.0.1:$backend" OO_DATA_DIR="${OFFICE_DATA_DIR:-.dev-data/office-sso}" "$binary" &
pids+=("$!")
for attempt in {1..120}; do
    kill -0 "${pids[0]}"
    if OO_STUDIO_SECRET= curl -q -fs --max-time 1 "$OO_API/api/health" >/dev/null; then break; fi
    if ((attempt == 120)); then echo 'Office 服务启动超时'; exit 1; fi
    sleep 0.25
done
node web/scripts/office-oauth.mjs &
pids+=("$!")
unset OO_STUDIO_SECRET
echo "Office $OFFICE_ORIGIN · Studio $STUDIO_PUBLIC_ORIGIN"
while kill -0 "${pids[0]}" && kill -0 "${pids[1]}"; do sleep 2; done
exit 1
