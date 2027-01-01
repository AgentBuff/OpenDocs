#!/bin/sh
# Studio supplies the existing secret. Never select a different bundle implicitly.
set -eu
: "${OO_STUDIO_SECRET:?请在持有原 OO_STUDIO_SECRET 的 Studio 环境启动}"
unset CDPATH
cd "$(OO_STUDIO_SECRET= dirname "$0")/.."
unset OO_TRUST_USER_HEADER OO_DATABASE_URL
if [ "$#" -ne 2 ] || [ "$1" != "--bundle" ]; then
    echo "用法：sh scripts/start-studio-docs-v36.sh --bundle docs-v36-p1-NN" >&2
    exit 2
fi
case "$2" in
  docs-v36-p1-[0-9][0-9]) bundle=".dev-data/$2" ;;
  *) echo "无效的 v36 制品名称" >&2; exit 2 ;;
esac
if [ ! -x "$bundle/oo-server" ]; then
    echo "缺少可执行的 v36 oo-server" >&2
    exit 2
fi
export OO_BIND=127.0.0.1:18787
# Do not infer or reuse the directory of a frozen Studio release.
case "${OO_STUDIO_V36_DATA_DIR:-}" in
  /*) OO_DATA_DIR="$OO_STUDIO_V36_DATA_DIR" ;;
  *) echo "请显式指定已验收的 OO_STUDIO_V36_DATA_DIR 绝对路径" >&2; exit 2 ;;
esac
export OO_DATA_DIR
OO_STUDIO_SECRET= python3 -I scripts/upgrade-studio-docs.py "$OO_DATA_DIR" \
    --schema-version 36 --verify --port "${OO_BIND##*:}" --bin-dir "$bundle"
exec "$bundle/oo-server"
