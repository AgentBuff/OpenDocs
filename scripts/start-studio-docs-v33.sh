#!/bin/sh
# Run from the Studio service manager with its existing secret in the environment.
set -eu
: "${OO_STUDIO_SECRET:?请在持有原 OO_STUDIO_SECRET 的 Studio 环境启动}"
unset CDPATH
cd "$(OO_STUDIO_SECRET= dirname "$0")/.."
unset OO_TRUST_USER_HEADER OO_DATABASE_URL
bundle=studio-v33-37
if [ "$#" -ne 0 ]; then
    if [ "$#" -ne 2 ] || [ "$1" != "--bundle" ]; then
        echo "用法：sh scripts/start-studio-docs-v33.sh [--bundle docs-v33-p1-NN]" >&2
        exit 2
    fi
    case "$2" in
      docs-v33-p1-[0-9][0-9]) bundle="$2" ;;
      *) echo "无效的 v33 制品名称" >&2; exit 2 ;;
    esac
fi
if [ ! -x ".dev-data/$bundle/oo-server" ]; then
    echo "缺少可执行的 v33 oo-server" >&2
    exit 2
fi
export OO_BIND=127.0.0.1:18787
OO_DATA_DIR="$PWD/../agentbuff-studio/data/office-dev/docs"
export OO_DATA_DIR
OO_STUDIO_SECRET= python3 -I scripts/upgrade-studio-docs.py "$OO_DATA_DIR" \
    --verify --port "${OO_BIND##*:}" --bin-dir ".dev-data/$bundle"
exec ".dev-data/$bundle/oo-server"
