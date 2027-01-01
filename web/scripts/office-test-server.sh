#!/bin/sh
set -eu
umask 077
work=$(mktemp -d "${TMPDIR:-/tmp}/oo-office-tests.XXXXXXXX")
trap 'rm -rf -- "$work"' EXIT
trap 'exit 143' TERM
trap 'exit 130' INT
unset OO_DATABASE_URL OO_STORAGE_KEY_FILE OO_STUDIO_SECRET OO_TRUST_USER_HEADER
export OO_DATA_DIR="$work/data"
export OO_DIRECTORY_FILE=web/apps/editor/e2e/support/directory.json
export OO_BIND=127.0.0.1:8788
cargo run --locked -p oo-server --bin oo-server
