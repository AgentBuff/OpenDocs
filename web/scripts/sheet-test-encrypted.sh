#!/bin/sh
# Invoked by playwright.sheets.config.ts in the Office root. Do not reuse
# a local database, mounted production key, or a fixed test key.
set -eu
umask 077
work=$(mktemp -d "${TMPDIR:-/tmp}/oo-sheets-encrypted.XXXXXXXX")
trap 'rm -rf -- "$work"' EXIT
trap 'exit 143' TERM
trap 'exit 130' INT
unset OO_DATABASE_URL
export OO_DATA_DIR="$work/data"
export OO_STORAGE_KEY_FILE="$work/test.key"
export OO_DIRECTORY_FILE=web/apps/editor/e2e/support/directory.json
export OO_BIND=127.0.0.1:8788
node -e 'require("node:fs").writeFileSync(process.env.OO_STORAGE_KEY_FILE, require("node:crypto").randomBytes(64), {flag:"wx",mode:0o600})'
cargo run --locked -p oo-server --features encrypted-storage --bin oo-server
