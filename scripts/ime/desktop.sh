#!/bin/sh
# Run inside a disposable, network-isolated desktop. No host X server or clipboard.
set -eu
umask 077
mkdir -p "$HOME/.config/fcitx5"
printf '%s' "$DBUS_SESSION_BUS_ADDRESS" > "$XDG_RUNTIME_DIR/bus"
cat > "$HOME/.config/fcitx5/profile" <<'CONFIG'
[Groups/0]
Name=Default
Default Layout=us
DefaultIM=pinyin

[Groups/0/Items/0]
Name=keyboard-us
Layout=

[Groups/0/Items/1]
Name=pinyin
Layout=

[GroupOrder]
0=Default
CONFIG
Xvfb "$DISPLAY" -screen 0 1560x1050x24 -nolisten tcp >/tmp/x.log 2>&1 &
for i in $(seq 1 100); do xdpyinfo >/dev/null 2>&1 && break; sleep .05; done
xdpyinfo >/dev/null
openbox >/tmp/wm.log 2>&1 &
# The first remote call activates Fcitx5 through the session bus.
for i in $(seq 1 100); do fcitx5-remote -n 2>/dev/null | grep -q . && break; sleep .05; done
chromium --version
dpkg-query -W fcitx5 fcitx5-chinese-addons fcitx5-frontend-gtk3
# Launch at connect time so Playwright can restrict network forwarding
# to the one temporary gateway selected by the test.
exe=$(node -p 'require("/tmp/pw").chromium.executablePath()')
mkdir -p "$(dirname "$exe")"
cat > "$exe" <<'WRAPPER'
#!/bin/sh
exec /usr/bin/chromium --ozone-platform=x11 --gtk-version=3 --disable-gpu "$@"
WRAPPER
chmod 700 "$exe"
exec node /tmp/pw/cli.js run-server --host 127.0.0.1 --port 0 --path "/$(cat /proc/sys/kernel/random/uuid)"
