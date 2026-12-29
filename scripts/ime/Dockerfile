FROM debian:bookworm-slim
ENV DEBIAN_FRONTEND=noninteractive
RUN apt-get -o Acquire::Retries=2 update && apt-get -o Acquire::Retries=2 install -y --no-install-recommends \
 chromium dbus-x11 xauth xvfb xdotool openbox fonts-noto-cjk fonts-noto-color-emoji \
 fcitx5 fcitx5-chinese-addons fcitx5-frontend-gtk3 fcitx5-module-xorg fcitx5-module-quickphrase \
 nodejs x11-utils imagemagick && rm -rf /var/lib/apt/lists/*
RUN useradd -m tester
USER tester
ENV DISPLAY=:99 LANG=C.UTF-8 XMODIFIERS=@im=fcitx GTK_IM_MODULE=fcitx QT_IM_MODULE=fcitx XDG_RUNTIME_DIR=/tmp/ime
COPY --from=node:24-bookworm-slim /usr/local/bin/node /usr/local/bin/node
CMD ["sleep","infinity"]
