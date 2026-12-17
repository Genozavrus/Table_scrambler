# Builder image for AppImage (run via packaging/build-appimage.sh).
# python:3.12-bookworm already has Python; fewer apt packages to fetch.
FROM python:3.12-bookworm

ENV DEBIAN_FRONTEND=noninteractive
RUN set -eux; \
    for i in 1 2 3; do \
      apt-get update -qq && break || sleep 5; \
    done; \
    apt-get install -y -qq --no-install-recommends \
      python3-dev \
      libgl1 libglib2.0-0 libxkbcommon0 libdbus-1-3 \
      libxcb-xinerama0 libxcb-cursor0 libfontconfig1 \
      fonts-dejavu-core \
      wget file desktop-file-utils binutils ca-certificates \
    && rm -rf /var/lib/apt/lists/*

WORKDIR /build
