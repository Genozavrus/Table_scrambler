# Builder image for AppImage (run via packaging/build-appimage.sh).
FROM ubuntu:24.04

ENV DEBIAN_FRONTEND=noninteractive
RUN apt-get update -qq \
 && apt-get install -y -qq \
      python3 python3-pip python3-venv python3-dev \
      libgl1 libglib2.0-0 libxkbcommon0 libdbus-1-3 \
      libxcb-xinerama0 libxcb-cursor0 libfontconfig1 \
      fonts-dejavu-core \
      wget file desktop-file-utils binutils ca-certificates \
 && rm -rf /var/lib/apt/lists/*

WORKDIR /build
