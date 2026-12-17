#!/usr/bin/env bash
# Build a Linux AppImage (x86_64) via Docker — usable on Ubuntu desktops.
# Why Docker: AppImage must be an ELF Linux binary; this Mac is not Linux.
set -euo pipefail

ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
IMAGE="table-scrambler-appimage-builder:ubuntu24"
PLATFORM="${APPIMAGE_PLATFORM:-linux/amd64}"

cd "${ROOT}"
docker build --platform "${PLATFORM}" \
  -t "${IMAGE}" \
  -f packaging/appimage/Dockerfile \
  packaging/appimage

docker run --rm --platform "${PLATFORM}" \
  -v "${ROOT}:/build" \
  -w /build \
  "${IMAGE}" \
  bash /build/packaging/appimage/build-inside.sh

echo
echo "Готово. Файл в dist/:"
ls -lh "${ROOT}/dist"/Table_scrambler-*.AppImage
