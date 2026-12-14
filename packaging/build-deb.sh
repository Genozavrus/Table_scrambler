#!/usr/bin/env bash
# Build an architecture-independent .deb for Astra / Debian without requiring dpkg-deb.
# Why ar+tar: the script must also run on macOS (dev machine) where dpkg-deb is often missing.
set -euo pipefail

root="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
pkg_name="table-scrambler"
version="$(awk -F': ' '/^Version:/{print $2; exit}' "${root}/packaging/debian/control")"
arch="all"
out_dir="${root}/dist"
stage="${out_dir}/.deb-stage"
pkg_root="${stage}/${pkg_name}_${version}_${arch}"
deb_path="${out_dir}/${pkg_name}_${version}_${arch}.deb"

rm -rf "${stage}"
mkdir -p "${pkg_root}/DEBIAN" \
         "${pkg_root}/opt/table-scrambler" \
         "${pkg_root}/usr/bin" \
         "${pkg_root}/usr/share/applications" \
         "${pkg_root}/usr/share/doc/${pkg_name}"

# Application payload (no venv, no tests — target machine uses apt packages).
cp "${root}/scrambler.py" "${root}/regions.py" "${root}/gui.py" \
   "${root}/requirements.txt" "${root}/requirements-gui.txt" \
   "${pkg_root}/opt/table-scrambler/"
install -m 0755 "${root}/packaging/table-scrambler.wrapper" \
                "${pkg_root}/usr/bin/table-scrambler"
install -m 0644 "${root}/packaging/table-scrambler.desktop" \
                "${pkg_root}/usr/share/applications/table-scrambler.desktop"
install -m 0644 "${root}/docs/INSTALL-DEB.md" \
                "${pkg_root}/usr/share/doc/${pkg_name}/"
install -m 0644 "${root}/docs/INSTALL-USB.md" \
                "${pkg_root}/usr/share/doc/${pkg_name}/" 2>/dev/null || true

# Debian metadata
cp "${root}/packaging/debian/control" "${pkg_root}/DEBIAN/control"
install -m 0755 "${root}/packaging/debian/postinst" "${pkg_root}/DEBIAN/postinst"

# Installed-Size in KiB (control field expected by apt/dpkg).
size_kb="$(du -sk "${pkg_root}" | awk '{print $1}')"
if grep -q '^Installed-Size:' "${pkg_root}/DEBIAN/control"; then
    sed -i.bak "s/^Installed-Size:.*/Installed-Size: ${size_kb}/" "${pkg_root}/DEBIAN/control"
    rm -f "${pkg_root}/DEBIAN/control.bak"
else
    printf 'Installed-Size: %s\n' "${size_kb}" >> "${pkg_root}/DEBIAN/control"
fi

# Build classic .deb: debian-binary + control.tar.gz + data.tar.gz
build="${stage}/build"
mkdir -p "${build}"
printf '2.0\n' > "${build}/debian-binary"

(
    cd "${pkg_root}/DEBIAN"
    # ustar keeps compatibility with older dpkg on Astra SE 1.7.
    tar --format=ustar -czf "${build}/control.tar.gz" .
)

(
    cd "${pkg_root}"
    tar --format=ustar -czf "${build}/data.tar.gz" \
        --exclude='./DEBIAN' .
)

rm -f "${deb_path}"
(
    cd "${build}"
    ar r "${deb_path}" debian-binary control.tar.gz data.tar.gz
)

rm -rf "${stage}"
echo "Built: ${deb_path}"
ls -lh "${deb_path}"
