"""Source archives for native code and build recipes in the release wheels."""

import sys
from importlib.metadata import version


# The upstream Pillow 13.0.0 Windows and Mac wheel recipes use this mirror.
# Pin its revision so that the archives stay available when Pillow upgrades.
PILLOW_MIRROR = (
    "https://raw.githubusercontent.com/python-pillow/pillow-depends/"
    "93950a8f9ada1165a4ab8c719326d5017e3f6c72"
)
PILLOW_ARCHIVES = (
    "brotli-1.2.0.tar.gz",
    "freetype-2.14.3.tar.gz",
    "harfbuzz-14.5.0.tar.xz",
    "lcms2-2.19.1.tar.gz",
    "libavif-1.4.2.tar.gz",
    "libjpeg-turbo-3.2.0.tar.gz",
    "libpng-1.6.58.tar.gz",
    "libwebp-1.6.0.tar.gz",
    "openjpeg-2.5.4.tar.gz",
    "tiff-4.7.2.tar.gz",
    "xz-5.8.4.tar.gz",
)
MAC_XCB_ARCHIVES = (
    "libxcb-1.17.0.tar.gz",
    "xcb-proto-1.17.0.tar.gz",
    "xorgproto-2025.1.tar.gz",
    "libXau-1.0.12.tar.gz",
    "libpthread-stubs-0.5.tar.gz",
)
NANOBIND_SOURCE = (
    "nanobind-3.1.0.tar.gz",
    "https://files.pythonhosted.org/packages/c7/1f/e28fae715401e8f57400e72aeaff4fde12046d31828164f34f61f0816da8/"
    "nanobind-3.1.0.tar.gz",
    "6661e3dc1434d78781ccf7913442d90361dab395c3424efadb63bbb6ddea7ea3",
)


def native_wheel_sources():
    """Yield archive names, source URLs and any published SHA-256 for the release wheels."""
    for name, expected in (("Pillow", "13.0.0"), ("tkinterdnd2", "0.7.0"),
                           ("zxing-cpp", "3.2.0.post1")):
        installed = version(name)
        if installed != expected:
            raise ValueError(f"Update native source records for {name} {installed} (expected {expected}).")

    for filename in PILLOW_ARCHIVES:
        yield filename, f"{PILLOW_MIRROR}/{filename}"
    yield "zlib-ng-2.3.3.tar.gz", f"{PILLOW_MIRROR}/2.3.3.tar.gz"
    if sys.platform == "darwin":
        for filename in MAC_XCB_ARCHIVES:
            yield filename, f"{PILLOW_MIRROR}/{filename}"

    # The PyPI sdist omits the wheel workflow, its version manifest and its
    # multibuild submodule. libavif's CMake recipes fetch the following codecs.
    yield "Pillow-13.0.0-build.tar.gz", "https://codeload.github.com/python-pillow/Pillow/tar.gz/refs/tags/13.0.0"
    multibuild = "c893f305c6066b6d940e10d3333be8cb27fa3947"
    yield "Pillow-multibuild.tar.gz", f"https://codeload.github.com/multi-build/multibuild/tar.gz/{multibuild}"
    yield "aom-3.14.1.tar.gz", "https://aomedia.googlesource.com/aom/+archive/refs/tags/v3.14.1.tar.gz"
    yield "dav1d-1.5.3.tar.gz", "https://code.videolan.org/videolan/dav1d/-/archive/1.5.3/dav1d-1.5.3.tar.gz"
    libyuv = "644251f252a84bf8ce91ff0aca86a9b16b069ab8"
    yield "libyuv-644251f.tar.gz", f"https://chromium.googlesource.com/libyuv/libyuv/+archive/{libyuv}.tar.gz"

    # TkinterDnD2 ships the Squiblydoo builds plus upstream's older Intel Mac
    # binary. Its PyPI sdist contains the shared libraries, without their C code.
    tkdnd = "f2b256ecf374595fa20005c479655e9fd72889f8"
    yield "tkdnd-2.10.3.tar.gz", f"https://codeload.github.com/Squiblydoo/tkdnd/tar.gz/{tkdnd}"
    yield "tkdnd-2.9.4.tar.gz", "https://codeload.github.com/petasis/tkdnd/tar.gz/refs/tags/tkdnd-release-test-v2.9.4"

    # ZXing-C++'s sdist already includes its Zint source. Its release build
    # (github.com/zxing-cpp/zxing-cpp/actions/runs/45796248538) links nanobind.
    # This PyPI source archive includes nanobind's robin_map headers as well.
    yield NANOBIND_SOURCE
