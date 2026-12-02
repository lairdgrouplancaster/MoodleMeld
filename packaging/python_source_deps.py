"""Locate the native sources used to build the python.org release interpreters."""

import platform
import re
import sqlite3
import ssl
import sys
import tarfile
from pathlib import Path
from tkinter import Tcl


# CPython 3.11.9's Mac/BuildScript/build-installer.py, universal2 recipe.
# The Tk patches applied to these sources are in the CPython source archive.
MAC_SOURCES = (
    ("https://github.com/openssl/openssl/releases/download/openssl-3.0.13/openssl-3.0.13.tar.gz",
     "88525753f79d3bec27d2fa7c66aa0b92b3aa9498dafd93d7cfa4b3780cdae313"),
    ("https://downloads.sourceforge.net/project/tcl/Tcl/8.6.13/tcl8.6.13-src.tar.gz",
     "43a1fae7412f61ff11de2cfd05d28cfc3a73762f354a417c62370a54e2caf066"),
    ("https://downloads.sourceforge.net/project/tcl/Tcl/8.6.13/tk8.6.13-src.tar.gz",
     "2e65fa069a23365440a3c56c556b8673b5e32a283800d8d9b257e3f584ce0675"),
    ("https://tukaani.org/xz/xz-5.2.3.tar.gz",
     "71928b357d0a09a12a4b4c5fafca8c31c19b0e7d3b8ebb19622e96f26dbf28cb"),
    ("https://ftp.gnu.org/gnu/ncurses/ncurses-5.9.tar.gz",
     "9046298fb440324c9d4135ecea7879ffed8546dd1b58e59430ea07a4633f563b"),
    ("https://invisible-mirror.net/archives/ncurses/5.9/ncurses-5.9-20120616-patch.sh.bz2",
     "0f2aee875e025ffc2fbed5c7bbb8e352c0db54136fad23920a91d6c17241a2e9"),
    ("https://sqlite.org/2024/sqlite-autoconf-3450100.tar.gz",
     "cd9c27841b7a5932c9897651e20b86c701dd740556989b01ca596fcfa3d49a0a"),
)


def python_native_sources(python_source: Path):
    """Yield archive names and URLs for the interpreter in this build environment."""
    if sys.platform == "win32":
        # The official build tags include CPython's downstream Tcl and Tk patches.
        with tarfile.open(python_source) as archive:
            version = platform.python_version()
            manifest = archive.extractfile(f"Python-{version}/PCbuild/get_externals.bat")
            recipe = manifest.read().decode("utf-8")
        tags = re.findall(r"set libraries=%libraries%\s+([\w.-]+)", recipe)
        openssl_tag = f"openssl-{ssl.OPENSSL_VERSION.split()[1]}"
        tcl_tag = f"tcl-core-{Tcl().eval('info patchlevel')}"
        tcl_matches = any(tag == tcl_tag or tag.startswith(tcl_tag + ".") for tag in tags)
        if openssl_tag not in tags or not tcl_matches:
            raise ValueError("The CPython source recipe does not match this Windows interpreter.")
        for tag in tags:
            yield f"cpython-{tag}.zip", f"https://github.com/python/cpython-source-deps/archive/{tag}.zip"
    elif sys.platform == "darwin":
        versions = (platform.python_version(), Tcl().eval("info patchlevel"),
                    ssl.OPENSSL_VERSION.split()[1], sqlite3.sqlite_version)
        if versions != ("3.11.9", "8.6.13", "3.0.13", "3.45.1"):
            raise ValueError("For the macOS 1.5.0 release use the Python 3.11.9 universal2 installer from python.org.")
        for url, digest in MAC_SOURCES:
            yield url.rsplit("/", 1)[1], url, digest
    else:
        raise ValueError("The desktop downloads are built on Windows and macOS.")
