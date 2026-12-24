# -*- mode: python ; coding: utf-8 -*-
"""Windowless portable launcher built with the same locked Win7 toolchain."""

import sys
from pathlib import Path

a = Analysis(['launcher.py'], pathex=[SPECPATH],
             excludes=['win32ui', 'pywin', 'pkg_resources'])
for dest, source, _ in list(a.binaries):
    if dest.lower().startswith(('api-ms-win-', 'ucrtbase.')):
        a.binaries.remove((dest, source, _))
    elif Path(sys.base_prefix).resolve() not in Path(source).resolve().parents:
        raise ValueError('Unexpected binary outside the build environment: ' + source)
pyz = PYZ(a.pure, a.zipped_data)
exe = EXE(pyz, a.scripts, a.binaries, a.zipfiles, a.datas,
          name='LanPrinting', icon='logo.ico', upx=False, console=False)
