# -*- mode: python ; coding: utf-8 -*-
"""Directory bundle. Never collect uploads, scans, configuration or local tools."""

import sys
from importlib.metadata import distribution
from pathlib import Path

name = 'print_server2.6'
assets = ['logo.ico', 'bootstrap.min.css', 'bootstrap.bundle.min.js', 'LICENSE',
          'config.default.json']
datas = [(file, '.') for file in assets]

# Include the Python license and each installed dependency's license notices.
datas.append((str(Path(sys.base_prefix) / 'LICENSE.txt'), 'licenses/Python'))
for line in (Path(SPECPATH) / 'requirements-win7.txt').read_text().splitlines():
    if '==' not in line:
        continue
    package = line.split('==')[0]
    for file in distribution(package).files:
        if file.name.lower().startswith(('copying', 'license', 'notice')):
            datas.append((str(file.locate()), str(Path('licenses') / package / file.parent)))

# These backends are imported dynamically or used only in a device-specific path.
hiddenimports = ['pystray._win32', 'comtypes.persist', 'comtypes.stream',
                 'win32gui', 'PIL.ImageWin']

# Pythonwin's interactive COM browser and setuptools' package browser are not
# used by the server. Avoid their optional GUI DLLs and development hooks.
a = Analysis([name + '.py'], pathex=[SPECPATH], datas=datas, hiddenimports=hiddenimports,
             excludes=['win32ui', 'pywin', 'pkg_resources'])
# Only CPython and its locked wheels may provide native code. Win7 itself must
# have the Universal C Runtime update; do not copy the build PC's system DLLs.
for dest, source, _ in list(a.binaries):
    if dest.lower().startswith(('api-ms-win-', 'ucrtbase.')):
        a.binaries.remove((dest, source, _))
    elif Path(sys.base_prefix).resolve() not in Path(source).resolve().parents:
        raise ValueError('Unexpected binary outside the build environment: ' + source)
pyz = PYZ(a.pure, a.zipped_data)
exe = EXE(pyz, a.scripts, exclude_binaries=True, name=name, icon='logo.ico',
          upx=False, console=True)
coll = COLLECT(exe, a.binaries, a.zipfiles, a.datas, upx=False, name=name)
