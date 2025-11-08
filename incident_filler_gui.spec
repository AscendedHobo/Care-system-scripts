# PyInstaller spec file for Incident Filler GUI
# Builds a single-file, windowed executable and bundles sample docs.

block_cipher = None

import sys
from PyInstaller.utils.hooks import collect_submodules

hiddenimports = collect_submodules('docx')

a = Analysis(
    ['incident_filler_gui.py'],
    pathex=[],
    binaries=[],
    datas=[
        ('Incident Report Blank format.docx', '.'),
        ('readme/INCIDENT_FILLER.md', 'readme'),
    ],
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)
pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='IncidentFiller',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='IncidentFiller'
)

