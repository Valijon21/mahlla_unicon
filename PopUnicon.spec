# -*- mode: python ; coding: utf-8 -*-
"""
╔══════════════════════════════════════════════════════════════╗
║  Popdata Unicon — Professional Build Spec                    ║
║  Windows 8 / 10 / 11 mos keluvchi                            ║
║  PyInstaller --onefile build konfiguratsiyasi                ║
╚══════════════════════════════════════════════════════════════╝
"""
import sys
import os
from PyInstaller.utils.hooks import collect_all, collect_submodules

# ─── Collect all necessary packages ───
datas = []
binaries = []
hiddenimports = []

# Core hidden imports — barcha kerakli modullar
CORE_HIDDEN = [
    # openpyxl — Excel read/write
    'openpyxl',
    'openpyxl.cell._writer',
    'openpyxl.workbook.workbook',

    # pynput — global keyboard listener (Windows-specific backends)
    'pynput',
    'pynput.keyboard',
    'pynput.keyboard._win32',
    'pynput.mouse._win32',
    'pynput._util',
    'pynput._util.win32',

    # pandas internals
    'pandas',
    'pandas._libs',
    'pandas._libs.tslibs',
    'pandas._libs.tslibs.timedeltas',
    'pandas._libs.tslibs.nattype',
    'pandas._libs.tslibs.np_datetime',

    # tkinter (included with Python, but ensure all submodules)
    'tkinter',
    'tkinter.ttk',
    'tkinter.filedialog',
    'tkinter.messagebox',

    # csv, threading, queue — standard lib (usually auto-detected)
    'csv',
    'threading',
    'queue',
    'dataclasses',
    'enum',
    'winsound',

    # colorama (if used anywhere)
    'colorama',

    # Windows-specific
    'ctypes',
    'ctypes.wintypes',
]

hiddenimports.extend(CORE_HIDDEN)

# ─── Collect full packages (selenium + websocket dependencies) ───
COLLECT_PACKAGES = [
    'selenium',
    'trio',
    'trio_websocket',
    'outcome',
    'certifi',          # SSL sertifikatlar — HTTPS saytlar uchun
    'urllib3',
    'websocket',
]

for pkg in COLLECT_PACKAGES:
    try:
        tmp_ret = collect_all(pkg)
        datas += tmp_ret[0]
        binaries += tmp_ret[1]
        hiddenimports += tmp_ret[2]
    except Exception:
        pass

# ─── Collect submodules ───
for pkg in ['selenium', 'pynput']:
    try:
        hiddenimports += collect_submodules(pkg)
    except Exception:
        pass

# Remove duplicates
hiddenimports = list(set(hiddenimports))

# ─── Icon file ───
icon_file = None
for candidate in ['sysone.ico', 'app.ico', 'icon.ico', 'popdata.ico']:
    if os.path.exists(candidate):
        icon_file = candidate
        break

# ─── Version info ───
version_file = 'version_info.txt' if os.path.exists('version_info.txt') else None

# ═══════════════════════════════════════════════════════
#  Analysis
# ═══════════════════════════════════════════════════════
a = Analysis(
    ['PopUnicon_yordamchi.py'],
    pathex=['.'],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        # Keraksiz katta modullarni chiqarib tashlash (exe hajmini kamaytirish)
        'matplotlib',
        'numpy.random._examples',
        'scipy',
        'PIL',
        'IPython',
        'jupyter',
        'notebook',
        'pytest',
        'unittest',
        'test',
        '_pytest',
    ],
    noarchive=False,
    optimize=1,  # Bytecode optimizatsiya
)

pyz = PYZ(a.pure)

# ═══════════════════════════════════════════════════════
#  EXE — Single file, No console
# ═══════════════════════════════════════════════════════
exe_kwargs = dict(
    name='Popdata Unicon Mahalla',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[
        'vcruntime140.dll',
        'python3.dll',
        'ucrtbase.dll',
        'api-ms-win-*.dll',
    ],
    console=False,                     # GUI dastur — konsol yo'q
    disable_windowed_traceback=False,   # Xatolarni ko'rish imkoniyati
    argv_emulation=False,
    target_arch=None,                  # x86 va x64 mos
    codesign_identity=None,
    entitlements_file=None,
    # Windows manifest — DPI awareness + Win8/10/11 compatibility
    manifest="""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<assembly xmlns="urn:schemas-microsoft-com:asm.v1" manifestVersion="1.0">
  <assemblyIdentity
    version="10.0.0.0"
    processorArchitecture="*"
    name="PopdataUnicon.Mahalla"
    type="win32"/>
  <description>Popdata Unicon — Mahalla.ijro.uz Avto-yordamchi</description>

  <!-- Windows versiya mosligi -->
  <compatibility xmlns="urn:schemas-microsoft-com:compatibility.v1">
    <application>
      <!-- Windows 8 -->
      <supportedOS Id="{4a2f28e3-53b9-4441-ba9c-d69d4a4a6e38}"/>
      <!-- Windows 8.1 -->
      <supportedOS Id="{1f676c76-80e1-4239-95bb-83d0f6d0da78}"/>
      <!-- Windows 10 / 11 -->
      <supportedOS Id="{8e0f7a12-bfb3-4fe8-b9a5-48fd50a15a9a}"/>
    </application>
  </compatibility>

  <!-- DPI Awareness — baland aniqlikdagi ekranlar uchun -->
  <application xmlns="urn:schemas-microsoft-com:asm.v3">
    <windowsSettings>
      <dpiAware xmlns="http://schemas.microsoft.com/SMI/2005/WindowsSettings">true/pm</dpiAware>
      <dpiAwareness xmlns="http://schemas.microsoft.com/SMI/2016/WindowsSettings">PerMonitorV2,PerMonitor,System</dpiAwareness>
    </windowsSettings>
  </application>

  <!-- UAC — admin huquqi talab qilinmaydi -->
  <trustInfo xmlns="urn:schemas-microsoft-com:asm.v3">
    <security>
      <requestedPrivileges>
        <requestedExecutionLevel level="asInvoker" uiAccess="false"/>
      </requestedPrivileges>
    </security>
  </trustInfo>

  <!-- Common Controls v6 (modern UI) -->
  <dependency>
    <dependentAssembly>
      <assemblyIdentity
        type="win32"
        name="Microsoft.Windows.Common-Controls"
        version="6.0.0.0"
        processorArchitecture="*"
        publicKeyToken="6595b64144ccf1df"
        language="*"/>
    </dependentAssembly>
  </dependency>
</assembly>""",
)

# Icon va version info qo'shish (agar mavjud bo'lsa)
if icon_file:
    exe_kwargs['icon'] = [icon_file]
if version_file:
    exe_kwargs['version'] = version_file

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    **exe_kwargs,
)
