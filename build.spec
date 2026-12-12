# -*- mode: python ; coding: utf-8 -*-
# PyInstaller 规格（Python 3.8, Windows 64 位, 目标 Win7 SP1+）
# 构建： py -3.8 -m PyInstaller --noconfirm --clean build.spec
# 版本由 gwps_edition.py 决定（build.ps1 会先改写它再打包）：
#   offline → 公文一键排版助手.exe          （单机版，不含联网模块）
#   online  → 公文一键排版助手(联网版).exe   （可在界面开启联网增强）
import os

block_cipher = None

# 读取构建时的版本标记（spec 执行环境 sys.path 不含项目目录，直接读文件而非 import）
import re
_EDITION = "offline"
try:
    with open(os.path.join(SPECPATH, 'gwps_edition.py'), encoding='utf-8') as _f:
        _m = re.search(r'EDITION\s*=\s*["\'](\w+)["\']', _f.read())
        if _m:
            _EDITION = _m.group(1).strip().lower()
except Exception:
    pass

_EXE_NAME = "公文一键排版助手" if _EDITION != "online" else "公文一键排版助手(联网版)"

# v2 起界面只接受"粘贴文字"，不再需要拖拽（tkinterdnd2），去掉可省几 MB 且少一个 Win7 兼容风险
a = Analysis(
    ['gwps_main.py'],
    pathex=['.'],
    binaries=[],
    datas=[('fonts', 'fonts'), ('assets', 'assets')],
    hiddenimports=['gwps_edition', 'win32timezone', 'docx', 'lxml', 'lxml._elementpath',
                   'win32api', 'win32com', 'win32com.client', 'pythoncom', 'pywintypes'],
    hookspath=[],
    runtime_hooks=[],
    # 单机版连 AI 模块都不打包：物理上不可能联网
    excludes=(['matplotlib', 'numpy', 'scipy'] +
              ([] if _EDITION == "online" else ['gwps_ai'])),
    cipher=block_cipher,
    noarchive=False,
)
pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz, a.scripts, a.binaries, a.zipfiles, a.datas, [],
    name=_EXE_NAME,
    debug=False,
    strip=False,
    upx=False,
    console=False,      # 窗口程序
    icon='assets/app.ico',
)
