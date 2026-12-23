# -*- mode: python ; coding: utf-8 -*-
'''排版工作台免安装版（单文件）打包配置。

用法（仓库根目录）：
    python -m PyInstaller --noconfirm --clean packaging/build_exe.spec
产物：dist/排版工作台_v0.6.1_免安装版.exe
'''
import os
import sys
from pathlib import Path
from PyInstaller.config import CONF
from PyInstaller.utils.hooks import collect_data_files

ROOT = Path(SPECPATH).parent
VERSION = '0.6.1'

# 隔离环境中其它 vendor Python 的 Qt 冲突：强制 PyInstaller 子进程优先使用当前解释器的 site-packages
LOCAL_SITE = os.path.join(sys.prefix, 'Lib', 'site-packages')
if os.path.isdir(LOCAL_SITE) and LOCAL_SITE not in CONF['pathex']:
    CONF['pathex'].insert(0, LOCAL_SITE)

datas = [
    (str(ROOT / 'assets'), 'assets'),
    (str(ROOT / 'examples'), 'examples'),
]
datas += collect_data_files('docx')

# 显式打包 Qt 平台/样式/图像插件（PyInstaller 的 Qt 探测在部分环境下会漏掉插件目录）
try:
    import PyQt5
    qt_plugins = Path(PyQt5.__file__).resolve().parent / 'Qt5' / 'plugins'
    for sub in ('platforms', 'styles', 'imageformats', 'iconengines', 'platformthemes', 'bearer'):
        folder = qt_plugins / sub
        if folder.is_dir():
            for dll in folder.glob('*.dll'):
                datas.append((str(dll), os.path.join('PyQt5', 'Qt5', 'plugins', sub)))
except ImportError:
    pass

a = Analysis(
    [str(ROOT / 'packaging' / 'entry.py')],
    pathex=[str(ROOT)],
    binaries=[],
    datas=datas,
    hiddenimports=[],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(a.pure)
exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name=f'排版工作台_v{VERSION}_免安装版',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=bool(os.environ.get('PB_CONSOLE')),
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=str(ROOT / 'assets' / 'app.ico'),
)
