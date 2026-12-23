"""直接运行恢复后的排版工作台源码（复用从安装包提取的运行时依赖）。"""
import os
import sys
from pathlib import Path

HERE = Path(__file__).resolve().parent
BASE = HERE.parent
for candidate in (BASE / 'extracted' / 'pyz_modules', BASE / 'runtime_deps'):
    if candidate.is_dir():
        runtime = candidate
        break
else:
    runtime = None

if runtime is not None:
    sys.path.insert(0, str(runtime))
    plugins = runtime / 'PyQt5' / 'Qt5' / 'plugins' / 'platforms'
    if plugins.is_dir():
        os.environ.setdefault('QT_QPA_PLATFORM_PLUGIN_PATH', str(plugins))
sys.path.insert(0, str(HERE))
sys.path.insert(0, str(HERE / 'packaging'))

from entry import main

if __name__ == '__main__':
    raise SystemExit(main())
