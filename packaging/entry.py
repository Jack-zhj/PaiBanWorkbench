'''PyInstaller 入口：打包后双击直接进入图形界面，不依赖本机 Python 环境。

python packaging/entry.py                  # 正常启动界面（打包后的 .exe 即走这里）
python packaging/entry.py 文档.docx        # 直接打开 doc / docx / txt 并重新排版
python packaging/entry.py --self-test 报告.json   # 离屏自检（构建后验证打包产物）

构建免安装版 exe（仓库根目录）：
    python -m PyInstaller --noconfirm --clean packaging/build_exe.spec
'''

from __future__ import annotations
import os
import sys

def _run_self_test(report_path: str) -> int:
    '''离屏跑一遍三模块的「载入示例 → 生成 docx」，把结果写入报告文件。'''

    if sys.platform != 'win32':
        os.environ.setdefault('QT_QPA_PLATFORM', 'offscreen')
    import faulthandler
    faulthandler.enable()
    import json
    import tempfile
    import traceback
    from pathlib import Path
    from PyQt5.QtWidgets import QApplication, QMessageBox
    for name in ('warning', 'critical', 'information', 'question'):
        setattr(QMessageBox, name, staticmethod((lambda *a, **k: QMessageBox.Ok)))
    from gongwen import __version__, modules
    from gongwen.gui.window import (MainWindow, examples_dir, is_frozen)
    report = {'version': __version__, 'frozen': is_frozen(), 'python': sys.version.split()[0], 'executable': sys.executable, 'examples_dir': str(examples_dir()), 'modules': [], 'ok': True}
    tmp = Path(tempfile.mkdtemp(prefix='gongwen-selftest-'))
    app = QApplication.instance() or QApplication(['gongwen-selftest'])
    preview_dir = tmp / 'preview'
    output_dir = tmp / 'output'
    try:
        window = MainWindow(output_dir=output_dir, preview_dir=preview_dir)
        for module in modules.available():
            entry = {'module': module.key, 'label': module.short_label}
            window.switch_module(module.key, announce=False)
            sample = module.samples[0] if module.samples else ''
            entry['sample'] = sample
            sample_path = examples_dir() / sample
            if not sample_path.is_file():
                raise FileNotFoundError(f'示例未打包进产物：{sample_path}')
            if not window.open_text_file(sample_path):
                raise RuntimeError(f'打开示例失败：{sample_path}')
            target = output_dir / f'{module.key}_排版.docx'
            preview_result = window.preview()
            if preview_result is None or not window.preview_valid:
                raise RuntimeError(f'预览失败：{module.key}')
            preview_path = Path(preview_result.path)
            if not preview_path.is_file() or preview_path.parent.resolve() != preview_dir.resolve():
                raise RuntimeError(f'预览文件未写入临时目录：{preview_path}')
            if target.exists():
                raise RuntimeError(f'预览阶段不应写入目标位置：{target}')
            preview_doc = window.preview_document
            pages = len(preview_doc.pages) if preview_doc is not None else 0
            if pages <= 0:
                raise RuntimeError(f'逐页预览为空：{module.key}')
            saved = window.save_to(target)
            if saved is None or not target.is_file():
                raise RuntimeError(f'保存失败：{module.key}')
            if preview_path.read_bytes() != target.read_bytes():
                raise RuntimeError(f'保存内容与预览不一致：{module.key}')
            entry.update(output=target.name, preview=preview_path.name, pages=pages, bytes=target.stat().st_size, paragraphs=preview_result.paragraph_count, warnings=list(preview_result.warnings))
            report['modules'].append(entry)
            continue
        window.close()
        app.processEvents()
    except Exception:
        report['ok'] = False
        report['error'] = traceback.format_exc()
    try:
        import shutil
        shutil.rmtree(tmp, ignore_errors=True)
    except OSError:
        pass
    Path(report_path).write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding='utf-8')
    return 0 if report['ok'] else 1

def main() -> int:
    args = sys.argv[1:]
    if '--self-test' in args:
        index = args.index('--self-test')
        report = args[index + 1] if index + 1 < len(args) else 'gongwen-selftest.json'
        return _run_self_test(report)
    from gongwen.gui.app import main as gui_main
    return gui_main(args)

if __name__ == '__main__':
    raise SystemExit(main())
