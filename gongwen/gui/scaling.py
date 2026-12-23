'''界面自适应缩放：按屏幕可用逻辑分辨率计算缩放系数，并统一作用于字体、QSS 与控件尺寸。

设计基准为 1920×1040（1080p 减去任务栏后的可用区域），采用阻尼映射避免小屏过度压缩、
大屏过度放大；Qt 的高 DPI 属性已处理物理像素比，因此这里以「逻辑分辨率」为准，
不会与 Windows 显示缩放叠加成双倍放大。用户可在「视图 → 界面缩放」里手动覆盖，
选择会写入 QSettings，重新启动后保留。
'''

from __future__ import annotations
import re
from typing import Optional
from PyQt5.QtCore import QSettings
from PyQt5.QtGui import QFont, QScreen
from PyQt5.QtWidgets import QApplication

BASE_WIDTH = 1920
BASE_HEIGHT = 1040
MIN_SCALE = 0.70
MAX_SCALE = 1.30
DAMPING = 0.75
SETTINGS_ORG = 'GongwenStudio'
SETTINGS_APP = 'PaiBanWorkbench'
SETTINGS_KEY = 'ui/scale'
AUTO = 'auto'
MANUAL_OPTIONS = (0.80, 0.90, 1.00, 1.10, 1.25, 1.50)

_PX_RE = re.compile(r'(?<![\w.-])(\d+(?:\.\d+)?)px')


def clamp(value: float, low: float=MIN_SCALE, high: float=MAX_SCALE) -> float:
    return max(low, min(high, value))


def auto_scale(screen: Optional[QScreen]=None) -> float:
    '''根据屏幕可用区域计算推荐缩放系数（1.0 对应 1920×1040）。'''

    app = QApplication.instance()
    if screen is None and app is not None:
        screen = app.primaryScreen()
    if screen is None:
        return 1.0
    geom = screen.availableGeometry()
    if geom.width() <= 0 or geom.height() <= 0:
        return 1.0
    ratio = min(geom.width() / BASE_WIDTH, geom.height() / BASE_HEIGHT)
    return round(clamp(1.0 + (ratio - 1.0) * DAMPING), 2)


def scale_mode() -> str:
    try:
        return str(QSettings(SETTINGS_ORG, SETTINGS_APP).value(SETTINGS_KEY, AUTO))
    except Exception:
        return AUTO


def set_scale_mode(value: str) -> None:
    try:
        QSettings(SETTINGS_ORG, SETTINGS_APP).setValue(SETTINGS_KEY, value)
    except Exception:
        pass


def preferred_scale(screen: Optional[QScreen]=None) -> float:
    '''读取用户设置；自动模式则按当前屏幕计算。'''

    mode = scale_mode()
    if mode != AUTO:
        try:
            return round(clamp(float(mode)), 2)
        except (TypeError, ValueError):
            pass
    return auto_scale(screen)


def current_scale() -> float:
    app = QApplication.instance()
    if app is not None:
        try:
            value = app.property('uiScale')
            if value:
                return float(value)
        except (TypeError, ValueError):
            pass
    return 1.0


def set_scale(scale: float) -> float:
    '''把当前缩放系数写入 QApplication，并同步全局默认字体。'''

    scale = round(clamp(float(scale)), 2)
    app = QApplication.instance()
    if app is not None:
        app.setProperty('uiScale', scale)
        font = QFont(app.font())
        font.setPointSize(max(8, int(round(10 * scale))))
        app.setFont(font)
    return scale


def scaled(value: float, scale: Optional[float]=None) -> int:
    '''把基准像素值按缩放系数换算成整数像素（最小 1）。'''

    factor = current_scale() if scale is None else scale
    result = int(round(value * factor))
    return 1 if value > 0 and result < 1 else result


def scaled_font_size(base: int, scale: Optional[float]=None, minimum: int=7) -> int:
    return max(minimum, int(round(base * (current_scale() if scale is None else scale))))


def scale_qss(qss: str, scale: Optional[float]=None) -> str:
    '''按缩放系数整体缩放 QSS 中的 px 数值，0px 保持 0px，非零边框至少 1px。'''

    factor = current_scale() if scale is None else scale
    if abs(factor - 1.0) < 0.001:
        return qss

    def _replace(match: 're.Match[str]') -> str:
        base = float(match.group(1))
        if base == 0:
            return '0px'
        result = base * factor
        if result < 1.0:
            result = 1.0
        return f'{int(round(result))}px'

    return _PX_RE.sub(_replace, qss)


def available_size(screen: Optional[QScreen]=None):
    app = QApplication.instance()
    if screen is None and app is not None:
        screen = app.primaryScreen()
    if screen is None:
        return 1920, 1040
    geom = screen.availableGeometry()
    return max(320, geom.width()), max(240, geom.height())
