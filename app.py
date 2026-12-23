import bisect
import ctypes
import heapq
import json
import os
import sys
import threading
import time
from collections import OrderedDict
from pathlib import Path

# Windows 11/10 のダークモード自動追従を無効化し、常にライトモードで起動する
if sys.platform == "win32":
    os.environ.setdefault("QT_QPA_PLATFORM", "windows:darkmode=0")
    import winreg
else:
    winreg = None

# PyMuPDF 1.24+ の新APIを優先し、旧バージョンとの互換性も維持
try:
    import pymupdf as fitz
except ImportError:
    import fitz

from PyQt6.QtCore import (
    Qt, QTimer, QRect, QRectF, QPointF, QSize, QEvent, QUrl,
    QThread, pyqtSignal, QSettings
)
from PyQt6.QtGui import (
    QPixmap, QImage, QPainter, QPainterPath, QAction, QKeySequence,
    QIcon, QColor, QPen, QBrush, QPalette, QFont, QLinearGradient,
    QPageLayout, QPageSize
)
from PyQt6.QtNetwork import QLocalServer, QLocalSocket
from PyQt6.QtPrintSupport import (
    QPrinter, QPrinterInfo, QPrintDialog, QAbstractPrintDialog, QPrintPreviewWidget
)
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QToolBar, QFileDialog, QScrollArea,
    QWidget, QVBoxLayout, QHBoxLayout, QLabel, QMessageBox, QSplitter,
    QTreeWidget, QTreeWidgetItem, QSpinBox, QComboBox, QLineEdit,
    QPushButton, QFrame, QStackedWidget, QDialog, QProgressDialog,
    QInputDialog, QSizePolicy, QToolButton, QStatusBar, QTabWidget,
    QRadioButton, QButtonGroup
)

APP_NAME = "PdfViewMiya"
APP_VERSION = "v2.0.0"
ORG_NAME = "MiyaTools"
PROG_ID = "PdfViewMiya.Document"
IPC_SERVER_NAME = "PdfViewMiya_SingleInstance_v1"

MIN_ZOOM = 0.1
MAX_ZOOM = 5.0
DEFAULT_ZOOM = 1.5
ZOOM_PRESETS = [25, 50, 75, 100, 125, 150, 200, 300, 400]

# 単一ページ描画時の最大ピクセル数上限（巨大図面の高倍率拡大でのOOM防止）
MAX_RENDER_PIXELS = 48_000_000

# 標準用紙サイズ一覧 (幅mm, 高さmm, 名称) ※短辺 <= 長辺で格納
PAPER_SIZES_MM = [
    (841.0, 1189.0, "A0"),
    (594.0, 841.0, "A1"),
    (420.0, 594.0, "A2"),
    (297.0, 420.0, "A3"),
    (210.0, 297.0, "A4"),
    (148.0, 210.0, "A5"),
    (257.0, 364.0, "B4"),
    (182.0, 257.0, "B5"),
    (215.9, 279.4, "Letter"),
    (215.9, 355.6, "Legal"),
]


def get_resource_path(relative_path: str) -> str:
    """PyInstaller実行時と通常Python実行時の双方でリソースパスを解決する"""
    base_dir = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base_dir, relative_path)


def format_paper_size(width_pt: float, height_pt: float, rotation: int = 0) -> str:
    """PDFポイント寸法と回転角度から用紙規格・向き・mm寸法の表記を生成する"""
    if rotation % 180 != 0:
        width_pt, height_pt = height_pt, width_pt
    w_mm = width_pt * 25.4 / 72.0
    h_mm = height_pt * 25.4 / 72.0
    short_side, long_side = (w_mm, h_mm) if w_mm <= h_mm else (h_mm, w_mm)
    orientation = "縦" if h_mm >= w_mm else "横"

    paper_name = None
    for std_short, std_long, name in PAPER_SIZES_MM:
        if abs(short_side - std_short) <= 4.0 and abs(long_side - std_long) <= 4.0:
            paper_name = name
            break

    if paper_name:
        return f"{paper_name} {orientation} ({w_mm:.0f} × {h_mm:.0f} mm)"
    return f"{w_mm:.0f} × {h_mm:.0f} mm ({orientation})"


def normalize_file_arg(arg: str) -> str | None:
    """コマンドライン引数やURLから実在するファイルパスを正規化して返す"""
    if not arg:
        return None
    cleaned = arg.strip().strip('"').strip("'")
    if not cleaned:
        return None
    if cleaned.lower().startswith("file://"):
        cleaned = QUrl(cleaned).toLocalFile()
    if not cleaned:
        return None
    try:
        resolved = os.path.abspath(cleaned)
    except OSError:
        return None
    if os.path.isfile(resolved):
        return resolved
    return None


def apply_windows_light_titlebar(window: QWidget):
    """Windows 11/10 のタイトルバーを確実にライトモードに固定する"""
    if sys.platform != "win32":
        return
    try:
        from ctypes import wintypes
        hwnd = int(window.winId())
        value = ctypes.c_int(0)
        dwmapi = ctypes.windll.dwmapi
        dwm_set = dwmapi.DwmSetWindowAttribute
        dwm_set.argtypes = [wintypes.HWND, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD]
        dwm_set.restype = ctypes.c_long
        for attr in (20, 19):  # DWMWA_USE_IMMERSIVE_DARK_MODE (Win11 / Win10)
            dwm_set(hwnd, attr, ctypes.byref(value), ctypes.sizeof(value))
    except Exception:
        pass


def apply_light_theme(app: QApplication):
    """OSのダークモード設定に関わらず、クリーンなライトモードを強制適用する"""
    app.setStyle("Fusion")
    if hasattr(app.styleHints(), "setColorScheme"):
        try:
            app.styleHints().setColorScheme(Qt.ColorScheme.Light)
        except Exception:
            pass

    palette = QPalette()
    palette.setColor(QPalette.ColorRole.Window, QColor("#F5F7FA"))
    palette.setColor(QPalette.ColorRole.WindowText, QColor("#1E293B"))
    palette.setColor(QPalette.ColorRole.Base, QColor("#FFFFFF"))
    palette.setColor(QPalette.ColorRole.AlternateBase, QColor("#F8FAFC"))
    palette.setColor(QPalette.ColorRole.ToolTipBase, QColor("#1E293B"))
    palette.setColor(QPalette.ColorRole.ToolTipText, QColor("#FFFFFF"))
    palette.setColor(QPalette.ColorRole.Text, QColor("#1E293B"))
    palette.setColor(QPalette.ColorRole.Button, QColor("#FFFFFF"))
    palette.setColor(QPalette.ColorRole.ButtonText, QColor("#1E293B"))
    palette.setColor(QPalette.ColorRole.BrightText, QColor("#FFFFFF"))
    palette.setColor(QPalette.ColorRole.Link, QColor("#0067C0"))
    palette.setColor(QPalette.ColorRole.Highlight, QColor("#0067C0"))
    palette.setColor(QPalette.ColorRole.HighlightedText, QColor("#FFFFFF"))
    palette.setColor(QPalette.ColorRole.PlaceholderText, QColor("#94A3B8"))
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.WindowText, QColor("#94A3B8"))
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.Text, QColor("#94A3B8"))
    palette.setColor(QPalette.ColorGroup.Disabled, QPalette.ColorRole.ButtonText, QColor("#94A3B8"))
    app.setPalette(palette)

    font = QFont("Yu Gothic UI", 9)
    font.setStyleHint(QFont.StyleHint.SansSerif)
    app.setFont(font)

    app.setStyleSheet("""
        QMainWindow, QDialog {
            background-color: #F5F7FA;
            color: #1E293B;
        }
        QMenuBar {
            background-color: #FFFFFF;
            color: #1E293B;
            border-bottom: 1px solid #E2E8F0;
            padding: 2px 6px;
        }
        QMenuBar::item {
            background: transparent;
            padding: 5px 10px;
            border-radius: 4px;
        }
        QMenuBar::item:selected {
            background-color: #EDF2F7;
            color: #0F172A;
        }
        QMenu {
            background-color: #FFFFFF;
            color: #1E293B;
            border: 1px solid #CBD5E1;
            border-radius: 6px;
            padding: 4px;
        }
        QMenu::item {
            padding: 6px 24px 6px 12px;
            border-radius: 4px;
        }
        QMenu::item:selected {
            background-color: #EBF4FF;
            color: #0056A3;
        }
        QMenu::item:disabled {
            color: #94A3B8;
        }
        QMenu::separator {
            height: 1px;
            background: #E2E8F0;
            margin: 4px 8px;
        }
        QToolBar {
            background-color: #FFFFFF;
            border: none;
            border-bottom: 1px solid #DCE3EC;
            spacing: 2px;
            padding: 4px 6px;
        }
        QToolBar::separator {
            width: 1px;
            background-color: #E2E8F0;
            margin: 4px 5px;
        }
        QToolButton {
            background-color: transparent;
            color: #1E293B;
            border: 1px solid transparent;
            border-radius: 6px;
            padding: 4px 6px;
            font-size: 12px;
        }
        QToolButton:hover {
            background-color: #F1F5F9;
            border-color: #CBD5E1;
        }
        QToolButton:pressed {
            background-color: #E2E8F0;
        }
        QToolButton:checked {
            background-color: #E6F2FF;
            border-color: #93C5FD;
            color: #0056A3;
        }
        QToolButton:disabled {
            color: #94A3B8;
        }
        QSpinBox, QComboBox, QLineEdit {
            background-color: #FFFFFF;
            color: #1E293B;
            border: 1px solid #CBD5E1;
            border-radius: 5px;
            padding: 2px 6px;
            min-height: 22px;
        }
        QSpinBox:hover, QComboBox:hover, QLineEdit:hover {
            border-color: #94A3B8;
        }
        QSpinBox:focus, QComboBox:focus, QLineEdit:focus {
            border-color: #0067C0;
        }
        QComboBox QAbstractItemView {
            background-color: #FFFFFF;
            color: #1E293B;
            border: 1px solid #CBD5E1;
            selection-background-color: #EBF4FF;
            selection-color: #0056A3;
        }
        QPushButton {
            background-color: #FFFFFF;
            color: #1E293B;
            border: 1px solid #CBD5E1;
            border-radius: 6px;
            padding: 6px 14px;
        }
        QPushButton:hover {
            background-color: #F1F5F9;
            border-color: #94A3B8;
        }
        QPushButton:pressed {
            background-color: #E2E8F0;
        }
        QPushButton[primary="true"] {
            background-color: #0067C0;
            color: #FFFFFF;
            border: 1px solid #0056A3;
        }
        QPushButton[primary="true"]:hover {
            background-color: #0056A3;
        }
        QPushButton[primary="true"]:pressed {
            background-color: #004585;
        }
        QSplitter::handle {
            background-color: #DCE3EC;
            width: 2px;
        }
        QSplitter::handle:hover {
            background-color: #0067C0;
        }
        QTreeWidget {
            background-color: #FFFFFF;
            color: #1E293B;
            border: none;
            outline: none;
            padding: 4px;
        }
        QTreeWidget::item {
            padding: 5px 6px;
            border-radius: 4px;
        }
        QTreeWidget::item:hover {
            background-color: #F1F5F9;
        }
        QTreeWidget::item:selected {
            background-color: #E6F2FF;
            color: #0056A3;
        }
        QTreeWidget::branch:selected {
            background-color: #E6F2FF;
        }
        QScrollBar:vertical {
            background: #EDF1F6;
            width: 12px;
            margin: 0px;
        }
        QScrollBar::handle:vertical {
            background: #B8C4D4;
            min-height: 36px;
            border-radius: 6px;
            margin: 2px;
        }
        QScrollBar::handle:vertical:hover {
            background: #8B9BB2;
        }
        QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical {
            height: 0px;
        }
        QScrollBar:horizontal {
            background: #EDF1F6;
            height: 12px;
            margin: 0px;
        }
        QScrollBar::handle:horizontal {
            background: #B8C4D4;
            min-width: 36px;
            border-radius: 6px;
            margin: 2px;
        }
        QScrollBar::handle:horizontal:hover {
            background: #8B9BB2;
        }
        QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal {
            width: 0px;
        }
        QStatusBar {
            background-color: #FFFFFF;
            color: #475569;
            border-top: 1px solid #DCE3EC;
            font-size: 12px;
        }
        QStatusBar::item {
            border: none;
        }
        QToolTip {
            background-color: #1E293B;
            color: #FFFFFF;
            border: 1px solid #334155;
            border-radius: 4px;
            padding: 4px 8px;
        }
    """)


class IconFactory:
    """外部画像に依存しない高DPI対応ベクターアイコン生成器"""

    @staticmethod
    def _make_canvas(size: int = 24) -> tuple[QPixmap, QPainter]:
        # 2x 高解像度で描画し、高DPI画面でも鮮明に表示
        scale = 2
        pm = QPixmap(size * scale, size * scale)
        pm.fill(Qt.GlobalColor.transparent)
        pm.setDevicePixelRatio(scale)
        p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        p.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
        return pm, p

    @staticmethod
    def _stroke_pen(color: str = "#334155", width: float = 1.75) -> QPen:
        pen = QPen(QColor(color), width)
        pen.setCapStyle(Qt.PenCapStyle.RoundCap)
        pen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        return pen

    @classmethod
    def get(cls, name: str, color: str = "#334155") -> QIcon:
        pm, p = cls._make_canvas(20)
        p.setPen(cls._stroke_pen(color, 1.7))
        p.setBrush(Qt.BrushStyle.NoBrush)

        if name == "toc":
            # サイドバー + 目次線
            p.drawRoundedRect(QRectF(2.5, 3.0, 15.0, 14.0), 2.0, 2.0)
            p.drawLine(QPointF(7.5, 3.2), QPointF(7.5, 16.8))
            p.drawLine(QPointF(10.0, 7.0), QPointF(14.8, 7.0))
            p.drawLine(QPointF(10.0, 10.0), QPointF(14.8, 10.0))
            p.drawLine(QPointF(10.0, 13.0), QPointF(13.5, 13.0))

        elif name == "single_page":
            path = QPainterPath()
            path.moveTo(5.0, 2.8)
            path.lineTo(12.2, 2.8)
            path.lineTo(15.5, 6.1)
            path.lineTo(15.5, 17.2)
            path.lineTo(5.0, 17.2)
            path.closeSubpath()
            p.drawPath(path)
            p.drawLine(QPointF(12.0, 2.8), QPointF(12.0, 6.2))
            p.drawLine(QPointF(12.0, 6.2), QPointF(15.4, 6.2))

        elif name == "prev":
            p.drawLine(QPointF(12.5, 4.5), QPointF(7.0, 10.0))
            p.drawLine(QPointF(7.0, 10.0), QPointF(12.5, 15.5))

        elif name == "next":
            p.drawLine(QPointF(7.5, 4.5), QPointF(13.0, 10.0))
            p.drawLine(QPointF(13.0, 10.0), QPointF(7.5, 15.5))

        elif name == "zoom_out":
            p.drawEllipse(QRectF(3.0, 3.0, 10.5, 10.5))
            p.drawLine(QPointF(12.0, 12.0), QPointF(16.8, 16.8))
            p.drawLine(QPointF(5.8, 8.25), QPointF(10.7, 8.25))

        elif name == "zoom_in":
            p.drawEllipse(QRectF(3.0, 3.0, 10.5, 10.5))
            p.drawLine(QPointF(12.0, 12.0), QPointF(16.8, 16.8))
            p.drawLine(QPointF(5.8, 8.25), QPointF(10.7, 8.25))
            p.drawLine(QPointF(8.25, 5.8), QPointF(8.25, 10.7))

        elif name == "actual_size":
            p.drawRoundedRect(QRectF(2.5, 3.5, 15.0, 13.0), 2.0, 2.0)
            p.drawLine(QPointF(6.5, 7.2), QPointF(6.5, 12.8))
            p.drawLine(QPointF(13.5, 7.2), QPointF(13.5, 12.8))
            p.setBrush(QColor(color))
            p.setPen(Qt.PenStyle.NoPen)
            p.drawEllipse(QPointF(10.0, 8.5), 1.0, 1.0)
            p.drawEllipse(QPointF(10.0, 11.5), 1.0, 1.0)

        elif name == "fit_width":
            p.drawLine(QPointF(3.0, 4.0), QPointF(3.0, 16.0))
            p.drawLine(QPointF(17.0, 4.0), QPointF(17.0, 16.0))
            p.drawLine(QPointF(5.5, 10.0), QPointF(14.5, 10.0))
            p.drawLine(QPointF(7.8, 7.6), QPointF(5.4, 10.0))
            p.drawLine(QPointF(7.8, 12.4), QPointF(5.4, 10.0))
            p.drawLine(QPointF(12.2, 7.6), QPointF(14.6, 10.0))
            p.drawLine(QPointF(12.2, 12.4), QPointF(14.6, 10.0))

        elif name == "fit_page":
            p.drawRoundedRect(QRectF(3.0, 2.5, 14.0, 15.0), 2.0, 2.0)
            p.drawLine(QPointF(10.0, 5.2), QPointF(10.0, 14.8))
            p.drawLine(QPointF(7.8, 7.4), QPointF(10.0, 5.2))
            p.drawLine(QPointF(12.2, 7.4), QPointF(10.0, 5.2))
            p.drawLine(QPointF(7.8, 12.6), QPointF(10.0, 14.8))
            p.drawLine(QPointF(12.2, 12.6), QPointF(10.0, 14.8))

        elif name == "rotate_ccw":
            p.drawArc(QRectF(4.0, 4.5, 12.0, 12.0), 90 * 16, -260 * 16)
            p.drawLine(QPointF(9.5, 4.5), QPointF(6.5, 2.6))
            p.drawLine(QPointF(9.5, 4.5), QPointF(7.0, 7.2))

        elif name == "rotate_cw":
            p.drawArc(QRectF(4.0, 4.5, 12.0, 12.0), 90 * 16, 260 * 16)
            p.drawLine(QPointF(10.5, 4.5), QPointF(13.5, 2.6))
            p.drawLine(QPointF(10.5, 4.5), QPointF(13.0, 7.2))

        elif name == "search":
            p.drawEllipse(QRectF(3.2, 3.2, 10.0, 10.0))
            p.drawLine(QPointF(11.8, 11.8), QPointF(16.8, 16.8))

        elif name == "open":
            path = QPainterPath()
            path.moveTo(2.5, 5.0)
            path.lineTo(7.5, 5.0)
            path.lineTo(9.2, 7.0)
            path.lineTo(17.5, 7.0)
            path.lineTo(17.5, 15.8)
            path.lineTo(2.5, 15.8)
            path.closeSubpath()
            p.drawPath(path)

        elif name == "print":
            # 給紙トレイ（上部用紙）
            p.setBrush(QColor("#FFFFFF"))
            p.drawRoundedRect(QRectF(5.5, 2.4, 9.0, 4.4), 0.8, 0.8)
            # プリンタ本体ボディ
            p.setBrush(QColor("#E2E8F0"))
            p.drawRoundedRect(QRectF(2.2, 6.4, 15.6, 6.6), 1.8, 1.8)
            # 電源ランプ（アクセント）
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor("#0067C0"))
            p.drawEllipse(QPointF(15.2, 8.8), 1.05, 1.05)
            # 排紙トレイの用紙とテキスト線
            p.setPen(cls._stroke_pen(color, 1.5))
            p.setBrush(QColor("#FFFFFF"))
            p.drawRoundedRect(QRectF(5.2, 11.2, 9.6, 6.4), 0.8, 0.8)
            p.setPen(cls._stroke_pen("#64748B", 1.2))
            p.drawLine(QPointF(7.2, 13.4), QPointF(12.8, 13.4))
            p.drawLine(QPointF(7.2, 15.4), QPointF(11.4, 15.4))

        elif name == "print_preview":
            # 用紙シルエット
            p.setBrush(QColor("#FFFFFF"))
            p.drawRoundedRect(QRectF(3.5, 2.5, 10.5, 14.0), 1.4, 1.4)
            p.setPen(cls._stroke_pen("#94A3B8", 1.2))
            p.drawLine(QPointF(5.8, 5.8), QPointF(11.5, 5.8))
            p.drawLine(QPointF(5.8, 8.4), QPointF(10.5, 8.4))
            p.drawLine(QPointF(5.8, 11.0), QPointF(9.0, 11.0))
            # ルーペ
            p.setPen(cls._stroke_pen("#0067C0", 1.7))
            p.setBrush(QColor(230, 242, 255, 220))
            p.drawEllipse(QRectF(9.8, 9.8, 6.0, 6.0))
            p.drawLine(QPointF(14.8, 14.8), QPointF(17.6, 17.6))

        elif name == "help":
            p.setBrush(QColor("#EBF4FF"))
            p.setPen(cls._stroke_pen("#0067C0", 1.6))
            p.drawEllipse(QRectF(2.5, 2.5, 15.0, 15.0))
            p.drawArc(QRectF(7.2, 5.8, 5.6, 4.6), 170 * 16, -210 * 16)
            p.drawLine(QPointF(10.0, 10.3), QPointF(10.0, 11.7))
            p.setPen(Qt.PenStyle.NoPen)
            p.setBrush(QColor("#0067C0"))
            p.drawEllipse(QPointF(10.0, 13.8), 1.0, 1.0)

        elif name == "link":
            p.drawRoundedRect(QRectF(2.8, 7.0, 7.5, 6.0), 3.0, 3.0)
            p.drawRoundedRect(QRectF(9.7, 7.0, 7.5, 6.0), 3.0, 3.0)

        elif name == "close":
            p.drawLine(QPointF(5.5, 5.5), QPointF(14.5, 14.5))
            p.drawLine(QPointF(14.5, 5.5), QPointF(5.5, 14.5))

        p.end()
        return QIcon(pm)

    @classmethod
    def create_app_icon(cls) -> QIcon:
        """同梱の app_icon.ico を読み込み、不在時はベクター描画で生成する"""
        ico_path = get_resource_path("app_icon.ico")
        if os.path.isfile(ico_path):
            icon = QIcon(ico_path)
            if not icon.isNull():
                return icon
        # フォールバック：ベクター描画でアプリアイコンを生成
        icon = QIcon()
        for sz in (32, 64, 128):
            icon.addPixmap(cls.render_app_pixmap(sz))
        return icon

    @staticmethod
    def render_app_pixmap(size: int = 64) -> QPixmap:
        """ウェルカム画面・フォールバック用の高精細アプリロゴを描画する"""
        scale = 2
        pm = QPixmap(size * scale, size * scale)
        pm.fill(Qt.GlobalColor.transparent)
        pm.setDevicePixelRatio(scale)

        p = QPainter(pm)
        p.setRenderHint(QPainter.RenderHint.Antialiasing, True)
        s = float(size)
        margin = s * 0.07
        doc_left = s * 0.16
        doc_top = margin
        doc_right = s * 0.84
        doc_bottom = s - margin - s * 0.02
        fold = s * 0.20
        radius = max(1.5, s * 0.06)

        doc_path = QPainterPath()
        doc_path.moveTo(doc_left + radius, doc_top)
        doc_path.lineTo(doc_right - fold, doc_top)
        doc_path.lineTo(doc_right, doc_top + fold)
        doc_path.lineTo(doc_right, doc_bottom - radius)
        doc_path.quadTo(doc_right, doc_bottom, doc_right - radius, doc_bottom)
        doc_path.lineTo(doc_left + radius, doc_bottom)
        doc_path.quadTo(doc_left, doc_bottom, doc_left, doc_bottom - radius)
        doc_path.lineTo(doc_left, doc_top + radius)
        doc_path.quadTo(doc_left, doc_top, doc_left + radius, doc_top)
        doc_path.closeSubpath()

        shadow_offset = max(1.0, s * 0.025)
        p.fillPath(doc_path.translated(shadow_offset * 0.4, shadow_offset), QColor(15, 23, 42, 30))

        bg_grad = QLinearGradient(doc_left, doc_top, doc_right, doc_bottom)
        bg_grad.setColorAt(0.0, QColor("#FFFFFF"))
        bg_grad.setColorAt(1.0, QColor("#F1F5F9"))
        p.fillPath(doc_path, bg_grad)

        p.setPen(QPen(QColor("#CBD5E1"), max(1.0, s * 0.022)))
        p.drawPath(doc_path)

        flap_path = QPainterPath()
        flap_path.moveTo(doc_right - fold, doc_top)
        flap_path.lineTo(doc_right - fold, doc_top + fold)
        flap_path.lineTo(doc_right, doc_top + fold)
        flap_path.closeSubpath()
        p.fillPath(flap_path, QColor("#DCE4EE"))
        p.drawPath(flap_path)

        badge_h = s * 0.30
        badge_y = doc_top + (doc_bottom - doc_top) * 0.49
        badge_rect = QRectF(doc_left - s * 0.07, badge_y, (doc_right - doc_left) + s * 0.14, badge_h)
        badge_radius = max(2.0, s * 0.055)
        badge_grad = QLinearGradient(badge_rect.left(), badge_rect.top(), badge_rect.right(), badge_rect.bottom())
        badge_grad.setColorAt(0.0, QColor("#E53E3E"))
        badge_grad.setColorAt(1.0, QColor("#C53030"))
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(badge_grad)
        p.drawRoundedRect(badge_rect, badge_radius, badge_radius)

        # ベクター 'PDF' ロゴ
        h = badge_rect.height() * 0.52
        stroke = max(1.2, h * 0.19)
        cy = badge_rect.center().y()
        top = cy - h * 0.5
        bot = cy + h * 0.5
        letter_w = h * 0.58
        gap = h * 0.24
        x0 = badge_rect.center().x() - (letter_w * 3 + gap * 2) * 0.5

        lpen = QPen(QColor("#FFFFFF"), stroke)
        lpen.setCapStyle(Qt.PenCapStyle.RoundCap)
        lpen.setJoinStyle(Qt.PenJoinStyle.RoundJoin)
        p.setPen(lpen)
        p.setBrush(Qt.BrushStyle.NoBrush)

        p_path = QPainterPath()
        p_path.moveTo(x0, bot)
        p_path.lineTo(x0, top)
        p_path.lineTo(x0 + letter_w * 0.58, top)
        p_path.cubicTo(
            x0 + letter_w * 1.05, top,
            x0 + letter_w * 1.05, cy + h * 0.04,
            x0 + letter_w * 0.58, cy + h * 0.04,
        )
        p_path.lineTo(x0, cy + h * 0.04)
        p.drawPath(p_path)

        dx = x0 + letter_w + gap
        d_path = QPainterPath()
        d_path.moveTo(dx, top)
        d_path.lineTo(dx, bot)
        d_path.lineTo(dx + letter_w * 0.42, bot)
        d_path.cubicTo(
            dx + letter_w * 1.12, bot,
            dx + letter_w * 1.12, top,
            dx + letter_w * 0.42, top,
        )
        d_path.closeSubpath()
        p.drawPath(d_path)

        fx = x0 + (letter_w + gap) * 2
        f_path = QPainterPath()
        f_path.moveTo(fx + letter_w * 0.90, top)
        f_path.lineTo(fx, top)
        f_path.lineTo(fx, bot)
        f_path.moveTo(fx, cy)
        f_path.lineTo(fx + letter_w * 0.72, cy)
        p.drawPath(f_path)

        accent_h = max(1.5, s * 0.042)
        p.setPen(Qt.PenStyle.NoPen)
        p.setBrush(QColor("#0067C0"))
        p.drawRoundedRect(
            QRectF(doc_left + s * 0.10, doc_bottom - s * 0.11, (doc_right - doc_left) - s * 0.20, accent_h),
            accent_h * 0.5, accent_h * 0.5,
        )
        p.end()
        return pm


class WindowsPdfAssociation:
    """Windows 11/10 エクスプローラーでのPDF関連付け（管理者権限不要・HKCU）管理"""

    CAPABILITIES_KEY = rf"Software\{APP_NAME}\Capabilities"

    @classmethod
    def is_supported(cls) -> bool:
        return sys.platform == "win32" and winreg is not None

    @classmethod
    def get_launch_command(cls) -> str:
        """実行形態（EXE / Pythonスクリプト）に応じた起動コマンドを返す"""
        if getattr(sys, "frozen", False):
            exe_path = os.path.abspath(sys.executable)
            return f'"{exe_path}" "%1"'

        exe_dir = os.path.dirname(os.path.abspath(sys.executable))
        pythonw = os.path.join(exe_dir, "pythonw.exe")
        interpreter = pythonw if os.path.isfile(pythonw) else os.path.abspath(sys.executable)
        script_path = os.path.abspath(__file__)
        return f'"{interpreter}" "{script_path}" "%1"'

    @classmethod
    def get_app_exe_name(cls) -> str:
        if getattr(sys, "frozen", False):
            return os.path.basename(sys.executable)
        return f"{APP_NAME}.exe"

    @classmethod
    def get_icon_location(cls) -> str:
        if getattr(sys, "frozen", False):
            return f'"{os.path.abspath(sys.executable)}",0'
        ico_path = os.path.join(os.path.dirname(os.path.abspath(__file__)), "app_icon.ico")
        if os.path.isfile(ico_path):
            return f'"{ico_path}",0'
        return f'"{os.path.abspath(sys.executable)}",0'

    @classmethod
    def notify_shell(cls):
        """エクスプローラーに関連付け変更を即時通知する"""
        if not cls.is_supported():
            return
        try:
            SHCNE_ASSOCCHANGED = 0x08000000
            SHCNF_IDLIST = 0x0000
            fn = ctypes.windll.shell32.SHChangeNotify
            fn.argtypes = [ctypes.c_long, ctypes.c_uint, ctypes.c_void_p, ctypes.c_void_p]
            fn.restype = None
            fn(SHCNE_ASSOCCHANGED, SHCNF_IDLIST, None, None)
        except Exception:
            pass

    @classmethod
    def register(cls) -> tuple[bool, str]:
        """現在のユーザー（HKCU）にPdfViewMiyaをPDF対応アプリとして登録する"""
        if not cls.is_supported():
            return False, "この機能はWindows環境でのみ利用できます。"

        cmd = cls.get_launch_command()
        icon_loc = cls.get_icon_location()
        exe_name = cls.get_app_exe_name()

        try:
            # 1. ProgID の登録
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"Software\Classes\{PROG_ID}") as key:
                winreg.SetValueEx(key, "", 0, winreg.REG_SZ, f"PDF ドキュメント ({APP_NAME})")
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"Software\Classes\{PROG_ID}\DefaultIcon") as key:
                winreg.SetValueEx(key, "", 0, winreg.REG_SZ, icon_loc)
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"Software\Classes\{PROG_ID}\shell\open") as key:
                winreg.SetValueEx(key, "", 0, winreg.REG_SZ, f"{APP_NAME} で開く")
                winreg.SetValueEx(key, "Icon", 0, winreg.REG_SZ, icon_loc)
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"Software\Classes\{PROG_ID}\shell\open\command") as key:
                winreg.SetValueEx(key, "", 0, winreg.REG_SZ, cmd)

            # 2. .pdf の OpenWithProgids に登録
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, r"Software\Classes\.pdf\OpenWithProgids") as key:
                winreg.SetValueEx(key, PROG_ID, 0, winreg.REG_SZ, "")

            # .pdf の既定値（HKCU）が未設定であれば設定
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, r"Software\Classes\.pdf") as key:
                try:
                    existing_default, _ = winreg.QueryValueEx(key, "")
                except FileNotFoundError:
                    existing_default = ""
                if not existing_default:
                    winreg.SetValueEx(key, "", 0, winreg.REG_SZ, PROG_ID)

            # 3. Applications 配下への登録（プログラムから開く一覧で名前・アイコンを綺麗に表示）
            app_key_base = rf"Software\Classes\Applications\{exe_name}"
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, app_key_base) as key:
                winreg.SetValueEx(key, "FriendlyAppName", 0, winreg.REG_SZ, APP_NAME)
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"{app_key_base}\DefaultIcon") as key:
                winreg.SetValueEx(key, "", 0, winreg.REG_SZ, icon_loc)
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"{app_key_base}\SupportedTypes") as key:
                winreg.SetValueEx(key, ".pdf", 0, winreg.REG_SZ, "")
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"{app_key_base}\shell\open") as key:
                winreg.SetValueEx(key, "FriendlyAppName", 0, winreg.REG_SZ, APP_NAME)
                winreg.SetValueEx(key, "Icon", 0, winreg.REG_SZ, icon_loc)
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"{app_key_base}\shell\open\command") as key:
                winreg.SetValueEx(key, "", 0, winreg.REG_SZ, cmd)

            # 4. Windows「既定のアプリ」設定画面に表示させるための RegisteredApplications 登録
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, cls.CAPABILITIES_KEY) as key:
                winreg.SetValueEx(key, "ApplicationName", 0, winreg.REG_SZ, APP_NAME)
                winreg.SetValueEx(key, "ApplicationDescription", 0, winreg.REG_SZ, "高速・軽量なデスクトップPDFビューア")
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, rf"{cls.CAPABILITIES_KEY}\FileAssociations") as key:
                winreg.SetValueEx(key, ".pdf", 0, winreg.REG_SZ, PROG_ID)
            with winreg.CreateKey(winreg.HKEY_CURRENT_USER, r"Software\RegisteredApplications") as key:
                winreg.SetValueEx(key, APP_NAME, 0, winreg.REG_SZ, cls.CAPABILITIES_KEY)

            cls.notify_shell()
            return True, f"{APP_NAME} をWindowsのPDF対応アプリとして登録しました。"
        except Exception as e:
            return False, f"レジストリ登録に失敗しました:\n{e}"

    @classmethod
    def _delete_tree_safe(cls, root, subkey: str):
        try:
            with winreg.OpenKey(root, subkey, 0, winreg.KEY_ALL_ACCESS) as key:
                while True:
                    try:
                        child = winreg.EnumKey(key, 0)
                        cls._delete_tree_safe(root, rf"{subkey}\{child}")
                    except OSError:
                        break
            winreg.DeleteKey(root, subkey)
        except FileNotFoundError:
            pass
        except OSError:
            pass

    @classmethod
    def unregister(cls) -> tuple[bool, str]:
        """本アプリが登録したHKCUの関連付け情報を安全に削除する"""
        if not cls.is_supported():
            return False, "この機能はWindows環境でのみ利用できます。"

        exe_name = cls.get_app_exe_name()
        try:
            cls._delete_tree_safe(winreg.HKEY_CURRENT_USER, rf"Software\Classes\{PROG_ID}")
            cls._delete_tree_safe(winreg.HKEY_CURRENT_USER, rf"Software\Classes\Applications\{exe_name}")
            cls._delete_tree_safe(winreg.HKEY_CURRENT_USER, rf"Software\{APP_NAME}")

            for key_path, val_name in (
                (r"Software\Classes\.pdf\OpenWithProgids", PROG_ID),
                (r"Software\RegisteredApplications", APP_NAME),
            ):
                try:
                    with winreg.OpenKey(winreg.HKEY_CURRENT_USER, key_path, 0, winreg.KEY_SET_VALUE) as key:
                        winreg.DeleteValue(key, val_name)
                except FileNotFoundError:
                    pass

            try:
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Classes\.pdf", 0, winreg.KEY_ALL_ACCESS) as key:
                    val, _ = winreg.QueryValueEx(key, "")
                    if val == PROG_ID:
                        winreg.DeleteValue(key, "")
            except FileNotFoundError:
                pass

            cls.notify_shell()
            return True, f"{APP_NAME} の関連付け登録を解除しました。"
        except Exception as e:
            return False, f"関連付けの解除に失敗しました:\n{e}"

    @classmethod
    def is_registered(cls) -> bool:
        """現在の実行パスがHKCUに正しく登録されているか確認する"""
        if not cls.is_supported():
            return False
        try:
            with winreg.OpenKey(winreg.HKEY_CURRENT_USER, rf"Software\Classes\{PROG_ID}\shell\open\command") as key:
                cmd, _ = winreg.QueryValueEx(key, "")
                return bool(cmd) and os.path.normcase(cmd) == os.path.normcase(cls.get_launch_command())
        except OSError:
            return False

    @classmethod
    def get_current_default_progid(cls) -> str:
        """現在のWindowsにおける .pdf の既定ProgIDを取得する"""
        if not cls.is_supported():
            return ""
        for subkey, value_name in (
            (r"Software\Microsoft\Windows\CurrentVersion\Explorer\FileExts\.pdf\UserChoice", "ProgId"),
            (r"Software\Classes\.pdf", ""),
        ):
            try:
                with winreg.OpenKey(winreg.HKEY_CURRENT_USER, subkey) as key:
                    val, _ = winreg.QueryValueEx(key, value_name)
                    if val:
                        return str(val)
            except OSError:
                continue
        return ""

    @classmethod
    def is_default_handler(cls) -> bool:
        prog_id = cls.get_current_default_progid()
        exe_stem = Path(cls.get_app_exe_name()).stem.lower()
        return prog_id == PROG_ID or (exe_stem and exe_stem in prog_id.lower())

    @classmethod
    def open_default_apps_settings(cls) -> bool:
        """Windows 11/10 の『既定のアプリ』設定画面を開く"""
        if not cls.is_supported():
            return False
        try:
            os.startfile("ms-settings:defaultapps")
            return True
        except Exception:
            return False


class AssociationDialog(QDialog):
    """エクスプローラーからダブルクリックでPDFを開くための関連付け設定ダイアログ"""

    def __init__(self, parent=None):
        super().__init__(parent)
        self.setWindowTitle("PDFファイルの関連付け設定")
        self.setMinimumWidth(520)
        self.setModal(True)
        self._init_ui()
        self._refresh_status()

    def showEvent(self, event):
        super().showEvent(event)
        apply_windows_light_titlebar(self)

    def _init_ui(self):
        layout = QVBoxLayout(self)
        layout.setSpacing(14)
        layout.setContentsMargins(20, 20, 20, 20)

        header = QLabel("エクスプローラーからPDFをダブルクリックで開く設定")
        header_font = QFont(self.font())
        header_font.setPointSize(11)
        header_font.setBold(True)
        header.setFont(header_font)
        layout.addWidget(header)

        desc = QLabel(
            f"Windows の『既定のアプリ』として {APP_NAME} を登録すると、"
            "エクスプローラー上の PDF ファイルをダブルクリックするだけで直接開けるようになります。"
        )
        desc.setWordWrap(True)
        desc.setStyleSheet("color: #475569;")
        layout.addWidget(desc)

        # 状態カード
        status_frame = QFrame()
        status_frame.setObjectName("statusCard")
        status_frame.setStyleSheet("""
            QFrame#statusCard {
                background-color: #FFFFFF;
                border: 1px solid #DCE3EC;
                border-radius: 8px;
            }
            QFrame#statusCard QLabel {
                background: transparent;
                border: none;
            }
        """)
        status_layout = QVBoxLayout(status_frame)
        status_layout.setContentsMargins(14, 12, 14, 12)
        status_layout.setSpacing(6)

        self.reg_status_label = QLabel()
        self.default_status_label = QLabel()
        self.cmd_label = QLabel()
        self.cmd_label.setWordWrap(True)
        self.cmd_label.setStyleSheet("color: #64748B; font-size: 11px;")
        status_layout.addWidget(self.reg_status_label)
        status_layout.addWidget(self.default_status_label)
        status_layout.addWidget(self.cmd_label)
        layout.addWidget(status_frame)

        # 手順案内
        steps_frame = QFrame()
        steps_frame.setObjectName("stepsCard")
        steps_frame.setStyleSheet("""
            QFrame#stepsCard {
                background-color: #F0F7FF;
                border: 1px solid #BFDBFE;
                border-radius: 8px;
            }
            QFrame#stepsCard QLabel {
                background: transparent;
                border: none;
            }
        """)
        steps_layout = QVBoxLayout(steps_frame)
        steps_layout.setContentsMargins(14, 12, 14, 12)
        steps_layout.setSpacing(6)

        steps_title = QLabel("設定の2ステップ（Windows 11）")
        steps_title.setStyleSheet("color: #0056A3; font-weight: bold;")
        steps_layout.addWidget(steps_title)

        steps_body = QLabel(
            f"1. 下の「Windows に登録する」を押して、{APP_NAME} をシステムへ登録します。\n"
            f"2. 「Windows の『既定のアプリ』を開く」を押し、上部検索欄に .pdf と入力して\n"
            f"   {APP_NAME} を選択し「既定値に設定」を押すと完了です。\n"
            "※ あるいは PDF ファイルを右クリック →「プログラムから開く」→「別のプログラムを選択」\n"
            f"   から {APP_NAME} を選び「常に使う」を押しても設定できます。"
        )
        steps_body.setWordWrap(True)
        steps_body.setStyleSheet("color: #1E3A5F; line-height: 1.4;")
        steps_layout.addWidget(steps_body)
        layout.addWidget(steps_frame)

        # アクションボタン群
        action_row = QHBoxLayout()
        action_row.setSpacing(8)

        self.register_btn = QPushButton("1. Windows に登録する")
        self.register_btn.setProperty("primary", True)
        self.register_btn.clicked.connect(self._on_register)
        action_row.addWidget(self.register_btn)

        self.settings_btn = QPushButton("2. Windows の『既定のアプリ』を開く")
        self.settings_btn.clicked.connect(self._on_open_settings)
        action_row.addWidget(self.settings_btn)

        layout.addLayout(action_row)

        footer_row = QHBoxLayout()
        self.unregister_btn = QPushButton("登録を解除する")
        self.unregister_btn.clicked.connect(self._on_unregister)
        footer_row.addWidget(self.unregister_btn)

        self.refresh_btn = QPushButton("状態を更新")
        self.refresh_btn.clicked.connect(self._refresh_status)
        footer_row.addWidget(self.refresh_btn)

        footer_row.addStretch()

        close_btn = QPushButton("閉じる")
        close_btn.clicked.connect(self.accept)
        footer_row.addWidget(close_btn)

        layout.addLayout(footer_row)

    def _refresh_status(self):
        if not WindowsPdfAssociation.is_supported():
            self.reg_status_label.setText("対応状況: Windows 以外の環境です")
            self.default_status_label.setText("")
            self.register_btn.setEnabled(False)
            self.settings_btn.setEnabled(False)
            self.unregister_btn.setEnabled(False)
            return

        registered = WindowsPdfAssociation.is_registered()
        is_default = WindowsPdfAssociation.is_default_handler()
        current_progid = WindowsPdfAssociation.get_current_default_progid()

        if registered:
            self.reg_status_label.setText(f"システム登録: 登録済み（{APP_NAME}）")
            self.reg_status_label.setStyleSheet("color: #15803D; font-weight: bold;")
        else:
            self.reg_status_label.setText("システム登録: 未登録（または移動後に再登録が必要）")
            self.reg_status_label.setStyleSheet("color: #B45309; font-weight: bold;")

        if is_default:
            self.default_status_label.setText("現在の .pdf 既定アプリ: PdfViewMiya（ダブルクリック起動が有効です）")
            self.default_status_label.setStyleSheet("color: #15803D;")
        elif current_progid:
            self.default_status_label.setText(f"現在の .pdf 既定アプリ: {current_progid}")
            self.default_status_label.setStyleSheet("color: #475569;")
        else:
            self.default_status_label.setText("現在の .pdf 既定アプリ: 未設定")
            self.default_status_label.setStyleSheet("color: #475569;")

        self.cmd_label.setText(f"登録先コマンド: {WindowsPdfAssociation.get_launch_command()}")

    def _on_register(self):
        ok, msg = WindowsPdfAssociation.register()
        self._refresh_status()
        if ok:
            if WindowsPdfAssociation.is_default_handler():
                QMessageBox.information(self, "登録完了", f"{msg}\n\nすでにダブルクリック起動が有効になっています。")
            else:
                res = QMessageBox.question(
                    self,
                    "登録完了",
                    f"{msg}\n\n続けて Windows の『既定のアプリ』設定画面を開き、"
                    f".pdf の既定アプリに {APP_NAME} を指定しますか？",
                    QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                    QMessageBox.StandardButton.Yes,
                )
                if res == QMessageBox.StandardButton.Yes:
                    WindowsPdfAssociation.open_default_apps_settings()
        else:
            QMessageBox.warning(self, "登録エラー", msg)

    def _on_open_settings(self):
        if not WindowsPdfAssociation.is_registered():
            WindowsPdfAssociation.register()
            self._refresh_status()
        if not WindowsPdfAssociation.open_default_apps_settings():
            QMessageBox.warning(
                self,
                "設定を開けませんでした",
                "Windows の『設定』→『アプリ』→『既定のアプリ』を手動で開いてください。",
            )

    def _on_unregister(self):
        ok, msg = WindowsPdfAssociation.unregister()
        self._refresh_status()
        if ok:
            QMessageBox.information(self, "解除完了", msg)
        else:
            QMessageBox.warning(self, "解除エラー", msg)


class PrintPreviewDialog(QDialog):
    """左に設定パネル・右にリアルタイムプレビューを備えた統合型印刷ダイアログ（常時ライトモード）"""

    def __init__(self, viewer: "PdfViewMiya", parent=None):
        super().__init__(parent or viewer)
        self.viewer = viewer
        self.doc = viewer.doc
        self.setWindowTitle(f"印刷 - {os.path.basename(viewer.file_path or '')}")
        self.setWindowIcon(IconFactory.get("print"))
        self.resize(1080, 740)
        self.setMinimumSize(820, 560)

        self.printer = QPrinter(QPrinter.PrinterMode.HighResolution)
        self._orientation_mode = "auto"  # "auto" | "portrait" | "landscape"
        self._color_mode = "color"       # "color" | "grayscale"
        self._page_indices = list(range(self.doc.page_count)) if self.doc else []
        self._printers_info = QPrinterInfo.availablePrinters()
        self._updating_sizes = False

        self._init_ui()
        self._populate_printers()
        self._sync_printer_from_ui()
        self._update_page_info()
        self.preview.updatePreview()

    def showEvent(self, event):
        super().showEvent(event)
        apply_windows_light_titlebar(self)

    def _init_ui(self):
        root = QHBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # プレビューウィジェットを先に生成
        self.preview = QPrintPreviewWidget(self.printer, self)
        self.preview.setZoomMode(QPrintPreviewWidget.ZoomMode.FitInView)
        self.preview.paintRequested.connect(self._on_paint_requested)

        # ================= 左側：印刷設定パネル =================
        left_panel = QFrame()
        left_panel.setObjectName("printSettingsPanel")
        left_panel.setFixedWidth(308)
        left_panel.setStyleSheet("""
            QFrame#printSettingsPanel {
                background-color: #FFFFFF;
                border-right: 1px solid #DCE3EC;
            }
            QFrame#printSettingsPanel QLabel {
                background: transparent;
                border: none;
            }
        """)
        left_root = QVBoxLayout(left_panel)
        left_root.setContentsMargins(0, 0, 0, 0)
        left_root.setSpacing(0)

        # 左パネルヘッダー
        hdr = QFrame()
        hdr.setObjectName("printPanelHeader")
        hdr.setStyleSheet("""
            QFrame#printPanelHeader {
                background-color: #FFFFFF;
                border-bottom: 1px solid #EEF2F6;
            }
        """)
        hdr_l = QHBoxLayout(hdr)
        hdr_l.setContentsMargins(18, 14, 18, 12)
        hdr_icon = QLabel()
        hdr_icon.setPixmap(IconFactory.get("print", "#0067C0").pixmap(20, 20))
        hdr_l.addWidget(hdr_icon)
        hdr_title = QLabel("印刷設定")
        hdr_title.setStyleSheet("font-size: 16px; font-weight: bold; color: #0F172A;")
        hdr_l.addWidget(hdr_title)
        hdr_l.addStretch()
        left_root.addWidget(hdr)

        # スクロール可能な設定フォーム
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setStyleSheet("QScrollArea { background-color: #FFFFFF; border: none; }")
        form_widget = QWidget()
        form_widget.setStyleSheet("background-color: #FFFFFF;")
        form = QVBoxLayout(form_widget)
        form.setContentsMargins(18, 14, 18, 14)
        form.setSpacing(12)

        # プリンター選択
        form.addWidget(self._make_field_label("プリンター"))
        self.printer_combo = QComboBox()
        self.printer_combo.setMinimumHeight(32)
        self.printer_combo.currentIndexChanged.connect(self._on_printer_changed)
        form.addWidget(self.printer_combo)

        # 印刷範囲
        form.addWidget(self._make_field_label("印刷範囲"))
        self.range_combo = QComboBox()
        self.range_combo.setMinimumHeight(30)
        self.range_combo.addItem("すべてのページ", "all")
        self.range_combo.addItem(f"現在のページ ({self.viewer.current_page + 1})", "current")
        self.range_combo.addItem("ページを指定", "custom")
        self.range_combo.currentIndexChanged.connect(self._on_range_changed)
        form.addWidget(self.range_combo)

        self.custom_range_edit = QLineEdit()
        self.custom_range_edit.setPlaceholderText("例: 1-3, 5")
        self.custom_range_edit.setMinimumHeight(30)
        self.custom_range_edit.setVisible(False)
        self.custom_range_edit.returnPressed.connect(self._apply_custom_range)
        self.custom_range_edit.editingFinished.connect(self._apply_custom_range)
        form.addWidget(self.custom_range_edit)

        # 印刷部数 & カラーモード（2列）
        row_copies_color = QHBoxLayout()
        row_copies_color.setSpacing(10)

        col_copies = QVBoxLayout()
        col_copies.setSpacing(4)
        col_copies.addWidget(self._make_field_label("部数"))
        self.copies_spin = QSpinBox()
        self.copies_spin.setMinimum(1)
        self.copies_spin.setMaximum(999)
        self.copies_spin.setValue(1)
        self.copies_spin.setMinimumHeight(30)
        col_copies.addWidget(self.copies_spin)
        row_copies_color.addLayout(col_copies, 1)

        col_color = QVBoxLayout()
        col_color.setSpacing(4)
        col_color.addWidget(self._make_field_label("カラーモード"))
        self.color_combo = QComboBox()
        self.color_combo.setMinimumHeight(30)
        self.color_combo.addItem("カラー", "color")
        self.color_combo.addItem("モノクロ", "grayscale")
        self.color_combo.currentIndexChanged.connect(self._on_color_changed)
        col_color.addWidget(self.color_combo)
        row_copies_color.addLayout(col_color, 1)

        form.addLayout(row_copies_color)

        # 印刷の向き
        form.addWidget(self._make_field_label("印刷の向き"))
        self.orient_combo = QComboBox()
        self.orient_combo.setMinimumHeight(30)
        self.orient_combo.addItem("自動（ページ毎）", "auto")
        self.orient_combo.addItem("縦", "portrait")
        self.orient_combo.addItem("横", "landscape")
        self.orient_combo.currentIndexChanged.connect(self._on_orientation_changed)
        form.addWidget(self.orient_combo)

        # 用紙サイズ
        form.addWidget(self._make_field_label("用紙サイズ"))
        self.paper_size_combo = QComboBox()
        self.paper_size_combo.setMinimumHeight(30)
        self.paper_size_combo.currentIndexChanged.connect(self._on_paper_size_changed)
        form.addWidget(self.paper_size_combo)

        # 両面印刷
        form.addWidget(self._make_field_label("両面印刷"))
        self.duplex_combo = QComboBox()
        self.duplex_combo.setMinimumHeight(30)
        self.duplex_combo.addItem("片面印刷", QPrinter.DuplexMode.DuplexNone)
        self.duplex_combo.addItem("両面（長辺とじ）", QPrinter.DuplexMode.DuplexLongSide)
        self.duplex_combo.addItem("両面（短辺とじ）", QPrinter.DuplexMode.DuplexShortSide)
        form.addWidget(self.duplex_combo)

        # 補助リンクボタン（プリンター固有の詳細設定）
        self.more_settings_btn = QPushButton("プリンターの詳細設定...")
        self.more_settings_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.more_settings_btn.setStyleSheet("""
            QPushButton {
                background: transparent;
                border: none;
                color: #0067C0;
                text-align: left;
                padding: 4px 0px;
                font-size: 12px;
            }
            QPushButton:hover {
                color: #004585;
                text-decoration: underline;
            }
        """)
        self.more_settings_btn.clicked.connect(self._open_system_settings)
        form.addWidget(self.more_settings_btn)

        form.addStretch()
        scroll.setWidget(form_widget)
        left_root.addWidget(scroll, 1)

        # 左パネル下部固定ボタン
        action_bar = QFrame()
        action_bar.setObjectName("printActionBar")
        action_bar.setStyleSheet("""
            QFrame#printActionBar {
                background-color: #F8FAFC;
                border-top: 1px solid #DCE3EC;
            }
        """)
        ab_layout = QHBoxLayout(action_bar)
        ab_layout.setContentsMargins(16, 12, 16, 12)
        ab_layout.setSpacing(8)

        self.print_btn = QPushButton(IconFactory.get("print", "#FFFFFF"), " 印刷")
        self.print_btn.setProperty("primary", True)
        self.print_btn.setMinimumHeight(36)
        self.print_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        self.print_btn.clicked.connect(self._on_print_clicked)
        ab_layout.addWidget(self.print_btn, 1)

        cancel_btn = QPushButton("キャンセル")
        cancel_btn.setMinimumHeight(36)
        cancel_btn.clicked.connect(self.reject)
        ab_layout.addWidget(cancel_btn)

        left_root.addWidget(action_bar)
        root.addWidget(left_panel)

        # ================= 右側：リアルタイムプレビュー =================
        right_panel = QWidget()
        right_layout = QVBoxLayout(right_panel)
        right_layout.setContentsMargins(0, 0, 0, 0)
        right_layout.setSpacing(0)

        # 右上部ミニツールバー
        pv_bar = QFrame()
        pv_bar.setObjectName("previewBar")
        pv_bar.setStyleSheet("""
            QFrame#previewBar {
                background-color: #FFFFFF;
                border-bottom: 1px solid #DCE3EC;
            }
            QFrame#previewBar QLabel {
                background: transparent;
                border: none;
            }
        """)
        pv_bar_l = QHBoxLayout(pv_bar)
        pv_bar_l.setContentsMargins(12, 7, 12, 7)
        pv_bar_l.setSpacing(6)

        self.info_label = QLabel("")
        self.info_label.setStyleSheet("color: #475569; font-size: 12px;")
        pv_bar_l.addWidget(self.info_label)

        pv_bar_l.addStretch()

        zoom_out_btn = QToolButton()
        zoom_out_btn.setIcon(IconFactory.get("zoom_out"))
        zoom_out_btn.setToolTip("縮小")
        zoom_out_btn.clicked.connect(lambda: self.preview.zoomOut(1.2))
        pv_bar_l.addWidget(zoom_out_btn)

        zoom_in_btn = QToolButton()
        zoom_in_btn.setIcon(IconFactory.get("zoom_in"))
        zoom_in_btn.setToolTip("拡大")
        zoom_in_btn.clicked.connect(lambda: self.preview.zoomIn(1.2))
        pv_bar_l.addWidget(zoom_in_btn)

        fit_w_btn = QToolButton()
        fit_w_btn.setIcon(IconFactory.get("fit_width"))
        fit_w_btn.setToolTip("幅に合わせる")
        fit_w_btn.clicked.connect(self.preview.fitToWidth)
        pv_bar_l.addWidget(fit_w_btn)

        fit_p_btn = QToolButton()
        fit_p_btn.setIcon(IconFactory.get("fit_page"))
        fit_p_btn.setToolTip("ページ全体に合わせる")
        fit_p_btn.clicked.connect(self.preview.fitInView)
        pv_bar_l.addWidget(fit_p_btn)

        right_layout.addWidget(pv_bar)

        # 中央プレビュー領域
        preview_bg = QFrame()
        preview_bg.setStyleSheet("QFrame { background-color: #DCE3EC; border: none; }")
        pv_layout = QVBoxLayout(preview_bg)
        pv_layout.setContentsMargins(12, 12, 12, 12)
        pv_layout.addWidget(self.preview)
        right_layout.addWidget(preview_bg, 1)

        # 右下部ナビゲーションバー
        footer = QFrame()
        footer.setObjectName("previewFooter")
        footer.setStyleSheet("""
            QFrame#previewFooter {
                background-color: #FFFFFF;
                border-top: 1px solid #DCE3EC;
            }
            QFrame#previewFooter QLabel {
                background: transparent;
                border: none;
            }
        """)
        f_layout = QHBoxLayout(footer)
        f_layout.setContentsMargins(14, 6, 14, 6)
        f_layout.setSpacing(8)

        hint_lbl = QLabel("左の設定を変更すると、プレビューに即座に反映されます。")
        hint_lbl.setStyleSheet("color: #64748B; font-size: 11px;")
        f_layout.addWidget(hint_lbl)

        f_layout.addStretch()

        self.prev_page_btn = QToolButton()
        self.prev_page_btn.setIcon(IconFactory.get("prev"))
        self.prev_page_btn.setToolTip("前のページ")
        self.prev_page_btn.clicked.connect(self._prev_preview_page)
        f_layout.addWidget(self.prev_page_btn)

        self.preview_page_spin = QSpinBox()
        self.preview_page_spin.setMinimum(1)
        self.preview_page_spin.setMaximum(max(1, len(self._page_indices)))
        self.preview_page_spin.setSuffix(f" / {max(1, len(self._page_indices))}")
        self.preview_page_spin.setMinimumWidth(84)
        self.preview_page_spin.valueChanged.connect(self.preview.setCurrentPage)
        f_layout.addWidget(self.preview_page_spin)

        self.next_page_btn = QToolButton()
        self.next_page_btn.setIcon(IconFactory.get("next"))
        self.next_page_btn.setToolTip("次のページ")
        self.next_page_btn.clicked.connect(self._next_preview_page)
        f_layout.addWidget(self.next_page_btn)

        self.preview.previewChanged.connect(self._on_preview_changed)
        right_layout.addWidget(footer)
        root.addWidget(right_panel, 1)

    @staticmethod
    def _make_field_label(text: str) -> QLabel:
        lbl = QLabel(text)
        lbl.setStyleSheet("color: #334155; font-size: 12px; font-weight: bold;")
        return lbl

    def _populate_printers(self):
        self.printer_combo.blockSignals(True)
        self.printer_combo.clear()
        default_name = QPrinterInfo.defaultPrinterName()
        default_idx = 0

        if not self._printers_info:
            self.printer_combo.addItem("（利用可能なプリンターが見つかりません）", "")
            self.print_btn.setEnabled(False)
        else:
            for idx, info in enumerate(self._printers_info):
                name = info.printerName()
                self.printer_combo.addItem(name, name)
                if name == default_name:
                    default_idx = idx
            self.printer_combo.setCurrentIndex(default_idx)
            self.print_btn.setEnabled(True)

        self.printer_combo.blockSignals(False)
        self._populate_paper_sizes()

    def _populate_paper_sizes(self):
        self._updating_sizes = True
        self.paper_size_combo.clear()
        printer_name = self.printer_combo.currentData() or ""
        selected_idx = 0
        added_ids: set[int] = set()

        info = None
        for p in self._printers_info:
            if p.printerName() == printer_name:
                info = p
                break

        sizes = info.supportedPageSizes() if info is not None else []
        if sizes:
            default_id = info.defaultPageSize().id() if info is not None else QPageSize.PageSizeId.A4
            for ps in sizes:
                pid = ps.id()
                if pid in added_ids:
                    continue
                added_ids.add(pid)
                self.paper_size_combo.addItem(ps.name(), pid)
                if pid == default_id:
                    selected_idx = self.paper_size_combo.count() - 1
        else:
            for fallback_id, fallback_name in (
                (QPageSize.PageSizeId.A4, "A4"),
                (QPageSize.PageSizeId.A3, "A3"),
                (QPageSize.PageSizeId.B4, "B4"),
                (QPageSize.PageSizeId.B5, "B5"),
                (QPageSize.PageSizeId.Letter, "Letter"),
            ):
                self.paper_size_combo.addItem(fallback_name, fallback_id)

        self.paper_size_combo.setCurrentIndex(selected_idx)
        self._updating_sizes = False

    def _sync_printer_from_ui(self):
        name = self.printer_combo.currentData() or ""
        if name:
            self.printer.setPrinterName(name)
        ps_id = self.paper_size_combo.currentData()
        if ps_id is not None:
            try:
                self.printer.setPageSize(QPageSize(ps_id))
            except Exception:
                pass
        self.printer.setCopyCount(self.copies_spin.value())
        self.printer.setColorMode(
            QPrinter.ColorMode.GrayScale if self._color_mode == "grayscale" else QPrinter.ColorMode.Color
        )
        duplex = self.duplex_combo.currentData()
        if duplex is not None:
            self.printer.setDuplex(duplex)

    def _on_printer_changed(self):
        self._populate_paper_sizes()
        self._sync_printer_from_ui()
        self.preview.updatePreview()

    def _on_paper_size_changed(self):
        if self._updating_sizes:
            return
        self._sync_printer_from_ui()
        self.preview.updatePreview()

    def _on_color_changed(self):
        self._color_mode = self.color_combo.currentData() or "color"
        self._sync_printer_from_ui()
        self._update_page_info()
        self.preview.updatePreview()

    def _parse_page_range(self, text: str) -> list[int]:
        if not self.doc:
            return []
        max_p = self.doc.page_count
        result: list[int] = []
        seen: set[int] = set()
        for part in text.replace("、", ",").replace(" ", "").split(","):
            if not part:
                continue
            if "-" in part:
                tokens = part.split("-", 1)
                if len(tokens) == 2 and tokens[0].isdigit() and tokens[1].isdigit():
                    start = max(1, min(int(tokens[0]), max_p))
                    end = max(1, min(int(tokens[1]), max_p))
                    if start > end:
                        start, end = end, start
                    for p in range(start - 1, end):
                        if p not in seen:
                            seen.add(p)
                            result.append(p)
            elif part.isdigit():
                p = int(part) - 1
                if 0 <= p < max_p and p not in seen:
                    seen.add(p)
                    result.append(p)
        return sorted(result)

    def _on_range_changed(self):
        mode = self.range_combo.currentData()
        self.custom_range_edit.setVisible(mode == "custom")
        if mode == "all":
            self._page_indices = list(range(self.doc.page_count))
        elif mode == "current":
            self._page_indices = [self.viewer.current_page]
        else:
            parsed = self._parse_page_range(self.custom_range_edit.text())
            self._page_indices = parsed if parsed else list(range(self.doc.page_count))
        self._update_page_info()
        self.preview.updatePreview()

    def _apply_custom_range(self):
        if self.range_combo.currentData() != "custom":
            return
        text = self.custom_range_edit.text().strip()
        if not text:
            self._page_indices = list(range(self.doc.page_count))
        else:
            parsed = self._parse_page_range(text)
            if not parsed:
                self.info_label.setText("ページ範囲の形式が正しくありません（例: 1-3, 5）")
                return
            self._page_indices = parsed
        self._update_page_info()
        self.preview.updatePreview()

    def _on_orientation_changed(self):
        self._orientation_mode = self.orient_combo.currentData() or "auto"
        self.preview.updatePreview()

    def _update_page_info(self):
        count = len(self._page_indices)
        self.preview_page_spin.blockSignals(True)
        self.preview_page_spin.setMaximum(max(1, count))
        self.preview_page_spin.setSuffix(f" / {max(1, count)}")
        self.preview_page_spin.setValue(1)
        self.preview_page_spin.blockSignals(False)
        color_txt = "モノクロ" if self._color_mode == "grayscale" else "カラー"
        self.info_label.setText(
            f"印刷対象: {count} ページ  |  {color_txt}  |  回転: {self.viewer.rotation}°"
        )

    def _on_preview_changed(self):
        cnt = max(1, self.preview.pageCount())
        cur = max(1, min(self.preview.currentPage(), cnt))
        self.preview_page_spin.blockSignals(True)
        self.preview_page_spin.setMaximum(cnt)
        self.preview_page_spin.setSuffix(f" / {cnt}")
        self.preview_page_spin.setValue(cur)
        self.preview_page_spin.blockSignals(False)
        self.prev_page_btn.setEnabled(cur > 1)
        self.next_page_btn.setEnabled(cur < cnt)

    def _prev_preview_page(self):
        cur = self.preview.currentPage()
        if cur > 1:
            self.preview.setCurrentPage(cur - 1)
            self._on_preview_changed()

    def _next_preview_page(self):
        cur = self.preview.currentPage()
        if cur < self.preview.pageCount():
            self.preview.setCurrentPage(cur + 1)
            self._on_preview_changed()

    def _on_paint_requested(self, printer: QPrinter):
        if not self._page_indices:
            return
        self.viewer.render_pages_to_printer(
            printer,
            self._page_indices,
            orientation_mode=self._orientation_mode,
            color_mode=self._color_mode,
            show_progress=False,
            parent=self,
        )

    def _open_system_settings(self):
        """プリンター固有の詳細設定（用紙種類など）が必要な場合のみ補助的にOSダイアログを開く"""
        self._sync_printer_from_ui()
        dialog = QPrintDialog(self.printer, self)
        dialog.setOption(QAbstractPrintDialog.PrintDialogOption.PrintPageRange, True)
        dialog.setOption(QAbstractPrintDialog.PrintDialogOption.PrintCurrentPage, True)
        dialog.setMinMax(1, self.doc.page_count)
        if self._page_indices:
            dialog.setFromTo(self._page_indices[0] + 1, self._page_indices[-1] + 1)

        if dialog.exec() == QPrintDialog.DialogCode.Accepted:
            # 変更内容を UI へ反映
            new_name = self.printer.printerName()
            idx = self.printer_combo.findData(new_name)
            if idx >= 0:
                self.printer_combo.blockSignals(True)
                self.printer_combo.setCurrentIndex(idx)
                self.printer_combo.blockSignals(False)
                self._populate_paper_sizes()
            self.copies_spin.setValue(max(1, self.printer.copyCount()))
            self._color_mode = (
                "grayscale"
                if self.printer.colorMode() == QPrinter.ColorMode.GrayScale
                else "color"
            )
            self.color_combo.setCurrentIndex(1 if self._color_mode == "grayscale" else 0)
            self._update_page_info()
            self.preview.updatePreview()

    def _on_print_clicked(self):
        if not self._page_indices:
            QMessageBox.warning(self, "印刷エラー", "印刷対象のページがありません。")
            return
        if not (self.printer_combo.currentData() or ""):
            QMessageBox.warning(self, "印刷エラー", "印刷先のプリンターを選択してください。")
            return

        self._sync_printer_from_ui()
        ok = self.viewer.render_pages_to_printer(
            self.printer,
            self._page_indices,
            orientation_mode=self._orientation_mode,
            color_mode=self._color_mode,
            show_progress=True,
            parent=self,
        )
        if ok:
            self.accept()


class HelpDialog(QDialog):
    """カードデザインとタブ切り替えを備えた見やすいヘルプダイアログ"""

    def __init__(self, initial_tab: int = 0, parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"{APP_NAME} ヘルプ")
        self.setWindowIcon(IconFactory.get("help"))
        self.resize(680, 560)
        self.setMinimumSize(580, 460)
        self._init_ui(initial_tab)

    def showEvent(self, event):
        super().showEvent(event)
        apply_windows_light_titlebar(self)

    def _init_ui(self, initial_tab: int):
        root = QVBoxLayout(self)
        root.setContentsMargins(0, 0, 0, 0)
        root.setSpacing(0)

        # ヘッダーバナー
        banner = QFrame()
        banner.setObjectName("helpBanner")
        banner.setStyleSheet("""
            QFrame#helpBanner {
                background-color: #FFFFFF;
                border-bottom: 1px solid #DCE3EC;
            }
            QFrame#helpBanner QLabel {
                background: transparent;
                border: none;
            }
        """)
        b_layout = QHBoxLayout(banner)
        b_layout.setContentsMargins(22, 16, 22, 16)
        b_layout.setSpacing(14)

        logo = QLabel()
        logo.setPixmap(IconFactory.render_app_pixmap(48))
        b_layout.addWidget(logo)

        title_col = QVBoxLayout()
        title_col.setSpacing(2)
        app_title = QLabel(f"{APP_NAME}")
        app_title.setStyleSheet("font-size: 18px; font-weight: bold; color: #0F172A;")
        title_col.addWidget(app_title)

        sub = QLabel("起動と描画の速さに特化したデスクトップ PDF ビューア")
        sub.setStyleSheet("font-size: 12px; color: #64748B;")
        title_col.addWidget(sub)
        b_layout.addLayout(title_col, 1)

        ver_badge = QLabel(APP_VERSION)
        ver_badge.setStyleSheet("""
            background-color: #E6F2FF;
            color: #0056A3;
            border: 1px solid #BFDBFE;
            border-radius: 10px;
            padding: 3px 10px;
            font-size: 12px;
            font-weight: bold;
        """)
        b_layout.addWidget(ver_badge)
        root.addWidget(banner)

        # タブ本体
        self.tabs = QTabWidget()
        self.tabs.setStyleSheet("""
            QTabWidget::pane {
                border: none;
                background-color: #F5F7FA;
            }
            QTabBar::tab {
                background-color: transparent;
                color: #475569;
                padding: 9px 18px;
                margin-right: 4px;
                border-bottom: 2px solid transparent;
                font-size: 13px;
            }
            QTabBar::tab:hover {
                color: #0F172A;
                background-color: #EDF2F7;
            }
            QTabBar::tab:selected {
                color: #0056A3;
                border-bottom: 2px solid #0067C0;
                font-weight: bold;
            }
        """)
        self.tabs.addTab(self._build_guide_tab(), "使い方・特徴")
        self.tabs.addTab(self._build_shortcut_tab(), "ショートカット")
        self.tabs.addTab(self._build_about_tab(), "バージョン情報")
        self.tabs.setCurrentIndex(max(0, min(initial_tab, 2)))
        root.addWidget(self.tabs, 1)

        # フッター
        footer = QFrame()
        footer.setObjectName("helpFooter")
        footer.setStyleSheet("""
            QFrame#helpFooter {
                background-color: #FFFFFF;
                border-top: 1px solid #DCE3EC;
            }
            QFrame#helpFooter QLabel {
                background: transparent;
                border: none;
            }
        """)
        f_layout = QHBoxLayout(footer)
        f_layout.setContentsMargins(18, 10, 18, 10)
        f_hint = QLabel("お困りの場合はメニューの「設定」から関連付けも確認できます。")
        f_hint.setStyleSheet("color: #64748B; font-size: 11px;")
        f_layout.addWidget(f_hint)
        f_layout.addStretch()
        close_btn = QPushButton("閉じる")
        close_btn.setProperty("primary", True)
        close_btn.setMinimumWidth(92)
        close_btn.clicked.connect(self.accept)
        f_layout.addWidget(close_btn)
        root.addWidget(footer)

    def _make_card(self, icon_name: str, title: str, body: str) -> QFrame:
        card = QFrame()
        card.setObjectName("helpCard")
        card.setStyleSheet("""
            QFrame#helpCard {
                background-color: #FFFFFF;
                border: 1px solid #DCE3EC;
                border-radius: 8px;
            }
            QFrame#helpCard QLabel {
                background: transparent;
                border: none;
            }
        """)
        h = QHBoxLayout(card)
        h.setContentsMargins(14, 12, 14, 12)
        h.setSpacing(12)

        icon_box = QLabel()
        icon_box.setFixedSize(34, 34)
        icon_box.setAlignment(Qt.AlignmentFlag.AlignCenter)
        icon_box.setPixmap(IconFactory.get(icon_name, "#0067C0").pixmap(20, 20))
        icon_box.setStyleSheet("""
            background-color: #EBF4FF;
            border: 1px solid #DBEAFE;
            border-radius: 8px;
        """)
        h.addWidget(icon_box, 0, Qt.AlignmentFlag.AlignTop)

        col = QVBoxLayout()
        col.setSpacing(3)
        t_lbl = QLabel(title)
        t_lbl.setStyleSheet("font-size: 13px; font-weight: bold; color: #0F172A;")
        col.addWidget(t_lbl)
        b_lbl = QLabel(body)
        b_lbl.setWordWrap(True)
        b_lbl.setStyleSheet("font-size: 12px; color: #475569; line-height: 1.45;")
        col.addWidget(b_lbl)
        h.addLayout(col, 1)
        return card

    def _build_guide_tab(self) -> QWidget:
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setStyleSheet("background-color: #F5F7FA;")

        content = QWidget()
        content.setStyleSheet("background-color: #F5F7FA;")
        layout = QVBoxLayout(content)
        layout.setContentsMargins(18, 16, 18, 16)
        layout.setSpacing(10)

        cards = [
            (
                "open",
                "ファイルを開く（ドラッグ＆ドロップ対応）",
                "PDF をウィンドウへ直接ドロップするか、Ctrl+O で開けます。一度開いたファイルは「ファイル」→「最近開いたファイル」からすぐ開き直せます。",
            ),
            (
                "link",
                "エクスプローラーからダブルクリックで開く",
                "メニューの「設定」→「PDFファイルの関連付け設定...」から登録すると、PDF をダブルクリックするだけで直接起動できます。",
            ),
            (
                "single_page",
                "単一ページ表示と A3・A4 自動サイズ調整",
                "ツールバーの「単一ページ」を押すと 1 ページずつ画面ぴったりに表示します。A3 図面と A4 資料が混在していても自動で最適倍率に調整します。",
            ),
            (
                "print_preview",
                "印刷プレビューと印刷",
                "ツールバーの「印刷」ボタン（または Ctrl+P）を押すとプレビュー画面が開きます。仕上がり・向き・ページ範囲を確認してからそのまま印刷できます。",
            ),
            (
                "search",
                "ページ内文字検索",
                "Ctrl+F で検索バーを開き、キーワードを入力して Enter を押すと、PDF 内の一致箇所をハイライトして順にジャンプできます。",
            ),
            (
                "toc",
                "目次ジャンプ・回転・拡大縮小",
                "「目次」ボタンでしおりを表示して見出しへ移動できます。左ドラッグで画面移動、Ctrl+ホイールでカーソル位置を中心に拡大・縮小できます。",
            ),
        ]
        for icon_name, title, body in cards:
            layout.addWidget(self._make_card(icon_name, title, body))

        layout.addStretch()
        scroll.setWidget(content)
        return scroll

    def _build_shortcut_tab(self) -> QWidget:
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        scroll.setFrameShape(QFrame.Shape.NoFrame)
        scroll.setStyleSheet("background-color: #F5F7FA;")

        content = QWidget()
        content.setStyleSheet("background-color: #F5F7FA;")
        layout = QVBoxLayout(content)
        layout.setContentsMargins(18, 16, 18, 16)
        layout.setSpacing(12)

        sections = [
            (
                "ファイル・検索・印刷",
                [
                    ("Ctrl + O", "PDF ファイルを開く"),
                    ("Ctrl + P", "印刷プレビューを開いて印刷"),
                    ("Ctrl + F", "ページ内文字検索（Esc で閉じる）"),
                    ("Ctrl + W", "現在のファイルを閉じる"),
                    ("F11", "フルスクリーン表示の切り替え"),
                ],
            ),
            (
                "ページ移動",
                [
                    ("← / →", "前のページ / 次のページ"),
                    ("↑ / ↓", "高速縦スクロール"),
                    ("Space / Shift + Space", "1 画面下へ / 1 画面上へ"),
                    ("PageUp / PageDown", "前後のページまたは 1 画面移動"),
                    ("Home / End", "最初のページ / 最後のページ"),
                ],
            ),
            (
                "拡大・縮小・回転",
                [
                    ("Ctrl + ホイール / + / -", "拡大・縮小"),
                    ("Ctrl + 0", "実際のサイズ（100%）"),
                    ("Ctrl + 1 / Ctrl + 2", "幅に合わせる / ページに合わせる"),
                    ("Ctrl + Shift + L / R", "左回転 / 右回転"),
                ],
            ),
            (
                "マウス操作",
                [
                    ("左クリックドラッグ", "手のひらツールで画面移動"),
                    ("Shift + ホイール", "横方向にスクロール"),
                    ("ホイール（単一ページ時）", "ページ端で前後のページへ移動"),
                ],
            ),
        ]

        for sec_title, rows in sections:
            card = QFrame()
            card.setObjectName("scCard")
            card.setStyleSheet("""
                QFrame#scCard {
                    background-color: #FFFFFF;
                    border: 1px solid #DCE3EC;
                    border-radius: 8px;
                }
                QFrame#scCard QLabel {
                    background: transparent;
                    border: none;
                }
            """)
            cl = QVBoxLayout(card)
            cl.setContentsMargins(14, 12, 14, 10)
            cl.setSpacing(6)

            hdr = QLabel(sec_title)
            hdr.setStyleSheet("font-size: 13px; font-weight: bold; color: #0056A3;")
            cl.addWidget(hdr)

            for idx, (keys, desc) in enumerate(rows):
                if idx > 0:
                    line = QFrame()
                    line.setFixedHeight(1)
                    line.setStyleSheet("background-color: #F1F5F9;")
                    cl.addWidget(line)
                row = QHBoxLayout()
                row.setContentsMargins(0, 3, 0, 3)

                key_lbl = QLabel(keys)
                key_lbl.setFixedWidth(185)
                key_lbl.setStyleSheet("""
                    background-color: #F1F5F9;
                    color: #1E293B;
                    border: 1px solid #CBD5E1;
                    border-radius: 5px;
                    padding: 2px 8px;
                    font-size: 11px;
                    font-weight: bold;
                """)
                row.addWidget(key_lbl)

                desc_lbl = QLabel(desc)
                desc_lbl.setStyleSheet("color: #334155; font-size: 12px; padding-left: 8px;")
                row.addWidget(desc_lbl, 1)
                cl.addLayout(row)

            layout.addWidget(card)

        layout.addStretch()
        scroll.setWidget(content)
        return scroll

    def _build_about_tab(self) -> QWidget:
        panel = QWidget()
        panel.setStyleSheet("background-color: #F5F7FA;")
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(18, 18, 18, 18)
        layout.setSpacing(12)

        card = QFrame()
        card.setObjectName("aboutCard")
        card.setStyleSheet("""
            QFrame#aboutCard {
                background-color: #FFFFFF;
                border: 1px solid #DCE3EC;
                border-radius: 10px;
            }
            QFrame#aboutCard QLabel {
                background: transparent;
                border: none;
            }
        """)
        cl = QVBoxLayout(card)
        cl.setContentsMargins(24, 22, 24, 20)
        cl.setSpacing(8)
        cl.setAlignment(Qt.AlignmentFlag.AlignCenter)

        logo = QLabel()
        logo.setAlignment(Qt.AlignmentFlag.AlignCenter)
        logo.setPixmap(IconFactory.render_app_pixmap(64))
        cl.addWidget(logo)

        name_lbl = QLabel(APP_NAME)
        name_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        name_lbl.setStyleSheet("font-size: 20px; font-weight: bold; color: #0F172A;")
        cl.addWidget(name_lbl)

        ver_lbl = QLabel(f"バージョン {APP_VERSION}")
        ver_lbl.setAlignment(Qt.AlignmentFlag.AlignCenter)
        ver_lbl.setStyleSheet("font-size: 13px; color: #0067C0; font-weight: bold;")
        cl.addWidget(ver_lbl)

        desc = QLabel(
            "非同期レンダリングと先読みキャッシュにより、\n"
            "大容量資料や図面 PDF でも快適に閲覧できる Windows 向け PDF ビューアです。"
        )
        desc.setAlignment(Qt.AlignmentFlag.AlignCenter)
        desc.setStyleSheet("font-size: 12px; color: #475569; margin-top: 4px;")
        cl.addWidget(desc)

        tech = QLabel("Powered by PyQt6 & PyMuPDF  |  常時ライトモード対応")
        tech.setAlignment(Qt.AlignmentFlag.AlignCenter)
        tech.setStyleSheet("font-size: 11px; color: #94A3B8; margin-top: 8px;")
        cl.addWidget(tech)

        layout.addWidget(card)

        notes_card = QFrame()
        notes_card.setObjectName("notesCard")
        notes_card.setStyleSheet("""
            QFrame#notesCard {
                background-color: #FFFFFF;
                border: 1px solid #DCE3EC;
                border-radius: 10px;
            }
            QFrame#notesCard QLabel {
                background: transparent;
                border: none;
            }
        """)
        nl = QVBoxLayout(notes_card)
        nl.setContentsMargins(18, 14, 18, 14)
        nl.setSpacing(6)
        n_title = QLabel(f"{APP_VERSION} の主な更新内容")
        n_title.setStyleSheet("font-size: 13px; font-weight: bold; color: #0F172A;")
        nl.addWidget(n_title)

        n_body = QLabel(
            "・ツールバーに印刷アイコンとボタンを追加し、ワンクリックでアクセス可能に\n"
            "・印刷プレビュー画面を新設（範囲指定・用紙の向き自動/縦/横切り替え・ズーム確認）\n"
            "・ヘルプ画面をカード＆タブ形式の見やすいデザインへ刷新\n"
            "・エクスプローラーからのダブルクリック起動（関連付け設定）と高速非同期描画を搭載"
        )
        n_body.setWordWrap(True)
        n_body.setStyleSheet("font-size: 12px; color: #334155; line-height: 1.55;")
        nl.addWidget(n_body)

        layout.addWidget(notes_card)
        layout.addStretch()
        return panel


class PixmapCache:
    """メモリ上限付きのページ描画LRUキャッシュ"""

    def __init__(self, max_bytes: int = 200 * 1024 * 1024, max_items: int = 40):
        self._cache: OrderedDict[tuple, tuple[QPixmap, int]] = OrderedDict()
        self._max_bytes = max_bytes
        self._max_items = max_items
        self._current_bytes = 0

    def get(self, key: tuple) -> QPixmap | None:
        item = self._cache.get(key)
        if item is None:
            return None
        self._cache.move_to_end(key)
        return item[0]

    def put(self, key: tuple, pixmap: QPixmap):
        size_bytes = max(1, pixmap.width() * pixmap.height() * 4)
        if key in self._cache:
            _, old_bytes = self._cache.pop(key)
            self._current_bytes -= old_bytes

        self._cache[key] = (pixmap, size_bytes)
        self._current_bytes += size_bytes

        while len(self._cache) > self._max_items or (
            self._current_bytes > self._max_bytes and len(self._cache) > 1
        ):
            _, (_, evicted_bytes) = self._cache.popitem(last=False)
            self._current_bytes -= evicted_bytes

    def clear(self):
        self._cache.clear()
        self._current_bytes = 0


class PdfRenderWorker(QThread):
    """専用スレッドでPyMuPDFレンダリングを非同期実行するワーカー"""

    page_rendered = pyqtSignal(int, int, int, float, int, float, QImage)

    def __init__(self, parent=None):
        super().__init__(parent)
        self._lock = threading.Lock()
        self._cond = threading.Condition(self._lock)
        self._running = True
        self._doc_id = 0
        self._render_gen = 0
        self._pending_open: tuple[int, str, str] | None = None
        self._pending_close = False
        self._queue: list[tuple[int, int, int, int, int, float, int, float]] = []
        self._queued_keys: set[tuple[int, int, int]] = set()
        self._seq = 0
        self._doc = None

    def open_document(self, doc_id: int, file_path: str, password: str = ""):
        with self._cond:
            self._doc_id = doc_id
            self._pending_open = (doc_id, file_path, password)
            self._pending_close = False
            self._queue.clear()
            self._queued_keys.clear()
            self._cond.notify_all()

    def close_document(self, doc_id: int):
        with self._cond:
            self._doc_id = doc_id
            self._pending_open = None
            self._pending_close = True
            self._queue.clear()
            self._queued_keys.clear()
            self._cond.notify_all()

    def set_render_generation(self, render_gen: int):
        with self._cond:
            self._render_gen = render_gen
            self._queue.clear()
            self._queued_keys.clear()
            self._cond.notify_all()

    def request_page(
        self,
        doc_id: int,
        render_gen: int,
        page_index: int,
        zoom: float,
        rotation: int,
        dpr: float,
        priority: int = 0,
    ):
        with self._cond:
            if doc_id != self._doc_id or render_gen != self._render_gen:
                return
            dedup_key = (doc_id, render_gen, page_index)
            if dedup_key in self._queued_keys:
                return
            self._queued_keys.add(dedup_key)
            self._seq += 1
            heapq.heappush(
                self._queue,
                (priority, self._seq, doc_id, render_gen, page_index, zoom, rotation, dpr),
            )
            self._cond.notify()

    def stop(self):
        with self._cond:
            self._running = False
            self._queue.clear()
            self._queued_keys.clear()
            self._cond.notify_all()
        self.wait(3000)

    def _safe_close_doc(self):
        if self._doc is not None:
            try:
                self._doc.close()
            except Exception:
                pass
            self._doc = None

    def run(self):
        try:
            while True:
                task = None
                open_req = None
                do_close = False

                with self._cond:
                    while (
                        self._running
                        and self._pending_open is None
                        and not self._pending_close
                        and not self._queue
                    ):
                        self._cond.wait()

                    if not self._running:
                        break

                    if self._pending_close:
                        do_close = True
                        self._pending_close = False
                    elif self._pending_open is not None:
                        open_req = self._pending_open
                        self._pending_open = None
                    elif self._queue:
                        task = heapq.heappop(self._queue)
                        self._queued_keys.discard((task[2], task[3], task[4]))

                if do_close:
                    self._safe_close_doc()
                    continue

                if open_req is not None:
                    req_doc_id, path, password = open_req
                    self._safe_close_doc()
                    try:
                        doc = fitz.open(path)
                        if doc.needs_pass and password:
                            doc.authenticate(password)
                        with self._lock:
                            if req_doc_id == self._doc_id:
                                self._doc = doc
                            else:
                                doc.close()
                    except Exception:
                        self._safe_close_doc()
                    continue

                if task is None:
                    continue

                _, _, req_doc_id, req_render_gen, page_index, zoom, rotation, dpr = task
                with self._lock:
                    if (
                        req_doc_id != self._doc_id
                        or req_render_gen != self._render_gen
                        or self._doc is None
                    ):
                        continue
                    doc = self._doc

                if page_index < 0 or page_index >= doc.page_count:
                    continue

                try:
                    page = doc.load_page(page_index)
                    eff_dpr = dpr
                    base_w = max(1.0, page.rect.width * zoom)
                    base_h = max(1.0, page.rect.height * zoom)
                    est_pixels = base_w * base_h * eff_dpr * eff_dpr
                    if est_pixels > MAX_RENDER_PIXELS:
                        scale_limit = (MAX_RENDER_PIXELS / max(1.0, base_w * base_h)) ** 0.5
                        eff_dpr = max(0.5, min(eff_dpr, scale_limit))

                    mat = fitz.Matrix(zoom * eff_dpr, zoom * eff_dpr).prerotate(rotation)
                    pix = page.get_pixmap(matrix=mat, alpha=False)

                    # スレッド間で安全に渡すため QImage をコピーしてバッファを独立させる
                    qimg = QImage(
                        pix.samples,
                        pix.width,
                        pix.height,
                        pix.stride,
                        QImage.Format.Format_RGB888,
                    ).copy()
                    qimg.setDevicePixelRatio(eff_dpr)

                    with self._lock:
                        still_valid = (
                            req_doc_id == self._doc_id
                            and req_render_gen == self._render_gen
                        )
                    if still_valid:
                        self.page_rendered.emit(
                            req_doc_id, req_render_gen, page_index, zoom, rotation, dpr, qimg
                        )
                except Exception:
                    pass
        finally:
            self._safe_close_doc()


class PdfPageWidget(QWidget):
    """スムーズズームプレビューと検索ハイライト描画を備えたPDFページウィジェット"""

    def __init__(self, page_index: int, page_rect: fitz.Rect, parent=None):
        super().__init__(parent)
        self.page_index = page_index
        self.page_rect = fitz.Rect(page_rect)
        self._pixmap: QPixmap | None = None
        self._preview_pixmap: QPixmap | None = None
        self._zoom = DEFAULT_ZOOM
        self._rotation = 0
        self._highlights: list[tuple[fitz.Rect, bool]] = []
        self.setAttribute(Qt.WidgetAttribute.WA_OpaquePaintEvent, True)

    def has_pixmap(self) -> bool:
        return self._pixmap is not None and not self._pixmap.isNull()

    def set_transform_state(self, zoom: float, rotation: int, keep_preview: bool):
        if keep_preview and self._pixmap is not None and not self._pixmap.isNull():
            self._preview_pixmap = self._pixmap
        elif not keep_preview:
            self._preview_pixmap = None
        self._pixmap = None
        self._zoom = zoom
        self._rotation = rotation
        self.update()

    def set_rendered_pixmap(self, pixmap: QPixmap):
        self._pixmap = pixmap
        self._preview_pixmap = None
        self.update()

    def release_pixmap(self):
        if self._pixmap is not None or self._preview_pixmap is not None:
            self._pixmap = None
            self._preview_pixmap = None
            self.update()

    def set_highlights(self, highlights: list[tuple[fitz.Rect, bool]]):
        if self._highlights != highlights:
            self._highlights = highlights
            self.update()

    def pdf_rect_to_widget_rect(self, pdf_rect: fitz.Rect) -> QRectF:
        mat = fitz.Matrix(self._zoom, self._zoom).prerotate(self._rotation)
        page_bbox = self.page_rect * mat
        hit_bbox = pdf_rect * mat
        return QRectF(
            hit_bbox.x0 - page_bbox.x0,
            hit_bbox.y0 - page_bbox.y0,
            hit_bbox.width,
            hit_bbox.height,
        )

    def paintEvent(self, event):
        painter = QPainter(self)
        rect = self.rect()

        # 用紙の白背景
        painter.fillRect(rect, QColor("#FFFFFF"))

        if self._pixmap is not None and not self._pixmap.isNull():
            painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
            painter.drawPixmap(rect, self._pixmap)
        elif self._preview_pixmap is not None and not self._preview_pixmap.isNull():
            painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
            painter.drawPixmap(rect, self._preview_pixmap)

        # 検索ハイライトのオーバーレイ描画（PDF再レンダリング不要）
        if self._highlights:
            painter.setRenderHint(QPainter.RenderHint.Antialiasing, True)
            for pdf_rect, is_active in self._highlights:
                wrect = self.pdf_rect_to_widget_rect(pdf_rect)
                if is_active:
                    painter.fillRect(wrect, QColor(255, 145, 0, 115))
                    painter.setPen(QPen(QColor(234, 88, 12, 220), 1.5))
                    painter.drawRect(wrect)
                else:
                    painter.fillRect(wrect, QColor(250, 204, 21, 105))

        # ページの繊細な枠線
        painter.setPen(QPen(QColor("#CBD5E1"), 1))
        painter.setBrush(Qt.BrushStyle.NoBrush)
        painter.drawRect(rect.adjusted(0, 0, -1, -1))
        painter.end()


class WelcomeWidget(QWidget):
    """PDF未読み込み時に表示する分かりやすいウェルカム画面"""

    open_requested = pyqtSignal()
    associate_requested = pyqtSignal()

    def __init__(self, parent=None):
        super().__init__(parent)
        self._init_ui()

    def _init_ui(self):
        self.setObjectName("welcomeRoot")
        self.setAttribute(Qt.WidgetAttribute.WA_StyledBackground, True)
        self.setStyleSheet("QWidget#welcomeRoot { background-color: #EDF1F6; }")
        outer = QVBoxLayout(self)
        outer.setAlignment(Qt.AlignmentFlag.AlignCenter)

        card = QFrame()
        card.setFixedWidth(480)
        card.setObjectName("welcomeCard")
        card.setStyleSheet("""
            QFrame#welcomeCard {
                background-color: #FFFFFF;
                border: 2px dashed #CBD5E1;
                border-radius: 14px;
            }
            QFrame#welcomeCard QLabel {
                background: transparent;
                border: none;
            }
        """)

        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(36, 36, 36, 32)
        card_layout.setSpacing(14)
        card_layout.setAlignment(Qt.AlignmentFlag.AlignCenter)

        logo_label = QLabel()
        logo_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        logo_label.setPixmap(IconFactory.render_app_pixmap(72))
        logo_label.setStyleSheet("background: transparent; border: none;")
        card_layout.addWidget(logo_label)

        title = QLabel(f"{APP_NAME}")
        title.setAlignment(Qt.AlignmentFlag.AlignCenter)
        title.setStyleSheet("font-size: 20px; font-weight: bold; color: #0F172A; background: transparent;")
        card_layout.addWidget(title)

        subtitle = QLabel("PDF ファイルをここにドラッグ＆ドロップするか、\n下のボタンからファイルを開いてください。")
        subtitle.setAlignment(Qt.AlignmentFlag.AlignCenter)
        subtitle.setStyleSheet("font-size: 13px; color: #475569; background: transparent; line-height: 1.5;")
        card_layout.addWidget(subtitle)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(10)
        btn_row.setContentsMargins(0, 8, 0, 4)

        open_btn = QPushButton("PDF ファイルを開く (Ctrl+O)")
        open_btn.setProperty("primary", True)
        open_btn.setMinimumHeight(38)
        open_btn.setCursor(Qt.CursorShape.PointingHandCursor)
        open_btn.clicked.connect(self.open_requested.emit)
        btn_row.addWidget(open_btn)

        card_layout.addLayout(btn_row)

        if WindowsPdfAssociation.is_supported():
            assoc_btn = QPushButton("エクスプローラーでダブルクリック起動を設定...")
            assoc_btn.setMinimumHeight(34)
            assoc_btn.setCursor(Qt.CursorShape.PointingHandCursor)
            assoc_btn.clicked.connect(self.associate_requested.emit)
            card_layout.addWidget(assoc_btn)

        hint = QLabel(
            "便利な操作:  Ctrl+ホイール で拡大縮小  /  ドラッグで画面移動  /  Ctrl+F で文字検索"
        )
        hint.setAlignment(Qt.AlignmentFlag.AlignCenter)
        hint.setWordWrap(True)
        hint.setStyleSheet("font-size: 11px; color: #64748B; background: transparent; margin-top: 6px;")
        card_layout.addWidget(hint)

        outer.addWidget(card)


class PdfViewMiya(QMainWindow):
    """高速・軽量デスクトップPDFビューア メインウィンドウ"""

    window_closed = pyqtSignal(object)

    def __init__(self, window_manager=None):
        super().__init__()
        self.window_manager = window_manager
        self.setWindowTitle(APP_NAME)
        self.setWindowIcon(IconFactory.create_app_icon())
        self.resize(1200, 800)
        self.setAcceptDrops(True)

        # 設定管理
        self.settings = QSettings(ORG_NAME, APP_NAME)

        # ドキュメント・表示状態
        self.doc = None
        self.file_path: str | None = None
        self._doc_password: str = ""
        self.zoom = DEFAULT_ZOOM
        self.rotation = 0
        self.page_widgets: list[PdfPageWidget] = []
        self.page_base_rects: list[fitz.Rect] = []
        self.page_y_tops: list[int] = []
        self.page_y_bottoms: list[int] = []
        self.current_page = 0
        self.is_updating_ui = False
        self.is_single_page_mode = False
        self.auto_fit_mode: str | None = None  # "width", "page", or None

        # 目次とページの対応管理
        self._toc_items_by_page: list[tuple[int, QTreeWidgetItem]] = []

        # 検索状態
        self._search_query = ""
        self._search_matches: list[tuple[int, fitz.Rect]] = []
        self._search_index = -1

        # パン（ドラッグ移動）用の状態
        self.is_panning = False
        self.last_mouse_global_pos: QPointF | None = None

        # 単一ページモードでのホイール連続ページめくり誤爆防止
        self._last_wheel_page_turn = 0.0

        # 非同期レンダリング管理（ドキュメント世代と描画世代を分離）
        self._doc_id = 0
        self._render_generation = 0
        self._pixmap_cache = PixmapCache()
        self._render_worker = PdfRenderWorker(self)
        self._render_worker.page_rendered.connect(self._on_page_rendered)

        # リサイズ追従デバウンスタイマー
        self._resize_timer = QTimer(self)
        self._resize_timer.setSingleShot(True)
        self._resize_timer.setInterval(80)
        self._resize_timer.timeout.connect(self._on_delayed_resize)

        self._ui_ready = False
        self._init_ui()
        self._ui_ready = True
        self._render_worker.start()
        self._update_document_actions_enabled(False)
        self._update_recent_files_menu()

    def showEvent(self, event):
        super().showEvent(event)
        apply_windows_light_titlebar(self)

    def closeEvent(self, event):
        self._close_current_document(clear_ui=False)
        self._render_worker.stop()
        self.window_closed.emit(self)
        super().closeEvent(event)

    def resizeEvent(self, event):
        super().resizeEvent(event)
        if self.doc is not None and self.auto_fit_mode in ("width", "page"):
            self._resize_timer.start()

    def _init_ui(self):
        self._init_menu()
        self._init_toolbar()

        # 中央エリア：ウェルカム画面 と PDFビューア を切り替え
        self.central_stack = QStackedWidget()
        self.setCentralWidget(self.central_stack)

        # ページ0: ウェルカム画面
        self.welcome_widget = WelcomeWidget()
        self.welcome_widget.open_requested.connect(self.open_pdf)
        self.welcome_widget.associate_requested.connect(self.open_association_dialog)
        self.central_stack.addWidget(self.welcome_widget)

        # ページ1: メインビューアコンテナ（検索バー + Splitter）
        viewer_container = QWidget()
        viewer_vbox = QVBoxLayout(viewer_container)
        viewer_vbox.setContentsMargins(0, 0, 0, 0)
        viewer_vbox.setSpacing(0)

        # インライン検索バー（初期は非表示）
        self.search_bar = self._build_search_bar()
        self.search_bar.setVisible(False)
        viewer_vbox.addWidget(self.search_bar)

        # メインレイアウト（Splitterで目次とビューアを分割）
        self.splitter = QSplitter(Qt.Orientation.Horizontal)
        self.splitter.splitterMoved.connect(self._on_splitter_moved)
        viewer_vbox.addWidget(self.splitter, 1)

        # 左側：目次（TOC）パネル
        self.toc_panel = QWidget()
        self.toc_panel.setMinimumWidth(180)
        toc_layout = QVBoxLayout(self.toc_panel)
        toc_layout.setContentsMargins(0, 0, 0, 0)
        toc_layout.setSpacing(0)

        toc_header = QFrame()
        toc_header.setStyleSheet(
            "background-color: #F8FAFC; border-bottom: 1px solid #E2E8F0;"
        )
        toc_header_layout = QHBoxLayout(toc_header)
        toc_header_layout.setContentsMargins(12, 6, 6, 6)
        toc_title = QLabel("目次")
        toc_title.setStyleSheet("font-weight: bold; color: #334155; border: none;")
        toc_header_layout.addWidget(toc_title)
        toc_header_layout.addStretch()
        toc_close_btn = QToolButton()
        toc_close_btn.setIcon(IconFactory.get("close"))
        toc_close_btn.setToolTip("目次を閉じる")
        toc_close_btn.setAutoRaise(True)
        toc_close_btn.clicked.connect(lambda: self.toc_action.setChecked(False))
        toc_close_btn.clicked.connect(lambda: self.toggle_toc(False))
        toc_header_layout.addWidget(toc_close_btn)
        toc_layout.addWidget(toc_header)

        self.toc_tree = QTreeWidget()
        self.toc_tree.setHeaderHidden(True)
        self.toc_tree.setIndentation(16)
        self.toc_tree.itemClicked.connect(self.on_toc_clicked)
        toc_layout.addWidget(self.toc_tree, 1)

        self.splitter.addWidget(self.toc_panel)
        self.toc_panel.setVisible(False)

        # 右側：スクロールエリア（メインビュー）
        self.scroll_area = QScrollArea()
        self.scroll_area.setWidgetResizable(True)
        self.scroll_area.setFrameShape(QFrame.Shape.NoFrame)
        self.scroll_area.setStyleSheet("QScrollArea { background-color: #DCE3EC; }")
        self.scroll_area.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.splitter.addWidget(self.scroll_area)

        self.splitter.setSizes([240, 960])

        self.scroll_widget = QWidget()
        self.scroll_widget.setStyleSheet("background-color: #DCE3EC;")
        self.scroll_layout = QVBoxLayout(self.scroll_widget)
        self.scroll_layout.setAlignment(Qt.AlignmentFlag.AlignHCenter | Qt.AlignmentFlag.AlignTop)
        self.scroll_layout.setSpacing(16)
        self.scroll_layout.setContentsMargins(20, 20, 20, 20)
        self.scroll_area.setWidget(self.scroll_widget)

        self.central_stack.addWidget(viewer_container)
        self.central_stack.setCurrentIndex(0)

        # スクロールイベント
        self.scroll_area.verticalScrollBar().valueChanged.connect(self.on_scroll)
        self.scroll_area.horizontalScrollBar().valueChanged.connect(self.on_scroll)

        # イベントフィルター（全ウィジェット生成後にまとめて登録）
        self.search_input.installEventFilter(self)
        self.scroll_area.installEventFilter(self)
        self.scroll_area.viewport().installEventFilter(self)
        self.scroll_area.viewport().setCursor(Qt.CursorShape.OpenHandCursor)

        # ステータスバー
        self._init_status_bar()

    def _build_search_bar(self) -> QFrame:
        bar = QFrame()
        bar.setStyleSheet(
            "QFrame { background-color: #F8FAFC; border-bottom: 1px solid #DCE3EC; }"
        )
        layout = QHBoxLayout(bar)
        layout.setContentsMargins(12, 6, 12, 6)
        layout.setSpacing(6)

        lbl = QLabel("検索:")
        lbl.setStyleSheet("color: #334155; border: none;")
        layout.addWidget(lbl)

        self.search_input = QLineEdit()
        self.search_input.setPlaceholderText("キーワードを入力して Enter...")
        self.search_input.setMaximumWidth(280)
        self.search_input.returnPressed.connect(self._on_search_enter)
        self.search_input.textChanged.connect(self._on_search_text_changed)
        layout.addWidget(self.search_input)

        self.search_count_label = QLabel("")
        self.search_count_label.setMinimumWidth(68)
        self.search_count_label.setStyleSheet("color: #64748B; border: none;")
        layout.addWidget(self.search_count_label)

        prev_btn = QToolButton()
        prev_btn.setIcon(IconFactory.get("prev"))
        prev_btn.setToolTip("前の一致箇所 (Shift+Enter)")
        prev_btn.clicked.connect(self.search_prev)
        layout.addWidget(prev_btn)

        next_btn = QToolButton()
        next_btn.setIcon(IconFactory.get("next"))
        next_btn.setToolTip("次の一致箇所 (Enter)")
        next_btn.clicked.connect(self.search_next)
        layout.addWidget(next_btn)

        layout.addStretch()

        close_btn = QToolButton()
        close_btn.setIcon(IconFactory.get("close"))
        close_btn.setToolTip("検索バーを閉じる (Esc)")
        close_btn.clicked.connect(self.close_search_bar)
        layout.addWidget(close_btn)

        return bar

    def _init_status_bar(self):
        status = QStatusBar(self)
        self.setStatusBar(status)

        self.status_file_label = QLabel("ファイルが開かれていません")
        self.status_file_label.setStyleSheet("padding-left: 6px; color: #334155;")
        status.addWidget(self.status_file_label, 1)

        self.status_paper_label = QLabel("")
        self.status_paper_label.setStyleSheet("padding: 0 10px; color: #475569;")
        status.addPermanentWidget(self.status_paper_label)

        self.status_zoom_label = QLabel("")
        self.status_zoom_label.setStyleSheet("padding: 0 10px; color: #475569;")
        status.addPermanentWidget(self.status_zoom_label)

        self.status_hint_label = QLabel("ドラッグで移動  |  Ctrl+ホイールで拡大縮小")
        self.status_hint_label.setStyleSheet("padding: 0 10px; color: #64748B;")
        status.addPermanentWidget(self.status_hint_label)

    def _init_toolbar(self):
        self.toolbar = QToolBar("Main Toolbar")
        self.toolbar.setMovable(False)
        self.toolbar.setIconSize(QSize(18, 18))
        self.toolbar.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self.addToolBar(self.toolbar)

        # 表示モード（目次・単一ページ）
        self.toc_action = QAction(IconFactory.get("toc"), "目次", self)
        self.toc_action.setCheckable(True)
        self.toc_action.setChecked(False)
        self.toc_action.setToolTip("目次サイドバーの表示/非表示を切り替え")
        self.toc_action.triggered.connect(self.toggle_toc)
        self.toolbar.addAction(self.toc_action)

        self.single_page_action = QAction(IconFactory.get("single_page"), "単一ページ", self)
        self.single_page_action.setCheckable(True)
        self.single_page_action.setChecked(False)
        self.single_page_action.setToolTip("1ページずつの表示モード（A3/A4自動調整対応）")
        self.single_page_action.triggered.connect(self.toggle_single_page)
        self.toolbar.addAction(self.single_page_action)

        self.toolbar.addSeparator()

        # ページナビゲーション
        self.prev_action = QAction(IconFactory.get("prev"), "前へ", self)
        self.prev_action.setToolTip("前のページへ移動 (←)")
        self.prev_action.triggered.connect(self.prev_page)
        self.toolbar.addAction(self.prev_action)

        self.page_spinbox = QSpinBox()
        self.page_spinbox.setMinimum(1)
        self.page_spinbox.setMaximum(1)
        self.page_spinbox.setSuffix(" / 1")
        self.page_spinbox.setKeyboardTracking(False)
        self.page_spinbox.setMinimumWidth(88)
        self.page_spinbox.setToolTip("表示するページ番号を指定")
        self.page_spinbox.valueChanged.connect(self.jump_to_page)
        self.toolbar.addWidget(self.page_spinbox)

        self.next_action = QAction(IconFactory.get("next"), "次へ", self)
        self.next_action.setToolTip("次のページへ移動 (→)")
        self.next_action.triggered.connect(self.next_page)
        self.toolbar.addAction(self.next_action)

        self.toolbar.addSeparator()

        # ズーム操作
        self.zoom_out_action = QAction(IconFactory.get("zoom_out"), "縮小", self)
        self.zoom_out_action.setShortcut(QKeySequence.StandardKey.ZoomOut)
        self.zoom_out_action.setToolTip("縮小 (Ctrl+- / Ctrl+ホイール下)")
        self.zoom_out_action.triggered.connect(self.zoom_out)
        self.toolbar.addAction(self.zoom_out_action)

        self.zoom_combo = QComboBox()
        self.zoom_combo.setEditable(True)
        self.zoom_combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self.zoom_combo.setMinimumWidth(78)
        self.zoom_combo.setMaximumWidth(90)
        self.zoom_combo.setToolTip("表示倍率を選択または数値入力")
        for pct in ZOOM_PRESETS:
            self.zoom_combo.addItem(f"{pct}%")
        self.zoom_combo.setCurrentText(f"{int(round(DEFAULT_ZOOM * 100))}%")
        self.zoom_combo.activated.connect(self._on_zoom_combo_selected)
        self.zoom_combo.lineEdit().returnPressed.connect(self._on_zoom_combo_entered)
        self.toolbar.addWidget(self.zoom_combo)

        self.zoom_in_action = QAction(IconFactory.get("zoom_in"), "拡大", self)
        self.zoom_in_action.setShortcuts([QKeySequence.StandardKey.ZoomIn, QKeySequence("Ctrl+=")])
        self.zoom_in_action.setToolTip("拡大 (Ctrl++ / Ctrl+ホイール上)")
        self.zoom_in_action.triggered.connect(self.zoom_in)
        self.toolbar.addAction(self.zoom_in_action)

        self.actual_size_action = QAction(IconFactory.get("actual_size"), "1:1", self)
        self.actual_size_action.setShortcut("Ctrl+0")
        self.actual_size_action.setToolTip("実際のサイズ 100% (Ctrl+0)")
        self.actual_size_action.triggered.connect(self.actual_size)
        self.toolbar.addAction(self.actual_size_action)

        self.fit_width_action = QAction(IconFactory.get("fit_width"), "幅調整", self)
        self.fit_width_action.setCheckable(True)
        self.fit_width_action.setShortcut("Ctrl+1")
        self.fit_width_action.setToolTip("ウィンドウ幅に合わせる (Ctrl+1)")
        self.fit_width_action.triggered.connect(lambda: self.fit_to_width())
        self.toolbar.addAction(self.fit_width_action)

        self.fit_page_action = QAction(IconFactory.get("fit_page"), "全体", self)
        self.fit_page_action.setCheckable(True)
        self.fit_page_action.setShortcut("Ctrl+2")
        self.fit_page_action.setToolTip("ページ全体を画面に収める (Ctrl+2)")
        self.fit_page_action.triggered.connect(lambda: self.fit_to_page())
        self.toolbar.addAction(self.fit_page_action)

        self.toolbar.addSeparator()

        # 回転操作
        self.rotate_ccw_action = QAction(IconFactory.get("rotate_ccw"), "左回転", self)
        self.rotate_ccw_action.setShortcut("Ctrl+Shift+L")
        self.rotate_ccw_action.setToolTip("反時計回りに90度回転 (Ctrl+Shift+L)")
        self.rotate_ccw_action.triggered.connect(self.rotate_ccw)
        self.toolbar.addAction(self.rotate_ccw_action)

        self.rotate_cw_action = QAction(IconFactory.get("rotate_cw"), "右回転", self)
        self.rotate_cw_action.setShortcut("Ctrl+Shift+R")
        self.rotate_cw_action.setToolTip("時計回りに90度回転 (Ctrl+Shift+R)")
        self.rotate_cw_action.triggered.connect(self.rotate_cw)
        self.toolbar.addAction(self.rotate_cw_action)

        # 右端スペーサー + 印刷・検索ボタン
        spacer = QWidget()
        spacer.setSizePolicy(QSizePolicy.Policy.Expanding, QSizePolicy.Policy.Preferred)
        self.toolbar.addWidget(spacer)

        self.print_toolbar_action = QAction(IconFactory.get("print"), "印刷", self)
        self.print_toolbar_action.setToolTip("印刷プレビューを開いて印刷 (Ctrl+P)")
        self.print_toolbar_action.triggered.connect(self.print_pdf)
        self.toolbar.addAction(self.print_toolbar_action)

        self.toolbar.addSeparator()

        self.search_action = QAction(IconFactory.get("search"), "検索", self)
        self.search_action.setCheckable(True)
        self.search_action.setShortcut(QKeySequence.StandardKey.Find)
        self.search_action.setToolTip("ページ内の文字を検索 (Ctrl+F)")
        self.search_action.triggered.connect(self.toggle_search_bar)
        self.toolbar.addAction(self.search_action)

    def _init_menu(self):
        menubar = self.menuBar()

        # ファイルメニュー
        file_menu = menubar.addMenu("ファイル(&F)")

        open_action = QAction(IconFactory.get("open"), "開く(&O)...", self)
        open_action.setShortcut(QKeySequence.StandardKey.Open)
        open_action.triggered.connect(self.open_pdf)
        file_menu.addAction(open_action)

        self.recent_menu = file_menu.addMenu("最近開いたファイル(&R)")

        file_menu.addSeparator()

        self.print_preview_action = QAction(IconFactory.get("print_preview"), "印刷プレビュー(&V)...", self)
        self.print_preview_action.triggered.connect(self.print_pdf)
        file_menu.addAction(self.print_preview_action)

        self.print_action = QAction(IconFactory.get("print"), "印刷(&P)...", self)
        self.print_action.setShortcut(QKeySequence.StandardKey.Print)
        self.print_action.triggered.connect(self.print_pdf)
        file_menu.addAction(self.print_action)

        file_menu.addSeparator()

        self.close_doc_action = QAction("ファイルを閉じる(&C)", self)
        self.close_doc_action.setShortcut("Ctrl+W")
        self.close_doc_action.triggered.connect(self.close_document)
        file_menu.addAction(self.close_doc_action)

        exit_action = QAction("終了(&X)", self)
        exit_action.setShortcut("Ctrl+Q")
        exit_action.triggered.connect(self.close)
        file_menu.addAction(exit_action)

        # 表示メニュー
        view_menu = menubar.addMenu("表示(&V)")
        fullscreen_action = QAction("フルスクリーン切り替え", self)
        fullscreen_action.setShortcut("F11")
        fullscreen_action.triggered.connect(self.toggle_fullscreen)
        view_menu.addAction(fullscreen_action)

        # 設定メニュー
        settings_menu = menubar.addMenu("設定(&S)")
        assoc_action = QAction(
            IconFactory.get("link"),
            "PDFファイルの関連付け設定（ダブルクリックで開く）...",
            self,
        )
        assoc_action.triggered.connect(self.open_association_dialog)
        settings_menu.addAction(assoc_action)

        # ヘルプメニュー
        help_menu = menubar.addMenu("ヘルプ(&H)")

        readme_action = QAction(IconFactory.get("help"), "使い方・ガイド", self)
        readme_action.triggered.connect(self.show_readme)
        help_menu.addAction(readme_action)

        shortcut_action = QAction("ショートカット一覧", self)
        shortcut_action.triggered.connect(self.show_shortcuts)
        help_menu.addAction(shortcut_action)

        help_menu.addSeparator()

        about_action = QAction("バージョン情報", self)
        about_action.triggered.connect(self.show_about)
        help_menu.addAction(about_action)

    def _update_document_actions_enabled(self, enabled: bool):
        for act in (
            self.toc_action,
            self.single_page_action,
            self.prev_action,
            self.next_action,
            self.zoom_out_action,
            self.zoom_in_action,
            self.actual_size_action,
            self.fit_width_action,
            self.fit_page_action,
            self.rotate_ccw_action,
            self.rotate_cw_action,
            self.print_toolbar_action,
            self.search_action,
            self.print_preview_action,
            self.print_action,
            self.close_doc_action,
        ):
            act.setEnabled(enabled)
        self.page_spinbox.setEnabled(enabled)
        self.zoom_combo.setEnabled(enabled)

    def _sync_fit_action_states(self):
        self.fit_width_action.setChecked(self.auto_fit_mode == "width")
        self.fit_page_action.setChecked(self.auto_fit_mode == "page")

    def _sync_zoom_display(self):
        pct_text = f"{int(round(self.zoom * 100))}%"
        self.zoom_combo.blockSignals(True)
        self.zoom_combo.setCurrentText(pct_text)
        self.zoom_combo.blockSignals(False)
        self._update_status_bar()

    def _update_status_bar(self):
        if not self.doc or self.doc.is_closed or not self.page_base_rects:
            self.status_file_label.setText("ファイルが開かれていません")
            self.status_file_label.setToolTip("")
            self.status_paper_label.setText("")
            self.status_zoom_label.setText("")
            return

        file_name = os.path.basename(self.file_path) if self.file_path else "無題"
        self.status_file_label.setText(
            f"{file_name}  ({self.current_page + 1} / {self.doc.page_count} ページ)"
        )
        self.status_file_label.setToolTip(self.file_path or "")

        rect = self.page_base_rects[self.current_page]
        self.status_paper_label.setText(
            format_paper_size(rect.width, rect.height, self.rotation)
        )

        rot_text = f"  |  回転 {self.rotation}°" if self.rotation else ""
        self.status_zoom_label.setText(f"{int(round(self.zoom * 100))}%{rot_text}")

    # ---------------- 最近開いたファイル ----------------

    def _get_recent_files(self) -> list[str]:
        val = self.settings.value("recent_files", [])
        if isinstance(val, str):
            return [val] if val else []
        return [p for p in (val or []) if isinstance(p, str)]

    def _add_recent_file(self, file_path: str):
        norm = os.path.abspath(file_path)
        recents = [p for p in self._get_recent_files() if os.path.normcase(p) != os.path.normcase(norm)]
        recents.insert(0, norm)
        recents = recents[:10]
        self.settings.setValue("recent_files", recents)
        self.settings.setValue("last_dir", os.path.dirname(norm))
        self._update_recent_files_menu()

    def _update_recent_files_menu(self):
        self.recent_menu.clear()
        recents = [p for p in self._get_recent_files() if os.path.isfile(p)]
        if not recents:
            empty_action = QAction("（履歴はありません）", self)
            empty_action.setEnabled(False)
            self.recent_menu.addAction(empty_action)
            return

        for idx, path in enumerate(recents, start=1):
            label = f"{idx}. {os.path.basename(path)}"
            act = QAction(label, self)
            act.setToolTip(path)
            act.triggered.connect(lambda checked=False, p=path: self.load_pdf(p))
            self.recent_menu.addAction(act)

        self.recent_menu.addSeparator()
        clear_act = QAction("履歴をクリア", self)
        clear_act.triggered.connect(self._clear_recent_files)
        self.recent_menu.addAction(clear_act)

    def _clear_recent_files(self):
        self.settings.setValue("recent_files", [])
        self._update_recent_files_menu()

    # ---------------- ドラッグ＆ドロップ ----------------

    def dragEnterEvent(self, event):
        if event.mimeData().hasUrls():
            event.acceptProposedAction()
        else:
            super().dragEnterEvent(event)

    def dropEvent(self, event):
        urls = event.mimeData().urls()
        if not urls:
            super().dropEvent(event)
            return

        pdf_paths = []
        non_pdf_found = False
        for u in urls:
            local = u.toLocalFile()
            if local and local.lower().endswith(".pdf") and os.path.isfile(local):
                pdf_paths.append(local)
            elif local:
                non_pdf_found = True

        if not pdf_paths:
            QMessageBox.warning(self, "エラー", "PDFファイルのみ対応しています。")
            return

        self.load_pdf(pdf_paths[0])
        if len(pdf_paths) > 1 and self.window_manager is not None:
            for extra_path in pdf_paths[1:]:
                self.window_manager.open_file(extra_path)
        elif non_pdf_found:
            self.statusBar().showMessage("PDF以外のファイルはスキップしました。", 4000)

    # ---------------- ヘルプ・設定ダイアログ ----------------

    def open_association_dialog(self):
        dlg = AssociationDialog(self)
        dlg.exec()

    def toggle_fullscreen(self):
        if self.isFullScreen():
            self.showMaximized()
        else:
            self.showFullScreen()

    def show_readme(self):
        dlg = HelpDialog(initial_tab=0, parent=self)
        dlg.exec()

    def show_shortcuts(self):
        dlg = HelpDialog(initial_tab=1, parent=self)
        dlg.exec()

    def show_about(self):
        dlg = HelpDialog(initial_tab=2, parent=self)
        dlg.exec()

    # ---------------- イベントフィルター ----------------

    def eventFilter(self, obj, event):
        if not getattr(self, "_ui_ready", False):
            return super().eventFilter(obj, event)

        # 検索ボックスでの Esc / Shift+Enter ハンドリング
        if obj is self.search_input and event.type() == QEvent.Type.KeyPress:
            if event.key() == Qt.Key.Key_Escape:
                self.close_search_bar()
                return True
            if event.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter):
                if QApplication.keyboardModifiers() & Qt.KeyboardModifier.ShiftModifier:
                    self.search_prev()
                    return True

        # ビューポートに対するマウス＆ホイール操作（二重処理防止のため viewport のみ）
        if obj is self.scroll_area.viewport():
            etype = event.type()
            if etype == QEvent.Type.Wheel:
                return self._handle_wheel_event(event)
            elif etype == QEvent.Type.MouseButtonPress:
                if event.button() == Qt.MouseButton.LeftButton:
                    self.is_panning = True
                    self.last_mouse_global_pos = event.globalPosition()
                    self.scroll_area.viewport().setCursor(Qt.CursorShape.ClosedHandCursor)
                    self.scroll_area.setFocus()
                    return True
            elif etype == QEvent.Type.MouseMove:
                if self.is_panning and self.last_mouse_global_pos is not None:
                    curr = event.globalPosition()
                    delta = curr - self.last_mouse_global_pos
                    h_bar = self.scroll_area.horizontalScrollBar()
                    v_bar = self.scroll_area.verticalScrollBar()
                    h_bar.setValue(int(h_bar.value() - delta.x()))
                    v_bar.setValue(int(v_bar.value() - delta.y()))
                    self.last_mouse_global_pos = curr
                    return True
            elif etype == QEvent.Type.MouseButtonRelease:
                if event.button() == Qt.MouseButton.LeftButton and self.is_panning:
                    self.is_panning = False
                    self.last_mouse_global_pos = None
                    self.scroll_area.viewport().setCursor(Qt.CursorShape.OpenHandCursor)
                    return True

        # キーボード操作（scroll_area 側で1回だけ処理）
        if obj is self.scroll_area and event.type() == QEvent.Type.KeyPress:
            return self._handle_key_press(event)

        return super().eventFilter(obj, event)

    def _handle_wheel_event(self, event) -> bool:
        if not self.doc:
            return False

        modifiers = QApplication.keyboardModifiers()
        delta_y = event.angleDelta().y()
        if delta_y == 0:
            return False

        if modifiers == Qt.KeyboardModifier.ControlModifier:
            anchor = event.position()
            if delta_y > 0:
                self.zoom_in(anchor_pos=anchor)
            else:
                self.zoom_out(anchor_pos=anchor)
            return True

        if modifiers == Qt.KeyboardModifier.ShiftModifier:
            h_bar = self.scroll_area.horizontalScrollBar()
            h_bar.setValue(h_bar.value() - delta_y)
            return True

        if self.is_single_page_mode:
            v_bar = self.scroll_area.verticalScrollBar()
            now = time.monotonic()
            if delta_y > 0 and v_bar.value() <= v_bar.minimum():
                if now - self._last_wheel_page_turn >= 0.18:
                    self._last_wheel_page_turn = now
                    self.prev_page()
                return True
            if delta_y < 0 and v_bar.value() >= v_bar.maximum():
                if now - self._last_wheel_page_turn >= 0.18:
                    self._last_wheel_page_turn = now
                    self.next_page()
                return True

        return False

    def _handle_key_press(self, event) -> bool:
        if not self.doc:
            return False

        key = event.key()
        v_bar = self.scroll_area.verticalScrollBar()

        if key == Qt.Key.Key_Escape and self.search_bar.isVisible():
            self.close_search_bar()
            return True

        if key == Qt.Key.Key_Space:
            modifiers = QApplication.keyboardModifiers()
            if modifiers & Qt.KeyboardModifier.ShiftModifier:
                if self.is_single_page_mode and v_bar.value() <= v_bar.minimum():
                    self.prev_page()
                else:
                    v_bar.setValue(v_bar.value() - v_bar.pageStep())
            else:
                if self.is_single_page_mode and v_bar.value() >= v_bar.maximum():
                    self.next_page()
                else:
                    v_bar.setValue(v_bar.value() + v_bar.pageStep())
            return True

        if key == Qt.Key.Key_Up:
            v_bar.setValue(v_bar.value() - 150)
            return True
        if key == Qt.Key.Key_Down:
            v_bar.setValue(v_bar.value() + 150)
            return True
        if key == Qt.Key.Key_Left:
            self.prev_page()
            return True
        if key == Qt.Key.Key_Right:
            self.next_page()
            return True
        if key == Qt.Key.Key_PageUp:
            if self.is_single_page_mode or v_bar.value() <= v_bar.minimum():
                self.prev_page()
            else:
                v_bar.setValue(v_bar.value() - v_bar.pageStep())
            return True
        if key == Qt.Key.Key_PageDown:
            if self.is_single_page_mode or v_bar.value() >= v_bar.maximum():
                self.next_page()
            else:
                v_bar.setValue(v_bar.value() + v_bar.pageStep())
            return True
        if key == Qt.Key.Key_Home:
            self.page_spinbox.setValue(1)
            return True
        if key == Qt.Key.Key_End:
            self.page_spinbox.setValue(self.doc.page_count)
            return True

        return False

    # ---------------- PDF 読み込み・解放 ----------------

    def open_pdf(self):
        last_dir = str(self.settings.value("last_dir", ""))
        file_path, _ = QFileDialog.getOpenFileName(
            self, "PDFを開く", last_dir, "PDF Files (*.pdf)"
        )
        if file_path:
            self.load_pdf(file_path)

    def close_document(self):
        self._close_current_document(clear_ui=True)

    def _close_current_document(self, clear_ui: bool = True):
        self._doc_id += 1
        self._render_generation += 1
        self._render_worker.close_document(self._doc_id)
        self._pixmap_cache.clear()

        if self.doc is not None:
            try:
                self.doc.close()
            except Exception:
                pass
            self.doc = None

        self.file_path = None
        self._doc_password = ""
        self.page_base_rects.clear()
        self.page_y_tops.clear()
        self.page_y_bottoms.clear()
        self._toc_items_by_page.clear()
        self._clear_search_state()

        if clear_ui:
            self._clear_page_widgets()
            self.toc_tree.clear()
            self.toc_panel.setVisible(False)
            self.toc_action.setChecked(False)
            self.close_search_bar()
            self.setWindowTitle(APP_NAME)
            self.is_updating_ui = True
            self.page_spinbox.setMinimum(1)
            self.page_spinbox.setMaximum(1)
            self.page_spinbox.setSuffix(" / 1")
            self.page_spinbox.setValue(1)
            self.is_updating_ui = False
            self._update_document_actions_enabled(False)
            self.central_stack.setCurrentIndex(0)
            self._update_status_bar()

    def _clear_page_widgets(self):
        while self.scroll_layout.count():
            item = self.scroll_layout.takeAt(0)
            w = item.widget()
            if w is not None:
                w.deleteLater()
        self.page_widgets.clear()

    def load_pdf(self, file_path: str) -> bool:
        norm_path = normalize_file_arg(file_path)
        if not norm_path:
            QMessageBox.warning(self, "エラー", f"ファイルが見つかりません:\n{file_path}")
            return False

        # まず新しいPDFを開いて検証・認証してから既存ドキュメントを差し替える（安全設計）
        new_doc = None
        password_used = ""
        try:
            new_doc = fitz.open(norm_path)
            if new_doc.needs_pass:
                authenticated = False
                while True:
                    pwd, ok = QInputDialog.getText(
                        self,
                        "パスワード保護されたPDF",
                        f"「{os.path.basename(norm_path)}」を開くにはパスワードが必要です:",
                        QLineEdit.EchoMode.Password,
                    )
                    if not ok:
                        new_doc.close()
                        return False
                    if new_doc.authenticate(pwd):
                        password_used = pwd
                        authenticated = True
                        break
                    QMessageBox.warning(self, "認証エラー", "パスワードが正しくありません。もう一度入力してください。")
                if not authenticated:
                    new_doc.close()
                    return False

            if new_doc.page_count <= 0:
                new_doc.close()
                QMessageBox.warning(self, "エラー", "このPDFには表示可能なページがありません。")
                return False

            # 全ページの基準Rectを初回に一度だけ高速キャッシュ
            base_rects = [fitz.Rect(new_doc.load_page(i).rect) for i in range(new_doc.page_count)]
        except Exception as e:
            if new_doc is not None:
                try:
                    new_doc.close()
                except Exception:
                    pass
            QMessageBox.critical(self, "エラー", f"PDFの読み込みに失敗しました:\n{e}")
            return False

        # 旧ドキュメントを閉じて切り替え
        self._close_current_document(clear_ui=False)
        self.doc = new_doc
        self.file_path = norm_path
        self._doc_password = password_used
        self.page_base_rects = base_rects
        self.zoom = DEFAULT_ZOOM
        self.rotation = 0
        self.current_page = 0
        self.auto_fit_mode = None

        self._doc_id += 1
        self._render_generation += 1
        self._render_worker.open_document(self._doc_id, norm_path, password_used)

        self.setWindowTitle(f"{os.path.basename(norm_path)} - {APP_NAME}")
        self.central_stack.setCurrentIndex(1)
        self._update_document_actions_enabled(True)
        self._sync_fit_action_states()

        self.is_updating_ui = True
        self.page_spinbox.setMinimum(1)
        self.page_spinbox.setMaximum(self.doc.page_count)
        self.page_spinbox.setSuffix(f" / {self.doc.page_count}")
        self.page_spinbox.setValue(1)
        self.is_updating_ui = False

        self.close_search_bar()
        self.load_toc()
        self.setup_pages()
        if self.is_single_page_mode:
            self.fit_to_page(auto=True)
        self._add_recent_file(norm_path)
        self._sync_zoom_display()
        self.scroll_area.verticalScrollBar().setValue(0)
        self.scroll_area.horizontalScrollBar().setValue(0)
        self.scroll_area.setFocus()
        return True

    # ---------------- 目次（TOC） ----------------

    def load_toc(self):
        self.toc_tree.clear()
        self._toc_items_by_page.clear()
        if not self.doc:
            return

        toc = self.doc.get_toc()
        if not toc:
            item = QTreeWidgetItem(["目次がありません"])
            item.setFlags(Qt.ItemFlag.NoItemFlags)
            item.setForeground(0, QColor("#94A3B8"))
            self.toc_tree.addTopLevelItem(item)
            return

        items = {}
        for level, title, page in toc:
            item = QTreeWidgetItem([title])
            if isinstance(page, int) and 1 <= page <= self.doc.page_count:
                item.setData(0, Qt.ItemDataRole.UserRole, page)
                self._toc_items_by_page.append((page - 1, item))

            if level <= 1:
                self.toc_tree.addTopLevelItem(item)
            else:
                parent_level = level - 1
                while parent_level > 0 and parent_level not in items:
                    parent_level -= 1
                if parent_level in items:
                    items[parent_level].addChild(item)
                else:
                    self.toc_tree.addTopLevelItem(item)
            items[level] = item

        self.toc_tree.expandAll()
        self._highlight_current_toc_item()

    def _highlight_current_toc_item(self):
        if not self._toc_items_by_page or not self.toc_panel.isVisible():
            return
        active_item = None
        for page_idx, item in self._toc_items_by_page:
            if page_idx <= self.current_page:
                active_item = item
            else:
                break
        if active_item is not None and self.toc_tree.currentItem() is not active_item:
            self.toc_tree.blockSignals(True)
            self.toc_tree.setCurrentItem(active_item)
            self.toc_tree.blockSignals(False)

    def on_toc_clicked(self, item, column):
        page = item.data(0, Qt.ItemDataRole.UserRole)
        if isinstance(page, int) and 1 <= page <= (self.doc.page_count if self.doc else 0):
            self.jump_to_page(page)

    def toggle_toc(self, checked: bool):
        self.toc_panel.setVisible(checked)
        if checked:
            self._highlight_current_toc_item()
        if self.doc is not None and self.auto_fit_mode in ("width", "page"):
            self._resize_timer.start()

    def _on_splitter_moved(self, pos: int, index: int):
        if self.doc is not None and self.auto_fit_mode in ("width", "page"):
            self._resize_timer.start()

    def _on_delayed_resize(self):
        if not self.doc or self.doc.is_closed:
            return
        if self.auto_fit_mode == "width":
            self.fit_to_width(auto=True)
        elif self.auto_fit_mode == "page":
            self.fit_to_page(auto=True)

    # ---------------- ページレイアウト・変換 ----------------

    def toggle_single_page(self, checked: bool):
        self.is_single_page_mode = checked
        if not self.doc:
            return

        self.update_page_visibility()
        if checked:
            if self.auto_fit_mode == "width":
                self.fit_to_width(auto=True)
            else:
                self.fit_to_page(auto=True)
            self.scroll_area.verticalScrollBar().setValue(0)
            self.scroll_area.horizontalScrollBar().setValue(0)
        else:
            self.apply_transformations(keep_preview=False)
            self._scroll_to_page_index(self.current_page)

    def update_page_visibility(self):
        for i, widget in enumerate(self.page_widgets):
            widget.setVisible((not self.is_single_page_mode) or (i == self.current_page))

    def setup_pages(self):
        self._clear_page_widgets()
        if not self.doc or self.doc.page_count == 0:
            return

        for i, rect in enumerate(self.page_base_rects):
            pw = PdfPageWidget(i, rect)
            self.scroll_layout.addWidget(pw)
            self.page_widgets.append(pw)

        self.update_page_visibility()
        self.apply_transformations(keep_preview=False)

    def _compute_logical_page_size(self, page_index: int, zoom: float, rotation: int) -> tuple[int, int]:
        rect = self.page_base_rects[page_index]
        if rotation % 180 != 0:
            w, h = rect.height * zoom, rect.width * zoom
        else:
            w, h = rect.width * zoom, rect.height * zoom
        return max(1, int(round(w))), max(1, int(round(h)))

    def _capture_scroll_anchor(self, viewport_pos: QPointF | None) -> tuple[int, float, float, float, float] | None:
        """ズーム前のアンカー（ページ番号とページ内相対座標）を記録する"""
        if not self.page_widgets:
            return None
        vp = self.scroll_area.viewport()
        if viewport_pos is None:
            vx = vp.width() * 0.5
            vy = vp.height() * 0.5
        else:
            vx = viewport_pos.x()
            vy = viewport_pos.y()

        content_x = self.scroll_area.horizontalScrollBar().value() + vx
        content_y = self.scroll_area.verticalScrollBar().value() + vy

        if self.is_single_page_mode:
            idx = self.current_page
        else:
            idx = self._find_page_at_y(int(content_y))

        if not (0 <= idx < len(self.page_widgets)):
            return None
        w = self.page_widgets[idx]
        pw = max(1, w.width())
        ph = max(1, w.height())
        rel_x = (content_x - w.x()) / pw
        rel_y = (content_y - w.y()) / ph
        return (idx, rel_x, rel_y, vx, vy)

    def _restore_scroll_anchor(self, anchor: tuple[int, float, float, float, float] | None):
        if anchor is None or not self.page_widgets:
            return
        idx, rel_x, rel_y, vx, vy = anchor
        if not (0 <= idx < len(self.page_widgets)):
            return
        w = self.page_widgets[idx]
        target_content_x = w.x() + rel_x * w.width()
        target_content_y = w.y() + rel_y * w.height()
        self.scroll_area.horizontalScrollBar().setValue(int(round(target_content_x - vx)))
        self.scroll_area.verticalScrollBar().setValue(int(round(target_content_y - vy)))

    def apply_transformations(
        self,
        keep_preview: bool = True,
        preserve_anchor: bool = False,
        anchor_pos: QPointF | None = None,
    ):
        if not self.doc or self.doc.is_closed or not self.page_widgets:
            return

        anchor = self._capture_scroll_anchor(anchor_pos) if preserve_anchor else None

        self._render_generation += 1
        self._render_worker.set_render_generation(self._render_generation)

        margins = self.scroll_layout.contentsMargins()
        spacing = self.scroll_layout.spacing()
        curr_y = margins.top()
        self.page_y_tops = [0] * len(self.page_widgets)
        self.page_y_bottoms = [0] * len(self.page_widgets)

        dpr = round(self.devicePixelRatioF(), 2)
        z_key = round(self.zoom, 4)

        for i, widget in enumerate(self.page_widgets):
            if self.is_single_page_mode and i != self.current_page:
                widget.setFixedSize(0, 0)
                widget.release_pixmap()
                continue

            w, h = self._compute_logical_page_size(i, self.zoom, self.rotation)
            widget.setFixedSize(w, h)
            self.page_y_tops[i] = curr_y
            self.page_y_bottoms[i] = curr_y + h
            curr_y += h + spacing

            # キャッシュヒットなら即適用、未ヒットならズーム中プレビュー保持
            cached = self._pixmap_cache.get((i, z_key, self.rotation, dpr))
            widget.set_transform_state(self.zoom, self.rotation, keep_preview=keep_preview)
            if cached is not None:
                widget.set_rendered_pixmap(cached)

        self.scroll_layout.activate()
        self.scroll_widget.adjustSize()

        if anchor is not None:
            self._restore_scroll_anchor(anchor)

        self._sync_zoom_display()
        self.on_scroll()

    # ---------------- 高速 O(log N) スクロール＆非同期レンダリング ----------------

    def _find_page_at_y(self, y: int) -> int:
        if not self.page_y_bottoms:
            return 0
        idx = bisect.bisect_left(self.page_y_bottoms, y)
        return max(0, min(idx, len(self.page_widgets) - 1))

    def on_scroll(self):
        if not self.doc or self.doc.is_closed or not self.page_widgets:
            return

        dpr = round(self.devicePixelRatioF(), 2)
        z_key = round(self.zoom, 4)

        if self.is_single_page_mode:
            if 0 <= self.current_page < len(self.page_widgets):
                self._ensure_page_rendered(self.current_page, z_key, dpr, priority=0)
                # 単一ページモードでも前後1ページを裏で先読みしておく（ページ送りが瞬時に！）
                if self.current_page + 1 < len(self.page_widgets):
                    self._prefetch_page(self.current_page + 1, z_key, dpr)
                if self.current_page - 1 >= 0:
                    self._prefetch_page(self.current_page - 1, z_key, dpr)
            return

        v_val = self.scroll_area.verticalScrollBar().value()
        vp_h = self.scroll_area.viewport().height()
        view_top = v_val
        view_bottom = v_val + vp_h
        center_y = v_val + vp_h // 2

        first_vis = self._find_page_at_y(view_top)
        last_vis = self._find_page_at_y(view_bottom)
        center_page = self._find_page_at_y(center_y)

        # 画面内ページを最優先描画
        for i in range(first_vis, last_vis + 1):
            self._ensure_page_rendered(i, z_key, dpr, priority=0)

        # 前後2ページを先読み（プリフェッチ）
        prefetch_start = max(0, first_vis - 2)
        prefetch_end = min(len(self.page_widgets) - 1, last_vis + 2)
        for i in range(prefetch_start, first_vis):
            self._ensure_page_rendered(i, z_key, dpr, priority=1)
        for i in range(last_vis + 1, prefetch_end + 1):
            self._ensure_page_rendered(i, z_key, dpr, priority=1)

        # バッファ外ページのウィジェット参照を解放（LRUキャッシュには残るため戻っても即表示）
        keep_start = max(0, first_vis - 3)
        keep_end = min(len(self.page_widgets) - 1, last_vis + 3)
        for i, widget in enumerate(self.page_widgets):
            if i < keep_start or i > keep_end:
                widget.release_pixmap()

        if center_page != self.current_page:
            self.current_page = center_page
            self.is_updating_ui = True
            self.page_spinbox.setValue(self.current_page + 1)
            self.is_updating_ui = False
            self._update_status_bar()
            self._highlight_current_toc_item()

    def _ensure_page_rendered(self, page_index: int, z_key: float, dpr: float, priority: int):
        widget = self.page_widgets[page_index]
        if widget.has_pixmap():
            return
        cached = self._pixmap_cache.get((page_index, z_key, self.rotation, dpr))
        if cached is not None:
            widget.set_rendered_pixmap(cached)
            return
        self._render_worker.request_page(
            self._doc_id,
            self._render_generation,
            page_index,
            self.zoom,
            self.rotation,
            dpr,
            priority=priority,
        )

    def _prefetch_page(self, page_index: int, z_key: float, dpr: float):
        if self._pixmap_cache.get((page_index, z_key, self.rotation, dpr)) is not None:
            return
        self._render_worker.request_page(
            self._doc_id,
            self._render_generation,
            page_index,
            self.zoom,
            self.rotation,
            dpr,
            priority=1,
        )

    def _on_page_rendered(
        self,
        doc_id: int,
        generation: int,
        page_index: int,
        zoom: float,
        rotation: int,
        dpr: float,
        qimg: QImage,
    ):
        if doc_id != self._doc_id or generation != self._render_generation:
            return
        if not self.doc or page_index < 0 or page_index >= len(self.page_widgets):
            return

        pixmap = QPixmap.fromImage(qimg)
        pixmap.setDevicePixelRatio(qimg.devicePixelRatio())
        self._pixmap_cache.put((page_index, round(zoom, 4), rotation, round(dpr, 2)), pixmap)

        widget = self.page_widgets[page_index]
        if widget.isVisible():
            widget.set_rendered_pixmap(pixmap)

    # ---------------- ページ移動・ズーム・回転 ----------------

    def _scroll_to_page_index(self, target_index: int):
        if 0 <= target_index < len(self.page_y_tops):
            y_pos = self.page_y_tops[target_index]
            self.scroll_area.verticalScrollBar().setValue(max(0, y_pos - 12))

    def jump_to_page(self, page_num: int):
        if self.is_updating_ui or not self.doc or not self.page_widgets:
            return

        target_index = page_num - 1
        if not (0 <= target_index < len(self.page_widgets)):
            return

        self.current_page = target_index
        self.is_updating_ui = True
        self.page_spinbox.setValue(page_num)
        self.is_updating_ui = False

        if self.is_single_page_mode:
            self.update_page_visibility()
            if self.auto_fit_mode == "width":
                self.fit_to_width(auto=True)
            else:
                self.fit_to_page(auto=True)
            self.scroll_area.verticalScrollBar().setValue(0)
            self.scroll_area.horizontalScrollBar().setValue(0)
        else:
            self._scroll_to_page_index(target_index)

        self._update_status_bar()
        self._highlight_current_toc_item()

    def next_page(self):
        if not self.doc:
            return
        val = self.page_spinbox.value()
        if val < self.page_spinbox.maximum():
            self.page_spinbox.setValue(val + 1)

    def prev_page(self):
        if not self.doc:
            return
        val = self.page_spinbox.value()
        if val > 1:
            self.page_spinbox.setValue(val - 1)

    def _apply_manual_zoom(self, new_zoom: float, anchor_pos: QPointF | None = None):
        if not self.doc or self.doc.is_closed:
            return
        clamped = max(MIN_ZOOM, min(MAX_ZOOM, new_zoom))
        self.auto_fit_mode = None
        self._sync_fit_action_states()
        if abs(clamped - self.zoom) < 1e-4:
            self._sync_zoom_display()
            return
        self.zoom = clamped
        self.apply_transformations(keep_preview=True, preserve_anchor=True, anchor_pos=anchor_pos)

    def zoom_in(self, anchor_pos: QPointF | None = None):
        self._apply_manual_zoom(self.zoom * 1.2, anchor_pos=anchor_pos)

    def zoom_out(self, anchor_pos: QPointF | None = None):
        self._apply_manual_zoom(self.zoom / 1.2, anchor_pos=anchor_pos)

    def actual_size(self):
        self._apply_manual_zoom(1.0)

    def _on_zoom_combo_selected(self, index: int):
        if 0 <= index < len(ZOOM_PRESETS):
            self._apply_manual_zoom(ZOOM_PRESETS[index] / 100.0)
            self.scroll_area.setFocus()

    def _on_zoom_combo_entered(self):
        text = self.zoom_combo.currentText().replace("%", "").strip()
        try:
            pct = float(text)
            self._apply_manual_zoom(pct / 100.0)
        except ValueError:
            self._sync_zoom_display()
        self.scroll_area.setFocus()

    def fit_to_width(self, auto: bool = False):
        if not self.doc or self.doc.is_closed or not self.page_base_rects:
            return
        if not auto:
            self.auto_fit_mode = "width"
            self._sync_fit_action_states()

        base_w, _ = self._compute_logical_page_size(self.current_page, 1.0, self.rotation)
        viewport_width = max(100, self.scroll_area.viewport().width() - 44)
        new_zoom = max(MIN_ZOOM, min(MAX_ZOOM, viewport_width / max(1, base_w)))
        self.zoom = new_zoom
        self.apply_transformations(keep_preview=True, preserve_anchor=not auto)

    def fit_to_page(self, auto: bool = False):
        if not self.doc or self.doc.is_closed or not self.page_base_rects:
            return
        if not auto:
            self.auto_fit_mode = "page"
            self._sync_fit_action_states()

        base_w, base_h = self._compute_logical_page_size(self.current_page, 1.0, self.rotation)
        viewport_width = max(100, self.scroll_area.viewport().width() - 44)
        viewport_height = max(100, self.scroll_area.viewport().height() - 44)
        new_zoom = min(viewport_width / max(1, base_w), viewport_height / max(1, base_h))
        self.zoom = max(MIN_ZOOM, min(MAX_ZOOM, new_zoom))
        self.apply_transformations(keep_preview=True, preserve_anchor=not auto)

    def rotate_cw(self):
        if not self.doc:
            return
        self.rotation = (self.rotation + 90) % 360
        if self.auto_fit_mode == "width":
            self.fit_to_width(auto=True)
        elif self.auto_fit_mode == "page":
            self.fit_to_page(auto=True)
        else:
            self.apply_transformations(keep_preview=False)

    def rotate_ccw(self):
        if not self.doc:
            return
        self.rotation = (self.rotation - 90) % 360
        if self.auto_fit_mode == "width":
            self.fit_to_width(auto=True)
        elif self.auto_fit_mode == "page":
            self.fit_to_page(auto=True)
        else:
            self.apply_transformations(keep_preview=False)

    # ---------------- ページ内文字検索 ----------------

    def toggle_search_bar(self, checked: bool):
        if checked:
            self.search_bar.setVisible(True)
            self.search_input.setFocus()
            self.search_input.selectAll()
        else:
            self.close_search_bar()

    def close_search_bar(self):
        self.search_bar.setVisible(False)
        self.search_action.setChecked(False)
        self._clear_search_state()
        if self.doc:
            self.scroll_area.setFocus()

    def _clear_search_state(self):
        self._search_query = ""
        self._search_matches.clear()
        self._search_index = -1
        if hasattr(self, "search_count_label"):
            self.search_count_label.setText("")
        for w in self.page_widgets:
            w.set_highlights([])

    def _on_search_text_changed(self, text: str):
        if not text.strip():
            self._clear_search_state()

    def _on_search_enter(self):
        query = self.search_input.text().strip()
        if not query or not self.doc:
            self._clear_search_state()
            return
        if query != self._search_query:
            self._execute_search(query)
        else:
            self.search_next()

    def _execute_search(self, query: str):
        self._search_query = query
        self._search_matches.clear()
        self._search_index = -1

        if not self.doc or self.doc.is_closed:
            return

        for page_idx in range(self.doc.page_count):
            page = self.doc.load_page(page_idx)
            rects = page.search_for(query)
            for r in rects:
                self._search_matches.append((page_idx, r))

        if not self._search_matches:
            self.search_count_label.setText("0 件")
            for w in self.page_widgets:
                w.set_highlights([])
            return

        # 現在ページ以降で最初の一致箇所を選択
        start_idx = 0
        for idx, (p_idx, _) in enumerate(self._search_matches):
            if p_idx >= self.current_page:
                start_idx = idx
                break
        self._go_to_search_match(start_idx)

    def search_next(self):
        query = self.search_input.text().strip()
        if not query or not self.doc:
            return
        if query != self._search_query:
            self._execute_search(query)
            return
        if not self._search_matches:
            return
        next_idx = (self._search_index + 1) % len(self._search_matches)
        self._go_to_search_match(next_idx)

    def search_prev(self):
        query = self.search_input.text().strip()
        if not query or not self.doc:
            return
        if query != self._search_query:
            self._execute_search(query)
            return
        if not self._search_matches:
            return
        prev_idx = (self._search_index - 1) % len(self._search_matches)
        self._go_to_search_match(prev_idx)

    def _go_to_search_match(self, match_index: int):
        self._search_index = match_index
        total = len(self._search_matches)
        self.search_count_label.setText(f"{match_index + 1} / {total}")

        by_page: dict[int, list[tuple[fitz.Rect, bool]]] = {}
        for idx, (p_idx, rect) in enumerate(self._search_matches):
            by_page.setdefault(p_idx, []).append((rect, idx == match_index))

        for p_idx, widget in enumerate(self.page_widgets):
            widget.set_highlights(by_page.get(p_idx, []))

        target_page, target_rect = self._search_matches[match_index]
        if self.is_single_page_mode:
            if target_page != self.current_page:
                self.jump_to_page(target_page + 1)
            widget = self.page_widgets[target_page]
            wrect = widget.pdf_rect_to_widget_rect(target_rect)
            vp_h = self.scroll_area.viewport().height()
            self.scroll_area.verticalScrollBar().setValue(
                max(0, int(widget.y() + wrect.center().y() - vp_h * 0.5))
            )
        else:
            widget = self.page_widgets[target_page]
            wrect = widget.pdf_rect_to_widget_rect(target_rect)
            vp_h = self.scroll_area.viewport().height()
            target_y = self.page_y_tops[target_page] + wrect.center().y() - vp_h * 0.5
            self.scroll_area.verticalScrollBar().setValue(max(0, int(target_y)))

    # ---------------- 印刷機能（統合型プレビュー・範囲指定・カラー/モノクロ・両面対応） ----------------

    def print_pdf(self):
        if not self.doc or self.doc.is_closed:
            return
        dlg = PrintPreviewDialog(self, parent=self)
        dlg.exec()

    def _resolve_orientation(self, page_idx: int, orientation_mode: str) -> QPageLayout.Orientation:
        if orientation_mode == "portrait":
            return QPageLayout.Orientation.Portrait
        if orientation_mode == "landscape":
            return QPageLayout.Orientation.Landscape
        pw, ph = self._compute_logical_page_size(page_idx, 1.0, self.rotation)
        return QPageLayout.Orientation.Landscape if pw > ph else QPageLayout.Orientation.Portrait

    def render_pages_to_printer(
        self,
        printer: QPrinter,
        page_indices: list[int],
        orientation_mode: str = "auto",
        color_mode: str = "color",
        show_progress: bool = True,
        parent: QWidget | None = None,
    ) -> bool:
        if not self.doc or self.doc.is_closed or not page_indices:
            return False

        owner = parent or self
        printer.setPageOrientation(self._resolve_orientation(page_indices[0], orientation_mode))

        painter = QPainter()
        if not painter.begin(printer):
            QMessageBox.critical(owner, "印刷エラー", "プリンタの初期化に失敗しました。")
            return False

        progress = None
        if show_progress:
            progress = QProgressDialog("印刷を準備しています...", "キャンセル", 0, len(page_indices), owner)
            progress.setWindowTitle("印刷中")
            progress.setWindowModality(Qt.WindowModality.WindowModal)
            progress.setMinimumDuration(300)

        dpi = min(max(printer.resolution(), 150), 300) if show_progress else 150
        base_scale = dpi / 72.0
        use_gray = (color_mode == "grayscale")
        completed = True

        try:
            for step, page_idx in enumerate(page_indices):
                if progress is not None:
                    if progress.wasCanceled():
                        printer.abort()
                        completed = False
                        break
                    progress.setLabelText(f"印刷中... ({step + 1} / {len(page_indices)} ページ)")
                    progress.setValue(step)
                    QApplication.processEvents()

                if step > 0:
                    printer.setPageOrientation(self._resolve_orientation(page_idx, orientation_mode))
                    printer.newPage()

                page = self.doc.load_page(page_idx)
                scale = base_scale
                est = (page.rect.width * scale) * (page.rect.height * scale)
                if est > MAX_RENDER_PIXELS:
                    scale = (MAX_RENDER_PIXELS / max(1.0, page.rect.width * page.rect.height)) ** 0.5

                mat = fitz.Matrix(scale, scale).prerotate(self.rotation)
                if use_gray:
                    pix = page.get_pixmap(matrix=mat, colorspace=fitz.csGRAY, alpha=False)
                    qimg = QImage(
                        pix.samples,
                        pix.width,
                        pix.height,
                        pix.stride,
                        QImage.Format.Format_Grayscale8,
                    ).copy()
                else:
                    pix = page.get_pixmap(matrix=mat, alpha=False)
                    qimg = QImage(
                        pix.samples,
                        pix.width,
                        pix.height,
                        pix.stride,
                        QImage.Format.Format_RGB888,
                    ).copy()

                vp_rect = painter.viewport()
                target_size = qimg.size()
                target_size.scale(vp_rect.size(), Qt.AspectRatioMode.KeepAspectRatio)
                offset_x = vp_rect.x() + (vp_rect.width() - target_size.width()) // 2
                offset_y = vp_rect.y() + (vp_rect.height() - target_size.height()) // 2

                painter.setRenderHint(QPainter.RenderHint.SmoothPixmapTransform, True)
                painter.drawImage(
                    QRect(offset_x, offset_y, target_size.width(), target_size.height()),
                    qimg,
                )

            if progress is not None and completed:
                progress.setValue(len(page_indices))
        except Exception as e:
            completed = False
            QMessageBox.critical(owner, "印刷エラー", f"印刷処理中にエラーが発生しました:\n{e}")
        finally:
            painter.end()
            if progress is not None:
                progress.close()
        return completed


class WindowManager:
    """単一プロセスで複数PDFウィンドウを高速管理するマネージャ"""

    def __init__(self):
        self.windows: list[PdfViewMiya] = []

    def create_window(self, initial_file: str | None = None) -> PdfViewMiya:
        win = PdfViewMiya(window_manager=self)
        win.window_closed.connect(self._on_window_closed)
        self.windows.append(win)
        win.showMaximized()
        if initial_file:
            # ウィンドウ最大化後にロードすることで初期レイアウト・自動フィットを正確にする
            QTimer.singleShot(0, lambda w=win, f=initial_file: w.load_pdf(f))
        return win

    def _activate_window(self, win: PdfViewMiya):
        if win.isMinimized():
            win.showMaximized()
        win.raise_()
        win.activateWindow()

    def open_file(self, file_path: str | None):
        norm = normalize_file_arg(file_path) if file_path else None

        if norm:
            # 1. すでに同じファイルを開いているウィンドウがあれば前面表示
            for win in self.windows:
                if win.file_path and os.path.normcase(win.file_path) == os.path.normcase(norm):
                    self._activate_window(win)
                    return

            # 2. ファイル未読み込みの空きウィンドウがあれば再利用
            for win in self.windows:
                if win.doc is None:
                    self._activate_window(win)
                    win.load_pdf(norm)
                    return

            # 3. すべて別ファイル表示中なら新しいウィンドウで即座に開く
            self.create_window(initial_file=norm)
            return

        # ファイル指定なし（アイコンから再起動された等）
        if self.windows:
            self._activate_window(self.windows[-1])
        else:
            self.create_window()

    def open_files(self, paths: list[str]):
        if not paths:
            self.open_file(None)
            return
        for p in paths:
            self.open_file(p)

    def _on_window_closed(self, win):
        if win in self.windows:
            self.windows.remove(win)


class SingleInstanceBridge:
    """2回目以降のダブルクリック起動を既存プロセスへ転送して高速オープンするIPC"""

    def __init__(self, server_name: str, on_files_received):
        self.server_name = server_name
        self.on_files_received = on_files_received
        self.server: QLocalServer | None = None

    def try_send_to_existing(self, file_paths: list[str]) -> bool:
        socket = QLocalSocket()
        socket.connectToServer(self.server_name)
        if not socket.waitForConnected(250):
            return False

        payload = json.dumps({"files": file_paths}, ensure_ascii=False).encode("utf-8") + b"\n"
        socket.write(payload)
        socket.flush()
        socket.waitForBytesWritten(500)
        socket.waitForReadyRead(500)
        socket.disconnectFromServer()
        return True

    def start_server(self):
        self.server = QLocalServer()
        if not self.server.listen(self.server_name):
            QLocalServer.removeServer(self.server_name)
            self.server.listen(self.server_name)
        self.server.newConnection.connect(self._on_new_connection)

    def stop(self):
        if self.server is not None:
            try:
                self.server.close()
            except Exception:
                pass
            self.server = None

    def _on_new_connection(self):
        if self.server is None:
            return
        while self.server.hasPendingConnections():
            client = self.server.nextPendingConnection()
            if client is None:
                continue
            client._ipc_buf = bytearray()
            client._ipc_handled = False
            client.readyRead.connect(lambda c=client: self._read_client(c))
            client.disconnected.connect(lambda c=client: self._on_client_disconnected(c))
            if client.bytesAvailable() > 0:
                self._read_client(client)

    def _on_client_disconnected(self, client: QLocalSocket):
        if not getattr(client, "_ipc_handled", False):
            self._read_client(client, flush_remaining=True)
        client.deleteLater()

    def _read_client(self, client: QLocalSocket, flush_remaining: bool = False):
        if getattr(client, "_ipc_handled", False):
            return
        chunk = bytes(client.readAll())
        if chunk:
            client._ipc_buf.extend(chunk)
        if b"\n" not in client._ipc_buf and not flush_remaining:
            return
        raw_line = client._ipc_buf.decode("utf-8", errors="ignore").strip()
        if not raw_line:
            return
        client._ipc_handled = True
        try:
            msg = json.loads(raw_line.splitlines()[0])
            files = msg.get("files", [])
            if isinstance(files, list):
                self.on_files_received(files)
        except Exception:
            pass
        finally:
            try:
                client.write(b"OK\n")
                client.flush()
                client.disconnectFromServer()
            except Exception:
                pass


def parse_cli_args(argv: list[str]) -> tuple[str | None, list[str]]:
    """コマンドライン引数を解析して (コマンドアクション, ファイルパス一覧) を返す"""
    action = None
    files: list[str] = []
    for raw in argv[1:]:
        if raw == "--register-pdf":
            action = "register"
        elif raw == "--unregister-pdf":
            action = "unregister"
        elif raw.startswith("-"):
            continue
        else:
            norm = normalize_file_arg(raw)
            if norm:
                files.append(norm)
    return action, files


def main():
    action, initial_files = parse_cli_args(sys.argv)

    # コマンドラインからの直接関連付け登録/解除にも対応
    if action == "register":
        ok, msg = WindowsPdfAssociation.register()
        print(msg)
        sys.exit(0 if ok else 1)
    elif action == "unregister":
        ok, msg = WindowsPdfAssociation.unregister()
        print(msg)
        sys.exit(0 if ok else 1)

    app = QApplication(sys.argv)
    app.setApplicationName(APP_NAME)
    app.setApplicationVersion(APP_VERSION)
    app.setOrganizationName(ORG_NAME)
    app.setWindowIcon(IconFactory.create_app_icon())
    apply_light_theme(app)

    manager = WindowManager()
    ipc = SingleInstanceBridge(IPC_SERVER_NAME, manager.open_files)

    # すでに起動中のインスタンスがあればファイルを転送して即座に開かせる
    if ipc.try_send_to_existing(initial_files):
        sys.exit(0)

    app.aboutToQuit.connect(ipc.stop)
    ipc.start_server()

    if initial_files:
        for path in initial_files:
            manager.create_window(initial_file=path)
    else:
        manager.create_window()

    sys.exit(app.exec())


if __name__ == "__main__":
    main()
