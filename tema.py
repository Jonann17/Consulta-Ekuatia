"""Tema visual de New York Store, el mismo de la app Control de jornada: blanco y negro, Poppins y las
franjas azul, roja y amarilla del logo. Siempre claro, no sigue el modo oscuro de Windows."""
from __future__ import annotations

import sys
from pathlib import Path

from PyQt6.QtCore import Qt, pyqtSignal
from PyQt6.QtGui import QColor, QFont, QFontDatabase, QIcon, QPalette, QPixmap
from PyQt6.QtWidgets import QFrame, QHBoxLayout, QLabel, QScrollArea, QVBoxLayout, QWidget

# en el .exe, PyInstaller deja los archivos en sys._MEIPASS
ASSETS = Path(getattr(sys, "_MEIPASS", Path(__file__).parent)) / "assets"

BRAND_BLUE = "#2a55a8"
BRAND_RED = "#ee1c2f"
BRAND_YELLOW = "#ecb423"
INK = "#111111"
BG = "#f5f5f5"
SURFACE = "#ffffff"
BORDER = "#e4e4e4"
TEXT = "#111111"
MUTED = "#6f6f6f"
SOFT = "#efefef"

_FLECHA = (ASSETS / "flecha.png").as_posix()
_TILDE = (ASSETS / "tilde.png").as_posix()

QSS = f"""
QMainWindow, QDialog {{ background: {BG}; }}
QWidget {{ color: {TEXT}; }}
QToolTip {{ background: {INK}; color: white; border: none; padding: 4px 8px; }}

QFrame#header {{ background: {SURFACE}; }}
QFrame#stripe {{ border: none; background: qlineargradient(x1:0, y1:0, x2:1, y2:0,
    stop:0 {BRAND_BLUE}, stop:0.333 {BRAND_BLUE}, stop:0.334 {BRAND_RED}, stop:0.666 {BRAND_RED},
    stop:0.667 {BRAND_YELLOW}, stop:1 {BRAND_YELLOW}); }}
QLabel#titulo {{ font-size: 18px; font-weight: 700; }}
QLabel#subtitulo {{ color: {MUTED}; }}

QTabWidget::pane {{ border: none; background: {BG}; }}
QScrollArea, QScrollArea > QWidget > QWidget {{ background: {BG}; }}
QTabBar {{ background: {SURFACE}; }}
QTabBar::tab {{ background: transparent; color: {MUTED}; padding: 12px 18px 10px; border: none;
               border-bottom: 3px solid transparent; font-weight: 600; }}
QTabBar::tab:hover {{ color: {INK}; }}
QTabBar::tab:selected {{ color: {INK}; border-bottom: 3px solid {INK}; }}

QPushButton {{ background: {SURFACE}; border: 1px solid #d6d6d6; border-radius: 10px; padding: 5px 16px;
              font-weight: 600; min-height: 18px; }}
QPushButton:hover {{ border-color: {INK}; }}
QPushButton:pressed {{ background: {SOFT}; }}
QPushButton:disabled {{ color: #b3b3b3; border-color: {BORDER}; background: #fafafa; }}
QPushButton#primario {{ background: {INK}; border: 1px solid {INK}; color: white; }}
QPushButton#primario:hover {{ background: #333333; border-color: #333333; }}
QPushButton#primario:disabled {{ background: #bdbdbd; border-color: #bdbdbd; color: white; }}

QLineEdit, QComboBox, QDateEdit, QSpinBox, QPlainTextEdit {{
    background: {SURFACE}; border: 1px solid #d6d6d6; border-radius: 10px; padding: 5px 10px;
    selection-background-color: {SOFT}; selection-color: {TEXT}; }}
QLineEdit {{ min-height: 20px; padding: 4px 10px; }}
QLineEdit:focus, QComboBox:focus, QDateEdit:focus, QSpinBox:focus, QPlainTextEdit:focus {{ border-color: {INK}; }}
QLineEdit:read-only {{ background: #fafafa; color: {MUTED}; }}
QSpinBox::up-button, QSpinBox::down-button, QDateEdit::up-button, QDateEdit::down-button {{ width: 0; border: none; }}
QComboBox::drop-down, QDateEdit::drop-down {{ border: none; width: 26px; }}
QComboBox::down-arrow, QDateEdit::down-arrow {{ image: url("{_FLECHA}"); width: 10px; height: 6px; }}
QComboBox QAbstractItemView {{ background: {SURFACE}; border: 1px solid {BORDER};
                               selection-background-color: {SOFT}; selection-color: {TEXT}; }}

QTableWidget, QListWidget {{ background: {SURFACE}; border: 1px solid {BORDER}; border-radius: 12px;
                             gridline-color: transparent; selection-background-color: {SOFT};
                             selection-color: {TEXT}; outline: none; }}
QTableWidget::item {{ border-bottom: 1px solid #f0f0f0; padding: 0 6px; }}
QHeaderView::section {{ background: {SURFACE}; color: {MUTED}; border: none; border-bottom: 2px solid {INK};
                        padding: 9px 6px; font-weight: 600; font-size: 11px; }}
QTableCornerButton::section {{ background: {SURFACE}; border: none; }}

QGroupBox {{ background: {SURFACE}; border: 1px solid {BORDER}; border-radius: 12px; margin-top: 20px;
             padding: 8px 6px 6px; font-weight: 700; }}
QGroupBox::title {{ subcontrol-origin: margin; left: 14px; top: 2px; padding: 0 4px; color: {TEXT};
                    }}
QGroupBox QLabel, QGroupBox QCheckBox {{ font-weight: normal; }}


QCheckBox {{ spacing: 8px; }}
QCheckBox::indicator {{ width: 16px; height: 16px; border: 1px solid #bdbdbd; border-radius: 4px;
                        background: {SURFACE}; }}
QCheckBox::indicator:checked {{ background: {INK}; border-color: {INK}; image: url("{_TILDE}"); }}

QScrollBar:vertical {{ background: transparent; width: 10px; margin: 2px; }}
QScrollBar::handle:vertical {{ background: #c8c8c8; border-radius: 4px; min-height: 30px; }}
QScrollBar:horizontal {{ background: transparent; height: 10px; margin: 2px; }}
QScrollBar::handle:horizontal {{ background: #c8c8c8; border-radius: 4px; min-width: 30px; }}
QScrollBar::add-line, QScrollBar::sub-line {{ width: 0; height: 0; }}

QLabel#estado {{ font-weight: 600; }}
QPlainTextEdit {{ font-family: Consolas, Menlo, monospace; font-size: 12px; }}
QProgressBar {{ background: {SOFT}; border: none; border-radius: 7px; min-height: 14px; max-height: 14px;
                text-align: center; font-size: 10px; font-weight: 600; }}
QProgressBar::chunk {{ background: {BRAND_YELLOW}; border-radius: 7px; }}
QFrame#opcion {{ background: {SURFACE}; border: 1px solid {BORDER}; border-radius: 12px; }}
QFrame#opcion:hover, QFrame#opcion:focus {{ border-color: {INK}; }}
QFrame#opcion QLabel {{ background: transparent; }}
QLabel#opcionTitulo {{ font-size: 14px; font-weight: 700; }}
QLabel#flecha {{ font-size: 20px; font-weight: 700; }}
"""


def aplicar(app):
    app.setStyle("Fusion")
    R = QPalette.ColorRole
    p = QPalette()
    for rol, color in ((R.Window, BG), (R.WindowText, TEXT), (R.Base, SURFACE), (R.AlternateBase, "#f7f7f7"), (R.Text, TEXT),
                       (R.Button, SURFACE), (R.ButtonText, TEXT), (R.Highlight, SOFT), (R.HighlightedText, TEXT),
                       (R.ToolTipBase, INK), (R.ToolTipText, "#ffffff"), (R.PlaceholderText, "#a6a6a6"), (R.Link, BRAND_BLUE)):
        p.setColor(rol, QColor(color))
    for rol in (R.Text, R.WindowText, R.ButtonText):
        p.setColor(QPalette.ColorGroup.Disabled, rol, QColor("#b3b3b3"))
    app.setPalette(p)
    ids = [QFontDatabase.addApplicationFont(str(f)) for f in sorted((ASSETS / "fonts").glob("*.ttf"))]
    fuente = QFont("Poppins" if any(i != -1 for i in ids) else "Segoe UI")
    fuente.setPixelSize(13)
    app.setFont(fuente)
    app.setStyleSheet(QSS)
    app.setWindowIcon(QIcon(str(ASSETS / "icono.png")))


def armar(central, titulo: str, descripcion: str) -> QVBoxLayout:
    """Pone la franja y el encabezado con el logo, y devuelve el layout para el contenido."""
    todo = QVBoxLayout(central)
    todo.setContentsMargins(0, 0, 0, 0)
    todo.setSpacing(0)
    franja = QFrame()
    franja.setObjectName("stripe")
    franja.setFixedHeight(4)
    todo.addWidget(franja)
    enc = QFrame()
    enc.setObjectName("header")
    h = QHBoxLayout(enc)
    h.setContentsMargins(20, 10, 24, 10)
    h.setSpacing(16)
    logo = QLabel()
    pix = QPixmap(str(ASSETS / "logo.png"))
    if not pix.isNull():
        logo.setPixmap(pix.scaledToHeight(62, Qt.TransformationMode.SmoothTransformation))
    h.addWidget(logo)
    textos = QVBoxLayout()
    textos.setSpacing(2)
    t = QLabel(titulo.upper())
    t.setObjectName("titulo")
    d = QLabel(descripcion)
    d.setObjectName("subtitulo")
    d.setWordWrap(True)
    textos.addStretch()
    textos.addWidget(t)
    textos.addWidget(d)
    textos.addStretch()
    h.addLayout(textos, 1)
    todo.addWidget(enc)
    # con pantallas bajas el contenido se desplaza en lugar de aplastarse
    zona = QScrollArea()
    zona.setWidgetResizable(True)
    zona.setFrameShape(QFrame.Shape.NoFrame)
    dentro = QWidget()
    zona.setWidget(dentro)
    cuerpo = QVBoxLayout(dentro)
    cuerpo.setContentsMargins(20, 14, 20, 16)
    cuerpo.setSpacing(10)
    todo.addWidget(zona, 1)
    return cuerpo


def tamano(ventana, ancho: int, alto: int):
    """Abre la ventana con ese tamaño, o con el que entre en la pantalla."""
    zona = ventana.screen().availableGeometry()
    ventana.resize(min(ancho, zona.width() - 40), min(alto, zona.height() - 60))


class Opcion(QFrame):
    """Tarjeta del menú principal: se abre con un clic, Enter o la barra espaciadora."""

    clicked = pyqtSignal()

    def __init__(self, titulo: str, detalle: str):
        super().__init__()
        self.setObjectName("opcion")
        self.setCursor(Qt.CursorShape.PointingHandCursor)
        self.setFocusPolicy(Qt.FocusPolicy.StrongFocus)
        self.setAccessibleName(titulo)
        self.setAccessibleDescription(detalle)
        h = QHBoxLayout(self)
        h.setContentsMargins(16, 10, 16, 10)
        v = QVBoxLayout()
        v.setSpacing(1)
        t = QLabel(titulo)
        t.setObjectName("opcionTitulo")
        d = QLabel(detalle)
        d.setObjectName("subtitulo")
        d.setWordWrap(True)
        v.addWidget(t)
        v.addWidget(d)
        h.addLayout(v, 1)
        f = QLabel("›")
        f.setObjectName("flecha")
        h.addWidget(f)

    def mouseReleaseEvent(self, e):
        if e.button() == Qt.MouseButton.LeftButton and self.rect().contains(e.position().toPoint()):
            self.clicked.emit()

    def keyPressEvent(self, e):
        if e.key() in (Qt.Key.Key_Return, Qt.Key.Key_Enter, Qt.Key.Key_Space):
            self.clicked.emit()
        else:
            super().keyPressEvent(e)
