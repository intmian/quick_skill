"""Shared paint and stylesheet tokens for the two desktop palettes."""

from pathlib import Path
from string import Template
from types import SimpleNamespace

from PySide6.QtGui import QColor, QPalette
from PySide6.QtWidgets import QApplication

#             light         dark
PAIRS = {
    "paper": ("#FCFCFB", "#17181C"),
    "ink": ("#1B2425", "#F2F3F5"),
    "muted": ("#5C686B", "#B0B3BD"),
    "faint": ("#657174", "#A3A6B1"),
    "accent": ("#006F58", "#CAFA62"),
    "on_accent": ("#FFFFFF", "#141910"),
    "bright": ("#005942", "#DBFF91"),
    "warn": ("#BC4047", "#FFA49D"),
    "warn_hover": ("#AA323A", "#FFBCB5"),
    "error": ("#B42C44", "#FF939F"),
    "surface": ("#FFFFFF", "#212228"),
    "button": ("#F4F5F4", "#292B31"),
    "soft": ("#F1F3F2", "#202126"),
    "line": ("#E2E6E4", "#323339"),
    "border": ("#D9DFDD", "#3D3F47"),
    "hover": ("#E8EDEA", "#373941"),
    "selection": ("#E8F3EE", "#292C30"),
    "key": ("#F0F2F1", "#313339"),
    "key_edge": ("#D9DFDC", "#494B55"),
    "tick": ("#C1C9C5", "#50535E"),
    "keys": ("#105C48", "#CEFA7B"),
    "keys_bg": ("#DFF2E9", "#303C25"),
    "mouse": ("#095E87", "#80DAEE"),
    "mouse_bg": ("#DBF0F8", "#1C3742"),
    "wait": ("#5E449C", "#CEBFFF"),
    "wait_bg": ("#EEE9FA", "#342F48"),
    "stripe": ("#E1DAF5", "#443C58"),
}
colors = SimpleNamespace()


def apply_theme(dark):
    for name, pair in PAIRS.items():
        setattr(colors, name, pair[int(dark)])
    app = QApplication.instance()
    palette = QPalette()
    for role, value in (
        (QPalette.Window, colors.paper),
        (QPalette.Base, colors.surface),
        (QPalette.Button, colors.button),
        (QPalette.Text, colors.ink),
        (QPalette.WindowText, colors.ink),
        (QPalette.ButtonText, colors.ink),
        (QPalette.Highlight, colors.accent),
        (QPalette.HighlightedText, colors.on_accent),
        (QPalette.Link, colors.accent),
        (QPalette.PlaceholderText, colors.faint),
    ):
        palette.setColor(role, QColor(value))
    app.setPalette(palette)

    def asset(name):
        return '"' + Path(__file__).with_name(name + ".svg").as_posix() + '"'

    app.setStyleSheet(
        STYLE.substitute(
            vars(colors),
            check=asset("check-dark" if dark else "check"),
            up=asset("chevron-up"),
            down=asset("chevron-down"),
        )
    )


STYLE = Template("""
* {font-family:"Microsoft YaHei UI","PingFang SC","Arial"; font-size:13px; color:$ink;}
QMainWindow,QDialog,QWidget#body,QScrollArea,QTextBrowser {background:$paper;}
QFrame#rule {background:$line;}
QFrame#properties {background:$soft;border-radius:9px;}
QComboBox {combobox-popup:0;padding:6px 10px;background:$surface;border:1px solid $border;border-radius:7px;}
QComboBox:hover {border-color:$tick;}
QComboBox:focus,QComboBox:on {border-color:$accent;}
QComboBox::drop-down {width:24px;border:none;}
QComboBox::down-arrow {image:url($down);width:12px;height:8px;}
QComboBox QAbstractItemView {background:$surface;border:1px solid $border;padding:4px 0;outline:none;}
QListWidget {background:$surface;selection-background-color:$accent;selection-color:$on_accent;}
QScrollArea {border:none;}
QLabel#title {font-size:19px;font-weight:650;}
QLabel#brand {font-family:"Segoe UI","Arial";font-size:17px;font-weight:700;letter-spacing:-0.45px;}
QLabel#heading {font-size:13px;font-weight:600;}
QLabel#muted {color:$muted;font-size:12px;}
QLabel#small {color:$faint;font-size:11px;}
QLabel#error {color:$error;font-size:12px;}
QLabel#badge {color:$muted;font-size:12px;}
QLabel#live {color:$accent;font-size:12px;}
QPushButton {border:1px solid $border; background:$button; padding:6px 10px; border-radius:7px;font-weight:500;}
QPushButton:hover {background:$hover;border-color:$tick;}
QPushButton:pressed {background:$border;}
QPushButton#primary,QPushButton#danger {background:$accent;color:$on_accent;border:none;font-weight:650;padding:8px 15px;}
QPushButton#primary:hover {background:$bright;}
QPushButton#danger {background:$warn;}
QPushButton#danger:hover {background:$warn_hover;}
QPushButton#flat,QPushButton#link,QPushButton#profile {border:1px solid transparent;background:transparent;padding:5px;}
QPushButton#link {color:$accent;}
QPushButton#flat:hover,QPushButton#link:hover,QPushButton#profile:hover {background:$hover;}
QPushButton:focus {border:1px solid $accent;}
QPushButton:disabled,QPushButton#primary:disabled,QPushButton#link:disabled {background:$soft;color:$faint;border-color:transparent;}
QPushButton::menu-indicator {image:none;width:0;}
QLineEdit,QSpinBox,QPlainTextEdit {padding:6px 9px;border:1px solid $border;border-radius:7px;background:$surface;selection-background-color:$accent;selection-color:$on_accent;}
QLineEdit:focus,QPlainTextEdit:focus,QSpinBox:focus {border-color:$accent;}
QSpinBox::up-button,QSpinBox::down-button {subcontrol-origin:border;width:24px;border:none;margin-right:3px;background:transparent;border-radius:4px;}
QSpinBox::up-button {subcontrol-position:top right;margin-top:2px;}
QSpinBox::down-button {subcontrol-position:bottom right;margin-bottom:2px;}
QSpinBox::up-button:hover,QSpinBox::down-button:hover {background:$hover;}
QSpinBox::up-button:pressed,QSpinBox::down-button:pressed {background:$border;}
QSpinBox::up-arrow {image:url($up);width:12px;height:8px;}
QSpinBox::down-arrow {image:url($down);width:12px;height:8px;}
QTableView {background:$paper;border:none;outline:none;selection-background-color:$selection;selection-color:$ink;}
QMenu {background:$surface;border:1px solid $border;padding:5px;}
QMenu::item {padding:7px 20px 7px 18px;border-radius:4px;}
QMenu::item:selected {background:$hover;}
QMenu::item:disabled {color:$faint;}
QMenu::separator {height:1px;background:$line;margin:4px;}
QScrollBar:horizontal {height:6px;background:transparent;}
QScrollBar:vertical {width:6px;background:transparent;}
QScrollBar::handle {background:$tick;border-radius:3px;min-width:24px;min-height:24px;}
QScrollBar::add-line,QScrollBar::sub-line {height:0;width:0;}
QCheckBox {spacing:8px;}
QCheckBox::indicator {width:13px;height:13px;border:1px solid $faint;background:$surface;border-radius:4px;}
QCheckBox::indicator:checked {border:1px solid $accent;background:$accent; image:url($check);}
QCheckBox::indicator:hover {border-color:$accent;}
QToolTip {color:#F5F6FA;background:#303239;border:1px solid #4A4D57;padding:4px;}
""")
