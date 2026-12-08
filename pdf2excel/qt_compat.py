# -*- coding: utf-8 -*-
"""Qt 兼容层：优先 PySide6，失败时回退 PyQt5（银河麒麟可用系统自带的 python3-pyqt5）"""
import os, sys
try:
    from PySide6.QtCore import Qt, QThread, Signal, QUrl
    from PySide6.QtGui import QPixmap, QImage, QPainter, QPen, QColor, QAction, QDesktopServices, QIcon
    from PySide6.QtWidgets import (QApplication, QMainWindow, QWidget, QSplitter, QListWidget, QListWidgetItem,
        QPushButton, QHBoxLayout, QVBoxLayout, QFileDialog, QTableWidget, QTableWidgetItem, QLabel, QComboBox,
        QSpinBox, QCheckBox, QProgressBar, QMessageBox, QScrollArea, QToolBar, QStatusBar, QAbstractItemView, QMenu,
        QDialog, QInputDialog, QLineEdit, QTextEdit, QDialogButtonBox)
    QT_API = "PySide6"
except ImportError:
    from PyQt5.QtCore import Qt, QThread, pyqtSignal as Signal, QUrl
    from PyQt5.QtGui import QPixmap, QImage, QPainter, QPen, QColor, QDesktopServices, QIcon
    from PyQt5.QtWidgets import (QApplication, QMainWindow, QWidget, QSplitter, QListWidget, QListWidgetItem,
        QPushButton, QHBoxLayout, QVBoxLayout, QFileDialog, QTableWidget, QTableWidgetItem, QLabel, QComboBox,
        QSpinBox, QCheckBox, QProgressBar, QMessageBox, QScrollArea, QToolBar, QStatusBar, QAbstractItemView, QMenu,
        QDialog, QInputDialog, QLineEdit, QTextEdit, QDialogButtonBox, QAction)
    QT_API = "PyQt5"
    QApplication.setAttribute(Qt.AA_EnableHighDpiScaling, True)
    QApplication.setAttribute(Qt.AA_UseHighDpiPixmaps, True)

def qexec(obj, *args):
    """exec() / exec_() 统一调用"""
    fn = getattr(obj, "exec", None) or getattr(obj, "exec_")
    return fn(*args)

def resource(rel):
    """打包后(PyInstaller)与源码运行时都能找到资源文件"""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
    return os.path.join(base, rel)
