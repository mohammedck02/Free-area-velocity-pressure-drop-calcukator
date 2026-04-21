"""
SAFID Louver Free Area Calculator
PyQt6 Desktop Application — SSL, STL, SALS, SALD Louvers & VCD Dampers
All formulas embedded from SAFID Free Area Excel sheets.
"""

import sys, json, math, os
from datetime import datetime
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QGroupBox, QLabel, QLineEdit, QComboBox, QPushButton, QTableWidget,
    QTableWidgetItem, QHeaderView, QAbstractItemView, QScrollArea,
    QTabWidget, QStatusBar, QSpinBox, QDoubleSpinBox, QMessageBox,
    QDialog, QDialogButtonBox, QSplitter, QSizePolicy, QFileDialog,
    QFormLayout, QCheckBox,
)
from PyQt6.QtCore import Qt, QTimer, QSize
from PyQt6.QtGui import QFont, QColor, QIcon

# Optional deps for export & graphs (lazy-loaded helpers below)
try:
    import matplotlib
    matplotlib.use("QtAgg")
    from matplotlib.figure import Figure
    from matplotlib.backends.backend_qtagg import FigureCanvasQTAgg as FigureCanvas
    from matplotlib.backends.backend_pdf import PdfPages
    import matplotlib.patches as mpatches
    HAS_MPL = True
except Exception:
    HAS_MPL = False

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font as XLFont, PatternFill, Alignment, Border, Side
    HAS_XLSX = True
except Exception:
    HAS_XLSX = False


# ═══════════════════════════════════════════════════════════════════
# CONFIG — All Excel formulas & lookup tables embedded
# ═══════════════════════════════════════════════════════════════════

CONFIG = {
    "pd_tables": {
        "stl": [
            (100,0.005),(150,0.01),(200,0.0175),(250,0.025),(300,0.0375),
            (350,0.05),(400,0.0625),(450,0.08),(500,0.0925),
            (550,0.12,500),    # Excel formula: 0.12*(T/500)
            (600,0.15),(650,0.175),(700,0.205),(750,0.23),(800,0.265),
            (900,0.32),(1000,0.4),(1100,0.5),(1200,0.6),(1500,1.0),
            (2000,1.7),
            (2250,2.0,2000),   # Excel formula: 2*(T/2000)
        ],
        "ssl_fa": [
            (100,0.005),(200,0.01),(300,0.0175),(400,0.03),(500,0.045),
            (600,0.0675),(700,0.0875),(800,0.12),(900,0.16),(1000,0.185),
            (1100,0.23),(1200,0.27),(1300,0.32),(1400,0.37),(1500,0.425),
            (1600,0.5),(1700,0.575),(1800,0.65),(1900,0.775),(2000,0.9),
            (2100,0.95),(2200,1.0),
        ],
        "ssl_ea": [
            (100,0.005),(200,0.0075),(300,0.015),(400,0.0275),(500,0.043),
            (600,0.063),(700,0.083),(800,0.115),(900,0.15),(1000,0.18),
            (1100,0.22),(1200,0.26),(1300,0.31),(1400,0.35),(1500,0.41),
            (1600,0.48),(1700,0.55),(1800,0.63),(1900,0.76),(2000,0.9),
            (2100,1.0),(2200,1.1),
        ],
        "filter": [
            (100,0.025),(150,0.04),(200,0.045),(250,0.05),(300,0.06),
            (350,0.07),(400,0.075),(450,0.085),(500,0.1),(550,0.11),
            (600,0.13),(650,0.17),
        ],
    },
    "sri": {
        "SALS": {
            "freqs": [63, 125, 250, 500, 1000, 2000, 4000, 8000],
            "values": [5, 5, 7, 11, 15, 18, 13, 13],
        },
        "SALD": {
            "freqs": [63, 125, 250, 500, 1000, 2000, 4000, 8000],
            "values": [8, 9, 12, 19, 28, 30, 23, 22],
        },
    },
    "acoustic_pd": {
        # SALS calibrated: H=1200 anchored to image example (v=2.8, dp=50 Pa → C=6.38)
        "SALS": [
            (450, 22.0), (600, 15.0), (750, 12.0), (900, 9.0), (1200, 6.38), (2400, 5.0),
        ],
        # SALD read from SALD graph at v=1 m/s
        "SALD": [
            (450, 30.0), (600, 21.0), (750, 16.0), (900, 12.0), (1200, 8.5), (2400, 6.0),
        ],
    },
    "damper_charts": {
        # PD_inwg = A × FPM² — A coefficient per reference damper size
        "VCD": [
            ("12×12", 305, 305, 2.40e-8),
            ("24×24", 610, 610, 2.40e-8),
            ("36×36", 914, 914, 1.60e-8),
            ("12×48", 305, 1219, 3.00e-8),
            ("48×12", 1219, 305, 3.00e-8),
        ],
        "SPK30-300": [
            ("12×12", 305, 305, 4.00e-8),
            ("24×24", 610, 610, 8.30e-9),
            ("36×36", 914, 914, 8.00e-9),
            ("12×48", 305, 1219, 1.00e-8),
            ("48×12", 1219, 305, 2.50e-8),
        ],
        "SPK30-400": [
            ("12×12", 305, 305, 1.20e-8),
            ("24×24", 610, 610, 8.30e-9),
            ("36×36", 914, 914, 1.00e-8),
        ],
        "CFSD-80": [
            ("12×12", 305, 305, 8.00e-8),
            ("24×24", 610, 610, 2.00e-8),
            ("36×36", 914, 914, 5.00e-9),
        ],
        "MFD-80": [
            ("12×12", 305, 305, 6.25e-8),
            ("24×24", 610, 610, 1.00e-8),
            ("36×36", 914, 914, 2.50e-9),
        ],
        "SD-80": [
            ("12×12", 305, 305, 1.20e-7),
            ("24×24", 610, 610, 3.00e-8),
            ("36×36", 914, 914, 7.50e-9),
        ],
    },

    "scd_pd": [
        (200, 0.012), (300, 0.036), (400, 0.06), (500, 0.086),
        (600, 0.122), (700, 0.17), (800, 0.22), (900, 0.27),
    ],
    "scd_ak": [
        (150, 0.129), (225, 0.246), (300, 0.405), (375, 0.613), (450, 0.864),
    ],
    "sni_table": [
        (25, 35, 25, 15),
        (40, 40, 30, 20),
        (50, 45, 35, 25),
        (70, 50, 40, 30),
        (100, 55, 45, 35),
    ],
    "ssl_chart": {
        "w": [12,16,20,24,28,32,36,40,44,48,52,56,60,64,68,72,76,80,84,88,92,96,100,104,108,112,116,120,124,128,132,136,140,144],
        "h": [12,16,20,24,28,32,36,40,44,48,52,56,60,64,68,72,76,80,84,88,92,96,100,104,108,112,116,120,124,128,132,136,140,144],
        "d": [
            [0.06,0.1,0.15,0.19,0.24,0.29,0.33,0.38,0.42,0.47,0.52,0.54,0.58,0.63,0.67,0.72,0.76,0.81,0.85,0.9,0.94,0.99,1.03,1.08,1.13,1.18,1.23,1.28,1.33,1.38,1.43,1.48,1.53,1.58],
            [0.14,0.23,0.33,0.43,0.53,0.63,0.72,0.82,0.92,1.02,1.12,1.16,1.26,1.36,1.46,1.56,1.65,1.75,1.85,1.95,2.05,2.14,2.24,2.34,2.44,2.54,2.64,2.74,2.84,2.94,3.04,3.14,3.24,3.34],
            [0.21,0.36,0.51,0.66,0.81,0.96,1.11,1.26,1.41,1.56,1.71,1.78,1.93,2.08,2.23,2.38,2.53,2.68,2.82,2.97,3.12,3.27,3.42,3.57,3.72,3.87,4.02,4.17,4.32,4.47,4.62,4.77,4.92,5.07],
            [0.28,0.49,0.69,0.89,1.1,1.3,1.51,1.71,1.91,2.12,2.32,2.42,2.62,2.81,3.01,3.21,3.4,3.61,3.8,3.99,4.2,4.45,4.65,4.86,5.07,5.28,5.49,5.7,5.91,6.12,6.33,6.54,6.75,6.96],
            [0.36,0.61,0.87,1.13,1.38,1.63,1.87,2.12,2.38,2.63,2.91,3.07,3.32,3.56,3.81,4.06,4.32,4.56,4.81,5.06,5.32,5.58,5.84,6.09,6.34,6.59,6.84,7.09,7.34,7.59,7.84,8.09,8.34,8.59],
            [0.46,0.75,1.05,1.37,1.67,1.97,2.27,2.57,2.87,3.18,3.77,3.71,4.01,4.32,4.62,4.92,5.22,5.53,5.83,6.14,6.44,6.8,7.15,7.5,7.85,8.2,8.55,8.9,9.25,9.6,9.95,10.3,10.65,11.0],
            [0.53,0.89,1.25,1.6,1.96,2.31,2.67,3.03,3.38,3.74,4.37,4.35,4.7,5.06,5.41,5.77,6.12,6.48,6.84,7.19,7.55,7.9,8.25,8.6,8.95,9.3,9.65,10.0,10.35,10.7,11.05,11.4,11.75,12.1],
            [0.61,1.08,1.51,1.94,2.37,2.8,3.24,3.67,4.1,4.53,4.98,5.29,5.72,6.15,6.58,7.01,7.44,7.87,8.3,8.73,9.17,9.61,10.05,10.49,10.93,11.37,11.81,12.25,12.69,13.13,13.57,14.01,14.45,14.89],
            [0.68,1.2,1.69,2.17,2.66,3.14,3.63,4.11,4.6,5.08,5.55,5.93,6.41,6.9,7.38,7.87,8.35,8.84,9.31,9.8,10.28,10.76,11.24,11.72,12.2,12.68,13.16,13.64,14.12,14.6,15.08,15.56,16.04,16.52],
            [0.76,1.45,1.87,2.41,2.95,3.49,4.03,4.56,5.1,5.91,6.18,6.58,7.1,7.64,8.18,8.72,9.26,9.8,10.33,10.86,11.4,11.94,12.48,13.02,13.56,14.1,14.64,15.18,15.72,16.26,16.8,17.34,17.88,18.42],
            [0.83,1.47,2.07,2.65,3.24,3.83,4.41,5.01,5.6,6.19,6.76,7.21,7.8,8.4,8.99,9.57,10.16,10.75,11.35,11.93,12.52,13.11,13.7,14.29,14.87,15.45,16.03,16.61,17.19,17.77,18.35,18.93,19.51,20.09],
            [0.91,1.6,2.25,2.88,3.53,4.18,4.81,5.46,6.09,6.74,7.44,7.86,8.5,9.15,9.78,10.43,11.06,11.71,12.36,12.99,13.64,14.28,14.92,15.58,16.23,16.88,17.53,18.18,18.83,19.48,20.13,20.78,21.43,22.08],
            [0.99,1.73,2.43,3.12,3.82,4.51,5.2,5.9,6.6,7.29,8.05,8.5,9.2,9.89,10.59,11.28,11.98,12.67,13.37,14.06,14.76,15.45,16.14,16.83,17.52,18.21,18.9,19.59,20.28,20.97,21.66,22.35,23.04,23.73],
            [1.06,1.86,2.62,3.36,4.11,4.85,5.6,6.35,7.09,7.75,8.6,9.15,9.89,10.65,11.39,12.14,12.88,13.63,14.38,15.12,15.88,16.51,17.14,17.77,18.4,19.03,19.66,20.29,20.92,21.55,22.18,22.81,23.44,24.07],
            [1.2,2.0,2.8,3.6,4.4,5.2,6.0,6.8,7.6,8.4,9.2,9.8,10.59,11.39,12.19,12.99,13.79,14.59,15.39,16.19,16.99,17.79,18.59,19.39,20.19,20.99,21.79,22.59,23.39,24.19,24.99,25.79,26.59,27.39],
            [1.28,2.13,2.98,3.83,4.68,5.54,6.39,7.24,8.09,8.94,9.79,10.44,11.29,12.14,12.99,13.84,14.69,15.54,16.39,17.24,18.09,18.94,19.79,20.64,21.49,22.34,23.19,24.04,24.89,25.74,26.59,27.44,28.29,29.14],
            [1.35,2.26,3.16,4.07,4.97,5.88,6.78,7.69,8.59,9.5,10.55,11.09,11.99,12.9,13.8,15.6,16.5,17.4,18.3,19.2,20.1,21.0,21.9,22.8,23.7,24.6,25.5,26.4,27.3,28.2,29.1,30.0,30.9,31.8],
            [1.43,2.39,3.35,4.31,5.26,6.22,7.18,8.14,9.1,10.06,11.02,11.72,12.68,13.64,14.6,15.56,16.52,17.48,18.44,19.4,20.36,21.32,22.28,23.24,24.2,25.16,26.12,27.08,28.04,29.0,29.96,30.92,31.88,32.84],
            [1.52,2.53,3.53,4.54,5.55,6.57,7.58,8.58,9.59,10.6,11.61,12.37,13.38,14.39,15.4,16.41,17.42,18.43,19.44,20.45,21.46,22.47,23.48,24.49,25.5,26.51,27.52,28.53,29.54,30.55,31.56,32.57,33.58,34.59],
            [1.56,2.68,3.64,4.71,5.79,6.86,7.93,9.0,10.07,11.14,12.21,12.73,13.8,14.87,15.94,17.01,18.08,19.15,20.22,21.29,22.36,23.43,24.5,25.57,26.64,27.71,28.78,29.85,30.92,31.99,33.06,34.13,35.2,36.27],
            [1.62,2.79,3.79,4.91,6.03,7.14,8.25,9.36,10.47,11.58,12.69,13.26,14.37,15.48,16.59,17.7,18.81,19.92,21.03,22.14,23.35,24.36,25.47,26.58,27.69,28.8,29.91,31.02,32.13,33.24,34.35,35.46,36.57,37.68],
            [1.71,2.94,4.16,5.17,6.34,7.51,8.68,9.85,11.02,12.19,13.36,13.96,15.13,16.3,17.47,18.64,19.81,20.98,22.15,23.32,24.49,25.66,26.83,28.0,29.17,30.34,31.51,32.68,33.85,35.02,36.19,37.36,38.53,39.7],
            [1.77,3.03,4.3,5.34,6.55,7.76,8.98,10.19,11.4,12.61,13.82,14.41,15.63,16.84,18.05,19.26,20.47,21.68,22.89,24.1,25.31,26.52,27.73,28.94,30.15,31.36,32.57,33.78,34.99,36.2,37.41,38.62,39.83,41.04],
            [1.86,3.19,4.52,5.62,6.9,8.17,9.44,10.71,11.98,13.25,14.52,15.17,16.45,17.73,19.0,20.27,21.54,22.81,24.08,25.35,26.62,27.89,29.16,30.43,31.7,32.97,34.24,35.51,36.78,38.05,39.32,40.59,41.86,43.13],
            [1.93,3.32,4.71,5.84,7.18,8.5,9.82,11.14,12.47,13.79,15.11,15.76,17.1,18.43,19.75,21.07,22.4,23.72,25.04,26.36,27.69,29.01,30.33,31.65,32.98,34.3,35.62,36.94,38.27,39.59,40.91,42.23,43.56,44.88],
            [2.0,3.45,4.9,6.06,7.46,8.83,10.2,11.57,12.96,14.33,15.7,16.35,17.75,19.13,20.5,21.88,23.26,24.63,26.0,27.37,28.76,30.13,31.5,32.87,34.26,35.63,37.0,38.37,39.76,41.13,42.5,43.87,45.26,46.63],
            [2.07,3.58,5.09,6.28,7.74,9.16,10.58,12.0,13.45,14.87,16.29,16.94,18.4,19.83,21.25,22.68,24.12,25.54,26.96,28.38,29.83,31.25,32.67,34.09,35.54,36.96,38.38,39.8,41.25,42.67,44.09,45.51,46.96,48.38],
            [2.14,3.71,5.28,6.5,8.02,9.49,10.96,12.43,13.94,15.41,16.88,17.53,19.05,20.53,22.0,23.49,24.98,26.45,27.92,29.39,30.9,32.37,33.84,35.31,36.82,38.29,39.76,41.23,42.74,44.21,45.68,47.15,48.66,50.13],
            [2.21,3.84,5.47,6.72,8.3,9.82,11.34,12.86,14.43,15.95,17.47,18.12,19.7,21.23,22.76,24.29,25.84,27.36,28.88,30.4,31.97,33.49,35.01,36.53,38.1,39.62,41.14,42.66,44.23,45.75,47.27,48.79,50.36,51.88],
            [2.28,3.97,5.66,6.94,8.58,10.15,11.72,13.29,14.92,16.49,18.06,18.71,20.35,21.92,23.51,25.09,26.7,28.27,29.84,31.41,33.04,34.61,36.18,37.75,39.38,40.95,42.52,44.09,45.72,47.29,48.86,50.43,52.06,53.63],
            [2.35,4.1,5.85,7.16,8.86,10.48,12.1,13.72,15.41,17.03,18.65,19.3,21.0,22.62,24.26,25.9,27.56,29.18,30.8,32.42,34.11,35.73,37.35,38.97,40.66,42.28,43.9,45.52,47.21,48.83,50.45,52.07,53.76,55.38],
            [2.42,4.23,6.04,7.38,9.14,10.81,12.48,14.15,15.9,17.57,19.24,19.89,21.65,23.32,25.01,26.7,28.42,30.09,31.76,33.43,35.18,36.85,38.52,40.19,41.94,43.61,45.28,46.95,48.7,50.37,52.04,53.71,55.46,57.13],
            [2.49,4.36,6.23,7.6,9.42,11.14,12.86,14.58,16.39,18.11,19.83,20.48,22.3,24.02,25.76,27.51,29.28,31.0,32.72,34.44,36.25,37.97,39.69,41.41,43.22,44.94,46.66,48.38,50.19,51.91,53.63,55.35,57.16,58.88],
            [2.56,4.49,6.42,7.82,9.7,11.47,13.24,15.01,16.88,18.65,20.42,21.07,22.95,24.72,26.51,28.31,30.14,31.91,33.68,35.45,37.32,39.09,40.86,42.63,44.5,46.27,48.04,49.81,51.68,53.45,55.22,56.99,58.86,60.63],
        ],
    },
    "stl_chart": {
        "w": [16,20,24,28,32,36,40,44,48,52,56,60,64,68,72,76,80,84,88,92,96,100,104,108,112,116,120,124,128,132,136,140,144],
        "h": [16,20,24,28,32,36,40,44,48,52,56,60,64,68,72,76,80,84,88,92,96,100,104,108,112,116,120,124,128,132,136,140,144],
        "d": [
            [0.31,0.47,0.47,0.62,0.78,0.78,0.94,1.09,1.09,1.25,1.4,1.4,1.56,1.72,1.72,1.87,2.03,2.03,2.19,2.34,2.34,2.5,2.65,2.65,2.8094,2.9655,2.9655,3.1216,3.2776,3.2776,3.4337,3.5898,3.5898],
            [0.42,0.63,0.63,0.84,1.05,1.05,1.26,1.47,1.47,1.68,1.89,1.89,2.1,2.31,2.31,2.52,2.73,2.73,2.94,3.15,3.15,3.36,3.57,3.57,3.7782,3.9881,3.9881,4.198,4.4079,4.4079,4.6178,4.8277,4.8277],
            [0.53,0.79,0.79,1.05,1.32,1.32,1.58,1.85,1.85,2.11,2.37,2.37,2.64,2.9,2.9,3.16,3.43,3.43,3.69,3.96,3.96,4.22,4.48,4.48,4.7469,5.0106,5.0106,5.2744,5.5381,5.5381,5.8018,6.0655,6.0655],
            [0.64,0.95,0.95,1.27,1.59,1.59,1.91,2.22,2.22,2.54,2.86,2.86,3.18,3.49,3.49,3.81,4.13,4.13,4.45,4.76,4.76,5.08,5.4,5.4,5.7157,6.0332,6.0332,6.3508,6.6683,6.6683,6.9858,7.3034,7.3034],
            [0.74,1.11,1.11,1.49,1.86,1.86,2.23,2.6,2.6,2.97,3.34,3.34,3.71,4.08,4.08,4.46,4.83,4.83,5.2,5.57,5.57,5.94,6.31,6.31,6.6844,7.0558,7.0558,7.4272,7.7985,7.7985,8.1699,8.5412,8.5412],
            [0.85,1.28,1.28,1.7,2.13,2.13,2.55,2.98,2.98,3.4,3.83,3.83,4.25,4.68,4.68,5.1,5.53,5.53,5.95,6.38,6.38,6.8,7.23,7.23,7.6532,8.0784,8.0784,8.5036,8.9287,8.9287,9.3539,9.7791,9.7791],
            [0.96,1.44,1.44,1.92,2.39,2.39,2.87,3.35,3.35,3.83,4.31,4.31,4.79,5.27,5.27,5.75,6.23,6.23,6.71,7.18,7.18,7.66,8.14,8.14,8.622,9.101,9.101,9.58,10.059,10.059,10.538,11.017,11.017],
            [1.07,1.6,1.6,2.13,2.66,2.66,3.2,3.73,3.73,4.26,4.8,4.8,5.33,5.86,5.86,6.39,6.93,6.93,7.46,7.99,7.99,8.53,9.06,9.06,9.5907,10.1235,10.1235,10.6564,11.1892,11.1892,11.722,12.2548,12.2548],
            [1.17,1.76,1.76,2.35,2.93,2.93,3.52,4.43,4.43,4.69,5.28,5.28,5.87,6.45,6.45,7.04,7.63,7.63,8.21,8.8,8.8,9.39,9.97,9.97,10.5595,11.1461,11.1461,11.7328,12.3194,12.3194,12.906,13.4927,13.4927],
            [1.28,1.92,1.92,2.56,3.2,3.2,3.84,4.48,4.48,5.12,5.76,5.76,6.4,7.05,7.05,7.69,8.33,8.33,8.97,9.61,9.61,10.25,10.89,10.89,11.5282,12.1687,12.1687,12.8092,13.4496,13.4496,14.0901,14.7305,14.7305],
            [1.28,1.92,1.92,2.56,3.2,3.2,3.84,4.48,4.48,5.12,5.76,5.76,6.4,7.05,7.05,7.69,8.33,8.33,8.97,9.61,9.61,10.25,10.89,10.89,11.5282,12.1687,12.1687,12.8092,13.4496,13.4496,14.0901,14.7305,14.7305],
            [1.39,2.08,2.08,2.78,3.47,3.47,4.17,4.86,4.86,5.55,6.25,6.25,6.94,7.64,7.64,8.33,9.03,9.03,9.72,10.41,10.41,11.11,11.8,11.8,12.497,13.1913,13.1913,13.8856,14.5798,14.5798,15.2741,15.9684,15.9684],
            [1.5,2.24,2.24,2.99,3.74,3.74,4.49,5.24,5.24,5.98,6.73,6.73,7.48,8.23,8.23,8.98,9.73,9.73,10.47,11.22,11.22,11.97,12.72,12.72,13.4658,14.2139,14.2139,14.962,15.7101,15.7101,16.4582,17.2063,17.2063],
            [1.6,2.41,2.41,3.21,4.01,4.01,4.81,5.61,5.61,6.42,7.22,7.22,8.02,8.82,8.82,9.62,10.42,10.42,11.23,12.03,12.03,12.83,13.63,13.63,14.4345,15.2364,15.2364,16.0384,16.8403,16.8403,17.6422,18.4441,18.4441],
            [1.71,2.57,2.57,3.42,4.28,4.28,5.13,5.99,5.99,6.85,7.7,7.7,8.56,9.41,9.41,10.27,11.12,11.12,11.98,12.84,12.84,13.69,14.55,14.55,15.4033,16.259,16.259,17.1148,17.9705,17.9705,18.8262,19.682,19.682],
            [1.82,2.73,2.73,3.64,4.55,4.55,5.46,6.37,6.37,7.28,8.19,8.19,9.1,10.01,10.01,10.91,11.82,11.82,12.73,13.64,13.64,14.55,15.46,15.46,16.372,17.2816,17.2816,18.1912,19.1007,19.1007,20.0103,20.9198,20.9198],
            [1.93,2.89,2.89,3.85,4.82,4.82,5.78,6.74,6.74,7.71,8.67,8.67,9.63,10.6,10.6,11.56,12.52,12.52,13.49,14.45,14.45,15.41,16.38,16.38,17.3408,18.3042,18.3042,19.2676,20.2309,20.2309,21.1943,22.1577,22.1577],
            [2.03,3.05,3.05,4.07,5.09,5.09,6.1,7.12,7.12,8.14,9.15,9.15,10.17,11.19,11.19,12.21,13.22,13.22,14.24,15.26,15.26,16.28,17.29,17.29,18.3096,19.3268,19.3268,20.344,21.3612,21.3612,22.3784,23.3956,23.3956],
            [2.14,3.21,3.21,4.28,5.36,5.36,6.43,7.5,7.5,8.57,9.64,9.64,10.71,11.78,11.78,12.85,13.92,13.92,14.99,16.07,16.07,17.14,18.21,18.21,19.2783,20.3493,20.3493,21.4204,22.4914,22.4914,23.5624,24.6334,24.6334],
            [2.25,3.37,3.37,4.5,5.62,5.62,6.75,7.87,7.87,9.0,10.12,10.12,11.25,12.37,12.37,13.5,14.62,14.62,15.75,16.87,16.87,18.0,19.12,19.12,20.2471,21.3719,21.3719,22.4968,23.6216,23.6216,24.7464,25.8713,25.8713],
            [2.36,3.54,3.54,4.71,5.89,5.89,7.07,8.25,8.25,9.43,10.61,10.61,11.79,12.97,12.97,14.14,15.32,15.32,16.5,17.68,17.68,18.86,20.04,20.04,21.2158,22.3945,22.3945,23.5732,24.7518,24.7518,25.9305,27.1091,27.1091],
            [2.46,3.7,3.7,4.93,6.16,6.16,7.39,8.63,8.63,9.86,11.09,11.09,12.32,13.56,13.56,14.79,16.02,16.02,17.25,18.49,18.49,19.72,20.95,20.95,22.1846,23.4171,23.4171,24.6496,25.882,25.882,27.1145,28.347,28.347],
            [2.57,3.86,3.86,5.15,6.43,6.43,7.72,9.0,9.0,10.29,11.58,11.58,12.86,14.15,14.15,15.44,16.72,16.72,18.01,19.29,19.29,20.58,21.87,21.87,23.1534,24.4397,24.4397,25.726,27.0123,27.0123,28.2986,29.5849,29.5849],
            [2.5726,3.8589,3.8589,5.1452,6.4315,6.4315,7.7178,9.0041,9.0041,10.2904,11.5767,11.5767,12.863,14.1493,14.1493,15.4356,16.7219,16.7219,18.0082,19.2945,19.2945,20.5808,21.8671,21.8671,23.1534,24.4397,24.4397,25.726,27.0123,27.0123,28.2986,29.5849,29.5849],
            [2.6802,4.0204,4.0204,5.3605,6.7006,6.7006,8.0407,9.3808,9.3808,10.7209,12.0611,12.0611,13.4012,14.7413,14.7413,16.0814,17.4215,17.4215,18.7617,20.1018,20.1018,21.4419,22.782,22.782,24.1221,25.4622,25.4622,26.8024,28.1425,28.1425,29.4826,30.8227,30.8227],
            [2.7879,4.1818,4.1818,5.5758,6.9697,6.9697,8.3636,9.7576,9.7576,11.1515,12.5454,12.5454,13.9394,15.3333,15.3333,16.7273,18.1212,18.1212,19.5151,20.9091,20.9091,22.303,23.6969,23.6969,25.0909,26.4848,26.4848,27.8788,29.2727,29.2727,30.6666,32.0606,32.0606],
            [2.8955,4.3433,4.3433,5.791,7.2388,7.2388,8.6865,10.1343,10.1343,11.5821,13.0298,13.0298,14.4776,15.9253,15.9253,17.3731,18.8209,18.8209,20.2686,21.7164,21.7164,23.1641,24.6119,24.6119,26.0596,27.5074,27.5074,28.9552,30.4029,30.4029,31.8507,33.2984,33.2984],
            [3.0032,4.5047,4.5047,6.0063,7.5079,7.5079,9.0095,10.511,10.511,12.0126,13.5142,13.5142,15.0158,16.5174,16.5174,18.0189,19.5205,19.5205,21.0221,22.5237,22.5237,24.0252,25.5268,25.5268,27.0284,28.53,28.53,30.0316,31.5331,31.5331,33.0347,34.5363,34.5363],
            [3.1108,4.6662,4.6662,6.2216,7.777,7.777,9.3324,10.8878,10.8878,12.4432,13.9986,13.9986,15.554,17.1094,17.1094,18.6648,20.2202,20.2202,21.7756,23.331,23.331,24.8864,26.4418,26.4418,27.9972,29.5526,29.5526,31.108,32.6634,32.6634,34.2188,35.7742,35.7742],
            [3.2184,4.8277,4.8277,6.4369,8.0461,8.0461,9.6553,11.2645,11.2645,12.8737,14.483,14.483,16.0922,17.7014,17.7014,19.3106,20.9198,20.9198,22.5291,24.1383,24.1383,25.7475,27.3567,27.3567,28.9659,30.5751,30.5751,32.1844,33.7936,33.7936,35.4028,37.012,37.012],
            [3.3261,4.9891,4.9891,6.6522,8.3152,8.3152,9.9782,11.6413,11.6413,13.3043,14.9673,14.9673,16.6304,18.2934,18.2934,19.9565,21.6195,21.6195,23.2825,24.9456,24.9456,26.6086,28.2716,28.2716,29.9347,31.5977,31.5977,33.2608,34.9238,34.9238,36.5868,38.2499,38.2499],
            [3.4337,5.1506,5.1506,6.8674,8.5843,8.5843,10.3011,12.018,12.018,13.7349,15.4517,15.4517,17.1686,18.8854,18.8854,20.6023,22.3192,22.3192,24.036,25.7529,25.7529,27.4697,29.1866,29.1866,30.9034,32.6203,32.6203,34.3372,36.054,36.054,37.7709,39.4877,39.4877],
            [3.5414,5.312,5.312,7.0827,8.8534,8.8534,10.6241,12.3947,12.3947,14.1654,15.9361,15.9361,17.7068,19.4775,19.4775,21.2481,23.0188,23.0188,24.7895,26.5602,26.5602,28.3308,30.1015,30.1015,31.8722,33.6429,33.6429,35.4136,37.1842,37.1842,38.9549,40.7256,40.7256],
        ],
    },
}


# ═══════════════════════════════════════════════════════════════════
# CALCULATION ENGINE
# ═══════════════════════════════════════════════════════════════════

def interp_pd(fpm, table):
    """Pressure drop lookup matching Excel's IF-ladder formula exactly.
    Each bracket uses: pd_at_bracket_max * (fpm / divisor).
    Table entries: (max_fpm, pd_inwg) or (max_fpm, pd_inwg, divisor).
    Matches the CALCULATIONS sheet formulas, including quirks where
    some brackets divide by a different number than their max."""
    if fpm <= 0:
        return 0.0
    for entry in table:
        mx, pd = entry[0], entry[1]
        divisor = entry[2] if len(entry) > 2 else mx
        if fpm <= mx:
            return pd * (fpm / divisor)
    # Above last bracket — extrapolate using last entry's divisor
    last = table[-1]
    divisor = last[2] if len(last) > 2 else last[0]
    return last[1] * (fpm / divisor)


def lookup_free_area(chart, w_label, h_label):
    """Free area lookup from SAFID chart.
    For sizes within chart range: bilinear interpolation.
    For sizes beyond chart range: SAFID scaling formula.
      if ExF > 12.25: X = 12.25/ExF, Y = corner/X
      where ExF = neck_W_m × neck_H_m, corner = chart(144,144)
      SSL corner=60.63, STL corner=40.73
    """
    ws = chart["w"]
    hs = chart["h"]
    data = chart["d"]
    w_max = ws[-1]  # 144
    h_max = hs[-1]  # 144

    def interp_axis_clamped(val, axis_vals):
        """Find fractional index, clamped to chart bounds."""
        if val <= axis_vals[0]:
            return 0.0
        if val >= axis_vals[-1]:
            return float(len(axis_vals) - 1)
        for i in range(len(axis_vals) - 1):
            if axis_vals[i] <= val <= axis_vals[i + 1]:
                frac = (val - axis_vals[i]) / (axis_vals[i + 1] - axis_vals[i])
                return i + frac
        return float(len(axis_vals) - 1)

    def bilinear(wl, hl):
        """Bilinear interpolation within chart bounds."""
        wf = interp_axis_clamped(wl, ws)
        hf = interp_axis_clamped(hl, hs)
        wi0 = min(int(math.floor(wf)), len(ws) - 2)
        hi0 = min(int(math.floor(hf)), len(hs) - 2)
        wi1 = wi0 + 1
        hi1 = hi0 + 1
        wt = wf - wi0
        ht = hf - hi0
        v00 = data[hi0][wi0]
        v01 = data[hi0][wi1]
        v10 = data[hi1][wi0]
        v11 = data[hi1][wi1]
        top = v00 * (1 - wt) + v01 * wt
        bot = v10 * (1 - wt) + v11 * wt
        return top * (1 - ht) + bot * ht

    # Convert labels to neck mm: neck_mm = (label - 4) * 25
    max_neck = (w_max - 4) * 25.0     # 3500 mm
    w_neck = (w_label - 4) * 25.0
    h_neck = (h_label - 4) * 25.0

    # SAFID formula: if neck area > max chart area, scale by area ratio
    # ExF = neck_w × neck_h / 1e6 (m²),  max_area = 3500×3500/1e6 = 12.25
    max_area = max_neck * max_neck / 1e6  # 12.25
    actual_area = w_neck * h_neck / 1e6

    if w_label > w_max or h_label > h_max:
        # Out of chart — use SAFID scaling formula: Y = corner × ExF / 12.25
        corner = data[-1][-1]  # SSL=60.63, STL=40.73
        return max(corner * actual_area / max_area, 0.0)

    # Within chart — bilinear interpolation
    return max(bilinear(w_label, h_label), 0.0)



def find_damper_chart(product_type, h_mm):
    """Find the nearest reference damper chart by HEIGHT."""
    charts = CONFIG["damper_charts"].get(product_type, CONFIG["damper_charts"]["VCD"])
    # Collect unique heights from chart entries
    best = None
    best_diff = float('inf')
    for name, cw, ch, a in charts:
        d = abs(ch - h_mm)
        if d < best_diff:
            best_diff = d
            best = (name, ch, a)
    return best[0], best[1], best[2]  # (chart_name, ref_H_mm, A_coeff)


DAMPER_TYPES = {"VCD", "SPK30-300", "SPK30-400", "CFSD-80", "MFD-80", "SD-80"}
DIFFUSER_TYPES = {"SCD-1", "SCD-2", "SCD-3", "SCD-4"}


def is_acoustic(louver_type):
    """Return True if the louver type is an acoustic type (SALS/SALD)."""
    return louver_type in ("SALS", "SALD")


def is_damper(louver_type):
    """Return True if the type is a damper product."""
    return louver_type in DAMPER_TYPES


def calculate(louver_type, sub_type, width_mm, height_mm, airflow_lps, free_area_override=0.0):
    """Run full calculation. Returns dict of all outputs."""
    cfm = airflow_lps * 2.12
    w_inch = width_mm / 25.4
    h_inch = height_mm / 25.4
    m3s = airflow_lps / 1000



    # ── SCD Diffusers (SCD-1, SCD-2, SCD-3, SCD-4) ──
    if louver_type in DIFFUSER_TYPES:
        face_area_m2 = (width_mm * height_mm) / 1_000_000
        face_area_ft2 = face_area_m2 * 10.76
        # Look up Ak (effective area) from neck size — nearest standard size
        neck_size = max(width_mm, height_mm)
        ak_table = CONFIG["scd_ak"]
        best_ak = ak_table[0][1]
        best_diff = float('inf')
        for ns, av in ak_table:
            d = abs(ns - neck_size)
            if d < best_diff:
                best_diff = d
                best_ak = av
        ak = best_ak
        # Neck velocity
        neck_vel_fpm = cfm / ak if ak > 0 else 0
        face_vel_ms = (m3s / face_area_m2) if face_area_m2 > 0 else 0
        face_vel_fpm = face_vel_ms * 197
        # PD from SCD table
        pd_inwg = interp_pd(neck_vel_fpm, CONFIG["scd_pd"])
        pd_pascal = pd_inwg * 250
        return {
            "cfm": cfm, "w_inch": w_inch, "h_inch": h_inch,
            "face_area_ft2": face_area_ft2, "face_area_m2": face_area_m2,
            "free_area_ft2": ak, "free_area_m2": ak / 10.76, "fa_source": "Ak",
            "face_vel_fpm": face_vel_fpm, "face_vel_ms": face_vel_ms,
            "fa_vel_fpm": neck_vel_fpm, "fa_vel_ms": neck_vel_fpm / 197,
            "pd_inwg": pd_inwg, "pd_pascal": pd_pascal,
            "pd_bs": 0, "pct_free": 0,
            "total_resistance": pd_pascal,
            "m3s": m3s, "neck_vel": neck_vel_fpm, "filter_pd": 0,
            "is_acoustic": False, "is_damper": False, "is_diffuser": True,
            "ak": ak,
        }

    # ── Dampers (VCD, SPK30-300, SPK30-400, CFSD-80, MFD-80, SD-80) ──
    # Height is reference. PD = (ref_H / actual_H) × chart_PD
    if louver_type in DAMPER_TYPES:
        face_area_m2 = (width_mm * height_mm) / 1_000_000
        face_area_ft2 = face_area_m2 * 10.76
        face_vel_ms = (m3s / face_area_m2) if face_area_m2 > 0 else 0
        face_vel_fpm = face_vel_ms * 197
        chart_name, ref_h_mm, a_coeff = find_damper_chart(louver_type, height_mm)
        chart_pd_inwg = a_coeff * face_vel_fpm * face_vel_fpm
        # Scale by height ratio: ref_H / actual_H
        scale = ref_h_mm / height_mm if height_mm > 0 else 1
        pd_inwg = chart_pd_inwg * scale
        pd_pascal = pd_inwg * 250
        return {
            "cfm": cfm, "w_inch": w_inch, "h_inch": h_inch,
            "face_area_ft2": face_area_ft2, "face_area_m2": face_area_m2,
            "free_area_ft2": 0, "free_area_m2": 0, "fa_source": "N/A",
            "face_vel_fpm": face_vel_fpm, "face_vel_ms": face_vel_ms,
            "fa_vel_fpm": 0, "fa_vel_ms": 0,
            "pd_inwg": pd_inwg, "pd_pascal": pd_pascal,
            "pd_bs": 0, "pct_free": 0,
            "total_resistance": pd_pascal,
            "m3s": m3s, "neck_vel": 0, "filter_pd": 0,
            "is_acoustic": False, "is_damper": True, "is_diffuser": False,
            "damper_chart": chart_name, "ref_h_mm": ref_h_mm, "scale": scale,
        }

    # ── Acoustic louvers (SALS / SALD): PD from face velocity + height ──
    if is_acoustic(louver_type):
        face_area_m2 = (width_mm * height_mm) / 1_000_000
        face_area_ft2 = face_area_m2 * 10.76
        face_vel_ms = (m3s / face_area_m2) if face_area_m2 > 0 else 0
        face_vel_fpm = face_vel_ms * 197

        # Pressure loss: dp = C(H) * vt^2, C interpolated from height table
        coeff_table = CONFIG["acoustic_pd"].get(louver_type, CONFIG["acoustic_pd"]["SALS"])
        h_mm = height_mm
        if h_mm <= coeff_table[0][0]:
            c_val = coeff_table[0][1]
        elif h_mm >= coeff_table[-1][0]:
            c_val = coeff_table[-1][1]
        else:
            for k in range(len(coeff_table) - 1):
                h1, c1 = coeff_table[k]
                h2, c2 = coeff_table[k + 1]
                if h1 <= h_mm <= h2:
                    frac = (h_mm - h1) / (h2 - h1)
                    c_val = c1 + frac * (c2 - c1)
                    break
            else:
                c_val = coeff_table[-1][1]
        pd_pascal = c_val * face_vel_ms * face_vel_ms
        pd_inwg = pd_pascal / 250.0

        # SNI lookup from pressure loss
        sni_1m, sni_3m, sni_10m = 0, 0, 0
        sni_table = CONFIG["sni_table"]
        if pd_pascal > 0:
            if pd_pascal <= sni_table[0][0]:
                sni_1m, sni_3m, sni_10m = sni_table[0][1], sni_table[0][2], sni_table[0][3]
            elif pd_pascal >= sni_table[-1][0]:
                sni_1m, sni_3m, sni_10m = sni_table[-1][1], sni_table[-1][2], sni_table[-1][3]
            else:
                for k in range(len(sni_table) - 1):
                    dp1, s1_1, s1_3, s1_10 = sni_table[k]
                    dp2, s2_1, s2_3, s2_10 = sni_table[k + 1]
                    if dp1 <= pd_pascal <= dp2:
                        frac = (pd_pascal - dp1) / (dp2 - dp1)
                        sni_1m = s1_1 + frac * (s2_1 - s1_1)
                        sni_3m = s1_3 + frac * (s2_3 - s1_3)
                        sni_10m = s1_10 + frac * (s2_10 - s1_10)
                        break

        return {
            "cfm": cfm, "w_inch": w_inch, "h_inch": h_inch,
            "face_area_ft2": face_area_ft2, "face_area_m2": face_area_m2,
            "free_area_ft2": 0, "free_area_m2": 0, "fa_source": "N/A",
            "face_vel_fpm": face_vel_fpm, "face_vel_ms": face_vel_ms,
            "fa_vel_fpm": 0, "fa_vel_ms": 0,
            "pd_inwg": pd_inwg, "pd_pascal": pd_pascal,
            "pd_bs": 0, "pct_free": 0,
            "total_resistance": pd_pascal,
            "m3s": m3s, "neck_vel": 0, "filter_pd": 0,
            "is_acoustic": True, "is_damper": False, "is_diffuser": False,
            "sri": CONFIG["sri"].get(louver_type, CONFIG["sri"]["SALS"]),
            "sni_1m": sni_1m, "sni_3m": sni_3m, "sni_10m": sni_10m,
            "c_val": c_val,
        }

    # ── Standard louvers (STL / SSL) ──
    w_label = width_mm / 25.0 + 4.0
    h_label = height_mm / 25.0 + 4.0
    face_area_ft2 = (((width_mm + 100) * (height_mm + 100)) / 1_000_000) * 10.76
    face_area_m2 = face_area_ft2 / 10.76

    if free_area_override and free_area_override > 0:
        free_area_ft2 = free_area_override
        fa_source = "Manual"
    else:
        chart = CONFIG["stl_chart"] if louver_type == "STL" else CONFIG["ssl_chart"]
        free_area_ft2 = lookup_free_area(chart, w_label, h_label)
        fa_source = "Chart"
    free_area_m2 = free_area_ft2 / 10.76

    face_vel_fpm = cfm / face_area_ft2 if face_area_ft2 > 0 else 0
    face_vel_ms = face_vel_fpm / 197
    fa_vel_fpm = cfm / free_area_ft2 if free_area_ft2 > 0 else 0
    fa_vel_ms = fa_vel_fpm / 197

    if louver_type == "STL":
        pd_table = CONFIG["pd_tables"]["stl"]
    else:
        pd_table = CONFIG["pd_tables"]["ssl_ea"] if sub_type == "EA" else CONFIG["pd_tables"]["ssl_fa"]

    pd_inwg = interp_pd(fa_vel_fpm, pd_table)
    pd_pascal = pd_inwg * 250
    pd_bs = fa_vel_ms * fa_vel_ms * 0.602 * 0.32
    pct_free = (free_area_ft2 / face_area_ft2 * 100) if face_area_ft2 > 0 else 0
    total_resistance = pd_pascal + pd_bs

    neck_vel = (m3s / ((width_mm * height_mm) / 1e6)) * 197 if (width_mm * height_mm) > 0 else 0
    filter_pd = interp_pd(neck_vel, CONFIG["pd_tables"]["filter"]) * 250

    return {
        "cfm": cfm, "w_inch": w_inch, "h_inch": h_inch,
        "face_area_ft2": face_area_ft2, "face_area_m2": face_area_m2,
        "free_area_ft2": free_area_ft2, "free_area_m2": free_area_m2,
        "fa_source": fa_source,
        "face_vel_fpm": face_vel_fpm, "face_vel_ms": face_vel_ms,
        "fa_vel_fpm": fa_vel_fpm, "fa_vel_ms": fa_vel_ms,
        "pd_inwg": pd_inwg, "pd_pascal": pd_pascal,
        "pd_bs": pd_bs, "pct_free": pct_free,
        "total_resistance": total_resistance,
        "m3s": m3s, "neck_vel": neck_vel, "filter_pd": filter_pd,
        "is_acoustic": False, "is_damper": False, "is_diffuser": False,
    }


# ═══════════════════════════════════════════════════════════════════
# EXCEL EXPORT — Matches "CALCULATIONS" sheet layout from SAFID files
# ═══════════════════════════════════════════════════════════════════

def export_excel_calculations(path, project_info, items):
    """Generate an Excel file matching the CALCULATIONS sheet layout
    from the source SAFID Free Area workbooks (SSL, STL & SALS)."""
    if not HAS_XLSX:
        raise RuntimeError("openpyxl is not installed. Run: pip install openpyxl")

    wb = Workbook()
    ws = wb.active
    ws.title = "CALCULATIONS"

    arial_bold = XLFont(name="Arial", size=10, bold=True)
    arial_small = XLFont(name="Arial", size=9)
    arial_amca = XLFont(name="Arial", size=11, bold=True)

    thin = Side(border_style="thin", color="000000")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    center_wrap = Alignment(horizontal="center", vertical="center", wrap_text=True)
    center = Alignment(horizontal="center", vertical="center")
    right = Alignment(horizontal="right", vertical="center")
    left = Alignment(horizontal="left", vertical="center")
    section_fill = PatternFill("solid", fgColor="DCE6F1")

    # ── Header rows (B6–B9) ──
    ws["B6"] = f"COMPANY: {project_info.get('company','')}"
    ws["B7"] = f"PROJECT: {project_info.get('project','')}"
    ws["B8"] = f"SUBJECT: {project_info.get('subject','Louvers Schedule')}"
    ws["B9"] = f"{project_info.get('date','')}, REV. {project_info.get('rev','0')}"
    for ref in ["B6", "B7", "B8", "B9"]:
        ws[ref].font = arial_bold
        ws[ref].alignment = left

    ws["Z9"] = "AMCA Rated Performance"
    ws["Z9"].font = arial_amca
    ws["Z9"].alignment = center

    # ── Column headers (row 11) ──
    headers = [
        ("B", "NO."), ("C", "TAG No."), ("D", "Unit Serving"),
        ("E", "Louver Neck / Wall   Opening Size                W X H (mm)"),
        ("G", "Model No."), ("H", "Made"),
        ("I", " Air Flow LPS"), ("J", " Air Flow m3/s"), ("K", "CFM"),
        ("L", 'W"'), ("M", 'H"'),
        ("N", "Face Area ft2"), ("O", "Face Area mt2"),
        ("P", "Face  \nVelocity FPM"), ("Q", "Face  \nVelocity m/s"),
        ("R", "Free Area ft2"), ("S", "Free Area mt2"),
        ("T", "Free Area Velocity FPM"), ("U", "Free Area Velocity m/s"),
        ("V", "P.D. without Bird Screen IN.W.G."),
        ("W", "P.D. without Bird Screen Pascal"),
        ("X", "PD BS"), ("Y", " Louver % Free Area approx."),
        ("Z", "Resistance with Bird Screen Pascal"),
        ("AA", "QTY"), ("AB", "Remarks"),
        ("AD", "STL Neck Velocity FPM"), ("AE", "25 mm FILTER PD"),
    ]
    for col, val in headers:
        c = ws[f"{col}11"]
        c.value = val
        c.font = arial_bold
        c.alignment = center_wrap
        c.border = border
    ws.merge_cells("E11:F11")
    # Add borders to F11 (merged with E11) too
    ws["F11"].border = border
    ws.row_dimensions[11].height = 50

    # ── Section title row (row 13) ──
    ws["B13"] = project_info.get("section", "Sand Trap Louver - Fresh Air Intake System")
    ws["B13"].font = arial_bold
    ws["B13"].fill = section_fill
    ws["B13"].alignment = left
    ws.merge_cells("B13:AB13")

    # ── Data rows starting at row 16 ──
    start_row = 16
    for i, it in enumerate(items):
        r = start_row + i
        res = it["result"]

        # Hardcoded inputs / pre-calculated outputs from app
        ws[f"B{r}"] = i + 1
        ws[f"C{r}"] = it["tag"] or ""
        ws[f"D{r}"] = it["serving"] or ""
        ws[f"E{r}"] = it["width_mm"]
        ws[f"F{r}"] = it["height_mm"]
        ws[f"G{r}"] = it["model_no"]
        ws[f"H{r}"] = "SAFID"
        ws[f"I{r}"] = it["airflow_lps"]

        # Excel formulas matching the source workbook
        ws[f"J{r}"] = f"=I{r}/1000"
        ws[f"K{r}"] = f"=I{r}*2.12"
        ws[f"L{r}"] = f"=E{r}/25.4"
        ws[f"M{r}"] = f"=F{r}/25.4"
        ws[f"N{r}"] = f"=(((E{r}+100)*(F{r}+100))/1000000)*10.76"
        ws[f"O{r}"] = f"=N{r}/10.76"
        ws[f"P{r}"] = f"=K{r}/N{r}"
        ws[f"Q{r}"] = f"=P{r}/197"

        # Free area and PD come from app calculation engine (do not recompute)
        acou = res.get("is_acoustic", False)
        damp = res.get("is_damper", False)
        if acou or damp:
            # Acoustic/Damper: face area = W×H directly, PD from calculation
            ws[f"N{r}"] = f"=((E{r}*F{r})/1000000)*10.76"
            ws[f"O{r}"] = f"=N{r}/10.76"
            ws[f"P{r}"] = f"=K{r}/N{r}"
            ws[f"Q{r}"] = f"=P{r}/197"
            ws[f"R{r}"] = "N/A"
            ws[f"S{r}"] = "N/A"
            ws[f"T{r}"] = "N/A"
            ws[f"U{r}"] = "N/A"
            ws[f"V{r}"] = res["pd_inwg"]
            ws[f"W{r}"] = res["pd_pascal"]
            ws[f"X{r}"] = "N/A"
            ws[f"Y{r}"] = "N/A"
            ws[f"Z{r}"] = res["pd_pascal"]
        else:
            ws[f"R{r}"] = res["free_area_ft2"]
            ws[f"S{r}"] = f"=R{r}/10.76"
            ws[f"T{r}"] = f"=K{r}/R{r}"
            ws[f"U{r}"] = f"=T{r}/197"
            ws[f"V{r}"] = res["pd_inwg"]
            ws[f"W{r}"] = f"=V{r}*250"
            ws[f"X{r}"] = res["pd_bs"]
            ws[f"Y{r}"] = f"=R{r}/N{r}"
            ws[f"Z{r}"] = f"=W{r}+X{r}"
        ws[f"AA{r}"] = it["qty"]
        ws[f"AB{r}"] = "Refer Notes"

        if it["louver_type"] == "STL":
            ws[f"AD{r}"] = res["neck_vel"]
            ws[f"AE{r}"] = res["filter_pd"] / 250  # IN.W.G., matches source

        # Apply borders + font + alignment to all cells in row
        for col in ["B","C","D","E","F","G","H","I","J","K","L","M","N","O",
                    "P","Q","R","S","T","U","V","W","X","Y","Z","AA","AB","AD","AE"]:
            cell = ws[f"{col}{r}"]
            cell.font = arial_small
            cell.border = border
            if col in ("C","D","G","H","AB"):
                cell.alignment = left
            else:
                cell.alignment = right

        # Number formats
        for col in ["I","J","K","L","M","N","O","P","Q","R","S","T","U","X","W","Z","AD"]:
            ws[f"{col}{r}"].number_format = "#,##0.00"
        ws[f"V{r}"].number_format = "0.0000"
        ws[f"AE{r}"].number_format = "0.0000"
        ws[f"Y{r}"].number_format = "0.00%"
        ws[f"B{r}"].number_format = "0"
        ws[f"E{r}"].number_format = "0"
        ws[f"F{r}"].number_format = "0"
        ws[f"AA{r}"].number_format = "0"

    # ── Column widths (matching source) ──
    widths = {
        "A": 2, "B": 7, "C": 18, "D": 13, "E": 10, "F": 10, "G": 14, "H": 11,
        "I": 10, "J": 10, "K": 9, "L": 11, "M": 11, "N": 9, "O": 9,
        "P": 11, "Q": 11, "R": 10, "S": 9, "T": 11, "U": 11,
        "V": 12, "W": 12, "X": 11, "Y": 11, "Z": 11, "AA": 8, "AB": 19,
        "AC": 2, "AD": 10, "AE": 10,
    }
    for col, w in widths.items():
        ws.column_dimensions[col].width = w

    wb.save(path)


# ═══════════════════════════════════════════════════════════════════
# PDF EXPORT — Full report with project info, graphs, item details
# ═══════════════════════════════════════════════════════════════════

_SAFID_LOGO_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "safid_logo.jpg")


def _safid_header_footer(fig, title_text="", page_info=""):
    """Draw SAFID branded header and footer on a PDF page."""
    from PIL import Image as PILImage
    import numpy as np

    # Load and place logo — top left, prominent size
    try:
        logo_img = PILImage.open(_SAFID_LOGO_PATH)
        logo_arr = np.array(logo_img)
        # Logo is ~2.26:1 aspect ratio (1520x672). Place it large in top-left.
        # On 11x8.5 landscape: 20% width ≈ 2.2in, height auto from aspect
        logo_w = 0.20
        logo_h = logo_w * (672 / 1520) * (11 / 8.5)
        logo_ax = fig.add_axes([0.03, 0.97 - logo_h, logo_w, logo_h], zorder=12)
        logo_ax.imshow(logo_arr, aspect='equal')
        logo_ax.axis("off")
        line_y = 0.97 - logo_h - 0.01
    except Exception as e:
        print(f"[SAFID PDF] Logo load error: {e}")
        fig.text(0.04, 0.95, "SAFID", fontsize=20, weight="bold",
                 color="#1a1a1a", zorder=11, family="sans-serif")
        line_y = 0.93

    # Header title (right-aligned, vertically centered with logo)
    if title_text:
        fig.text(0.97, 0.94, title_text, fontsize=9, ha="right",
                 color="#666666", zorder=11, family="sans-serif")

    # Thin line under header
    line = mpatches.FancyBboxPatch((0.03, line_y), 0.94, 0.001,
        boxstyle="square,pad=0", facecolor="#cccccc", edgecolor="none",
        transform=fig.transFigure, zorder=10)
    fig.patches.append(line)

    # Footer line
    footer_line = mpatches.FancyBboxPatch((0.03, 0.042), 0.94, 0.001,
        boxstyle="square,pad=0", facecolor="#cccccc", edgecolor="none",
        transform=fig.transFigure, zorder=10)
    fig.patches.append(footer_line)
    fig.text(0.03, 0.022, "SAFID CO. LTD",
             fontsize=7, color="#999999", zorder=11, family="sans-serif")
    if page_info:
        fig.text(0.97, 0.022, page_info, fontsize=7, color="#999999",
                 ha="right", zorder=11, family="sans-serif")


def export_pdf_report(path, project_info, items):
    """Generate a multi-page PDF report containing project info,
    a comparison bar chart, and a per-item PD curve + details page."""
    if not HAS_MPL:
        raise RuntimeError("matplotlib is not installed. Run: pip install matplotlib")

    with PdfPages(path) as pdf:
        total_pages = 2 + len(items) if items else 1
        # ── Page 1: Cover ──
        fig = Figure(figsize=(11, 8.5))
        _safid_header_footer(fig, "Calculation Report", f"Page 1 of {total_pages}")

        fig.text(0.5, 0.78, "Louver Free Area Calculator",
                 ha="center", fontsize=22, weight="bold", color="#1f4e79")
        fig.text(0.5, 0.73, "Calculation Report", ha="center", fontsize=14, color="#444")
        fig.text(0.5, 0.69, "—" * 40, ha="center", fontsize=10, color="#ccc")

        y = 0.58
        labels = [("Company", "company"), ("Project", "project"),
                  ("Subject", "subject"), ("Date", "date"),
                  ("Revision", "rev"), ("Section", "section")]
        for label, key in labels:
            fig.text(0.18, y, f"{label}:", fontsize=12, weight="bold")
            fig.text(0.36, y, str(project_info.get(key, "—")), fontsize=12)
            y -= 0.05

        # Summary stats
        y -= 0.03
        fig.text(0.18, y, f"Total Items:", fontsize=12, weight="bold")
        fig.text(0.36, y, str(len(items)), fontsize=12)
        pdf.savefig(fig)

        # ── Page 2: Bar comparison (standard louvers only) ──
        std_items = [it for it in items if not it["result"].get("is_acoustic")]
        if std_items:
            fig = Figure(figsize=(11, 8.5))
            _safid_header_footer(fig, "Resistance Comparison", f"Page 2 of {total_pages}")
            ax = fig.add_axes([0.08, 0.1, 0.84, 0.7])
            xlabels = [f"{i+1}. {it['tag'] or '—'}" for i, it in enumerate(std_items)]
            totals = [it["result"]["total_resistance"] for it in std_items]
            colors = ["#1f4e79" for t in totals]
            bars = ax.bar(xlabels, totals, color=colors, edgecolor="#333", linewidth=0.6)
            ax.set_ylabel("Total Resistance (Pa)", fontsize=11)
            ax.set_title("Total Resistance Comparison — Standard Louvers",
                         fontsize=14, weight="bold", pad=15)
            ax.tick_params(axis="x", rotation=45, labelsize=9)
            for bar, val in zip(bars, totals):
                ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height(),
                        f"{val:.1f}", ha="center", va="bottom", fontsize=8)
            ax.legend(loc="upper right")
            ax.grid(True, alpha=0.3, axis="y")
            ax.set_axisbelow(True)
            pdf.savefig(fig)
        elif items:
            # All items are acoustic — blank comparison page
            fig = Figure(figsize=(11, 8.5))
            _safid_header_footer(fig, "Item Summary", f"Page 2 of {total_pages}")
            fig.text(0.5, 0.5, "All items are acoustic louvers — no resistance comparison",
                     ha="center", fontsize=12, color="#888")
            pdf.savefig(fig)

        # ── One page per item: PD curve + detail table (or SRI for acoustic) ──
        for i, it in enumerate(items):
            fig = Figure(figsize=(11, 8.5))
            type_str_hdr = it["louver_type"] + (
                f" {it['sub_type']}" if it["louver_type"] in ("SSL", "SALS", "SALD") else "")
            _safid_header_footer(fig, f"Item {i+1}: {it['tag'] or '—'} ({type_str_hdr})",
                                 f"Page {i+3} of {total_pages}")
            res = it["result"]

            if res.get("is_acoustic"):
                # ── Acoustic item: SRI table + detail table ──
                ax = fig.add_axes([0.08, 0.48, 0.84, 0.33])
                ax.axis("off")
                sri = res.get("sri", {})
                freqs = sri.get("freqs", [])
                vals = sri.get("values", [])
                sri_header = [["Freq (Hz)"] + [str(f) for f in freqs]]
                sri_row = [["SRI (dB)"] + [str(v) for v in vals]]
                sri_data = sri_header + sri_row
                stbl = ax.table(cellText=sri_data, loc="center", cellLoc="center",
                                colWidths=[0.1] + [0.1125] * len(freqs))
                stbl.auto_set_font_size(False)
                stbl.set_fontsize(10)
                stbl.scale(1, 2.0)
                for j in range(len(freqs) + 1):
                    stbl[0, j].set_facecolor("#e8eef5")
                    stbl[0, j].set_text_props(weight="bold")
                type_str = it["louver_type"] + (
                    f" {it['sub_type']}" if it["louver_type"] in ("SSL", "SALS", "SALD") else "")
                ax.set_title(
                    f"Item {i+1}: {it['tag'] or '—'} ({type_str}) — {it['model_no']}  —  Sound Reduction Index",
                    fontsize=13, weight="bold", pad=20)

                # Bottom: details table (acoustic)
                ax2 = fig.add_axes([0.08, 0.07, 0.84, 0.36])
                ax2.axis("off")
                data = [
                    ["Tag", it["tag"] or "—",
                     "W × H", f"{it['width_mm']:.0f} × {it['height_mm']:.0f} mm"],
                    ["Serving", it["serving"] or "—",
                     "Airflow", f"{it['airflow_lps']:,.0f} LPS / {res['cfm']:,.0f} CFM"],
                    ["Model", it["model_no"], "Quantity", str(it["qty"])],
                    ["Face Area", f"{res['face_area_ft2']:.2f} ft²",
                     "Face Area", f"{res['face_area_m2']:.4f} m²"],
                    ["Face Velocity", f"{res['face_vel_fpm']:.1f} FPM",
                     "Face Velocity", f"{res['face_vel_ms']:.3f} m/s"],
                    ["Pressure Loss", f"{res['pd_pascal']:.2f} Pa",
                     "PD Coeff C(H)", f"{res.get('c_val',0):.2f}"],
                    ["SNI @ 1m", f"{res.get('sni_1m',0):.0f} NC",
                     "SNI @ 3m", f"{res.get('sni_3m',0):.0f} NC"],
                ]
                tbl = ax2.table(cellText=data, loc="center", cellLoc="left",
                                colWidths=[0.18, 0.32, 0.18, 0.32])
                tbl.auto_set_font_size(False)
                tbl.set_fontsize(9)
                tbl.scale(1, 1.6)
                for ri in range(len(data)):
                    tbl[ri, 0].set_facecolor("#e8eef5")
                    tbl[ri, 2].set_facecolor("#e8eef5")
                    tbl[ri, 0].set_text_props(weight="bold")
                    tbl[ri, 2].set_text_props(weight="bold")
                pdf.savefig(fig)
            elif res.get("is_damper"):
                # ── Damper item: simple detail table ──
                ax = fig.add_axes([0.08, 0.48, 0.84, 0.33])
                ax.axis("off")
                ax.text(0.5, 0.6, f"Damper: {it['louver_type']}  —  Reference Chart: {res.get('damper_chart','')}",
                        ha="center", fontsize=14, weight="bold", color="#1f4e79")
                ax.text(0.5, 0.4, f"Pressure Drop: {res['pd_pascal']:.2f} Pa  ({res['pd_inwg']:.4f} in.WG)",
                        ha="center", fontsize=12, color="#333")
                ax.text(0.5, 0.25, f"Face Velocity: {res['face_vel_fpm']:.0f} FPM  ({res['face_vel_ms']:.2f} m/s)",
                        ha="center", fontsize=12, color="#1565c0")
                ax.text(0.5, 0.1, "Fully Open Blades  |  Δp = A × FPM²",
                        ha="center", fontsize=10, color="#888")

                ax2 = fig.add_axes([0.08, 0.07, 0.84, 0.36])
                ax2.axis("off")
                data = [
                    ["Tag", it["tag"] or "—",
                     "W × H", f"{it['width_mm']:.0f} × {it['height_mm']:.0f} mm"],
                    ["Serving", it["serving"] or "—",
                     "Airflow", f"{it['airflow_lps']:,.0f} LPS / {res['cfm']:,.0f} CFM"],
                    ["Model", it["model_no"], "Quantity", str(it["qty"])],
                    ["Face Area", f"{res['face_area_ft2']:.2f} ft²",
                     "Face Area", f"{res['face_area_m2']:.4f} m²"],
                    ["Face Velocity", f"{res['face_vel_fpm']:.1f} FPM",
                     "Face Velocity", f"{res['face_vel_ms']:.3f} m/s"],
                    ["Pressure Drop", f"{res['pd_pascal']:.2f} Pa",
                     "Ref Chart", res.get("damper_chart", "")],
                ]
                tbl = ax2.table(cellText=data, loc="center", cellLoc="left",
                                colWidths=[0.18, 0.32, 0.18, 0.32])
                tbl.auto_set_font_size(False)
                tbl.set_fontsize(9)
                tbl.scale(1, 1.6)
                for ri in range(len(data)):
                    tbl[ri, 0].set_facecolor("#e8eef5")
                    tbl[ri, 2].set_facecolor("#e8eef5")
                    tbl[ri, 0].set_text_props(weight="bold")
                    tbl[ri, 2].set_text_props(weight="bold")
                pdf.savefig(fig)
            else:
                if it["louver_type"] == "STL":
                    table = CONFIG["pd_tables"]["stl"]
                else:  # SSL and SALS
                    table = (CONFIG["pd_tables"]["ssl_ea"]
                             if it["sub_type"] == "EA"
                             else CONFIG["pd_tables"]["ssl_fa"])
                max_fpm = max(t[0] for t in table)
                xs = list(range(0, int(max_fpm) + 1, 25))
                ys = [interp_pd(x, table) * 250 for x in xs]
                ax.plot(xs, ys, linewidth=2, color="#1f4e79", label="PD curve")

                op_x = res["fa_vel_fpm"]
                op_y = res["pd_pascal"]
                ax.scatter([op_x], [op_y], color="#c00", s=110, zorder=5,
                           label=f"Operating point ({op_x:.0f} FPM, {op_y:.1f} Pa)")
                ax.axvline(op_x, color="#c00", linestyle=":", alpha=0.5)
                ax.axhline(op_y, color="#c00", linestyle=":", alpha=0.5)
                ax.set_xlabel("FA Velocity (FPM)")
                ax.set_ylabel("Pressure Drop (Pa)")
                type_str = it["louver_type"] + (
                    f" {it['sub_type']}" if it["louver_type"] in ("SSL", "SALS", "SALD") else "")
                ax.set_title(
                    f"Item {i+1}: {it['tag'] or '—'} ({type_str}) — {it['model_no']}",
                    fontsize=13, weight="bold")
                ax.grid(True, alpha=0.3)
                ax.legend(loc="upper left", fontsize=9)
                ax.set_axisbelow(True)

                # Bottom: details table
                ax2 = fig.add_axes([0.08, 0.07, 0.84, 0.36])
                ax2.axis("off")
                data = [
                    ["Tag", it["tag"] or "—",
                     "W × H", f"{it['width_mm']:.0f} × {it['height_mm']:.0f} mm"],
                    ["Serving", it["serving"] or "—",
                     "Airflow", f"{it['airflow_lps']:,.0f} LPS / {res['cfm']:,.0f} CFM"],
                    ["Model", it["model_no"], "Quantity", str(it["qty"])],
                    ["Face Area", f"{res['face_area_ft2']:.2f} ft²",
                     "Free Area", f"{res['free_area_ft2']:.2f} ft² ({res['fa_source']})"],
                    ["Face Vel", f"{res['face_vel_fpm']:.1f} FPM",
                     "FA Vel", f"{res['fa_vel_fpm']:.1f} FPM"],
                    ["PD w/o BS", f"{res['pd_pascal']:.2f} Pa",
                     "PD Bird Screen", f"{res['pd_bs']:.3f} Pa"],
                    ["% Free Area", f"{res['pct_free']:.1f}%",
                     "Total Resistance", f"{res['total_resistance']:.2f} Pa"],
                    ["Neck Velocity", f"{res['neck_vel']:.1f} FPM",
                     "25mm Filter PD", f"{res['filter_pd']:.2f} Pa"],
                ]
                tbl = ax2.table(cellText=data, loc="center", cellLoc="left",
                                colWidths=[0.18, 0.32, 0.18, 0.32])
                tbl.auto_set_font_size(False)
                tbl.set_fontsize(9)
                tbl.scale(1, 1.6)
                for ri in range(len(data)):
                    tbl[ri, 0].set_facecolor("#e8eef5")
                    tbl[ri, 2].set_facecolor("#e8eef5")
                    tbl[ri, 0].set_text_props(weight="bold")
                    tbl[ri, 2].set_text_props(weight="bold")

                pdf.savefig(fig)


# ═══════════════════════════════════════════════════════════════════
# EDIT ITEM DIALOG — Edit any field of an existing item
# ═══════════════════════════════════════════════════════════════════

class EditItemDialog(QDialog):
    def __init__(self, item, parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"Edit Item — {item.get('tag') or 'Untitled'}")
        self.setMinimumWidth(460)
        self.setStyleSheet("""
            QDialog{background:#fff;}
            QLabel{font-size:11px;font-weight:600;color:#333;}
            QLineEdit, QComboBox{padding:6px 8px;border:1px solid #aaa;font-size:11px;background:#fff;}
            QLineEdit:focus, QComboBox:focus{border-color:#1f4e79;}
        """)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 18)
        layout.setSpacing(12)

        title = QLabel("Edit Item")
        title.setStyleSheet("font-size:14px;font-weight:bold;color:#1f4e79;padding-bottom:6px;border-bottom:1px solid #ccc;")
        layout.addWidget(title)

        note = QLabel("Edit any field below and click OK. Calculations will update when you press the Recalculate button in the main window.")
        note.setStyleSheet("font-size:10px;color:#666;font-weight:normal;padding:4px 0;")
        note.setWordWrap(True)
        layout.addWidget(note)

        form = QFormLayout()
        form.setSpacing(10)
        form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)

        self.tag = QLineEdit(item.get("tag", ""))
        self.serving = QLineEdit(item.get("serving", ""))

        self.louver_type = QComboBox()
        self.louver_type.addItems(["STL — Sand Trap Louver", "SSL — Stationary Louver", "SALS — Acoustic Louver (Standard)", "SALD — Acoustic Louver (High Perf)", "VCD100 — Volume Control Damper", "SPK30-300 — Spoke Damper 300", "SPK30-400 — Spoke Damper 400", "CFSD-80 — Fire Smoke Damper", "MFD-80 — Motorized Fire Damper", "SD-80 — Smoke Damper", "SCD-1 — Ceiling Diffuser (1-Way)", "SCD-2 — Ceiling Diffuser (2-Way)", "SCD-3 — Ceiling Diffuser (3-Way)", "SCD-4 — Ceiling Diffuser (4-Way)"])
        self.louver_type.setCurrentIndex({"STL": 0, "SSL": 1, "SALS": 2, "SALD": 3, "VCD": 4, "SPK30-300": 5, "SPK30-400": 6, "CFSD-80": 7, "MFD-80": 8, "SD-80": 9, "SCD-1": 10, "SCD-2": 11, "SCD-3": 12, "SCD-4": 13}.get(item.get("louver_type"), 0))

        self.sub_type = QComboBox()
        self.sub_type.addItems(["Fresh Air (FA)", "Exhaust Air (EA)"])
        self.sub_type.setCurrentIndex(0 if item.get("sub_type") == "FA" else 1)

        self.model_no = QLineEdit(item.get("model_no", ""))
        self.width_mm = QLineEdit(str(item.get("width_mm", "")))
        self.height_mm = QLineEdit(str(item.get("height_mm", "")))
        self.airflow_lps = QLineEdit(str(item.get("airflow_lps", "")))
        self.free_area = QLineEdit("")
        self.free_area.setPlaceholderText("Auto from chart (leave blank)")
        self.qty = QLineEdit(str(item.get("qty", 1)))

        for w in (self.tag, self.serving, self.model_no, self.width_mm,
                  self.height_mm, self.airflow_lps, self.free_area, self.qty):
            w.setMinimumWidth(260)

        form.addRow("Tag No.:", self.tag)
        form.addRow("Unit Serving:", self.serving)
        form.addRow("Louver Type:", self.louver_type)
        form.addRow("Application:", self.sub_type)
        form.addRow("Model Number:", self.model_no)
        form.addRow("Width (mm):", self.width_mm)
        form.addRow("Height (mm):", self.height_mm)
        form.addRow("Airflow (LPS):", self.airflow_lps)
        form.addRow("Free Area ft² (override):", self.free_area)
        form.addRow("Quantity:", self.qty)
        layout.addLayout(form)

        bb = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        layout.addWidget(bb)

    def get_values(self):
        try:
            w = float(self.width_mm.text())
            h = float(self.height_mm.text())
            lps = float(self.airflow_lps.text())
        except (ValueError, TypeError):
            return None
        try:
            fa = float(self.free_area.text()) if self.free_area.text().strip() else 0
        except ValueError:
            fa = 0
        try:
            qty = int(self.qty.text()) if self.qty.text().strip() else 1
        except ValueError:
            qty = 1
        return {
            "tag": self.tag.text().strip(),
            "serving": self.serving.text().strip(),
            "louver_type": ["STL", "SSL", "SALS", "SALD", "VCD", "SPK30-300", "SPK30-400", "CFSD-80", "MFD-80", "SD-80", "SCD-1", "SCD-2", "SCD-3", "SCD-4"][self.louver_type.currentIndex()],
            "sub_type": "FA" if self.sub_type.currentIndex() == 0 else "EA",
            "model_no": self.model_no.text().strip(),
            "width_mm": w, "height_mm": h, "airflow_lps": lps,
            "free_area_override": fa, "qty": qty,
        }


# ═══════════════════════════════════════════════════════════════════
# PROJECT INFO DIALOG
# ═══════════════════════════════════════════════════════════════════

class ProjectInfoDialog(QDialog):
    def __init__(self, info, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Project Information")
        self.setMinimumWidth(480)
        self.setStyleSheet("QDialog{background:#fff;} QLabel{font-size:11px;font-weight:600;color:#333;} QLineEdit{padding:5px 6px;border:1px solid #aaa;font-size:11px;}")

        layout = QVBoxLayout(self)
        layout.setContentsMargins(20, 18, 20, 18)
        layout.setSpacing(12)

        title = QLabel("Project Information")
        title.setStyleSheet("font-size:14px;font-weight:bold;color:#1f4e79;padding-bottom:6px;border-bottom:1px solid #ccc;")
        layout.addWidget(title)

        form = QFormLayout()
        form.setSpacing(10)
        form.setLabelAlignment(Qt.AlignmentFlag.AlignRight)

        self.company = QLineEdit(info.get("company", ""))
        self.project = QLineEdit(info.get("project", ""))
        self.subject = QLineEdit(info.get("subject", "Louvers Schedule"))
        self.date = QLineEdit(info.get("date", datetime.now().strftime("%d-%b-%Y").upper()))
        self.rev = QLineEdit(info.get("rev", "0"))
        self.section = QLineEdit(info.get("section", "Sand Trap Louver - Fresh Air Intake System"))

        for w in (self.company, self.project, self.subject, self.date, self.rev, self.section):
            w.setMinimumWidth(280)

        form.addRow("Company:", self.company)
        form.addRow("Project:", self.project)
        form.addRow("Subject:", self.subject)
        form.addRow("Date:", self.date)
        form.addRow("Revision:", self.rev)
        form.addRow("Section Title:", self.section)
        layout.addLayout(form)

        bb = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Ok | QDialogButtonBox.StandardButton.Cancel)
        bb.accepted.connect(self.accept)
        bb.rejected.connect(self.reject)
        layout.addWidget(bb)

    def get_info(self):
        return {
            "company": self.company.text().strip(),
            "project": self.project.text().strip(),
            "subject": self.subject.text().strip(),
            "date": self.date.text().strip(),
            "rev": self.rev.text().strip(),
            "section": self.section.text().strip(),
        }


# ═══════════════════════════════════════════════════════════════════
# GRAPHS DIALOG — In-app interactive graphs
# ═══════════════════════════════════════════════════════════════════

class GraphsDialog(QDialog):
    def __init__(self, items, project_info, parent=None):
        super().__init__(parent)
        self.setWindowTitle("Calculation Graphs")
        self.setMinimumSize(950, 680)
        self.items = items
        self.project_info = project_info
        self.mode = "curve"
        self.safid_scope = "all"

        self.setStyleSheet("""
            QDialog{background:#f4f4f4;}
            QPushButton{background:#fff;border:1px solid #aaa;padding:6px 14px;font-size:11px;font-weight:600;}
            QPushButton:hover{background:#e8eef5;}
            QPushButton:checked{background:#1f4e79;color:#fff;border-color:#1f4e79;}
            QLabel{font-size:11px;color:#333;}
            QComboBox{padding:5px 8px;border:1px solid #aaa;background:#fff;font-size:11px;min-width:200px;}
        """)

        layout = QVBoxLayout(self)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(8)

        # ── Toolbar ──
        toolbar = QHBoxLayout()
        toolbar.setSpacing(8)

        self.btn_curve = QPushButton("📈  PD vs FA Velocity Curve")
        self.btn_curve.setCheckable(True)
        self.btn_curve.setChecked(True)
        self.btn_curve.clicked.connect(lambda: self._set_mode("curve"))
        toolbar.addWidget(self.btn_curve)

        self.btn_bars = QPushButton("📊  Compare All Items (Bars)")
        self.btn_bars.setCheckable(True)
        self.btn_bars.clicked.connect(lambda: self._set_mode("bars"))
        toolbar.addWidget(self.btn_bars)

        self.btn_safid = QPushButton("📐  SAFID PD Chart")
        self.btn_safid.setCheckable(True)
        self.btn_safid.clicked.connect(lambda: self._set_mode("safid"))
        toolbar.addWidget(self.btn_safid)

        toolbar.addSpacing(20)

        self.item_label = QLabel("Item:")
        toolbar.addWidget(self.item_label)
        self.item_combo = QComboBox()
        for i, it in enumerate(items):
            type_str = it["louver_type"] + (
                f" {it['sub_type']}" if it["louver_type"] in ("SSL", "SALS", "SALD") else "")
            self.item_combo.addItem(f"{i+1}. {it['tag'] or 'Item'}  ({type_str})")
        self.item_combo.currentIndexChanged.connect(self._redraw)
        toolbar.addWidget(self.item_combo)

        self.btn_safid_all = QPushButton("All Items")
        self.btn_safid_all.setCheckable(True)
        self.btn_safid_all.setChecked(True)
        self.btn_safid_all.setVisible(False)
        self.btn_safid_all.clicked.connect(lambda: self._set_safid_scope("all"))
        toolbar.addWidget(self.btn_safid_all)

        self.btn_safid_per = QPushButton("Per Item")
        self.btn_safid_per.setCheckable(True)
        self.btn_safid_per.setVisible(False)
        self.btn_safid_per.clicked.connect(lambda: self._set_safid_scope("per"))
        toolbar.addWidget(self.btn_safid_per)

        toolbar.addStretch()

        self.btn_pdf = QPushButton("💾  Export Full Report PDF")
        self.btn_pdf.setStyleSheet("background:#1f4e79;color:#fff;border-color:#1f4e79;")
        self.btn_pdf.clicked.connect(self._save_pdf)
        toolbar.addWidget(self.btn_pdf)

        layout.addLayout(toolbar)

        # ── Canvas ──
        if HAS_MPL:
            self.figure = Figure(figsize=(9, 6), tight_layout=True, facecolor="#fff")
            self.canvas = FigureCanvas(self.figure)
            self.canvas.setStyleSheet("background:#fff;border:1px solid #ccc;")
            layout.addWidget(self.canvas, 1)
            self._redraw()
        else:
            warn = QLabel("⚠ matplotlib not installed. Run: pip install matplotlib")
            warn.setStyleSheet("color:#c00;font-size:13px;padding:40px;")
            warn.setAlignment(Qt.AlignmentFlag.AlignCenter)
            layout.addWidget(warn, 1)

    def focus_item(self, idx):
        """Open in per-item curve mode focused on the given item."""
        if 0 <= idx < self.item_combo.count():
            self.item_combo.setCurrentIndex(idx)
        self._set_mode("curve")

    def _set_mode(self, mode):
        self.mode = mode
        self.btn_curve.setChecked(mode == "curve")
        self.btn_bars.setChecked(mode == "bars")
        self.btn_safid.setChecked(mode == "safid")
        # Item picker visible for curve mode and safid per-item mode
        show_picker = (mode == "curve") or (mode == "safid" and self.safid_scope == "per")
        self.item_label.setVisible(show_picker)
        self.item_combo.setVisible(show_picker)
        # SAFID scope buttons only visible in safid mode
        self.btn_safid_all.setVisible(mode == "safid")
        self.btn_safid_per.setVisible(mode == "safid")
        self._redraw()

    def _set_safid_scope(self, scope):
        self.safid_scope = scope
        self.btn_safid_all.setChecked(scope == "all")
        self.btn_safid_per.setChecked(scope == "per")
        show_picker = self.mode == "safid" and scope == "per"
        self.item_label.setVisible(show_picker)
        self.item_combo.setVisible(show_picker)
        self._redraw()

    def _redraw(self):
        if not HAS_MPL or not self.items:
            return
        self.figure.clear()
        ax = self.figure.add_subplot(111)
        if self.mode == "curve":
            self._plot_curve(ax)
        elif self.mode == "bars":
            self._plot_bars(ax)
        else:
            self._plot_safid(ax)
        self.canvas.draw()

    def _plot_safid(self, ax):
        """SAFID-style log-log Pressure Drop chart with red operating point lines."""
        # Use the first item's louver type to pick the correct PD curve.
        # If "per item" mode, use selected item.
        if self.safid_scope == "per":
            idx = self.item_combo.currentIndex()
            if idx < 0 or idx >= len(self.items):
                return
            items_to_plot = [self.items[idx]]
            ref_item = self.items[idx]
        else:
            items_to_plot = [it for it in self.items if not it["result"].get("is_acoustic") and not it["result"].get("is_damper") and not it["result"].get("is_diffuser")]
            if not items_to_plot:
                ax.text(0.5, 0.5, "No standard louver items to chart\n(Acoustic louvers have no PD curve)",
                        ha="center", va="center", fontsize=12, color="#888",
                        transform=ax.transAxes)
                ax.set_xticks([]); ax.set_yticks([])
                return
            ref_item = items_to_plot[0]

        # Skip chart for acoustic items
        if ref_item["result"].get("is_acoustic"):
            sri = ref_item["result"].get("sri", {})
            freqs = sri.get("freqs", [])
            vals = sri.get("values", [])
            ax.text(0.5, 0.7, f"Acoustic Louver — {ref_item['louver_type']}",
                    ha="center", fontsize=14, weight="bold", color="#1f4e79",
                    transform=ax.transAxes)
            ax.text(0.5, 0.55, "Sound Reduction Index (SRI in dB)",
                    ha="center", fontsize=11, color="#444", transform=ax.transAxes)
            sri_text = "  |  ".join(f"{freqs[i]} Hz: {vals[i]} dB" for i in range(len(freqs)))
            ax.text(0.5, 0.4, sri_text, ha="center", fontsize=10, color="#333",
                    transform=ax.transAxes)
            ax.text(0.5, 0.25, f"Face Velocity: {ref_item['result']['face_vel_ms']:.2f} m/s  ({ref_item['result']['face_vel_fpm']:.0f} FPM)",
                    ha="center", fontsize=11, color="#1565c0", transform=ax.transAxes)
            ax.set_xticks([]); ax.set_yticks([])
            return

        # Skip chart for damper items — show text summary instead
        if ref_item["result"].get("is_damper"):
            r = ref_item["result"]
            ax.text(0.5, 0.7, f"Damper — {ref_item['louver_type']}",
                    ha="center", fontsize=14, weight="bold", color="#1f4e79",
                    transform=ax.transAxes)
            ax.text(0.5, 0.55, f"Reference Chart: {r.get('damper_chart','')}",
                    ha="center", fontsize=11, color="#444", transform=ax.transAxes)
            ax.text(0.5, 0.4, f"Δp = A × FPM²  (Fully Open Blades)",
                    ha="center", fontsize=10, color="#333", transform=ax.transAxes)
            ax.text(0.5, 0.25, f"Face Velocity: {r['face_vel_fpm']:.0f} FPM  |  PD: {r['pd_pascal']:.1f} Pa ({r['pd_inwg']:.4f} in.WG)",
                    ha="center", fontsize=11, color="#1565c0", transform=ax.transAxes)
            ax.set_xticks([]); ax.set_yticks([])
            return

        # Show diffuser summary
        if ref_item["result"].get("is_diffuser"):
            r = ref_item["result"]
            ax.text(0.5, 0.7, f"Ceiling Diffuser — {ref_item['louver_type']}",
                    ha="center", fontsize=14, weight="bold", color="#1f4e79",
                    transform=ax.transAxes)
            ax.text(0.5, 0.55, f"Ak: {r.get('ak',0):.3f} ft²  |  Neck Velocity: {r['neck_vel']:.0f} FPM",
                    ha="center", fontsize=11, color="#444", transform=ax.transAxes)
            ax.text(0.5, 0.4, f"PD: {r['pd_pascal']:.1f} Pa  ({r['pd_inwg']:.4f} in.WG)",
                    ha="center", fontsize=12, weight="bold", color="#333", transform=ax.transAxes)
            ax.set_xticks([]); ax.set_yticks([])
            return

        if ref_item["louver_type"] == "STL":
            table = CONFIG["pd_tables"]["stl"]
            type_label = "STL Series [STL-100, STL-110, STL-120, STL-130]"
        elif ref_item["louver_type"] == "SALS":
            table = (CONFIG["pd_tables"]["ssl_ea"]
                     if ref_item["sub_type"] == "EA"
                     else CONFIG["pd_tables"]["ssl_fa"])
            type_label = f"SALS Acoustic Series — {'Exhaust' if ref_item['sub_type']=='EA' else 'Intake'} Air"
        else:
            table = (CONFIG["pd_tables"]["ssl_ea"]
                     if ref_item["sub_type"] == "EA"
                     else CONFIG["pd_tables"]["ssl_fa"])
            type_label = f"SSL Series — {'Exhaust' if ref_item['sub_type']=='EA' else 'Intake'} Air"

        max_fpm = max(t[0] for t in table)
        # Plot bracket data points directly — produces a smooth SAFID-style
        # curve instead of the stepped output from dense interp_pd sampling
        curve_pts = [(t[0], t[1]) for t in table if t[0] > 0 and t[1] > 0]
        curve_pts.sort()
        xs_chart = [fpm / 100.0 for fpm, _ in curve_pts]
        ys = [pd for _, pd in curve_pts]

        ax.plot(xs_chart, ys, color="#000", linewidth=1.6, label="PD curve", zorder=3)

        # Plot operating points + red guide lines, track extremes for axis limits
        op_xs, op_ys = [], []
        for i, it in enumerate(items_to_plot):
            res = it["result"]
            op_x = res["fa_vel_fpm"] / 100.0
            op_y = res["pd_inwg"]
            if op_x <= 0 or op_y <= 0:
                continue
            op_xs.append(op_x)
            op_ys.append(op_y)
            ax.axhline(op_y, color="#c00", linewidth=1.0, alpha=0.85, zorder=2)
            ax.axvline(op_x, color="#c00", linewidth=1.0, alpha=0.85, zorder=2)
            ax.scatter([op_x], [op_y], color="#c00", s=70,
                       edgecolor="white", linewidth=1.2, zorder=5)
            tag = it.get("tag") or f"Item {i+1}"
            ax.annotate(f"{tag}\n({res['fa_vel_fpm']:.0f} FPM, {op_y:.3f} in.W.G)",
                        xy=(op_x, op_y), xytext=(8, 8),
                        textcoords="offset points",
                        fontsize=7, color="#c00",
                        bbox=dict(boxstyle="round,pad=0.25",
                                  facecolor="#fff", edgecolor="#c00",
                                  linewidth=0.8, alpha=0.9))

        ax.set_xscale("log")
        ax.set_yscale("log")
        ax.set_xlabel("Free Area Velocity (FPM x 100)", fontsize=11, weight="bold")
        ax.set_ylabel("Pressure Drop (in. W.G)", fontsize=11, weight="bold")
        ax.set_title(f"SAND TRAP LOUVER — Pressure Drop\n{type_label}\nIntake Air Performance",
                     fontsize=12, weight="bold", pad=12)
        ax.grid(True, which="major", linestyle="-", linewidth=0.6, color="#333", alpha=0.7)
        ax.grid(True, which="minor", linestyle="-", linewidth=0.3, color="#888", alpha=0.5)
        ax.set_axisbelow(True)
        # Axis limits — include both curve range and operating points
        all_x = xs_chart + op_xs
        all_y = ys + op_ys
        x_lo = max(0.05, min(all_x) * 0.7)
        x_hi = max(all_x) * 1.3
        y_lo = max(0.001, min(all_y) * 0.5)
        y_hi = max(all_y) * 2.0
        ax.set_xlim(x_lo, x_hi)
        ax.set_ylim(y_lo, y_hi)

    def _plot_curve(self, ax):
        idx = self.item_combo.currentIndex()
        if idx < 0 or idx >= len(self.items):
            return
        it = self.items[idx]
        res = it["result"]
        if it["louver_type"] == "STL":
            table = CONFIG["pd_tables"]["stl"]
        else:  # SSL and SALS
            table = (CONFIG["pd_tables"]["ssl_ea"]
                     if it["sub_type"] == "EA"
                     else CONFIG["pd_tables"]["ssl_fa"])
        max_fpm = max(t[0] for t in table)
        xs = list(range(0, int(max_fpm) + 1, 25))
        ys = [interp_pd(x, table) * 250 for x in xs]
        ax.plot(xs, ys, linewidth=2.2, color="#1f4e79", label="PD curve")

        op_x = res["fa_vel_fpm"]
        op_y = res["pd_pascal"]
        ax.scatter([op_x], [op_y], color="#c00", s=130, zorder=5,
                   label=f"Operating point ({op_x:.0f} FPM, {op_y:.1f} Pa)",
                   edgecolor="white", linewidth=1.5)
        ax.axvline(op_x, color="#c00", linestyle=":", alpha=0.5)
        ax.axhline(op_y, color="#c00", linestyle=":", alpha=0.5)

        ax.set_xlabel("Free Area Velocity (FPM)", fontsize=11)
        ax.set_ylabel("Pressure Drop (Pa)", fontsize=11)
        type_str = it["louver_type"] + (
            f" {it['sub_type']}" if it["louver_type"] in ("SSL", "SALS", "SALD") else "")
        ax.set_title(
            f"PD vs FA Velocity — {it['tag'] or 'Item'}  ({type_str}, {it['model_no']})",
            fontsize=13, weight="bold", pad=12)
        ax.grid(True, alpha=0.3)
        ax.legend(loc="upper left", fontsize=9, framealpha=0.95)
        ax.set_axisbelow(True)

    def _plot_bars(self, ax):
        std_items = [(i, it) for i, it in enumerate(self.items) if not it["result"].get("is_acoustic")]
        if not std_items:
            ax.text(0.5, 0.5, "No standard louver items to chart",
                    ha="center", va="center", fontsize=12, color="#888",
                    transform=ax.transAxes)
            ax.set_xticks([]); ax.set_yticks([])
            return
        labels = [f"{i+1}. {it['tag'] or '—'}" for i, it in std_items]
        totals = [it["result"]["total_resistance"] for _, it in std_items]
        colors = ["#1f4e79" for t in totals]
        bars = ax.bar(labels, totals, color=colors, edgecolor="#333", linewidth=0.6)
        ax.set_ylabel("Total Resistance (Pa)", fontsize=11)
        ax.set_title("Total Resistance Comparison — All Items",
                     fontsize=13, weight="bold", pad=12)
        ax.tick_params(axis="x", rotation=45, labelsize=9)
        for bar, val in zip(bars, totals):
            ax.text(bar.get_x() + bar.get_width() / 2, bar.get_height(),
                    f"{val:.1f}", ha="center", va="bottom", fontsize=8)
        ax.legend(loc="upper right")
        ax.grid(True, alpha=0.3, axis="y")
        ax.set_axisbelow(True)

    def _save_pdf(self):
        if not self.items:
            QMessageBox.warning(self, "No Items", "Add at least one item before exporting.")
            return
        default_name = "louver_calculation_report.pdf"
        path, _ = QFileDialog.getSaveFileName(
            self, "Export Full Report PDF", default_name, "PDF (*.pdf)")
        if not path:
            return
        try:
            export_pdf_report(path, self.project_info, self.items)
            QMessageBox.information(self, "Export Complete",
                                    f"PDF report saved:\n{path}")
        except Exception as e:
            QMessageBox.critical(self, "Export Error", str(e))


# ═══════════════════════════════════════════════════════════════════
# STYLESHEET — Matching cost estimator exactly
# ═══════════════════════════════════════════════════════════════════

STYLESHEET = """
QMainWindow { background: #f4f4f4; }

/* Header */
#headerTitle { font-size: 15px; font-weight: bold; color: #111; }
#headerSub   { font-size: 11px; color: #888; }

/* GroupBox */
QGroupBox {
    background: #fff;
    border: 1px solid #ccc;
    margin-top: 8px;
    padding: 14px 14px 10px 14px;
    font-size: 12px;
    font-weight: bold;
    color: #333;
}
QGroupBox::title {
    subcontrol-origin: margin;
    subcontrol-position: top left;
    padding: 2px 10px;
    font-size: 11px;
    font-weight: bold;
    color: #333;
    text-transform: uppercase;
    letter-spacing: 0.4px;
    background: #fff;
    border: 1px solid #ccc;
    border-bottom: none;
}

/* Hint banner */
#hintBanner {
    background: #f9f9f0;
    border: 1px solid #ddd;
    padding: 6px 12px;
    font-size: 11px;
    color: #666;
}

/* Inputs */
QLineEdit, QComboBox, QSpinBox, QDoubleSpinBox {
    padding: 4px 8px;
    border: 1px solid #bbb;
    background: #fff;
    font-size: 12px;
    color: #222;
    min-height: 22px;
}
QLineEdit:focus, QComboBox:focus { border-color: #666; }
QComboBox::drop-down { border: none; width: 20px; }
QComboBox::down-arrow {
    image: none;
    border-left: 4px solid transparent;
    border-right: 4px solid transparent;
    border-top: 5px solid #666;
    margin-right: 6px;
}

/* Labels */
QLabel { font-size: 12px; }
.fieldLabel {
    font-size: 10px; color: #666;
    text-transform: uppercase;
    letter-spacing: 0.3px;
    font-weight: bold;
}

/* Buttons */
QPushButton {
    padding: 6px 14px;
    border: 1px solid #888;
    background: #fff;
    color: #333;
    font-size: 12px;
    font-weight: 600;
    min-height: 24px;
}
QPushButton:hover { background: #f0f0f0; }
QPushButton:pressed { background: #e0e0e0; }
QPushButton:disabled { color: #aaa; background: #f0f0f0; }

/* Tables */
QTableWidget {
    background: #fff;
    border: 1px solid #ccc;
    gridline-color: #ddd;
    font-size: 12px;
    selection-background-color: #e0eaf5;
    selection-color: #222;
}
QTableWidget::item { padding: 3px 5px; }
QHeaderView::section {
    background: #555;
    color: #fff;
    padding: 6px 4px;
    font-size: 10px;
    font-weight: 600;
    text-transform: uppercase;
    letter-spacing: 0.3px;
    border: 1px solid #444;
}
QHeaderView::section:horizontal { border-bottom: 2px solid #333; }

/* Tabs */
QTabWidget::pane { border: 1px solid #ccc; background: #fff; top: -1px; }
QTabBar::tab {
    background: #eee; border: 1px solid #ccc;
    padding: 6px 16px; font-size: 11px;
    font-weight: 600; color: #555; margin-right: 2px;
}
QTabBar::tab:selected { background: #fff; border-bottom: 1px solid #fff; color: #222; }
QTabBar::tab:hover { background: #f5f5f5; }

/* Summary */
#summaryBar { background: #f0f0f0; border: 1px solid #ddd; padding: 8px 12px; }
#summaryTotal { color: #006400; font-size: 14px; font-weight: bold; }

/* Detail panels */
#detailPanel { background: #f8fbff; border: 1px solid #bcd; padding: 10px; }
#detailTitle {
    font-size: 11px; font-weight: bold; color: #444;
    text-transform: uppercase; letter-spacing: 0.3px;
    padding-bottom: 4px; border-bottom: 1px solid #ddd;
}

/* Messages */
#msgSuccess { background: #f5fff5; border: 1px solid #bdb; color: #060; padding: 6px 12px; font-size: 12px; }
#msgError   { background: #fff5f5; border: 1px solid #dbb; color: #800; padding: 6px 12px; font-size: 12px; }

/* Status bar */
QStatusBar { background: #fff; border-top: 1px solid #ddd; color: #aaa; font-size: 11px; padding: 4px; }

/* Scroll area */
QScrollArea { border: none; background: #f4f4f4; }
"""


# ═══════════════════════════════════════════════════════════════════
# DETAIL DIALOG
# ═══════════════════════════════════════════════════════════════════

class DetailDialog(QDialog):
    def __init__(self, item, result, parent=None):
        super().__init__(parent)
        self.setWindowTitle(f"Detail — {item.get('tag', '')} ({item['louver_type']})")
        self.setMinimumSize(680, 480)
        self.setStyleSheet(STYLESHEET)
        r = result
        layout = QVBoxLayout(self)
        layout.setSpacing(10)

        # Header
        hdr = QLabel(
            f"{item.get('tag','')}  —  {item['louver_type']}"
            f"{(' ' + item['sub_type']) if item['louver_type'] in ('SSL','SALS','SALD') else ''}  "
            f"({item['model_no']})  —  {item['width_mm']}×{item['height_mm']}mm  —  Qty: {item['qty']}"
        )
        hdr.setStyleSheet("font-size:13px; font-weight:bold; color:#222; padding:4px;")
        layout.addWidget(hdr)

        tabs = QTabWidget()
        layout.addWidget(tabs)

        # Tab 1: Areas & Velocities
        t1 = QWidget()
        t1l = QVBoxLayout(t1)
        rows1 = [
            ["Width", f"{item['width_mm']} mm", f'{r["w_inch"]:.2f}"'],
            ["Height", f"{item['height_mm']} mm", f'{r["h_inch"]:.2f}"'],
            ["Airflow", f'{item["airflow_lps"]:,.0f} LPS', f'{r["m3s"]:.3f} m³/s'],
            ["CFM", f'{r["cfm"]:,.0f}', ""],
            ["Face Area", f'{r["face_area_ft2"]:.2f} ft²', f'{r["face_area_m2"]:.4f} m²'],
        ]
        if not r.get("is_acoustic"):
            rows1 += [
                ["Free Area", f'{r["free_area_ft2"]:.2f} ft²  ({r["fa_source"]})', f'{r["free_area_m2"]:.4f} m²'],
                ["Face Velocity", f'{r["face_vel_fpm"]:.1f} FPM', f'{r["face_vel_ms"]:.3f} m/s'],
                ["FA Velocity", f'{r["fa_vel_fpm"]:.1f} FPM', f'{r["fa_vel_ms"]:.3f} m/s'],
                ["% Free Area", f'{r["pct_free"]:.1f}%', ""],
            ]
        else:
            rows1 += [
                ["Face Velocity", f'{r["face_vel_fpm"]:.1f} FPM', f'{r["face_vel_ms"]:.3f} m/s'],
            ]
        tbl1 = self._make_table(["Parameter", "Value", "Alt Unit"], rows1)
        t1l.addWidget(tbl1)
        tabs.addTab(t1, "Areas & Velocities")

        if r.get("is_acoustic"):
            # Tab 2: Pressure Loss + SNI for acoustic louvers
            t2 = QWidget()
            t2l = QVBoxLayout(t2)
            rows2 = [
                ["Pressure Loss", f'{r["pd_pascal"]:.2f} Pa', f'{r["pd_inwg"]:.4f} IN.WG'],
                ["PD Coefficient C(H)", f'{r.get("c_val",0):.2f}', "Δp = C × vt²"],
                ["SNI at 1 metre", f'{r.get("sni_1m",0):.0f} NC', ""],
                ["SNI at 3 metres", f'{r.get("sni_3m",0):.0f} NC', ""],
                ["SNI at 10 metres", f'{r.get("sni_10m",0):.0f} NC', ""],
            ]
            tbl2 = self._make_table(["Parameter", "Value", "Alt"], rows2)
            t2l.addWidget(tbl2)
            tabs.addTab(t2, "Pressure Loss & SNI")

            # Tab 3: SRI Table
            t3 = QWidget()
            t3l = QVBoxLayout(t3)
            sri = r.get("sri", {})
            freqs = sri.get("freqs", [])
            vals = sri.get("values", [])
            rows3 = [[f"{freqs[i]} Hz", f"{vals[i]} dB", ""] for i in range(len(freqs))]
            tbl3 = self._make_table(["Frequency", "SRI (dB)", ""], rows3)
            t3l.addWidget(tbl3)
            tabs.addTab(t3, "Sound Reduction Index")
        elif r.get("is_damper"):
            # Tab 2: Damper Pressure Drop
            t2 = QWidget()
            t2l = QVBoxLayout(t2)
            rows2 = [
                ["Pressure Drop", f'{r["pd_pascal"]:.2f} Pa', f'{r["pd_inwg"]:.4f} IN.WG'],
                ["Reference Chart", r.get("damper_chart", ""), "Fully Open Blades"],
                ["Formula", "Δp = A × FPM²", ""],
            ]
            tbl2 = self._make_table(["Parameter", "Value", "Info"], rows2)
            t2l.addWidget(tbl2)
            tabs.addTab(t2, "Pressure Drop — Damper")
        else:
            # Tab 2: Pressure Drop for standard louvers
            t2 = QWidget()
            t2l = QVBoxLayout(t2)
            rows2 = [
                ["PD w/o Bird Screen", f'{r["pd_inwg"]:.4f} IN.WG', f'{r["pd_pascal"]:.2f} Pa'],
                ["Bird Screen PD", f'{r["pd_bs"]:.4f} Pa', ""],
                ["Total w/ Bird Screen", f'{r["total_resistance"]:.2f} Pa', ""],
                ["Neck Velocity", f'{r["neck_vel"]:.1f} FPM', ""],
            ]
            if r["filter_pd"] > 0:
                rows2.append(["25mm Filter PD", f'{r["filter_pd"]:.2f} Pa', ""])
            tbl2 = self._make_table(["Parameter", "Value", "Status / Alt"], rows2)
            t2l.addWidget(tbl2)
            tabs.addTab(t2, "Pressure Drop")

        # Close button
        bb = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        bb.rejected.connect(self.reject)
        layout.addWidget(bb)

    def _make_table(self, headers, rows):
        t = QTableWidget(len(rows), len(headers))
        t.setHorizontalHeaderLabels(headers)
        t.horizontalHeader().setStretchLastSection(True)
        t.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        t.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        t.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        t.setAlternatingRowColors(True)
        t.verticalHeader().setVisible(False)
        t.setStyleSheet("""
            QTableWidget {
                border: 1px solid #b0c4d8;
                background: #ffffff;
                alternate-background-color: #f0f5fa;
                gridline-color: #d8e2ec;
                font-size: 12px;
            }
            QTableWidget::item { padding: 6px 10px; }
            QHeaderView::section {
                background: #3a5068; color: #fff;
                padding: 7px 10px; font-size: 11px; font-weight: 600;
                text-transform: uppercase; letter-spacing: 0.4px;
                border: 1px solid #2e4155;
            }
        """)
        for i, row in enumerate(rows):
            for j, val in enumerate(row):
                item = QTableWidgetItem(str(val))
                f = item.font()
                f.setPointSize(10)
                if j == 0:
                    item.setForeground(QColor("#2c3e50"))
                elif j == 1:
                    item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                    f.setBold(True)
                    item.setForeground(QColor("#1a1a2e"))
                else:
                    item.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                    item.setForeground(QColor("#607080"))
                    sv = str(val)
                    if "PASS" in sv:
                        item.setForeground(QColor("#006400"))
                        f.setBold(True)
                    elif "EXCEEDS" in sv:
                        item.setForeground(QColor("#c00"))
                        f.setBold(True)
                item.setFont(f)
                t.setItem(i, j, item)
            t.setRowHeight(i, 32)
        return t


# ═══════════════════════════════════════════════════════════════════
# MAIN WINDOW
# ═══════════════════════════════════════════════════════════════════

class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("SAFID Louver Free Area Calculator")
        self.setMinimumSize(1100, 700)
        self.setStyleSheet(STYLESHEET)
        self.items = []
        self.project_info = {
            "company": "",
            "project": "",
            "subject": "Louvers Schedule",
            "date": datetime.now().strftime("%d-%b-%Y").upper(),
            "rev": "0",
            "section": "Sand Trap Louver - Fresh Air Intake System",
        }

        central = QWidget()
        self.setCentralWidget(central)
        main_layout = QVBoxLayout(central)
        main_layout.setContentsMargins(0, 0, 0, 0)
        main_layout.setSpacing(0)

        # ── Header ──
        header = QWidget()
        header.setStyleSheet("background:#fff; border-bottom:2px solid #333; padding:8px 16px;")
        h_layout = QVBoxLayout(header)
        h_layout.setContentsMargins(16, 8, 16, 8)
        h_layout.setSpacing(1)
        title = QLabel("SAFID Louver Free Area Calculator")
        title.setObjectName("headerTitle")
        subtitle = QLabel("Louver Products (SSL, STL, SALS, SALD & VCD) — Free Area, Velocity & Pressure Drop Analysis")
        subtitle.setObjectName("headerSub")
        h_layout.addWidget(title)
        h_layout.addWidget(subtitle)
        main_layout.addWidget(header)

        # ── Message banner ──
        self.msg_label = QLabel()
        self.msg_label.setVisible(False)
        main_layout.addWidget(self.msg_label)

        # ── Hint banner ──
        hint = QLabel("📐 Config: All formulas embedded from SAFID Free Area Excel sheets. "
                       "Free area auto-lookup from built-in charts when not manually specified.")
        hint.setObjectName("hintBanner")
        hint.setWordWrap(True)
        main_layout.addWidget(hint)

        # ── Scroll area ──
        scroll = QScrollArea()
        scroll.setWidgetResizable(True)
        content = QWidget()
        content.setStyleSheet("background:#f4f4f4;")
        self.content_layout = QVBoxLayout(content)
        self.content_layout.setContentsMargins(16, 8, 16, 8)
        self.content_layout.setSpacing(10)
        scroll.setWidget(content)
        main_layout.addWidget(scroll, 1)

        # ── Louver Configuration ──
        config_group = QGroupBox("Louver Configuration")
        config_layout = QHBoxLayout()
        config_layout.setSpacing(12)
        self.louver_type = self._make_combo(config_layout, "Louver Type",
            ["STL — Sand Trap Louver", "SSL — Stationary Louver", "SALS — Acoustic Louver (Standard)", "SALD — Acoustic Louver (High Perf)", "VCD100 — Volume Control Damper", "SPK30-300 — Spoke Damper 300", "SPK30-400 — Spoke Damper 400", "CFSD-80 — Fire Smoke Damper", "MFD-80 — Motorized Fire Damper", "SD-80 — Smoke Damper", "SCD-1 — Ceiling Diffuser (1-Way)", "SCD-2 — Ceiling Diffuser (2-Way)", "SCD-3 — Ceiling Diffuser (3-Way)", "SCD-4 — Ceiling Diffuser (4-Way)"], 220)
        self.louver_type.currentIndexChanged.connect(self._on_type_change)
        # Wrap Application combo in a container widget for easy show/hide
        self.sub_type_container = QWidget()
        self.sub_type_container.setFixedWidth(150)
        sub_type_inner = QVBoxLayout(self.sub_type_container)
        sub_type_inner.setContentsMargins(0, 0, 0, 0)
        sub_type_inner.setSpacing(2)
        st_lbl = QLabel("Application")
        st_lbl.setStyleSheet("font-size:10px; color:#666; text-transform:uppercase; letter-spacing:0.3px; font-weight:bold;")
        self.sub_type = QComboBox()
        self.sub_type.addItems(["Fresh Air (FA)", "Exhaust Air (EA)"])
        self.sub_type.setFixedWidth(150)
        sub_type_inner.addWidget(st_lbl)
        sub_type_inner.addWidget(self.sub_type)
        self.sub_type_container.setVisible(False)
        config_layout.addWidget(self.sub_type_container)
        self.model_no = self._make_combo(config_layout, "Model Number",
            ["STL-100-Z", "STL-110-Z"], 150)

        self.tag_input = self._make_field(config_layout, "Tag No.", "e.g. STL-01 / SALS-01", 140)
        self.serving_input = self._make_field(config_layout, "Unit Serving", "e.g. FAHU-01", 140)
        config_group.setLayout(config_layout)
        self.content_layout.addWidget(config_group)

        # ── Louver Items ──
        items_group = QGroupBox("Louver Items")
        items_layout = QVBoxLayout()
        items_layout.setSpacing(6)

        # Input fields row
        input_row = QHBoxLayout()
        input_row.setSpacing(12)
        self.width_input = self._make_field(input_row, "Width (mm)", "3200", 110)
        self.height_input = self._make_field(input_row, "Height (mm)", "3000", 110)
        self.airflow_input = self._make_field(input_row, "Airflow (LPS)", "19070", 120)
        self.free_area_input = self._make_field(input_row, "Free Area ft² (optional)", "Auto from chart", 160)
        self.qty_input = self._make_field(input_row, "Qty", "1", 55)
        self.filter_check = QCheckBox("Include 25mm Filter")
        self.filter_check.setChecked(False)
        input_row.addWidget(self.filter_check)
        items_layout.addLayout(input_row)

        # Items table
        self.items_table = QTableWidget(0, 16)
        self.items_table.setHorizontalHeaderLabels([
            "#", "Tag", "Serving", "Type", "Model", "W(mm)", "H(mm)",
            "LPS", "CFM", "Face ft²", "Free ft²", "FA Vel FPM",
            "PD(Pa)", "Total(Pa)", "Qty", ""
        ])
        self.items_table.horizontalHeader().setStretchLastSection(True)
        self.items_table.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Fixed)
        self.items_table.setColumnWidth(0, 38)
        self.items_table.setColumnWidth(1, 90)
        self.items_table.setColumnWidth(2, 90)
        self.items_table.setColumnWidth(3, 65)
        self.items_table.setColumnWidth(4, 90)
        self.items_table.setColumnWidth(5, 70)
        self.items_table.setColumnWidth(6, 70)
        self.items_table.setColumnWidth(7, 75)
        self.items_table.setColumnWidth(8, 75)
        self.items_table.setColumnWidth(9, 75)
        self.items_table.setColumnWidth(10, 78)
        self.items_table.setColumnWidth(11, 88)
        self.items_table.setColumnWidth(12, 78)
        self.items_table.setColumnWidth(13, 85)
        self.items_table.setColumnWidth(14, 48)
        self.items_table.setColumnWidth(15, 36)
        self.items_table.verticalHeader().setVisible(False)
        self.items_table.verticalHeader().setDefaultSectionSize(28)
        self.items_table.horizontalHeader().setMinimumHeight(32)
        self.items_table.setMinimumHeight(150)
        self.items_table.setMaximumHeight(220)
        self.items_table.setStyleSheet("""
            QTableWidget {
                background: #fff;
                color: #222;
                font-size: 11px;
                gridline-color: #ddd;
                alternate-background-color: #f5f8fc;
                selection-background-color: #cfe0f5;
                selection-color: #111;
                border: 1px solid #ccc;
            }
            QTableWidget::item { padding: 4px 6px; color: #222; }
            QTableWidget::item:selected { color: #111; background: #cfe0f5; }
            QHeaderView::section {
                background: #555;
                color: #fff;
                font-size: 10px;
                font-weight: bold;
                padding: 6px 4px;
                border: 1px solid #444;
                text-transform: uppercase;
            }
        """)
        self.items_table.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.items_table.setAlternatingRowColors(True)
        self.items_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.items_table.doubleClicked.connect(self._on_double_click)
        self.items_table.cellClicked.connect(self._on_cell_click)
        items_layout.addWidget(self.items_table)

        # Button row
        btn_row = QHBoxLayout()
        btn_add = QPushButton("+ Add Item")
        btn_add.clicked.connect(self.add_item)
        btn_clear = QPushButton("Clear All")
        btn_clear.clicked.connect(self.clear_all)
        btn_row.addWidget(btn_add)
        btn_row.addWidget(btn_clear)

        btn_recalc = QPushButton("🔄  Recalculate All")
        btn_recalc.clicked.connect(self.recalculate_all)
        btn_row.addWidget(btn_recalc)

        btn_row.addStretch()

        btn_proj = QPushButton("📋  Project Info...")
        btn_proj.clicked.connect(self.edit_project_info)
        btn_row.addWidget(btn_proj)

        btn_graphs = QPushButton("📈  Graphs")
        btn_graphs.clicked.connect(self.show_graphs)
        btn_row.addWidget(btn_graphs)

        btn_xlsx = QPushButton("📑  Export Excel")
        btn_xlsx.clicked.connect(self.export_excel)
        btn_row.addWidget(btn_xlsx)

        btn_pdf = QPushButton("📄  Export PDF")
        btn_pdf.clicked.connect(self.export_pdf)
        btn_row.addWidget(btn_pdf)

        btn_calc = QPushButton("Calculate")
        btn_calc.setStyleSheet("QPushButton{background:#000;color:#fff;border:1px solid #000;padding:6px 14px;font-size:12px;font-weight:600;min-height:24px;} QPushButton:hover{background:#222;}")
        btn_calc.clicked.connect(self.add_item)
        btn_row.addWidget(btn_calc)
        items_layout.addLayout(btn_row)

        items_group.setLayout(items_layout)
        self.content_layout.addWidget(items_group)

        # ── Results Section (hidden until items exist) ──
        self.results_group = QGroupBox("Calculation Results")
        self.results_group.setVisible(False)
        results_layout = QVBoxLayout()
        results_layout.setSpacing(6)

        # Summary bar
        self.summary_bar = QWidget()
        self.summary_bar.setObjectName("summaryBar")
        self.summary_layout = QHBoxLayout(self.summary_bar)
        self.summary_layout.setContentsMargins(8, 4, 8, 4)
        self.summary_layout.setSpacing(24)

        self.sum_total = self._make_summary_item("Total Resistance", "—")
        self.sum_fa_vel = self._make_summary_item("FA Velocity", "—")
        self.sum_pct = self._make_summary_item("% Free Area", "—")
        self.sum_pd = self._make_summary_item("PD w/o BS", "—")
        self.summary_layout.addStretch()
        self.sum_status = self._make_summary_item("Status", "—")
        results_layout.addWidget(self.summary_bar)

        # Detail label
        self.detail_label = QLabel()
        self.detail_label.setStyleSheet("font-size:13px; font-weight:bold; color:#222; padding:6px 0;")
        results_layout.addWidget(self.detail_label)

        # Detail tabs
        self.detail_tabs = QTabWidget()
        results_layout.addWidget(self.detail_tabs)

        self.results_group.setLayout(results_layout)
        self.content_layout.addWidget(self.results_group)

        self.content_layout.addStretch()

        # ── Status Bar ──
        sb = QStatusBar()
        self.setStatusBar(sb)
        self.status_label = QLabel("SAFID CO. LTD — Louver Free Area Calculator v1.0  |  Items: 0")
        sb.addWidget(self.status_label)

        # Connect table selection
        self.items_table.itemSelectionChanged.connect(self._on_selection_change)

    # ── Helper: make labeled field ──
    def _make_field(self, layout, label_text, placeholder, width):
        container = QVBoxLayout()
        container.setSpacing(2)
        lbl = QLabel(label_text)
        lbl.setProperty("class", "fieldLabel")
        lbl.setStyleSheet("font-size:10px; color:#666; text-transform:uppercase; letter-spacing:0.3px; font-weight:bold;")
        inp = QLineEdit()
        inp.setPlaceholderText(placeholder)
        inp.setFixedWidth(width)
        container.addWidget(lbl)
        container.addWidget(inp)
        layout.addLayout(container)
        return inp

    # ── Helper: make labeled combo ──
    def _make_combo(self, layout, label_text, options, width):
        container = QVBoxLayout()
        container.setSpacing(2)
        lbl = QLabel(label_text)
        lbl.setStyleSheet("font-size:10px; color:#666; text-transform:uppercase; letter-spacing:0.3px; font-weight:bold;")
        combo = QComboBox()
        combo.addItems(options)
        combo.setFixedWidth(width)
        container.addWidget(lbl)
        container.addWidget(combo)
        layout.addLayout(container)
        return combo

    # ── Helper: summary item ──
    def _make_summary_item(self, label, value):
        container = QVBoxLayout()
        container.setSpacing(0)
        lbl = QLabel(label)
        lbl.setStyleSheet("font-size:10px; color:#888; text-transform:uppercase;")
        val = QLabel(value)
        val.setStyleSheet("font-size:14px; font-weight:bold; color:#333;")
        container.addWidget(lbl)
        container.addWidget(val)
        self.summary_layout.addLayout(container)
        return val

    # ── Louver type changed ──
    def _on_type_change(self):
        lt = self.louver_type.currentIndex()
        is_ssl_like = lt in (1, 2, 3)  # SSL, SALS, SALD show sub_type; STL/VCD don't
        self.sub_type_container.setVisible(is_ssl_like)
        self.model_no.clear()
        if lt == 0:   # STL
            self.model_no.addItems(["STL-100-Z", "STL-110-Z"])
        elif lt == 1: # SSL
            self.model_no.addItems(["SSL-100-Z", "SSL-110-Z"])
        elif lt == 2: # SALS
            self.model_no.addItems(["SALS-100-Z", "SALS-110-Z"])
        elif lt == 3: # SALD
            self.model_no.addItems(["SALD-100-Z", "SALD-110-Z"])
        elif lt == 4: # VCD
            self.model_no.addItems(["VCD100 — Parallel Blade", "VCD100 — Opposed Blade"])
        elif lt == 5: # SPK30-300
            self.model_no.addItems(["SPK30-300 — Parallel Blade", "SPK30-300 — Opposed Blade"])
        elif lt == 6: # SPK30-400
            self.model_no.addItems(["SPK30-400 — Parallel Blade", "SPK30-400 — Opposed Blade"])
        elif lt == 7: # CFSD-80
            self.model_no.addItems(["CFSD-80 — Fire Smoke Damper"])
        elif lt == 8: # MFD-80
            self.model_no.addItems(["MFD-80 — Motorized Fire Damper"])
        elif lt == 9: # SD-80
            self.model_no.addItems(["SD-80 — Smoke Damper"])
        elif lt in (10, 11, 12, 13): # SCD diffusers
            scd_type = ["SCD-1", "SCD-2", "SCD-3", "SCD-4"][lt - 10]
            self.model_no.addItems([f"{scd_type} — Supply Ceiling Diffuser"])

    # ── Show message ──
    def _show_msg(self, text, error=False):
        self.msg_label.setText(text)
        self.msg_label.setObjectName("msgError" if error else "msgSuccess")
        self.msg_label.setStyleSheet(
            "background:#fff5f5;border:1px solid #dbb;color:#800;padding:6px 12px;font-size:12px;margin:0 16px;"
            if error else
            "background:#f5fff5;border:1px solid #bdb;color:#060;padding:6px 12px;font-size:12px;margin:0 16px;"
        )
        self.msg_label.setVisible(True)
        QTimer.singleShot(4000, lambda: self.msg_label.setVisible(False))

    # ── Add Item ──
    def add_item(self):
        try:
            w = float(self.width_input.text())
            h = float(self.height_input.text())
            lps = float(self.airflow_input.text())
        except (ValueError, TypeError):
            self._show_msg("Please enter valid Width, Height, and Airflow.", error=True)
            return

        if w % 5 != 0 or h % 5 != 0:
            self._show_msg("Width and Height must be multiples of 5 mm.", error=True)
            return

        try:
            fa_override = float(self.free_area_input.text()) if self.free_area_input.text() else 0
        except ValueError:
            fa_override = 0

        try:
            qty = int(self.qty_input.text()) if self.qty_input.text() else 1
        except ValueError:
            qty = 1

        louver_type = ["STL", "SSL", "SALS", "SALD", "VCD", "SPK30-300", "SPK30-400", "CFSD-80", "MFD-80", "SD-80", "SCD-1", "SCD-2", "SCD-3", "SCD-4"][self.louver_type.currentIndex()]
        sub_type = "FA" if self.sub_type.currentIndex() == 0 else "EA"
        model_no = self.model_no.currentText()
        tag = self.tag_input.text().strip()
        serving = self.serving_input.text().strip()

        result = calculate(louver_type, sub_type, w, h, lps, fa_override)

        include_filter = self.filter_check.isChecked()
        if not include_filter:
            result["filter_pd"] = 0

        item = {
            "tag": tag, "serving": serving, "louver_type": louver_type,
            "sub_type": sub_type, "model_no": model_no,
            "width_mm": w, "height_mm": h, "airflow_lps": lps,
            "qty": qty, "result": result, "include_filter": include_filter,
        }
        self.items.append(item)
        self._refresh_table()
        self.items_table.selectRow(len(self.items) - 1)

        # Clear inputs
        self.tag_input.clear()
        self.serving_input.clear()
        self.width_input.clear()
        self.height_input.clear()
        self.airflow_input.clear()
        self.free_area_input.clear()
        self.qty_input.setText("1")

        self._show_msg(f"Item {len(self.items)} added and calculated.")

    # ── Clear All ──
    def clear_all(self):
        self.items.clear()
        self._refresh_table()
        self.results_group.setVisible(False)
        self._show_msg("All items cleared.")

    # ── Refresh table ──
    def _refresh_table(self):
        self.items_table.setRowCount(len(self.items))
        for i, it in enumerate(self.items):
            r = it["result"]
            acou = r.get("is_acoustic", False)
            damp = r.get("is_damper", False)
            no_fa = acou or damp  # No free area for acoustic or damper
            vals = [
                str(i + 1), it["tag"] or "—", it["serving"] or "—",
                it["louver_type"] + (" " + it["sub_type"] if it["louver_type"] in ("SSL", "SALS", "SALD") else ""),
                it["model_no"],
                f'{it["width_mm"]:.0f}', f'{it["height_mm"]:.0f}',
                f'{it["airflow_lps"]:,.0f}', f'{r["cfm"]:,.0f}',
                f'{r["face_area_ft2"]:.2f}',
                "N/A" if no_fa else f'{r["free_area_ft2"]:.2f}',
                f'{r["face_vel_fpm"]:.1f}' if no_fa else f'{r["fa_vel_fpm"]:.1f}',
                f'{r["pd_pascal"]:.2f}',
                f'{r["total_resistance"]:.2f}',
                str(it["qty"]), "×"
            ]
            for j, v in enumerate(vals):
                cell = QTableWidgetItem(v)
                if j in (5,6,7,8,9,10,11,12,13,14):
                    cell.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
                if j == 10:  # Free Area
                    cell.setForeground(QColor("#006400"))
                    f = cell.font(); f.setBold(True); cell.setFont(f)
                if j == 13:  # Total
                    cell.setForeground(QColor("#1f4e79"))
                    f = cell.font(); f.setBold(True); cell.setFont(f)
                if j == 15:  # Delete button placeholder
                    cell.setText("🗑")
                    cell.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                    cell.setForeground(QColor("#c00"))
                    f = cell.font(); f.setBold(True); cell.setFont(f)
                self.items_table.setItem(i, j, cell)
            # Highlight dirty (edited but not yet recalculated) rows
            if it.get("_dirty"):
                for j in range(self.items_table.columnCount()):
                    cell = self.items_table.item(i, j)
                    if cell:
                        cell.setBackground(QColor("#fff8d6"))

        self.status_label.setText(f"SAFID CO. LTD — Louver Free Area Calculator v1.0  |  Items: {len(self.items)}")

    # ── Selection changed ──
    def _on_selection_change(self):
        rows = self.items_table.selectionModel().selectedRows()
        if not rows:
            self.results_group.setVisible(False)
            return
        idx = rows[0].row()
        if idx >= len(self.items):
            return
        self._show_results(idx)

    # ── Show results ──
    def _show_results(self, idx):
        it = self.items[idx]
        r = it["result"]
        self.results_group.setVisible(True)

        # Summary
        is_acou = r.get("is_acoustic", False)
        is_damp = r.get("is_damper", False)
        if is_acou:
            self.sum_total.setText(f'{r["pd_pascal"]:.2f} Pa')
            self.sum_total.setStyleSheet("font-size:14px; font-weight:bold; color:#1f4e79;")
            self.sum_fa_vel.setText(f'{r["face_vel_ms"]:.2f} m/s')
            self.sum_fa_vel.setStyleSheet("font-size:14px; font-weight:bold; color:#1565c0;")
            self.sum_pct.setText(f'SNI@3m: {r.get("sni_3m",0):.0f} NC')
            self.sum_pct.setStyleSheet("font-size:14px; font-weight:bold; color:#6a1b9a;")
            self.sum_pd.setText(f'{r["pd_pascal"]:.2f} Pa')
            self.sum_pd.setStyleSheet("font-size:14px; font-weight:bold; color:#333;")
            self.sum_status.setText(f'{it["louver_type"]} Acoustic')
            self.sum_status.setStyleSheet("font-size:13px; font-weight:bold; color:#1f4e79;")
        elif is_damp:
            self.sum_total.setText(f'{r["pd_pascal"]:.2f} Pa')
            self.sum_total.setStyleSheet("font-size:14px; font-weight:bold; color:#1f4e79;")
            self.sum_fa_vel.setText(f'{r["face_vel_fpm"]:.0f} FPM')
            self.sum_fa_vel.setStyleSheet("font-size:14px; font-weight:bold; color:#1565c0;")
            self.sum_pct.setText(f'Chart: {r.get("damper_chart","")}')
            self.sum_pct.setStyleSheet("font-size:14px; font-weight:bold; color:#6a1b9a;")
            self.sum_pd.setText(f'{r["pd_pascal"]:.2f} Pa')
            self.sum_pd.setStyleSheet("font-size:14px; font-weight:bold; color:#333;")
            self.sum_status.setText("VCD Damper")
            self.sum_status.setStyleSheet("font-size:13px; font-weight:bold; color:#1f4e79;")
        else:
            total_color = "#1f4e79"
            self.sum_total.setText(f'{r["total_resistance"]:.2f} Pa')
            self.sum_total.setStyleSheet(f"font-size:14px; font-weight:bold; color:{total_color};")
            self.sum_fa_vel.setText(f'{r["fa_vel_fpm"]:.1f} FPM')
            self.sum_fa_vel.setStyleSheet("font-size:14px; font-weight:bold; color:#1565c0;")
            self.sum_pct.setText(f'{r["pct_free"]:.1f}%')
            self.sum_pct.setStyleSheet("font-size:14px; font-weight:bold; color:#6a1b9a;")
            self.sum_pd.setText(f'{r["pd_pascal"]:.2f} Pa')
            self.sum_pd.setStyleSheet("font-size:14px; font-weight:bold; color:#333;")
            self.sum_status.setText(f'{r["total_resistance"]:.2f} Pa')
            self.sum_status.setStyleSheet(f"font-size:13px; font-weight:bold; color:{total_color};")

        # Detail label
        self.detail_label.setText(
            f'{it["tag"] or f"Item {idx+1}"} — {it["louver_type"]}'
            f'{" " + it["sub_type"] if it["louver_type"] in ("SSL","SALS","SALD") else ""} '
            f'({it["model_no"]}) — {it["width_mm"]:.0f}×{it["height_mm"]:.0f}mm — Qty: {it["qty"]}'
        )

        # Rebuild tabs
        while self.detail_tabs.count():
            self.detail_tabs.removeTab(0)

        # Tab 1: Areas & Velocities
        if is_acou or is_damp:
            t1_rows = [
                ("Width", f'{it["width_mm"]:.0f} mm', f'{r["w_inch"]:.2f}"'),
                ("Height", f'{it["height_mm"]:.0f} mm', f'{r["h_inch"]:.2f}"'),
                ("Airflow", f'{it["airflow_lps"]:,.0f} LPS', f'{r["m3s"]:.3f} m³/s'),
                ("CFM", f'{r["cfm"]:,.0f}', ""),
                ("Face Area", f'{r["face_area_ft2"]:.2f} ft²', f'{r["face_area_m2"]:.4f} m²'),
                ("Face Velocity", f'{r["face_vel_fpm"]:.1f} FPM', f'{r["face_vel_ms"]:.3f} m/s'),
            ]
        else:
            t1_rows = [
                ("Width", f'{it["width_mm"]:.0f} mm', f'{r["w_inch"]:.2f}"'),
                ("Height", f'{it["height_mm"]:.0f} mm', f'{r["h_inch"]:.2f}"'),
                ("Airflow", f'{it["airflow_lps"]:,.0f} LPS', f'{r["m3s"]:.3f} m³/s'),
                ("CFM", f'{r["cfm"]:,.0f}', ""),
                ("Face Area", f'{r["face_area_ft2"]:.2f} ft²', f'{r["face_area_m2"]:.4f} m²'),
                ("Free Area ({})".format(r["fa_source"]), f'{r["free_area_ft2"]:.2f} ft²', f'{r["free_area_m2"]:.4f} m²'),
                ("Face Velocity", f'{r["face_vel_fpm"]:.1f} FPM', f'{r["face_vel_ms"]:.3f} m/s'),
                ("FA Velocity", f'{r["fa_vel_fpm"]:.1f} FPM', f'{r["fa_vel_ms"]:.3f} m/s'),
                ("% Free Area", f'{r["pct_free"]:.1f}%', ""),
            ]
        t1 = self._make_detail_table(t1_rows)
        self.detail_tabs.addTab(t1, "Areas & Velocities")

        if is_acou:
            # Tab 2: Pressure Loss & SNI
            pd_sni_rows = [
                ("Pressure Loss", f'{r["pd_pascal"]:.2f} Pa', f'{r["pd_inwg"]:.4f} IN.WG'),
                ("PD Coefficient C(H)", f'{r.get("c_val",0):.2f}', "Δp = C × vt²"),
                ("SNI at 1 metre", f'{r.get("sni_1m",0):.0f} NC', ""),
                ("SNI at 3 metres", f'{r.get("sni_3m",0):.0f} NC', ""),
                ("SNI at 10 metres", f'{r.get("sni_10m",0):.0f} NC', ""),
            ]
            t2 = self._make_detail_table(pd_sni_rows)
            self.detail_tabs.addTab(t2, "Pressure Loss & SNI")

            # Tab 3: SRI Table
            sri = r.get("sri", {})
            freqs = sri.get("freqs", [])
            vals = sri.get("values", [])
            sri_rows = [(f"{freqs[i]} Hz", f"{vals[i]} dB", "") for i in range(len(freqs))]
            t3 = self._make_detail_table(sri_rows)
            self.detail_tabs.addTab(t3, "Sound Reduction Index (SRI)")
        elif is_damp:
            # Tab 2: Damper Pressure Drop
            pd_rows = [
                ("Pressure Drop", f'{r["pd_pascal"]:.2f} Pa', f'{r["pd_inwg"]:.4f} IN.WG'),
                ("Reference Chart", r.get("damper_chart", ""), "Fully Open Blades"),
                ("Formula", "Δp = A × FPM²", ""),
            ]
            t2 = self._make_detail_table(pd_rows)
            self.detail_tabs.addTab(t2, "Pressure Drop — Damper")
        else:
            # Tab 2: Pressure Drop
            pd_rows = [
                ("PD w/o Bird Screen", f'{r["pd_inwg"]:.4f} IN.WG', f'{r["pd_pascal"]:.2f} Pa'),
                ("Bird Screen PD", f'{r["pd_bs"]:.4f} Pa', ""),
                ("Total w/ Bird Screen", f'{r["total_resistance"]:.2f} Pa', ""),
                ("Neck Velocity", f'{r["neck_vel"]:.1f} FPM', ""),
            ]
            if r["filter_pd"] > 0:
                pd_rows.append(("25mm Filter PD", f'{r["filter_pd"]:.2f} Pa', ""))
            t2 = self._make_detail_table(pd_rows)
            self.detail_tabs.addTab(t2, "Pressure Drop — AMCA Rated")

    # ── Make detail table widget ──
    def _make_detail_table(self, rows):
        tbl = QTableWidget(len(rows), 3)
        tbl.setHorizontalHeaderLabels(["Parameter", "Value", "Alt / Status"])
        tbl.horizontalHeader().setStretchLastSection(True)
        tbl.horizontalHeader().setSectionResizeMode(0, QHeaderView.ResizeMode.Stretch)
        tbl.horizontalHeader().setSectionResizeMode(1, QHeaderView.ResizeMode.Stretch)
        tbl.verticalHeader().setVisible(False)
        tbl.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        tbl.setAlternatingRowColors(True)
        tbl.setShowGrid(True)
        tbl.setStyleSheet("""
            QTableWidget {
                border: 1px solid #b0c4d8;
                background: #ffffff;
                alternate-background-color: #f0f5fa;
                gridline-color: #d8e2ec;
                font-size: 12px;
            }
            QTableWidget::item {
                padding: 6px 10px;
                border-bottom: 1px solid #e0e8f0;
            }
            QHeaderView::section {
                background: #3a5068;
                color: #fff;
                padding: 7px 10px;
                font-size: 11px;
                font-weight: 600;
                text-transform: uppercase;
                letter-spacing: 0.4px;
                border: 1px solid #2e4155;
                border-bottom: 2px solid #263545;
            }
        """)
        for i, (param, val, alt) in enumerate(rows):
            # Parameter column — left-aligned, medium weight
            pi = QTableWidgetItem(param)
            pf = pi.font()
            pf.setPointSize(10)
            pi.setFont(pf)
            pi.setForeground(QColor("#2c3e50"))
            tbl.setItem(i, 0, pi)

            # Value column — right-aligned, bold, prominent
            vi = QTableWidgetItem(val)
            vi.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            vf = vi.font()
            vf.setBold(True)
            vf.setPointSize(10)
            vi.setFont(vf)
            vi.setForeground(QColor("#1a1a2e"))
            if "Free Area" in param:
                vi.setForeground(QColor("#006400"))
            if "Total" in param:
                vi.setForeground(QColor("#006400") if "PASS" in alt else QColor("#c00"))
            if "CFM" == param:
                vi.setForeground(QColor("#006400"))
            if "FA Velocity" in param:
                vi.setForeground(QColor("#1565c0"))
            tbl.setItem(i, 1, vi)

            # Alt / Status column — right-aligned, dimmer
            ai = QTableWidgetItem(alt)
            ai.setTextAlignment(Qt.AlignmentFlag.AlignRight | Qt.AlignmentFlag.AlignVCenter)
            af = ai.font()
            af.setPointSize(10)
            ai.setFont(af)
            ai.setForeground(QColor("#607080"))
            if "PASS" in alt:
                ai.setForeground(QColor("#006400"))
                af.setBold(True)
                ai.setFont(af)
            elif "EXCEEDS" in alt:
                ai.setForeground(QColor("#c00"))
                af.setBold(True)
                ai.setFont(af)
            tbl.setItem(i, 2, ai)

        # Set row heights for readability
        for i in range(len(rows)):
            tbl.setRowHeight(i, 32)
        return tbl

    # ── Double-click detail dialog ──
    def _show_detail(self, index):
        row = index.row()
        if row < len(self.items):
            dlg = DetailDialog(self.items[row], self.items[row]["result"], self)
            dlg.exec()

    # ── Cell click — handles delete column ──
    def _on_cell_click(self, row, col):
        if col == 15 and row < len(self.items):
            self.delete_item(row)

    # ── Double click — open edit dialog ──
    def _on_double_click(self, index):
        row = index.row()
        if row >= len(self.items):
            return
        if index.column() == 15:
            return  # Delete column handled separately
        self.edit_item(row)

    # ── Edit item ──
    def edit_item(self, row):
        item = self.items[row]
        dlg = EditItemDialog(item, self)
        if dlg.exec() != QDialog.DialogCode.Accepted:
            return
        vals = dlg.get_values()
        if vals is None:
            self._show_msg("Invalid numeric values. Edit cancelled.", error=True)
            return
        # Update item fields (do not recalculate — user must press Recalculate)
        for k in ("tag","serving","louver_type","sub_type","model_no",
                  "width_mm","height_mm","airflow_lps","qty"):
            item[k] = vals[k]
        item["_fa_override"] = vals["free_area_override"]
        item["_dirty"] = True
        self._refresh_table()
        # Mark dirty visually in status
        dirty_count = sum(1 for it in self.items if it.get("_dirty"))
        self._show_msg(f"Item {row+1} edited. {dirty_count} item(s) need recalculation — press 'Recalculate All'.")

    # ── Delete item ──
    def delete_item(self, row):
        if row >= len(self.items):
            return
        item = self.items[row]
        tag = item.get("tag") or f"Item {row+1}"
        reply = QMessageBox.question(
            self, "Delete Item",
            f"Delete {tag}?\n\nThis cannot be undone.",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No)
        if reply != QMessageBox.StandardButton.Yes:
            return
        del self.items[row]
        self._refresh_table()
        if not self.items:
            self.results_group.setVisible(False)
        self._show_msg(f"{tag} deleted.")

    # ── Recalculate all ──
    def recalculate_all(self):
        if not self.items:
            self._show_msg("No items to recalculate.", error=True)
            return
        for it in self.items:
            fa = it.get("_fa_override", 0) or 0
            it["result"] = calculate(
                it["louver_type"], it["sub_type"],
                it["width_mm"], it["height_mm"], it["airflow_lps"], fa)
            it["_dirty"] = False
        self._refresh_table()
        # Refresh detail panel if a row is selected
        rows = self.items_table.selectionModel().selectedRows()
        if rows:
            self._show_results(rows[0].row())
        self._show_msg(f"Recalculated {len(self.items)} item(s).")

    # ── Project Info ──
    def edit_project_info(self):
        dlg = ProjectInfoDialog(self.project_info, self)
        if dlg.exec() == QDialog.DialogCode.Accepted:
            self.project_info = dlg.get_info()
            self._show_msg("Project info updated.")

    # ── Graphs ──
    def show_graphs(self):
        if not self.items:
            self._show_msg("Add at least one item before viewing graphs.", error=True)
            return
        if not HAS_MPL:
            QMessageBox.warning(self, "Missing Dependency",
                                "matplotlib is not installed.\n\nRun: pip install matplotlib")
            return
        # If a row is selected, open graphs focused on that item
        sel_idx = -1
        rows = self.items_table.selectionModel().selectedRows()
        if rows:
            sel_idx = rows[0].row()
        dlg = GraphsDialog(self.items, self.project_info, self)
        if 0 <= sel_idx < len(self.items):
            dlg.focus_item(sel_idx)
        dlg.exec()

    # ── Export Excel ──
    def export_excel(self):
        if not self.items:
            self._show_msg("Add at least one item before exporting.", error=True)
            return
        if not HAS_XLSX:
            QMessageBox.warning(self, "Missing Dependency",
                                "openpyxl is not installed.\n\nRun: pip install openpyxl")
            return
        default_name = "louver_calculations.xlsx"
        path, _ = QFileDialog.getSaveFileName(
            self, "Export Excel — CALCULATIONS sheet",
            default_name, "Excel (*.xlsx)")
        if not path:
            return
        try:
            export_excel_calculations(path, self.project_info, self.items)
            QMessageBox.information(self, "Export Complete",
                                    f"Excel file saved:\n{path}")
        except Exception as e:
            QMessageBox.critical(self, "Export Error", str(e))

    # ── Export PDF ──
    def export_pdf(self):
        if not self.items:
            self._show_msg("Add at least one item before exporting.", error=True)
            return
        if not HAS_MPL:
            QMessageBox.warning(self, "Missing Dependency",
                                "matplotlib is not installed.\n\nRun: pip install matplotlib")
            return
        default_name = "louver_calculation_report.pdf"
        path, _ = QFileDialog.getSaveFileName(
            self, "Export Full Report PDF", default_name, "PDF (*.pdf)")
        if not path:
            return
        try:
            export_pdf_report(path, self.project_info, self.items)
            QMessageBox.information(self, "Export Complete",
                                    f"PDF report saved:\n{path}")
        except Exception as e:
            QMessageBox.critical(self, "Export Error", str(e))


# ═══════════════════════════════════════════════════════════════════
# ENTRY POINT
# ═══════════════════════════════════════════════════════════════════

def main():
    app = QApplication(sys.argv)
    app.setStyle("Fusion")
    app.setFont(QFont("Segoe UI", 10))
    window = MainWindow()
    window.showMaximized()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
