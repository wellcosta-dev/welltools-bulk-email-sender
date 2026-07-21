#!/usr/bin/env python3
"""
╔══════════════════════════════════════════════╗
║  wellcosta-dev / email-sender                ║
║  Kostyál Árpád · wellcosta.dev               ║
║  Bulk Email Sender — PyQt6 + SMTP            ║
╚══════════════════════════════════════════════╝
"""

import sys
import json
import csv
import smtplib
import time
from pathlib import Path
from email.mime.text import MIMEText
from email.mime.multipart import MIMEMultipart
from PyQt6.QtWidgets import (
    QApplication, QMainWindow, QWidget, QVBoxLayout, QHBoxLayout,
    QPushButton, QLabel, QLineEdit, QFrame, QStatusBar, QFileDialog,
    QSpinBox, QTabWidget, QTextEdit, QTableWidget, QTableWidgetItem,
    QMessageBox, QProgressBar, QCheckBox, QComboBox, QHeaderView
)
from PyQt6.QtCore import Qt, QThread, pyqtSignal, QTimer
from PyQt6.QtGui import QColor

try:
    import openpyxl
    EXCEL_SUPPORT = True
except ImportError:
    EXCEL_SUPPORT = False

# ── Stílus ───────────────────────────────────────────────────────────────────

DARK_STYLE = """
QMainWindow, QWidget {
    background-color: #0f0f11;
    color: #e8e8ec;
    font-family: 'Segoe UI', 'Inter', sans-serif;
    font-size: 13px;
}
QLabel#title {
    font-size: 22px;
    font-weight: 700;
    color: #ffffff;
    letter-spacing: -0.5px;
}
QLabel#subtitle { font-size: 12px; color: #6b6b7a; }
QLabel#section {
    font-size: 11px;
    font-weight: 600;
    color: #6b6b7a;
    letter-spacing: 1px;
}
QFrame#divider { background-color: #1e1e28; max-height: 1px; }
QFrame#card {
    background-color: #141418;
    border: 1px solid #1e1e28;
    border-radius: 10px;
}
QLineEdit, QTextEdit {
    background-color: #1e1e28;
    color: #e8e8ec;
    border: 1px solid #2a2a35;
    border-radius: 8px;
    padding: 8px 12px;
    selection-background-color: #4f46e5;
}
QLineEdit:focus, QTextEdit:focus { border-color: #4f46e5; }
QLineEdit#password { letter-spacing: 2px; }
QTableWidget {
    background-color: #141418;
    border: 1px solid #1e1e28;
    border-radius: 8px;
    gridline-color: #1e1e28;
    outline: none;
}
QTableWidget::item {
    padding: 6px 10px;
    color: #c8c8d4;
    border: none;
}
QTableWidget::item:selected {
    background-color: #1e1e2e;
    color: #ffffff;
}
QHeaderView::section {
    background-color: #0f0f11;
    color: #6b6b7a;
    font-size: 11px;
    font-weight: 600;
    padding: 6px 10px;
    border: none;
    border-bottom: 1px solid #1e1e28;
    letter-spacing: 0.5px;
}
QPushButton#primary {
    background-color: #4f46e5;
    color: #ffffff;
    border: none;
    border-radius: 8px;
    padding: 10px 20px;
    font-weight: 600;
    font-size: 13px;
}
QPushButton#primary:hover { background-color: #4338ca; }
QPushButton#primary:pressed { background-color: #3730a3; }
QPushButton#primary:disabled { background-color: #2a2a35; color: #4a4a5a; }
QPushButton#secondary {
    background-color: #1e1e28;
    color: #c8c8d4;
    border: 1px solid #2a2a35;
    border-radius: 8px;
    padding: 8px 14px;
    font-size: 12px;
}
QPushButton#secondary:hover { background-color: #252532; color: #ffffff; }
QPushButton#danger {
    background-color: transparent;
    color: #6b6b7a;
    border: 1px solid #2a2a35;
    border-radius: 8px;
    padding: 8px 14px;
    font-size: 12px;
}
QPushButton#danger:hover { background-color: #1e0a0a; color: #f87171; border-color: #3a1a1a; }
QPushButton#stop {
    background-color: #7f1d1d;
    color: #fca5a5;
    border: none;
    border-radius: 8px;
    padding: 10px 20px;
    font-weight: 600;
}
QPushButton#stop:hover { background-color: #991b1b; }
QTabWidget::pane {
    border: 1px solid #1e1e28;
    border-radius: 8px;
    background-color: #141418;
    top: -1px;
}
QTabBar::tab {
    background-color: #0f0f11;
    color: #6b6b7a;
    padding: 8px 20px;
    border: 1px solid #1e1e28;
    border-bottom: none;
    border-radius: 6px 6px 0 0;
    margin-right: 2px;
    font-size: 12px;
}
QTabBar::tab:selected { background-color: #141418; color: #ffffff; }
QTabBar::tab:hover:!selected { color: #c8c8d4; }
QSpinBox, QComboBox {
    background-color: #1e1e28;
    color: #e8e8ec;
    border: 1px solid #2a2a35;
    border-radius: 8px;
    padding: 7px 10px;
}
QSpinBox:hover, QComboBox:hover { border-color: #4f46e5; }
QComboBox::drop-down { border: none; width: 24px; }
QComboBox QAbstractItemView {
    background-color: #1a1a24;
    border: 1px solid #2a2a35;
    selection-background-color: #2a2a3e;
    color: #e8e8ec;
}
QCheckBox { color: #c8c8d4; spacing: 8px; }
QCheckBox::indicator {
    width: 16px; height: 16px;
    border-radius: 4px;
    border: 1.5px solid #2a2a35;
    background-color: #1e1e28;
}
QCheckBox::indicator:checked { background-color: #4f46e5; border-color: #4f46e5; }
QProgressBar {
    background-color: #1e1e28;
    border: none;
    border-radius: 4px;
    height: 8px;
    text-align: center;
}
QProgressBar::chunk { background-color: #4f46e5; border-radius: 4px; }
QStatusBar {
    background-color: #0a0a0d;
    color: #6b6b7a;
    font-size: 11px;
    border-top: 1px solid #1e1e28;
}
"""

# ── Perzisztencia ────────────────────────────────────────────────────────────

CONFIG_PATH = Path.home() / ".wellcosta" / "email_sender.json"

def load_config():
    try:
        if CONFIG_PATH.exists():
            return json.loads(CONFIG_PATH.read_text())
    except:
        pass
    return {
        "smtp_host": "",
        "smtp_port": 587,
        "smtp_user": "",
        "smtp_password": "",
        "from_name": "",
        "use_tls": True,
        "delay": 2,
        "subject": "",
        "body": ""
    }

def save_config(cfg):
    try:
        CONFIG_PATH.parent.mkdir(parents=True, exist_ok=True)
        CONFIG_PATH.write_text(json.dumps(cfg, indent=2))
    except:
        pass

# ── Küldő thread ─────────────────────────────────────────────────────────────

class SendThread(QThread):
    progress = pyqtSignal(int)
    row_done = pyqtSignal(int, bool, str)
    finished = pyqtSignal(int, int)
    log = pyqtSignal(str)

    def __init__(self, contacts, subject, body, smtp_cfg, delay):
        super().__init__()
        self.contacts = contacts
        self.subject = subject
        self.body = body
        self.smtp_cfg = smtp_cfg
        self.delay = delay
        self._stop = False

    def stop(self):
        self._stop = True

    def run(self):
        success = 0
        fail = 0
        total = len(self.contacts)

        try:
            if self.smtp_cfg["use_tls"]:
                server = smtplib.SMTP(self.smtp_cfg["host"], self.smtp_cfg["port"], timeout=10)
                server.starttls()
            else:
                server = smtplib.SMTP_SSL(self.smtp_cfg["host"], self.smtp_cfg["port"], timeout=10)

            server.login(self.smtp_cfg["user"], self.smtp_cfg["password"])
            self.log.emit("✓ SMTP kapcsolat felépítve")

        except Exception as e:
            self.log.emit(f"✗ SMTP kapcsolat hiba: {e}")
            self.finished.emit(0, total)
            return

        for i, contact in enumerate(self.contacts):
            if self._stop:
                self.log.emit("⏹ Küldés leállítva")
                break

            email = contact.get("email", "").strip()
            name = contact.get("name", "").strip()

            if not email:
                self.row_done.emit(i, False, "Hiányzó email cím")
                fail += 1
                continue

            try:
                # Template helyettesítés
                subj = self.subject
                msg_body = self.body
                for key, val in contact.items():
                    subj = subj.replace(f"{{{key}}}", str(val))
                    msg_body = msg_body.replace(f"{{{key}}}", str(val))

                msg = MIMEMultipart("alternative")
                msg["Subject"] = subj
                msg["From"] = (
                    f"{self.smtp_cfg['from_name']} <{self.smtp_cfg['user']}>"
                    if self.smtp_cfg.get("from_name")
                    else self.smtp_cfg["user"]
                )
                msg["To"] = f"{name} <{email}>" if name else email

                # HTML vagy plain text
                if "<" in msg_body and ">" in msg_body:
                    msg.attach(MIMEText(msg_body, "html", "utf-8"))
                else:
                    msg.attach(MIMEText(msg_body, "plain", "utf-8"))

                server.sendmail(self.smtp_cfg["user"], email, msg.as_string())
                success += 1
                self.row_done.emit(i, True, "Elküldve")
                self.log.emit(f"✓ {email}")

            except Exception as e:
                fail += 1
                self.row_done.emit(i, False, str(e))
                self.log.emit(f"✗ {email}: {e}")

            self.progress.emit(int((i + 1) / total * 100))

            if i < total - 1 and not self._stop:
                time.sleep(self.delay)

        try:
            server.quit()
        except:
            pass

        self.finished.emit(success, fail)


# ── Főablak ──────────────────────────────────────────────────────────────────

class EmailSender(QMainWindow):
    def __init__(self):
        super().__init__()
        self.cfg = load_config()
        self.contacts = []
        self.send_thread = None

        self.setWindowTitle("Email Sender — wellcosta-dev")
        self.setMinimumSize(960, 660)
        self.resize(1100, 740)
        self.setStyleSheet(DARK_STYLE)
        self._build_ui()
        self._restore_state()

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)
        main = QVBoxLayout(central)
        main.setContentsMargins(24, 24, 24, 16)
        main.setSpacing(14)

        # ── Header
        header = QHBoxLayout()
        title_block = QVBoxLayout()
        title_block.setSpacing(2)
        title = QLabel("Email Sender")
        title.setObjectName("title")
        subtitle = QLabel("wellcosta-dev · CSV / Excel lista alapú tömeges emailküldés SMTP-vel")
        subtitle.setObjectName("subtitle")
        title_block.addWidget(title)
        title_block.addWidget(subtitle)
        header.addLayout(title_block)
        header.addStretch()
        version = QLabel("v1.0")
        version.setStyleSheet("color: #2a2a3a; font-size: 11px;")
        header.addWidget(version)
        main.addLayout(header)

        div = QFrame()
        div.setObjectName("divider")
        div.setFrameShape(QFrame.Shape.HLine)
        main.addWidget(div)

        # ── Fő tab
        self.tabs = QTabWidget()
        self.tabs.addTab(self._build_contacts_tab(), "📋  Kontaktok")
        self.tabs.addTab(self._build_template_tab(), "✉️  Email sablon")
        self.tabs.addTab(self._build_smtp_tab(), "⚙️  SMTP")
        self.tabs.addTab(self._build_log_tab(), "📜  Log")
        main.addWidget(self.tabs)

        # ── Progress + gombok
        bottom = QVBoxLayout()
        bottom.setSpacing(8)

        self.progress_bar = QProgressBar()
        self.progress_bar.setValue(0)
        self.progress_bar.setVisible(False)
        self.progress_bar.setFixedHeight(8)
        bottom.addWidget(self.progress_bar)

        btn_row = QHBoxLayout()
        btn_row.setSpacing(10)

        self.progress_label = QLabel("")
        self.progress_label.setStyleSheet("color: #6b6b7a; font-size: 12px;")

        self.btn_send = QPushButton("Küldés indítása")
        self.btn_send.setObjectName("primary")
        self.btn_send.setFixedHeight(42)
        self.btn_send.clicked.connect(self.start_send)

        self.btn_stop = QPushButton("Leállítás")
        self.btn_stop.setObjectName("stop")
        self.btn_stop.setFixedHeight(42)
        self.btn_stop.setVisible(False)
        self.btn_stop.clicked.connect(self.stop_send)

        btn_row.addWidget(self.progress_label)
        btn_row.addStretch()
        btn_row.addWidget(self.btn_send)
        btn_row.addWidget(self.btn_stop)
        bottom.addLayout(btn_row)
        main.addLayout(bottom)

        self.statusbar = QStatusBar()
        self.setStatusBar(self.statusbar)
        self.statusbar.showMessage("Kész · wellcosta-dev")

    # ── Tab: Kontaktok ───────────────────────────────────────────────────────

    def _build_contacts_tab(self):
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        # Betöltés gombok
        btn_row = QHBoxLayout()
        btn_csv = QPushButton("CSV betöltése")
        btn_csv.setObjectName("secondary")
        btn_csv.clicked.connect(self.load_csv)

        btn_xlsx = QPushButton("Excel betöltése")
        btn_xlsx.setObjectName("secondary")
        btn_xlsx.clicked.connect(self.load_xlsx)
        if not EXCEL_SUPPORT:
            btn_xlsx.setEnabled(False)
            btn_xlsx.setToolTip("pip install openpyxl szükséges")

        btn_clear = QPushButton("Lista törlése")
        btn_clear.setObjectName("danger")
        btn_clear.clicked.connect(self.clear_contacts)

        self.contact_count = QLabel("0 kontakt")
        self.contact_count.setStyleSheet("color: #4a4a5a; font-size: 12px;")

        btn_row.addWidget(btn_csv)
        btn_row.addWidget(btn_xlsx)
        btn_row.addWidget(btn_clear)
        btn_row.addStretch()
        btn_row.addWidget(self.contact_count)
        layout.addLayout(btn_row)

        # Hint
        hint = QLabel(
            "A fájl első sora fejléc legyen. Kötelező oszlop: email  |  "
            "Opcionális: name (és bármilyen egyedi oszlop {{placeholder}}-ként használható a sablonban)"
        )
        hint.setStyleSheet("color: #3a3a4a; font-size: 11px;")
        hint.setWordWrap(True)
        layout.addWidget(hint)

        # Táblázat
        self.contact_table = QTableWidget()
        self.contact_table.setAlternatingRowColors(True)
        self.contact_table.setStyleSheet(
            self.contact_table.styleSheet() +
            "QTableWidget { alternate-background-color: #161620; }"
        )
        self.contact_table.horizontalHeader().setSectionResizeMode(
            QHeaderView.ResizeMode.Stretch
        )
        layout.addWidget(self.contact_table)
        return w

    # ── Tab: Email sablon ────────────────────────────────────────────────────

    def _build_template_tab(self):
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        layout.addWidget(QLabel("Tárgy"))
        self.subject_input = QLineEdit()
        self.subject_input.setPlaceholderText("Pl: Üdvözöljük, {name}!")
        layout.addWidget(self.subject_input)

        body_header = QHBoxLayout()
        body_header.addWidget(QLabel("Szöveg (HTML vagy plain text)"))
        body_header.addStretch()
        hint2 = QLabel("{email} {name} stb. – oszlopnév alapján helyettesít")
        hint2.setStyleSheet("color: #3a3a4a; font-size: 11px;")
        body_header.addWidget(hint2)
        layout.addLayout(body_header)

        self.body_input = QTextEdit()
        self.body_input.setPlaceholderText(
            "Tisztelt {name}!\n\nÍrja ide az email szövegét...\n\nHTML is támogatott."
        )
        layout.addWidget(self.body_input)

        delay_row = QHBoxLayout()
        delay_row.addWidget(QLabel("Várakozás emailek között:"))
        self.delay_spin = QSpinBox()
        self.delay_spin.setRange(0, 60)
        self.delay_spin.setValue(self.cfg.get("delay", 2))
        self.delay_spin.setSuffix(" mp")
        delay_row.addWidget(self.delay_spin)
        delay_row.addStretch()
        layout.addLayout(delay_row)

        return w

    # ── Tab: SMTP ────────────────────────────────────────────────────────────

    def _build_smtp_tab(self):
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(10)

        # Preset-ek
        preset_row = QHBoxLayout()
        preset_row.addWidget(QLabel("Gyors beállítás:"))
        self.preset_combo = QComboBox()
        self.preset_combo.addItems([
            "– válassz –", "Gmail", "Outlook / Hotmail",
            "Yahoo", "Zoho", "Egyedi"
        ])
        self.preset_combo.currentTextChanged.connect(self._apply_preset)
        preset_row.addWidget(self.preset_combo)
        preset_row.addStretch()
        layout.addLayout(preset_row)

        # SMTP mezők
        fields = [
            ("SMTP szerver", "smtp_host_input", "smtp.gmail.com"),
            ("Port", "smtp_port_input", "587"),
            ("Felhasználónév (email)", "smtp_user_input", "koroskenyi.istvan@mcisti.com"),
            ("Jelszó / App jelszó", "smtp_pw_input", "••••••••"),
            ("Feladó neve (opcionális)", "smtp_name_input", "Köröskényi István"),
        ]

        for label, attr, placeholder in fields:
            layout.addWidget(QLabel(label))
            field = QLineEdit()
            field.setPlaceholderText(placeholder)
            if "Jelszó" in label:
                field.setEchoMode(QLineEdit.EchoMode.Password)
                field.setObjectName("password")
            setattr(self, attr, field)
            layout.addWidget(field)

        self.tls_check = QCheckBox("TLS használata (STARTTLS) – ajánlott")
        self.tls_check.setChecked(True)
        layout.addWidget(self.tls_check)

        btn_test = QPushButton("Kapcsolat tesztelése")
        btn_test.setObjectName("secondary")
        btn_test.clicked.connect(self.test_smtp)
        layout.addWidget(btn_test)

        self.smtp_status = QLabel("")
        self.smtp_status.setStyleSheet("color: #6b6b7a; font-size: 12px;")
        layout.addWidget(self.smtp_status)

        layout.addStretch()
        return w

    # ── Tab: Log ─────────────────────────────────────────────────────────────

    def _build_log_tab(self):
        w = QWidget()
        layout = QVBoxLayout(w)
        layout.setContentsMargins(12, 12, 12, 12)
        layout.setSpacing(8)

        log_header = QHBoxLayout()
        log_header.addWidget(QLabel("KÜLDÉSI LOG"))
        btn_clear_log = QPushButton("Törlés")
        btn_clear_log.setObjectName("danger")
        btn_clear_log.clicked.connect(lambda: self.log_edit.clear())
        log_header.addStretch()
        log_header.addWidget(btn_clear_log)
        layout.addLayout(log_header)

        self.log_edit = QTextEdit()
        self.log_edit.setReadOnly(True)
        self.log_edit.setStyleSheet(
            "font-family: 'Consolas', monospace; font-size: 12px; "
            "background-color: #0a0a0d; border: 1px solid #1e1e28; border-radius: 8px;"
        )
        layout.addWidget(self.log_edit)
        return w

    # ── Logika ───────────────────────────────────────────────────────────────

    def _apply_preset(self, preset):
        presets = {
            "Gmail":              ("smtp.gmail.com", "587"),
            "Outlook / Hotmail":  ("smtp-mail.outlook.com", "587"),
            "Yahoo":              ("smtp.mail.yahoo.com", "465"),
            "Zoho":               ("smtp.zoho.eu", "587"),
        }
        if preset in presets:
            host, port = presets[preset]
            self.smtp_host_input.setText(host)
            self.smtp_port_input.setText(port)

    def load_csv(self):
        path, _ = QFileDialog.getOpenFileName(
            self, "CSV betöltése", "", "CSV fájlok (*.csv)"
        )
        if not path:
            return
        try:
            with open(path, newline="", encoding="utf-8-sig") as f:
                reader = csv.DictReader(f)
                rows = list(reader)
            self._load_contacts(rows)
            self.statusbar.showMessage(f"✓ {len(rows)} kontakt betöltve: {path}")
        except Exception as e:
            QMessageBox.critical(self, "CSV hiba", str(e))

    def load_xlsx(self):
        if not EXCEL_SUPPORT:
            QMessageBox.warning(self, "Hiányzó csomag", "pip install openpyxl")
            return
        path, _ = QFileDialog.getOpenFileName(
            self, "Excel betöltése", "", "Excel fájlok (*.xlsx *.xls)"
        )
        if not path:
            return
        try:
            wb = openpyxl.load_workbook(path)
            ws = wb.active
            rows_raw = list(ws.iter_rows(values_only=True))
            if not rows_raw:
                return
            headers = [str(h).strip() if h else f"col{i}" for i, h in enumerate(rows_raw[0])]
            rows = []
            for row in rows_raw[1:]:
                rows.append({headers[i]: str(v) if v is not None else "" for i, v in enumerate(row)})
            self._load_contacts(rows)
            self.statusbar.showMessage(f"✓ {len(rows)} kontakt betöltve: {path}")
        except Exception as e:
            QMessageBox.critical(self, "Excel hiba", str(e))

    def _load_contacts(self, rows):
        self.contacts = rows
        if not rows:
            return
        headers = list(rows[0].keys())
        self.contact_table.setColumnCount(len(headers) + 1)
        self.contact_table.setHorizontalHeaderLabels(headers + ["Státusz"])
        self.contact_table.setRowCount(len(rows))
        for i, row in enumerate(rows):
            for j, key in enumerate(headers):
                item = QTableWidgetItem(str(row.get(key, "")))
                item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.contact_table.setItem(i, j, item)
            status_item = QTableWidgetItem("–")
            status_item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
            self.contact_table.setItem(i, len(headers), status_item)
        self.contact_count.setText(f"{len(rows)} kontakt")

    def clear_contacts(self):
        self.contacts = []
        self.contact_table.setRowCount(0)
        self.contact_table.setColumnCount(0)
        self.contact_count.setText("0 kontakt")

    def test_smtp(self):
        cfg = self._get_smtp_cfg()
        if not cfg["host"] or not cfg["user"] or not cfg["password"]:
            self.smtp_status.setText("⚠ Töltsd ki az összes mezőt")
            self.smtp_status.setStyleSheet("color: #fbbf24; font-size: 12px;")
            return
        self.smtp_status.setText("Kapcsolódás...")
        self.smtp_status.setStyleSheet("color: #6b6b7a; font-size: 12px;")
        QApplication.processEvents()
        try:
            if cfg["use_tls"]:
                s = smtplib.SMTP(cfg["host"], cfg["port"], timeout=8)
                s.starttls()
            else:
                s = smtplib.SMTP_SSL(cfg["host"], cfg["port"], timeout=8)
            s.login(cfg["user"], cfg["password"])
            s.quit()
            self.smtp_status.setText("✓ Kapcsolat sikeres")
            self.smtp_status.setStyleSheet("color: #34d399; font-size: 12px; font-weight: 600;")
        except Exception as e:
            self.smtp_status.setText(f"✗ {e}")
            self.smtp_status.setStyleSheet("color: #f87171; font-size: 12px;")

    def _get_smtp_cfg(self):
        return {
            "host": self.smtp_host_input.text().strip(),
            "port": int(self.smtp_port_input.text().strip() or 587),
            "user": self.smtp_user_input.text().strip(),
            "password": self.smtp_pw_input.text(),
            "from_name": self.smtp_name_input.text().strip(),
            "use_tls": self.tls_check.isChecked()
        }

    def start_send(self):
        if not self.contacts:
            QMessageBox.warning(self, "Nincs kontakt", "Tölts be egy CSV vagy Excel fájlt.")
            return
        subject = self.subject_input.text().strip()
        body = self.body_input.toPlainText().strip()
        if not subject or not body:
            QMessageBox.warning(self, "Hiányzó sablon", "Add meg a tárgyat és a szöveget.")
            return
        cfg = self._get_smtp_cfg()
        if not cfg["host"] or not cfg["user"] or not cfg["password"]:
            QMessageBox.warning(self, "SMTP hiba", "Töltsd ki az SMTP beállításokat.")
            return

        reply = QMessageBox.question(
            self, "Küldés megerősítése",
            f"{len(self.contacts)} emailt küldesz el.\nBiztosan folytatod?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No
        )
        if reply != QMessageBox.StandardButton.Yes:
            return

        self._save_state()
        self.btn_send.setVisible(False)
        self.btn_stop.setVisible(True)
        self.progress_bar.setVisible(True)
        self.progress_bar.setValue(0)
        self.tabs.setCurrentIndex(3)  # Log tab
        self.log_edit.append("─── Küldés indítva ───")

        self.send_thread = SendThread(
            contacts=self.contacts,
            subject=subject,
            body=body,
            smtp_cfg=cfg,
            delay=self.delay_spin.value()
        )
        self.send_thread.progress.connect(self._on_progress)
        self.send_thread.row_done.connect(self._on_row_done)
        self.send_thread.finished.connect(self._on_finished)
        self.send_thread.log.connect(self._on_log)
        self.send_thread.start()

    def stop_send(self):
        if self.send_thread:
            self.send_thread.stop()
        self.btn_stop.setEnabled(False)

    def _on_progress(self, val):
        self.progress_bar.setValue(val)
        self.progress_label.setText(f"{val}%")

    def _on_row_done(self, row_idx, success, msg):
        col = self.contact_table.columnCount() - 1
        item = self.contact_table.item(row_idx, col)
        if item:
            item.setText("✓" if success else "✗")
            item.setForeground(QColor("#34d399" if success else "#f87171"))

    def _on_log(self, msg):
        self.log_edit.append(msg)

    def _on_finished(self, success, fail):
        self.btn_send.setVisible(True)
        self.btn_stop.setVisible(False)
        self.btn_stop.setEnabled(True)
        self.progress_bar.setVisible(False)
        self.progress_label.setText("")
        total = success + fail
        self.log_edit.append(f"─── Kész: {success}/{total} email elküldve ───")
        self.statusbar.showMessage(f"✓ {success}/{total} elküldve · {fail} hiba")
        QMessageBox.information(
            self, "Küldés kész",
            f"✓ Sikeres: {success}\n✗ Hibás: {fail}\n\nRészletek a Log fülön."
        )

    def _restore_state(self):
        self.smtp_host_input.setText(self.cfg.get("smtp_host", ""))
        self.smtp_port_input.setText(str(self.cfg.get("smtp_port", 587)))
        self.smtp_user_input.setText(self.cfg.get("smtp_user", ""))
        self.smtp_pw_input.setText(self.cfg.get("smtp_password", ""))
        self.smtp_name_input.setText(self.cfg.get("from_name", ""))
        self.tls_check.setChecked(self.cfg.get("use_tls", True))
        self.delay_spin.setValue(self.cfg.get("delay", 2))
        self.subject_input.setText(self.cfg.get("subject", ""))
        self.body_input.setPlainText(self.cfg.get("body", ""))

    def _save_state(self):
        self.cfg.update({
            "smtp_host": self.smtp_host_input.text().strip(),
            "smtp_port": int(self.smtp_port_input.text().strip() or 587),
            "smtp_user": self.smtp_user_input.text().strip(),
            "smtp_password": self.smtp_pw_input.text(),
            "from_name": self.smtp_name_input.text().strip(),
            "use_tls": self.tls_check.isChecked(),
            "delay": self.delay_spin.value(),
            "subject": self.subject_input.text(),
            "body": self.body_input.toPlainText()
        })
        save_config(self.cfg)

    def closeEvent(self, event):
        self._save_state()
        super().closeEvent(event)


# ── Entry point ──────────────────────────────────────────────────────────────

if __name__ == "__main__":
    app = QApplication(sys.argv)
    app.setApplicationName("Email Sender")
    app.setOrganizationName("wellcosta-dev")
    window = EmailSender()
    window.show()
    sys.exit(app.exec())