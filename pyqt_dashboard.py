"""PyQt6 desktop dashboard for the Community Service Awards system."""

import csv
import html
import json
import math
import re
import signal
import tempfile
import uuid
from copy import deepcopy
from collections import Counter, defaultdict
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from openpyxl import Workbook
from PyQt6.QtCore import QItemSelectionModel, QThread, QTimer, QUrl, Qt, pyqtSignal
from PyQt6.QtGui import QAction, QColor, QIcon
from PyQt6.QtWidgets import (
    QApplication, QCheckBox, QComboBox, QDialog, QFileDialog, QFormLayout, QInputDialog,
    QDoubleSpinBox, QGridLayout, QGroupBox, QHBoxLayout, QLabel, QLineEdit, QMainWindow,
    QMenu, QMessageBox, QProgressBar, QPushButton, QPlainTextEdit, QSpinBox, QSplitter, QTabWidget,
    QSystemTrayIcon, QTableWidget, QTableWidgetItem, QToolButton, QVBoxLayout,
    QWidget, QDialogButtonBox,
)
from PyQt6.QtGui import QDesktopServices
from sqlalchemy.orm import selectinload

from award_engine import AWARD_ORDER, calculate_awards
from config import (AWARD_MESSAGE_FILE, DASHBOARD_DEFAULT_HEIGHT, DASHBOARD_DEFAULT_WIDTH,
                    DASHBOARD_MINIMUM_WIDTH,
                    EXPORT_DIRECTORY, FILE_PRODUCER, FILE_PUBLISHER, OWL_TOP_PERCENTAGE,
                    SMTP_PASSWORD, SMTP_PORT,
                    SMTP_SERVER, SMTP_TIMEOUT, SMTP_USE_SSL, SMTP_USE_TLS, SENDER_EMAIL,
                    SMTP_USERNAME, WEB_RESOURCES_FILE, GOOGLE_SHEET_URL,
                    GOOGLE_STUDENT_HOURS_FORM_URL, GOOGLE_STUDENT_DATA_SHEET_URL,
                    MICROSOFT_COUNSELOR_FORM_FILL_URL, MICROSOFT_COUNSELOR_FORM_PREFILL_URL,
                    STUDENT_HOURS_FORM_URL,
                    STUDENT_HOURS_WORKBOOK_URL)
from database import (
    AwardOverride, PinHistory, SessionLocal, Student, Submission,
    export_database_backup, restore_database_backup,
)
from document_templates import (
    DOCUMENT_PARAMETER_KEYS, document_text,
    load_document_settings, save_document_settings,
)
from email_dispatcher import (build_counselor_google_form_url, generate_counselor_token,
                              build_counselor_microsoft_form_url, send_email,
                              test_smtp_connection)
from importer import (
    active_graduation_years, current_academic_year, import_counselor_form_responses, import_form_responses,
    import_counselor_form_response_rows, import_form_response_rows, import_student_award_history,
    import_student_directory, is_student_award_history_file, rollover_students,
)
from mailsend import (
    acquire_interactive_token, get_signed_in_email, plain_text_to_html, render_word_invitation,
    send_graph_email, sign_out_account, send_word_invitation, word_attachment_name,
)
from ms_cloud_sync import WORKBOOK_SCOPES, read_worksheet_rows
from web_server import LANPortal, local_ip_addresses


LOGO_PATH = Path(__file__).resolve().parent / "data" / "logo.jpg"


class GradeDialog(QDialog):
    def __init__(self, parent, title):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.checks = []
        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("Choose the grade levels to include:"))
        for grade in (9, 10, 11, 12):
            check = QCheckBox(f"Grade {grade}")
            check.setChecked(True)
            self.checks.append(check)
            layout.addWidget(check)
        buttons = QHBoxLayout()
        export = QPushButton("Use Selected Grades")
        export.clicked.connect(self.accept)
        cancel = QPushButton("Cancel")
        cancel.clicked.connect(self.reject)
        buttons.addWidget(cancel)
        buttons.addWidget(export)
        layout.addLayout(buttons)

    def grades(self):
        return {check.text().split()[-1] for check in self.checks if check.isChecked()}


def pin_history_matrix(students):
    students = [student for student in students if student.pin_history]
    academic_years = sorted({
        record.academic_year
        for student in students
        for record in student.pin_history
    })
    headers = ["Email", "Student ID", "Full Name", "Grade"]
    headers.extend(f"{year or 'Unassigned Year'} Pin" for year in academic_years)
    headers.extend(["Owl Write-up", "Requested"])

    rows = []
    for student in students:
        awards_by_year = defaultdict(list)
        owl_records = []
        for record in student.pin_history:
            if record.pin_awarded == "Owl":
                owl_records.append(record)
            awards_by_year[record.academic_year].append(record.pin_awarded)
        values = [student.email, student.student_id or "", student.full_name, student.grade_level or ""]
        for year in academic_years:
            values.append(" + ".join(dict.fromkeys(awards_by_year[year])))
        values.extend([
            "Received" if any(record.owl_writeup for record in owl_records) else ("Pending" if owl_records else "-"),
            "Yes" if any(record.owl_requested for record in owl_records) else "No",
        ])
        rows.append(values)
    return headers, rows


class CollapsibleSection(QWidget):
    def __init__(self, title, parent=None, expanded=True):
        super().__init__(parent)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        self.toggle = QToolButton()
        self.toggle.setText(title)
        self.toggle.setToolButtonStyle(Qt.ToolButtonStyle.ToolButtonTextBesideIcon)
        self.toggle.setArrowType(Qt.ArrowType.DownArrow if expanded else Qt.ArrowType.RightArrow)
        self.toggle.setCheckable(True)
        self.toggle.setChecked(expanded)
        self.toggle.clicked.connect(self._toggle_content)
        layout.addWidget(self.toggle)
        self.content = QWidget()
        self.content.setVisible(expanded)
        layout.addWidget(self.content)

    def _toggle_content(self, expanded):
        self.content.setVisible(expanded)
        self.toggle.setArrowType(Qt.ArrowType.DownArrow if expanded else Qt.ArrowType.RightArrow)


class SMTPSettingsDialog(QDialog):
    def __init__(self, parent, settings):
        super().__init__(parent)
        self.setWindowTitle("SMTP Account Settings")
        self.setMinimumWidth(520)
        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.server = QLineEdit(settings["server"])
        self.port = QSpinBox()
        self.port.setRange(1, 65535)
        self.port.setValue(int(settings["port"]))
        self.username = QLineEdit(settings["username"])
        self.password = QLineEdit(settings["password"])
        self.password.setEchoMode(QLineEdit.EchoMode.Password)
        self.from_email = QLineEdit(settings["from_email"])
        self.timeout = QSpinBox()
        self.timeout.setRange(1, 300)
        self.timeout.setValue(int(settings["timeout"]))
        self.use_tls = QCheckBox("Use STARTTLS")
        self.use_tls.setChecked(settings["use_tls"])
        self.use_ssl = QCheckBox("Use SSL")
        self.use_ssl.setChecked(settings["use_ssl"])
        form.addRow("SMTP server", self.server)
        form.addRow("SMTP port", self.port)
        form.addRow("Username", self.username)
        form.addRow("Password", self.password)
        form.addRow("From address", self.from_email)
        form.addRow("Timeout (seconds)", self.timeout)
        security = QHBoxLayout()
        security.addWidget(self.use_tls)
        security.addWidget(self.use_ssl)
        security.addStretch()
        form.addRow("Security", security)
        layout.addLayout(form)
        actions = QHBoxLayout()
        test = QPushButton("Test SMTP Connection")
        test.clicked.connect(lambda _checked=False: parent.test_smtp(self.smtp_settings(), self))
        actions.addWidget(test)
        actions.addStretch()
        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Cancel
        )
        buttons.accepted.connect(self.accept)
        buttons.rejected.connect(self.reject)
        actions.addWidget(buttons)
        layout.addLayout(actions)

    def smtp_settings(self):
        return {
            "server": self.server.text().strip(),
            "port": self.port.value(),
            "username": self.username.text().strip(),
            "password": self.password.text(),
            "from_email": self.from_email.text().strip(),
            "use_tls": self.use_tls.isChecked(),
            "use_ssl": self.use_ssl.isChecked(),
            "timeout": self.timeout.value(),
        }


class EmailComposerDialog(QDialog):
    def __init__(self, parent, title, rows, recipient_field, subject, body, smtp_settings):
        super().__init__(parent)
        self.setWindowTitle(title)
        self.resize(820, 700)
        self.rows = rows
        self.smtp_settings = smtp_settings
        self.fields = sorted({key for row in rows for key in row})
        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.recipient = QComboBox()
        self.recipient.addItems(self.fields)
        if recipient_field in self.fields:
            self.recipient.setCurrentText(recipient_field)
        self.subject = QLineEdit(subject)
        self.body = QPlainTextEdit()
        self.body.setPlainText(body)
        self.preview_row = QComboBox()
        self.preview_row.addItems([self._label(row) for row in rows])
        form.addRow("Recipient column", self.recipient)
        form.addRow("Subject template", self.subject)
        form.addRow("Preview row", self.preview_row)
        layout.addLayout(form)
        layout.addWidget(QLabel("Message template. Use {column_name} tokens from the recipient data."))
        layout.addWidget(self.body, 1)
        preview_group = QGroupBox("Rendered email preview")
        preview_layout = QVBoxLayout(preview_group)
        self.preview = QPlainTextEdit()
        self.preview.setReadOnly(True)
        preview_layout.addWidget(self.preview)
        layout.addWidget(preview_group, 1)
        buttons = QDialogButtonBox()
        send = buttons.addButton("Send to All", QDialogButtonBox.ButtonRole.AcceptRole)
        cancel = buttons.addButton("Cancel", QDialogButtonBox.ButtonRole.RejectRole)
        send.clicked.connect(self.send_all)
        cancel.clicked.connect(self.reject)
        layout.addWidget(buttons)
        self.recipient.currentTextChanged.connect(self.update_preview)
        self.subject.textChanged.connect(self.update_preview)
        self.body.textChanged.connect(self.update_preview)
        self.preview_row.currentIndexChanged.connect(self.update_preview)
        self.update_preview()

    @staticmethod
    def _label(row):
        return f"{row.get('student_name') or row.get('recipient_email') or 'Unnamed'} <{row.get('recipient_email', '')}>"

    @staticmethod
    def _render(template, row):
        return re.sub(r"\{([^{}]+)\}", lambda match: str(row.get(match.group(1), "")), template)

    def update_preview(self):
        if not self.rows:
            self.preview.setPlainText("No rows are available for this send.")
            return
        row = self.rows[self.preview_row.currentIndex()]
        recipient = self._render("{" + self.recipient.currentText() + "}", row).strip()
        subject = self._render(self.subject.text(), row)
        body = self._render(self.body.toPlainText(), row)
        self.preview.setPlainText(f"To: {recipient}\nSubject: {subject}\n\n{body}")

    def send_all(self):
        recipient_field = self.recipient.currentText()
        used_parameters = set(re.findall(r"\{([^{}]+)\}", self.body.toPlainText())) & set(DOCUMENT_PARAMETER_KEYS)
        missing_parameters = sorted(
            key for key in used_parameters
            if any(not str(row.get(key, "")).strip() for row in self.rows)
        )
        if missing_parameters:
            QMessageBox.warning(
                self, "Invitation details missing",
                "Complete these fields in Document Settings before sending: " + ", ".join(missing_parameters),
            )
            return
        rendered = []
        for row in self.rows:
            recipient = str(row.get(recipient_field, "")).strip()
            if not recipient:
                continue
            rendered.append((recipient, self._render(self.subject.text(), row), self._render(self.body.toPlainText(), row)))
        if not rendered:
            QMessageBox.warning(self, "No recipients", f"No rows contain a value in '{recipient_field}'.")
            return
        answer = QMessageBox.question(self, "Confirm send", f"Send {len(rendered)} email(s) now?")
        if answer != QMessageBox.StandardButton.Yes:
            return
        failures = []
        for recipient, subject, body in rendered:
            try:
                send_email(recipient, subject, body, settings=self.smtp_settings)
            except Exception as error:
                failures.append(f"{recipient}: {error}")
        if failures:
            QMessageBox.critical(self, "Send completed with errors", "\n".join(failures[:10]))
        else:
            QMessageBox.information(self, "Send complete", f"Sent {len(rendered)} email(s).")
            self.accept()


class GraphMailSendWorker(QThread):
    authentication_status = pyqtSignal(str)
    account_authenticated = pyqtSignal(str)
    progress = pyqtSignal(int, int, str)
    completed = pyqtSignal(int, int, str)

    def __init__(self, rows, template_path, subject_template, invitation_label, body_template="", parent=None):
        super().__init__(parent)
        self.rows = rows
        self.template_path = template_path
        self.subject_template = subject_template
        self.invitation_label = invitation_label
        self.body_template = body_template

    def run(self):
        sent = 0
        failures = []
        try:
            self.authentication_status.emit("Checking Microsoft sign-in; a browser will open if needed...")
            access_token = acquire_interactive_token()
            self.account_authenticated.emit(get_signed_in_email() or "")
        except Exception as error:
            self.completed.emit(0, len(self.rows), f"Microsoft sign-in failed: {error}")
            return

        for index, row in enumerate(self.rows, start=1):
            name = row.get("student_name") or row.get("recipient_email") or "Student"
            try:
                subject = EmailComposerDialog._render(self.subject_template, row)
                if self.template_path:
                    document_bytes = render_word_invitation(self.template_path, row)
                    send_word_invitation(
                        access_token,
                        str(row["recipient_email"]).strip(),
                        str(row.get("parent_email") or "").strip(),
                        subject,
                        name,
                        word_attachment_name(name, row.get("student_id", "")),
                        document_bytes,
                    )
                else:
                    body = EmailComposerDialog._render(self.body_template, row)
                    send_graph_email(
                        access_token,
                        str(row["recipient_email"]).strip(),
                        str(row.get("parent_email") or "").strip(),
                        subject,
                        plain_text_to_html(body),
                    )
                sent += 1
                message = f"Sent: {name} <{row['recipient_email']}>"
            except Exception as error:
                message = f"Failed: {name} <{row.get('recipient_email', '')}>: {error}"
                failures.append(message)
            self.progress.emit(index, len(self.rows), message)

        summary = f"{self.invitation_label}: {sent} of {len(self.rows)} emails sent."
        if failures:
            summary += "\n\n" + "\n".join(failures[:10])
            if len(failures) > 10:
                summary += f"\n...and {len(failures) - 10} more failures."
        self.completed.emit(sent, len(self.rows), summary)


class MSCloudSyncWorker(QThread):
    completed = pyqtSignal(int, int, str)

    def __init__(self, workbook_url, parent=None):
        super().__init__(parent)
        self.workbook_url = workbook_url

    def run(self):
        try:
            access_token = acquire_interactive_token(WORKBOOK_SCOPES)
            rows = read_worksheet_rows(self.workbook_url, access_token, worksheet_name="Sheet2")
            imported = import_form_response_rows(rows, skip_existing_upload_urls=True)
            self.completed.emit(imported, len(rows), "")
        except Exception as error:
            self.completed.emit(0, 0, str(error))


class MSCounselorSyncWorker(QThread):
    completed = pyqtSignal(int, int, str)

    def __init__(self, workbook_url, parent=None):
        super().__init__(parent)
        self.workbook_url = workbook_url

    def run(self):
        try:
            access_token = acquire_interactive_token(WORKBOOK_SCOPES)
            rows = read_worksheet_rows(self.workbook_url, access_token, worksheet_name="Sheet1")
            imported = import_counselor_form_response_rows(rows, require_token=True)
            self.completed.emit(imported, len(rows), "")
        except Exception as error:
            self.completed.emit(0, 0, str(error))


class GraphSendDialog(QDialog):
    def __init__(self, parent, rows, subject_template, invitation_label, template_path=None, body_template=""):
        super().__init__(parent)
        self.setWindowTitle(f"Preview and send: {invitation_label}")
        self.resize(760, 650)
        self.rows = rows
        self.subject_template = subject_template
        self.invitation_label = invitation_label
        self.template_path = template_path
        self.body_template = body_template
        self.send_rows = []
        self.send_mode = ""

        layout = QVBoxLayout(self)
        form = QFormLayout()
        self.preview_recipient = QComboBox()
        self.preview_recipient.addItems([
            f"{row.get('student_name') or row.get('recipient_email')} <{row.get('recipient_email', '')}>"
            for row in rows
        ])
        self.to_address = QLineEdit(str(rows[0].get("recipient_email", "")))
        self.parent_address = QLineEdit(str(rows[0].get("parent_email", "") or ""))
        self.parent_address.setReadOnly(True)
        self.cc_parent = QCheckBox("CC parent email where available")
        self.cc_parent.setChecked(False)
        self.subject_preview = QLineEdit()
        self.subject_preview.setReadOnly(True)
        form.addRow("Preview student", self.preview_recipient)
        form.addRow("To address for test", self.to_address)
        form.addRow("Parent email", self.parent_address)
        form.addRow("CC parent on send", self.cc_parent)
        form.addRow("Subject preview", self.subject_preview)
        layout.addLayout(form)

        preview_group = QGroupBox("Individualized email preview")
        preview_layout = QVBoxLayout(preview_group)
        self.email_preview = QPlainTextEdit()
        self.email_preview.setReadOnly(True)
        preview_layout.addWidget(self.email_preview)
        layout.addWidget(preview_group, 1)

        buttons = QDialogButtonBox()
        self.open_word_button = buttons.addButton(
            "Open Full Word Preview", QDialogButtonBox.ButtonRole.ActionRole
        )
        self.test_send_button = buttons.addButton(
            "Send Test to Address", QDialogButtonBox.ButtonRole.ActionRole
        )
        self.send_all_button = buttons.addButton(
            f"Send All ({len(rows)})", QDialogButtonBox.ButtonRole.AcceptRole
        )
        cancel = buttons.addButton(QDialogButtonBox.StandardButton.Cancel)
        self.open_word_button.setEnabled(template_path is not None)
        self.open_word_button.clicked.connect(self.open_word_preview)
        self.test_send_button.clicked.connect(self.send_test)
        self.send_all_button.clicked.connect(self.send_all)
        cancel.clicked.connect(self.reject)
        layout.addWidget(buttons)

        self.preview_recipient.currentIndexChanged.connect(self.change_preview_recipient)
        self.cc_parent.toggled.connect(self.update_preview)
        self.to_address.textChanged.connect(self.update_preview)
        self.update_preview()

    def selected_row(self):
        return self.rows[self.preview_recipient.currentIndex()]

    def change_preview_recipient(self):
        self.to_address.setText(str(self.selected_row().get("recipient_email", "")))
        self.update_preview()

    def update_preview(self):
        row = self.selected_row()
        self.parent_address.setText(str(row.get("parent_email", "") or ""))
        subject = EmailComposerDialog._render(self.subject_template, row)
        self.subject_preview.setText(subject)
        recipient = self.to_address.text().strip()
        parent = str(row.get("parent_email", "") or "").strip() if self.cc_parent.isChecked() else ""
        if self.template_path:
            letter = EmailComposerDialog._render(document_text(self.template_path), row)
            body = letter
        else:
            body = EmailComposerDialog._render(self.body_template, row)
        self.email_preview.setPlainText(
            f"To: {recipient}\nCC: {parent or 'None'}\nSubject: {subject}\n\n{body}"
        )

    def _prepared_rows(self, is_test):
        if is_test:
            address = self.to_address.text().strip()
            if not re.fullmatch(r"[^@\s]+@[^@\s]+\.[^@\s]+", address):
                QMessageBox.warning(self, "Invalid test address", "Enter a valid To email address for the test message.")
                return None
            source = self.selected_row()
            rows = [dict(source, recipient_email=address)]
        else:
            rows = [dict(row) for row in self.rows]
        for row in rows:
            if "@" not in str(row.get("recipient_email", "")):
                QMessageBox.warning(self, "Invalid recipient", "Every To address must be a valid email address.")
                return None
            if not self.cc_parent.isChecked():
                row["parent_email"] = ""
        return rows

    def send_test(self):
        rows = self._prepared_rows(is_test=True)
        if rows is None:
            return
        self.send_rows = rows
        self.send_mode = "test"
        self.accept()

    def send_all(self):
        rows = self._prepared_rows(is_test=False)
        if rows is None:
            return
        self.send_rows = rows
        self.send_mode = "all"
        self.accept()

    def open_word_preview(self):
        if self.template_path is None:
            return
        row = self.selected_row()
        try:
            document_bytes = render_word_invitation(self.template_path, row)
            preview_directory = Path(tempfile.gettempdir()) / "csa_graph_word_previews"
            preview_directory.mkdir(parents=True, exist_ok=True)
            filename = word_attachment_name(row.get("student_name", "Student"), row.get("student_id", ""))
            preview_path = preview_directory / f"{uuid.uuid4().hex}_{filename}"
            preview_path.write_bytes(document_bytes)
            if not QDesktopServices.openUrl(QUrl.fromLocalFile(str(preview_path.resolve()))):
                raise OSError(f"Could not open Word preview: {preview_path}")
        except (OSError, ValueError) as error:
            QMessageBox.critical(self, "Word preview failed", str(error))


class CSADashboard(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("CSA Management System - Montclair Public Schools")
        self.summaries = []
        self._overview_checked_student_ids = set()
        self.rubric_percentage = float(OWL_TOP_PERCENTAGE)
        self.document_settings = load_document_settings()
        self._document_settings_save_timer = QTimer(self)
        self._document_settings_save_timer.setSingleShot(True)
        self._document_settings_save_timer.setInterval(500)
        self._document_settings_save_timer.timeout.connect(self._persist_document_settings)
        self._launch_size_applied = False
        self.portal = LANPortal()
        self._last_portal_activity = None
        self.tray_icon = QSystemTrayIcon(self)
        self.tray_icon.setIcon(QIcon(str(LOGO_PATH)))
        self.tray_icon.setToolTip("CSA Management System")
        self.tray_menu = QMenu(self)
        self.tray_open_action = self.tray_menu.addAction("Open CSA Awards")
        self.tray_open_action.triggered.connect(self._show_dashboard)
        self.tray_about_action = self.tray_menu.addAction("About")
        self.tray_about_action.triggered.connect(self.show_about)
        self.tray_menu.addSeparator()
        self.tray_close_action = self.tray_menu.addAction("Close CSA Awards")
        self.tray_close_action.triggered.connect(self.close)
        self.tray_icon.setContextMenu(self.tray_menu)
        self.tray_icon.setVisible(QSystemTrayIcon.isSystemTrayAvailable())
        self._build_ui()
        available_height = QApplication.primaryScreen().availableGeometry().height()
        self._launch_height = min(DASHBOARD_DEFAULT_HEIGHT, max(300, available_height - 40))
        self.setMinimumHeight(self._launch_height)
        self.setMinimumWidth(DASHBOARD_MINIMUM_WIDTH)
        self.resize(DASHBOARD_DEFAULT_WIDTH, self._launch_height)
        self.refresh_all()
        self._sync_timer = QTimer(self)
        self._sync_timer.setInterval(2000)
        self._sync_timer.timeout.connect(self._refresh_background_state)
        self._sync_timer.start()

    def _notify_desktop(self, title, message):
        if self.tray_icon.isVisible():
            self.tray_icon.showMessage(
                title,
                message,
                QSystemTrayIcon.MessageIcon.Information,
                10000,
            )

    def _show_dashboard(self):
        self.showNormal()
        self.raise_()
        self.activateWindow()

    def _refresh_background_state(self):
        self.refresh_all()
        if not self.portal.activity:
            return
        latest = self.portal.activity[0]
        signature = (latest["time"], latest["actor"], latest["action"], latest["student"])
        if signature != self._last_portal_activity:
            self._last_portal_activity = signature
            self._notify_desktop(
                "CSA portal update",
                f"{latest['actor']}: {latest['action']} ({latest['student']})",
            )

    def showEvent(self, event):
        super().showEvent(event)
        if not self._launch_size_applied:
            QTimer.singleShot(0, lambda: QTimer.singleShot(0, self._apply_launch_size))

    def _apply_launch_size(self):
        if not self._launch_size_applied:
            self.resize(DASHBOARD_DEFAULT_WIDTH, self._launch_height)
            self._launch_size_applied = True

    def _build_ui(self):
        self.setStyleSheet("""
            QMainWindow, QWidget { background: #eef2f5; color: #17202a; }
            QLabel { background: #e7edf1; padding: 4px; margin: -4px; }
            QGroupBox { background: white; border: 1px solid #c8d3dc; border-radius: 4px; margin-top: 12px; padding: 12px; }
            QGroupBox::title { subcontrol-origin: margin; left: 10px; padding: 0 4px; font-weight: bold; color: #183b56; }
            QPushButton { background: #2f6f9f; color: white; border: 0; padding: 6px 8px; min-height: 28px; font-size: 11px; border-radius: 3px; }
            QPushButton:hover { background: #4b91c1; }
            QLineEdit, QPlainTextEdit, QComboBox, QSpinBox, QDoubleSpinBox { background: white; color: #17202a; border: 1px solid #aebdca; padding: 5px; }
            QTabWidget::pane { border: 1px solid #c8d3dc; background: #eef2f5; }
            QTabBar::tab { background: #d6e0e7; padding: 10px 18px; margin-right: 2px; }
            QTabBar::tab:selected { background: #2f6f9f; color: white; }
            QHeaderView::section { background: #d6e0e7; color: #17202a; padding: 7px; font-weight: bold; border: 0; }
            QTableWidget { background: white; alternate-background-color: #f6f9fb; gridline-color: #d7e0e8; }
        """)
        central = QWidget()
        root = QVBoxLayout(central)
        header = QWidget()
        header.setStyleSheet("background:#183b56;")
        header_layout = QHBoxLayout(header)
        header_layout.setContentsMargins(16, 8, 12, 8)
        title = QLabel("CSA Management System  |  Montclair Public Schools")
        title.setStyleSheet("color:white; font-size:22px; font-weight:bold;")
        header_layout.addWidget(title)
        header_layout.addStretch()
        about_button = QPushButton("About")
        about_button.setStyleSheet("QPushButton { background:#315d7c; color:white; border:1px solid #9bc1d8; padding:7px 14px; border-radius:4px; } QPushButton:hover { background:#467d9e; }")
        about_button.clicked.connect(self.show_about)
        header_layout.addWidget(about_button)
        resources_button = QPushButton("Web Resources")
        resources_button.setStyleSheet("QPushButton { background:#39765f; color:white; border:1px solid #a8dec3; padding:7px 14px; border-radius:4px; } QPushButton:hover { background:#4d9477; }")
        resources_button.clicked.connect(self.show_web_resources)
        header_layout.addWidget(resources_button)
        root.addWidget(header)
        self.tabs = QTabWidget()
        self.tabs.addTab(self._imports_tab(), "1. Data Imports")
        self.tabs.addTab(self._overview_tab(), "2. Student Overview")
        self.tabs.addTab(self._history_tab(), "3. Pin History")
        self.tabs.addTab(self._counselor_tab(), "4. Counselor Owl Hub")
        self.tabs.addTab(self._stats_tab(), "5. Award Stats")
        self.tabs.addTab(self._email_tab(), "6. Email Center")
        self.tabs.addTab(self._document_settings_tab(), "7. Document Settings")
        root.addWidget(self.tabs)
        self.status = QLabel("SQLite database")
        root.addWidget(self.status)
        self.setCentralWidget(central)

        refresh_action = QAction("Refresh", self)
        refresh_action.triggered.connect(self.refresh_all)
        self.menuBar().addAction(refresh_action)

    def show_about(self):
        dialog = QDialog(self)
        dialog.setWindowTitle("About MPS CSA Email Blast Manager")
        dialog.setMinimumWidth(560)
        layout = QVBoxLayout(dialog)
        about = QLabel(
            "<h2>MPS CSA Email Blast Manager</h2>"
            "<p><b>Developer:</b> Rayan Nasir "
            "(<a href='https://github.com/usrr961'>@usrr961</a>)</p>"
            "<p><b>Version:</b> 2.4.0</p>"
            "<p>Automated utility built to streamline and manage individualized school "
            "email blasts for Community Service Awards (CSA). Dynamically syncs high "
            "school student directories and manages custom communications.</p>"
            "<hr>"
            "<p><b>CSA Google Sheet:</b><br>"
            f"<a href='{html.escape(GOOGLE_SHEET_URL, quote=True)}'>"
            "Open the Community Service Awards Google Sheet</a></p>"
        )
        about.setOpenExternalLinks(False)
        about.linkActivated.connect(lambda url: QDesktopServices.openUrl(QUrl(url)) )
        about.setWordWrap(True)
        layout.addWidget(about)
        data_actions = QGroupBox("Database Data")
        data_layout = QVBoxLayout(data_actions)
        data_layout.addWidget(QLabel("Use these actions to reset the local database or restore the sample dataset included with the application."))
        data_buttons = QHBoxLayout()
        data_buttons.addWidget(self._button("Clear All Student Data", self.clear_database))
        data_buttons.addWidget(self._button("Load Current Sample Data", self.load_sample_data))
        data_layout.addLayout(data_buttons)
        layout.addWidget(data_actions)
        close_button = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        close_button.rejected.connect(dialog.reject)
        layout.addWidget(close_button)
        dialog.exec()

    def clear_database(self):
        answer = QMessageBox.warning(
            self,
            "Clear database",
            "This permanently deletes all students, service submissions, and pin history from the local database. Continue?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        session = SessionLocal()
        try:
            submission_count = session.query(Submission).delete(synchronize_session=False)
            pin_count = session.query(PinHistory).delete(synchronize_session=False)
            session.query(AwardOverride).delete(synchronize_session=False)
            student_count = session.query(Student).delete(synchronize_session=False)
            session.commit()
        except Exception as error:
            session.rollback()
            QMessageBox.critical(self, "Clear failed", str(error))
            return
        finally:
            session.close()
        self.refresh_all()
        QMessageBox.information(self, "Database cleared", f"Deleted {student_count} students, {submission_count} submissions, and {pin_count} pin records.")

    def load_sample_data(self):
        answer = QMessageBox.warning(
            self,
            "Load sample data",
            "This replaces all current local database data with the sample dataset included with the application. Continue?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        data_directory = Path(__file__).resolve().parent / "data"
        roster_path = data_directory / "sample_roster.csv"
        hours_path = data_directory / "sample_form_responses.csv"
        counselor_path = data_directory / "sample_counselor_form_responses.csv"
        session = SessionLocal()
        try:
            session.query(Submission).delete(synchronize_session=False)
            session.query(PinHistory).delete(synchronize_session=False)
            session.query(AwardOverride).delete(synchronize_session=False)
            session.query(Student).delete(synchronize_session=False)
            session.commit()
            roster_count = import_student_directory(roster_path, session=session)
            session.flush()
            hours_count = import_form_responses(hours_path, session=session)
            counselor_count = import_counselor_form_responses(
                counselor_path, session=session, require_token=False
            )
            session.commit()
        except Exception as error:
            session.rollback()
            QMessageBox.critical(self, "Sample load failed", str(error))
            return
        finally:
            session.close()
        self.refresh_all()
        QMessageBox.information(self, "Sample data loaded", f"Loaded {roster_count} roster records, {hours_count} service submissions, and {counselor_count} counselor responses.")

    def show_web_resources(self):
        dialog = QDialog(self)
        dialog.setWindowTitle("CSA Web Resources")
        dialog.setMinimumWidth(700)
        layout = QVBoxLayout(dialog)

        portal_group = QGroupBox("Shared Student Portal")
        portal_layout = QVBoxLayout(portal_group)
        description = QLabel("Start a shared web portal for devices connected to the same Wi-Fi network.")
        description.setWordWrap(True)
        portal_layout.addWidget(description)

        portal_settings = QFormLayout()
        portal_pin = QLineEdit(self.portal.pin)
        portal_pin.setEchoMode(QLineEdit.EchoMode.Password)
        portal_pin.setMaxLength(64)
        portal_settings.addRow("Portal password", portal_pin)
        portal_layout.addLayout(portal_settings)

        link_row = QHBoxLayout()
        portal_link = QLineEdit()
        portal_link.setReadOnly(True)
        copy_link = QPushButton("Copy Link")
        copy_link.setEnabled(False)
        link_row.addWidget(portal_link, 1)
        link_row.addWidget(copy_link)
        portal_layout.addLayout(link_row)

        pin_row = QHBoxLayout()
        portal_pin_display = QLineEdit()
        portal_pin_display.setReadOnly(True)
        copy_pin = QPushButton("Copy Password")
        copy_pin.setEnabled(False)
        pin_row.addWidget(portal_pin_display, 1)
        pin_row.addWidget(copy_pin)
        portal_layout.addLayout(pin_row)

        portal_toggle = QPushButton("Stop Shared Portal" if self.portal.server else "Start Shared Portal")
        portal_layout.addWidget(portal_toggle)

        def update_portal_details():
            if self.portal.server:
                addresses = local_ip_addresses()
                url = f"http://{addresses[0]}:{self.portal.port}" if addresses else f"http://localhost:{self.portal.port}"
                portal_link.setText(url)
                copy_link.setEnabled(True)
                portal_pin_display.setText(self.portal.pin)
                copy_pin.setEnabled(True)
                portal_toggle.setText("Stop Shared Portal")
            else:
                portal_link.clear()
                portal_link.setPlaceholderText("Start the portal to generate a link")
                copy_link.setEnabled(False)
                portal_pin_display.clear()
                portal_pin_display.setPlaceholderText("Portal password")
                copy_pin.setEnabled(False)
                portal_toggle.setText("Start Shared Portal")

        def save_pin():
            try:
                self.portal.set_pin(portal_pin.text())
                if self.portal.server:
                    update_portal_details()
                return True
            except ValueError as error:
                QMessageBox.warning(dialog, "Portal Password", str(error))
                return False

        def toggle_from_modal():
            portal_toggle.setEnabled(False)
            try:
                if self.portal.server:
                    self.portal.stop()
                else:
                    if not save_pin():
                        return
                    self.portal.start()
            except Exception as error:
                QMessageBox.critical(dialog, "Shared Portal Error", str(error))
            finally:
                update_portal_details()
                portal_toggle.setEnabled(True)

        portal_toggle.clicked.connect(toggle_from_modal)
        portal_pin.editingFinished.connect(save_pin)
        copy_link.clicked.connect(lambda: QApplication.clipboard().setText(portal_link.text()))
        copy_pin.clicked.connect(lambda: QApplication.clipboard().setText(portal_pin_display.text()))
        update_portal_details()
        layout.addWidget(portal_group)

        export_group = QGroupBox("Desktop File Exports")
        export_layout = QGridLayout(export_group)
        export_layout.addWidget(self._button("Counselor Word + Excel", self.export_counselor_mail_merge), 0, 0)
        export_layout.addWidget(self._button("Student Word + Excel", self.export_student_mail_merge), 0, 1)
        export_layout.addWidget(self._button("Senior Word + Excel", self.export_senior_mail_merge), 0, 2)
        export_layout.addWidget(self._button("Student Awards CSV", self.export_awards), 1, 0)
        export_layout.addWidget(self._button("Counselor Autocrat CSV", self.export_counselor), 1, 1)
        export_layout.addWidget(self._button("Owl Rubric CSV", self.export_rubric), 1, 2)
        export_layout.addWidget(self._button("Pin History CSV", self.export_history), 2, 0)
        layout.addWidget(export_group)

        layout.addWidget(QLabel("Open a configured CSA web resource:"))
        try:
            resources = json.loads(Path(WEB_RESOURCES_FILE).read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError) as error:
            layout.addWidget(QLabel(f"Could not load web resources: {error}"))
            resources = {}
        for label, url in resources.items():
            link = QLabel(f"<a href='{url}'>{label}</a>")
            link.setOpenExternalLinks(False)
            link.linkActivated.connect(lambda clicked_url: QDesktopServices.openUrl(QUrl(clicked_url)))
            link.setStyleSheet("QLabel { background:white; border:1px solid #b7c9d5; padding:10px; color:#1c5d8a; }")
            layout.addWidget(link)
        close_button = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        close_button.rejected.connect(dialog.reject)
        layout.addWidget(close_button)
        dialog.exec()

    def _button(self, text, slot):
        button = QPushButton(text)
        button.clicked.connect(slot)
        return button

    @staticmethod
    def _web_resources():
        try:
            resources = json.loads(Path(WEB_RESOURCES_FILE).read_text(encoding="utf-8"))
            return resources if isinstance(resources, dict) else {}
        except (OSError, json.JSONDecodeError):
            return {}

    def sync_ms_workbook(self):
        workbook_url = STUDENT_HOURS_WORKBOOK_URL.strip()
        parsed_url = QUrl(workbook_url)
        if parsed_url.scheme().lower() != "https" or not parsed_url.host():
            QMessageBox.warning(self, "MS Cloud Sync", "Set a valid HTTPS workbook sharing URL in config.py.")
            return
        workers = (
            getattr(self, "ms_cloud_sync_worker", None),
            getattr(self, "ms_counselor_sync_worker", None),
        )
        if any(worker is not None and worker.isRunning() for worker in workers):
            return
        self._set_ms_import_buttons_enabled(False)
        self.status.setText("MS Cloud Sync: signing in and reading Sheet2...")
        self.ms_cloud_sync_worker = MSCloudSyncWorker(workbook_url, self)
        self.ms_cloud_sync_worker.completed.connect(self._finish_ms_cloud_sync)
        self.ms_cloud_sync_worker.start()

    def _set_ms_import_buttons_enabled(self, enabled):
        for button_name in ("ms_sync_button", "ms_counselor_sync_button", "counselor_ms_sync_button"):
            button = getattr(self, button_name, None)
            if button is not None:
                button.setEnabled(enabled)

    def _finish_ms_cloud_sync(self, imported, row_count, error):
        self._set_ms_import_buttons_enabled(True)
        if error:
            self.status.setText("MS Cloud Sync failed")
            QMessageBox.critical(self, "MS Cloud Sync failed", error)
            return
        self.refresh_all()
        message = f"Imported {imported} new service submission(s) from {row_count} Sheet2 row(s)."
        self.status.setText(message)
        QMessageBox.information(self, "MS Cloud Sync complete", message)

    def sync_ms_counselor_responses(self):
        workers = (
            getattr(self, "ms_cloud_sync_worker", None),
            getattr(self, "ms_counselor_sync_worker", None),
        )
        if any(worker is not None and worker.isRunning() for worker in workers):
            return
        self._set_ms_import_buttons_enabled(False)
        self.status.setText("Microsoft counselor sync: signing in and reading Sheet1...")
        self.ms_counselor_sync_worker = MSCounselorSyncWorker(STUDENT_HOURS_WORKBOOK_URL, self)
        self.ms_counselor_sync_worker.completed.connect(self._finish_ms_counselor_sync)
        self.ms_counselor_sync_worker.finished.connect(self._release_ms_counselor_sync_worker)
        self.ms_counselor_sync_worker.start()

    def _finish_ms_counselor_sync(self, imported, row_count, error):
        self._set_ms_import_buttons_enabled(True)
        if error:
            self.status.setText("Microsoft counselor sync failed")
            QMessageBox.critical(self, "Microsoft counselor sync failed", error)
            return
        self.refresh_all()
        message = f"Imported {imported} counselor response(s) from {row_count} Sheet1 row(s)."
        self.status.setText(message)
        QMessageBox.information(self, "Microsoft counselor sync complete", message)

    def _release_ms_counselor_sync_worker(self):
        self.ms_counselor_sync_worker = None

    def show_google_resources(self):
        dialog = QDialog(self)
        dialog.setWindowTitle("Google Forms and Sheets")
        dialog.setMinimumWidth(420)
        layout = QVBoxLayout(dialog)
        resources = (
            ("Open Student Hours Form", GOOGLE_STUDENT_HOURS_FORM_URL),
            ("Open Student Data Google Sheet", GOOGLE_STUDENT_DATA_SHEET_URL),
        )
        for label, url in resources:
            button = QPushButton(label)
            button.clicked.connect(
                lambda _checked=False, target=url: QDesktopServices.openUrl(QUrl(target))
            )
            layout.addWidget(button)
        close_button = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        close_button.rejected.connect(dialog.reject)
        layout.addWidget(close_button)
        dialog.exec()

    def _imports_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        imports = QGroupBox("Import data")
        import_layout = QGridLayout(imports)
        import_layout.addWidget(self._button("Service Hours / Pin History", self.import_hours), 0, 0)
        import_layout.addWidget(self._button("Student Roster", self.import_roster), 0, 1)
        import_layout.addWidget(self._button("Counselor Form Responses", self.import_counselor), 0, 2)
        import_layout.addWidget(QLabel("Use CSV, XLSX, or XLSM."), 1, 0, 1, 3)
        layout.addWidget(imports)

        rollover = QGroupBox("School-year rollover")
        rollover_layout = QHBoxLayout(rollover)
        rollover_button = self._button("Run Rollover", self.rollover)
        rollover_layout.addWidget(rollover_button)
        years = QLabel("Active graduation years: " + ", ".join(map(str, active_graduation_years())))
        rollover_layout.addWidget(years, 1)
        layout.addWidget(rollover)

        backup_group = QGroupBox("Full database backup")
        backup_layout = QVBoxLayout(backup_group)
        backup_note = QLabel("Export or restore the complete local dataset, including students, hours, pin history, and award overrides.")
        backup_note.setWordWrap(True)
        backup_layout.addWidget(backup_note)
        backup_buttons = QHBoxLayout()
        backup_buttons.addWidget(self._button("Export Full Backup", self.export_full_backup))
        backup_buttons.addWidget(self._button("Import Backup", self.import_full_backup))
        backup_buttons.addStretch()
        backup_layout.addLayout(backup_buttons)
        layout.addWidget(backup_group)

        resource_group = QGroupBox("Microsoft Forms and Excel")
        resource_layout = QVBoxLayout(resource_group)
        form_link = QLabel(
            f'<a href="{html.escape(STUDENT_HOURS_FORM_URL, quote=True)}">'
            "Community Service Hours Submission Form - Fill out form</a>"
        )
        form_link.setOpenExternalLinks(True)
        form_link.setWordWrap(True)

        workbook_url = STUDENT_HOURS_WORKBOOK_URL
        self.ms_workbook_link = QLabel()
        self.ms_workbook_link.setOpenExternalLinks(True)
        self.ms_workbook_link.setWordWrap(True)
        self.ms_workbook_link.setText(
            f'<a href="{html.escape(workbook_url, quote=True)}">Open Microsoft Excel workbook</a>'
        )

        links_row = QHBoxLayout()
        links_row.addWidget(form_link, 1)
        links_row.addWidget(self.ms_workbook_link, 1)
        resource_layout.addLayout(links_row)

        self.ms_sync_button = self._button("Import Hours from Excel", self.sync_ms_workbook)
        self.ms_sync_button.setToolTip(
            "Imports Sheet2 columns Student Name, Student id, Hours Submitted, and File upload URL. "
            "Sign in with a Microsoft work or school account that can access the workbook."
        )
        sync_row = QHBoxLayout()
        sync_row.addWidget(self.ms_sync_button)
        sync_row.addWidget(self._button("Google Forms & Sheet", self.show_google_resources))
        self.ms_counselor_sync_button = self._button(
            "Import Counselor Responses from Excel", self.sync_ms_counselor_responses
        )
        self.ms_counselor_sync_button.setToolTip(
            "Imports Sheet1 columns Student ID, Student Name, Owl Pin Blurb, JWT (DO NOT EDIT), and Confirm."
        )
        sync_row.addWidget(self.ms_counselor_sync_button)
        sync_row.addStretch()
        resource_layout.addLayout(sync_row)
        layout.addWidget(resource_group)

        expected = QGroupBox("Accepted columns")
        expected_text = QLabel(
            "Roster: Email required. Optional: Student ID, Full Name, Grade Level, Parent Email, Counselor Email, Graduation Year, Owl Rubric Score.\n"
            "Hours: Email, Student ID, or Student Name plus Hours Submitted; File Upload URL optional; School Year is ignored.\n"
            "Pin history: Student ID, Class Of, and Grade 09-12 Pin columns.\n"
            "Counselor forms: Student ID, Owl Pin Blurb, JWT (DO NOT EDIT), and Confirm (must include Nominate). "
            "Google CSV and Microsoft Sheet1 imports require a valid JWT."
        )
        expected_text.setStyleSheet("font-size: 10px; background:none;")
        expected_text.setWordWrap(True)
        expected_layout = QVBoxLayout(expected)
        expected_layout.addWidget(expected_text)
        layout.addWidget(expected)
        layout.addStretch()
        return tab

    def _overview_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        filters = QGroupBox("Student Directory Filters")
        row = QHBoxLayout(filters)
        self.search = QLineEdit()
        self.search.setPlaceholderText("Search by name, student ID, or email...")
        self.search.textChanged.connect(self.refresh_overview)
        self.grade_filter = QComboBox()
        self.grade_filter.addItems(["All Grades", "9", "10", "11", "12"])
        self.grade_filter.currentTextChanged.connect(self.refresh_overview)
        self.award_filter = QComboBox()
        self.award_filter.addItems(["All Awards", "First Year", "Bronze", "Silver", "Gold", "Owl", "None"])
        self.award_filter.currentTextChanged.connect(self.refresh_overview)
        self.status_filter = QComboBox()
        self.status_filter.addItems(["Active Students Only", "All Students", "Graduated Only"])
        self.status_filter.currentTextChanged.connect(self.refresh_overview)
        for label, widget in (("Search", self.search), ("Grade", self.grade_filter), ("Award", self.award_filter), ("Status", self.status_filter)):
            row.addWidget(QLabel(label))
            row.addWidget(widget)
        row.addWidget(self._button("Refresh", self.refresh_all))
        layout.addWidget(filters)
        batch = QGroupBox("Batch Award Overrides")
        batch_row = QHBoxLayout(batch)
        batch_row.addWidget(self._button("Select Visible", lambda: self._overview_select_all(True)))
        batch_row.addWidget(self._button("Clear Selection", lambda: self._overview_select_all(False)))
        self.overview_standard_batch = QComboBox()
        self.overview_standard_batch.addItems(["Keep/Calculated", "Reset Override", *AWARD_ORDER])
        self.overview_owl_batch = QComboBox()
        self.overview_owl_batch.addItems(["Keep Owl", "Award Owl", "Remove Owl"])
        batch_row.addWidget(QLabel("Standard"))
        batch_row.addWidget(self.overview_standard_batch)
        batch_row.addWidget(QLabel("Owl"))
        batch_row.addWidget(self.overview_owl_batch)
        batch_row.addWidget(self._button("Apply to Selected", self.apply_overview_batch))
        layout.addWidget(batch)
        self.student_table = self._table(["Select", "Email", "Student ID", "Full Name", "Grade", "4-Year Hours", "Award", "Standard Override", "Owl Override", "Counselor Write-up"])
        self.student_table.setSelectionMode(QTableWidget.SelectionMode.ExtendedSelection)
        self.student_table.itemChanged.connect(self._overview_selection_changed)
        self.student_table.cellDoubleClicked.connect(self.show_student_detail)
        self.student_table.setToolTip("Double-click a student to edit contact emails, total hours, and award override.")
        layout.addWidget(self.student_table)
        return tab

    def _history_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        filters = QGroupBox("Pin History Filters")
        row = QHBoxLayout(filters)
        self.history_search = QLineEdit()
        self.history_search.setPlaceholderText("Search by name, student ID, or email...")
        self.history_search.textChanged.connect(self.refresh_history)
        self.history_grade_filter = QComboBox()
        self.history_grade_filter.addItems(["All Grades", "9", "10", "11", "12"])
        self.history_grade_filter.currentTextChanged.connect(self.refresh_history)
        self.history_award_filter = QComboBox()
        self.history_award_filter.addItems(["All Awards", *AWARD_ORDER, "Owl"])
        self.history_award_filter.currentTextChanged.connect(self.refresh_history)
        self.history_status_filter = QComboBox()
        self.history_status_filter.addItems(["Active Students Only", "All Students", "Graduated Only"])
        self.history_status_filter.currentTextChanged.connect(self.refresh_history)
        for label, widget in (("Search", self.history_search), ("Grade", self.history_grade_filter),
                              ("Award", self.history_award_filter), ("Status", self.history_status_filter)):
            row.addWidget(QLabel(label))
            row.addWidget(widget)
        row.addWidget(self._button("Refresh", self.refresh_history))
        layout.addWidget(filters)
        top = QHBoxLayout()
        top.addStretch()
        top.addWidget(self._button("Export Pin History CSV", self.export_history))
        layout.addLayout(top)
        self.history_table = self._table(["Email", "Student ID", "Full Name", "Grade"])
        self.history_table.cellDoubleClicked.connect(self.show_student_detail)
        layout.addWidget(self.history_table)
        return tab

    def _counselor_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        top = QGridLayout()
        top.addWidget(QLabel("Generate counselor requests, send them with Microsoft Graph, or import form responses."), 0, 0, 1, 3)
        top.addWidget(self._button("Export Counselor Autocrat CSV", self.export_counselor), 1, 0)
        top.addWidget(self._button("Send Counselor Emails SMTP", self.compose_counselor), 1, 1)
        top.addWidget(self._button("Import Google Form CSV", self.import_counselor), 1, 2)
        self.counselor_ms_sync_button = self._button(
            "Import Microsoft Form Responses (Sheet1)", self.sync_ms_counselor_responses
        )
        self.counselor_ms_sync_button.setToolTip(
            "Imports counselor responses from Sheet1. Responses must include a valid student JWT."
        )
        top.addWidget(self.counselor_ms_sync_button, 2, 0)
        self.counselor_graph_send_button = self._button(
            "Send Counselor Owl Requests", self.send_graph_counselor_requests
        )
        self.counselor_graph_send_button.setToolTip(
            "Preview the Microsoft Form request, send a test, or send to all eligible counselors."
        )
        top.addWidget(self.counselor_graph_send_button, 2, 1)
        top.addWidget(self._button("Microsoft Form Links", self.show_counselor_form_links), 2, 2)
        layout.addLayout(top)
        self.counselor_table = self._table(["Student", "Student ID", "Grade", "Counselor Email", "Write-up Status"])
        self.counselor_table.cellDoubleClicked.connect(self.show_student_detail)
        layout.addWidget(self.counselor_table)
        return tab

    def show_counselor_form_links(self):
        dialog = QDialog(self)
        dialog.setWindowTitle("Microsoft Counselor Forms")
        dialog.setMinimumWidth(420)
        layout = QVBoxLayout(dialog)
        links = (
            ("Open blank counselor form", MICROSOFT_COUNSELOR_FORM_FILL_URL),
            ("Open prefilled form template", MICROSOFT_COUNSELOR_FORM_PREFILL_URL),
        )
        for label, url in links:
            button = QPushButton(label)
            button.clicked.connect(
                lambda _checked=False, target=url: QDesktopServices.openUrl(QUrl(target))
            )
            layout.addWidget(button)
        close_button = QDialogButtonBox(QDialogButtonBox.StandardButton.Close)
        close_button.rejected.connect(dialog.reject)
        layout.addWidget(close_button)
        dialog.exec()

    def _stats_tab(self):
        tab = QWidget()
        tab.setStyleSheet(
            "QPushButton { padding: 3px 6px; min-height: 20px; font-size: 10px; }"
        )
        layout = QVBoxLayout(tab)
        actions_section = CollapsibleSection("Award controls", expanded=True)
        actions = QGridLayout(actions_section.content)
        self.percent = QSpinBox()
        self.percent.setRange(0, 100)
        self.percent.setValue(int(self.rubric_percentage))
        actions.addWidget(QLabel("Award Owl to top"), 0, 0)
        percentage_controls = QWidget()
        percentage_layout = QHBoxLayout(percentage_controls)
        percentage_layout.setContentsMargins(0, 0, 0, 0)
        percentage_layout.addWidget(self.percent)
        percentage_layout.addWidget(QLabel("% of eligible Gold students"))
        actions.addWidget(percentage_controls, 0, 1)
        simulation_buttons = QWidget()
        simulation_layout = QHBoxLayout(simulation_buttons)
        simulation_layout.setContentsMargins(0, 0, 0, 0)
        simulation_layout.addWidget(self._button("Simulate, reserve overrides", self.simulate_owl_reserving_overrides))
        simulation_layout.addWidget(self._button("Simulate full slots", self.simulate_owl_full_slots))
        actions.addWidget(simulation_buttons, 0, 2)
        actions.addWidget(self._button("Reset All Award Overrides", self.reset_all_award_overrides), 1, 0, 1, 3)
        layout.addWidget(actions_section)
        filters = CollapsibleSection("Awarded This Year Filters", expanded=True)
        filter_grid = QGridLayout(filters.content)
        self.stats_search = QLineEdit()
        self.stats_search.setPlaceholderText("Search name, student ID, or email...")
        self.stats_grade_filter = QComboBox()
        self.stats_grade_filter.addItems(["All Grades", "9", "10", "11", "12"])
        self.stats_award_filter = QComboBox()
        self.stats_award_filter.addItems(["Awarded This Year", "All Awards", *AWARD_ORDER, "None"])
        self.stats_status_filter = QComboBox()
        self.stats_status_filter.addItems(["Active Students Only", "All Students", "Graduated Only"])
        for widget in (self.stats_grade_filter, self.stats_award_filter, self.stats_status_filter):
            widget.currentTextChanged.connect(self.refresh_stats)
        self.stats_search.textChanged.connect(self.refresh_stats)
        filter_grid.addWidget(QLabel("Search"), 0, 0)
        filter_grid.addWidget(self.stats_search, 0, 1)
        filter_grid.addWidget(QLabel("Grade"), 0, 2)
        filter_grid.addWidget(self.stats_grade_filter, 0, 3)
        filter_grid.addWidget(QLabel("Award"), 1, 0)
        filter_grid.addWidget(self.stats_award_filter, 1, 1)
        filter_grid.addWidget(QLabel("Status"), 1, 2)
        filter_grid.addWidget(self.stats_status_filter, 1, 3)
        layout.addWidget(filters)
        self.stats_label = QLabel()
        layout.addWidget(self.stats_label)
        self.rubric_table = self._table(["Score", "Student ID", "Student Name", "Grade", "Total Hours", "Award This Year", "Keep Current", *AWARD_ORDER, "Owl"])
        self.rubric_table.setSelectionMode(QTableWidget.SelectionMode.ExtendedSelection)
        self.rubric_table.itemChanged.connect(self._rubric_selection_changed)
        self.rubric_table.cellDoubleClicked.connect(self.show_student_detail)
        self.rubric_table.setToolTip("Double-click a student to edit contact emails, total hours, and award override.")
        layout.addWidget(self.rubric_table)
        message_group = CollapsibleSection("Award Message", expanded=True)
        message_layout = QVBoxLayout(message_group.content)
        self.message_editor = QPlainTextEdit()
        self.message_editor.setPlainText(self._award_message())
        message_layout.addWidget(self.message_editor)
        save_message = self._button("Save Award Message", self.save_message)
        message_layout.addWidget(save_message)
        layout.addWidget(message_group)
        return tab

    def _email_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        self.smtp_account = {
            "server": SMTP_SERVER,
            "port": SMTP_PORT,
            "username": SMTP_USERNAME,
            "password": SMTP_PASSWORD,
            "from_email": SENDER_EMAIL,
            "use_tls": SMTP_USE_TLS,
            "use_ssl": SMTP_USE_SSL,
            "timeout": SMTP_TIMEOUT,
        }
        self.file_producer = QLineEdit(FILE_PRODUCER)
        self.file_publisher = QLineEdit(FILE_PUBLISHER)
        actions = QGridLayout()
        send_group = QGroupBox("Send award invitations")
        send_layout = QGridLayout(send_group)
        send_layout.addWidget(self._button("Send Counselor Owl Requests", self.compose_counselor), 0, 0)
        send_layout.addWidget(self._button("Grades 9-11 Awards", self.compose_student_awards), 0, 1)
        send_layout.addWidget(self._button("Senior Service Pins", self.compose_senior_awards), 1, 0)
        send_layout.addWidget(self._button("Senior MHS Awards Night", self.compose_senior_mhs_awards), 1, 1)
        send_layout.addWidget(self._button("SMTP Account Settings", self.open_smtp_settings), 2, 0, 1, 2)
        files_group = QGroupBox("Create files")
        files_layout = QGridLayout(files_group)
        files_layout.addWidget(self._button("Counselor Word + Excel", self.export_counselor_mail_merge), 0, 0)
        files_layout.addWidget(self._button("Student Word + Excel", self.export_student_mail_merge), 0, 1)
        files_layout.addWidget(self._button("Senior Word + Excel", self.export_senior_mail_merge), 1, 0)
        files_layout.addWidget(self._button("Awards Names DOCX", self.export_awards_names_docx), 1, 1)
        files_layout.addWidget(QLabel("File producer"), 2, 0)
        files_layout.addWidget(self.file_producer, 2, 1)
        files_layout.addWidget(QLabel("File publisher"), 3, 0)
        files_layout.addWidget(self.file_publisher, 3, 1)
        actions.addWidget(send_group, 0, 0)
        actions.addWidget(files_group, 0, 1)
        layout.addLayout(actions)

        graph_group = QGroupBox("Word Email Invitations")
        graph_layout = QVBoxLayout(graph_group)
        graph_description = QLabel("")
        graph_description.setWordWrap(True)
        graph_layout.addWidget(graph_description)
        graph_buttons = QHBoxLayout()
        self.graph_grade_button = self._button("Grades 9-11 Word Letters", self.send_graph_grade_awards)
        self.graph_senior_button = self._button("Senior Service Pin Word Letters", self.send_graph_senior_awards)
        self.graph_mhs_button = self._button("Senior MHS Awards Word Letters", self.send_graph_mhs_awards)
        self.graph_counselor_button = self._button("Send Counselor Owl Requests", self.send_graph_counselor_requests)
        self.graph_send_buttons = [
            self.graph_grade_button, self.graph_senior_button, self.graph_mhs_button, self.graph_counselor_button,
        ]
        for button in self.graph_send_buttons:
            graph_buttons.addWidget(button)
        graph_layout.addLayout(graph_buttons)
        account_row = QHBoxLayout()
        self.graph_account_email = None
        self.graph_send_running = False
        self.graph_account_status = QLabel("Sign in when sending")
        account_row.addWidget(self.graph_account_status)
        account_row.addStretch()
        self.graph_sign_out_button = self._button("Sign out", self._sign_out_graph_account)
        self.graph_sign_out_button.setVisible(False)
        account_row.addWidget(self.graph_sign_out_button)
        graph_layout.addLayout(account_row)
        self.graph_send_progress = QProgressBar()
        self.graph_send_progress.setRange(0, 1)
        self.graph_send_progress.setValue(0)
        self.graph_send_status = QLabel("")
        self.graph_send_status.setWordWrap(True)
        graph_layout.addWidget(self.graph_send_progress)
        graph_layout.addWidget(self.graph_send_status)
        layout.addWidget(graph_group)
        self._refresh_graph_account_status()
        layout.addStretch()
        return tab

    def _document_settings_tab(self):
        tab = QWidget()
        layout = QVBoxLayout(tab)
        self.use_word_templates = QCheckBox("Use Word documents for award email text")
        self.use_word_templates.setChecked(self.document_settings["use_word_templates"])
        layout.addWidget(self.use_word_templates)

        columns = QGridLayout()
        templates_group = QGroupBox("Word templates")
        templates_form = QFormLayout(templates_group)
        self.document_template_paths = {}
        template_labels = {
            "grade": "Grades 9-11 award invitation",
            "senior": "Senior Service Pin invitation",
            "mhs_senior": "Senior MHS Awards invitation",
            "names": "Awards program names (not sent)",
        }
        for key, label in template_labels.items():
            row = QHBoxLayout()
            path_input = QLineEdit(self.document_settings["templates"][key])
            browse = self._button("Browse", lambda _checked=False, field=path_input: self._browse_document_template(field))
            edit = self._button("Edit", lambda _checked=False, field=path_input: self._open_document_template(field))
            row.addWidget(path_input, 1)
            row.addWidget(browse)
            row.addWidget(edit)
            templates_form.addRow(label, row)
            self.document_template_paths[key] = path_input
        columns.addWidget(templates_group, 0, 0)

        params_group = QGroupBox("Invitation parameters")
        params_form = QFormLayout(params_group)
        self.document_param_fields = {}
        param_labels = {
            "letter_date": "Letter date",
            "event_date": "Event date and day",
            "event_year": "Event year",
            "event_time": "Event time",
            "event_location": "Event location",
            "rsvp_url": "RSVP Google Form URL",
            "rsvp_instructions": "RSVP instructions",
            "pickup_start_date": "Pin pickup start date",
            "pickup_end_date": "Pin pickup end date",
            "pickup_location": "Pin pickup location",
        }
        for key, label in param_labels.items():
            field = QLineEdit(self.document_settings["params"][key])
            field.textChanged.connect(self._schedule_document_settings_save)
            params_form.addRow(label, field)
            self.document_param_fields[key] = field
        columns.addWidget(params_group, 0, 1)
        columns.setColumnStretch(0, 1)
        columns.setColumnStretch(1, 1)
        layout.addLayout(columns)

        subjects_group = QGroupBox("Email subjects")
        subjects_form = QFormLayout(subjects_group)
        self.document_subject_fields = {}
        for key, label in (("grade", "Grades 9-11"), ("senior", "Senior Service Pin"),
                           ("mhs_senior", "Senior MHS Awards")):
            field = QLineEdit(self.document_settings["subjects"][key])
            field.textChanged.connect(self._schedule_document_settings_save)
            subjects_form.addRow(label, field)
            self.document_subject_fields[key] = field
        self.use_word_templates.toggled.connect(self._schedule_document_settings_save)
        for field in self.document_template_paths.values():
            field.textChanged.connect(self._schedule_document_settings_save)
        bottom = QHBoxLayout()
        bottom.addWidget(subjects_group, 1)
        bottom.addWidget(self._button("Save Document Settings", self.save_document_settings_ui))
        layout.addLayout(bottom)
        layout.addStretch()
        return tab

    def _browse_document_template(self, field):
        path, _ = QFileDialog.getOpenFileName(self, "Select Word template", field.text(), "Word documents (*.docx)")
        if path:
            field.setText(path)

    def _open_document_template(self, field):
        path = Path(field.text()).expanduser()
        if not path.is_file():
            QMessageBox.warning(self, "Template not found", f"Word template does not exist:\n{path}")
            return
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(path.resolve())))

    def save_document_settings_ui(self):
        self._document_settings_save_timer.stop()
        self._persist_document_settings()

    def _schedule_document_settings_save(self, *_):
        self._document_settings_save_timer.start()

    def _persist_document_settings(self):
        if not hasattr(self, "document_param_fields"):
            return
        settings = self._current_document_settings()
        try:
            save_document_settings(settings)
        except OSError as error:
            self.status.setText(f"Document settings could not be saved: {error}")
            return
        self.document_settings = settings
        self.status.setText("Document settings saved")

    def _current_document_settings(self):
        return {
            "use_word_templates": self.use_word_templates.isChecked(),
            "templates": {key: field.text().strip() for key, field in self.document_template_paths.items()},
            "subjects": {key: field.text() for key, field in self.document_subject_fields.items()},
            "params": {key: field.text() for key, field in self.document_param_fields.items()},
        }

    def _table(self, headers):
        table = QTableWidget(0, len(headers))
        table.setHorizontalHeaderLabels(headers)
        table.setAlternatingRowColors(True)
        table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        table.setWordWrap(False)
        table.verticalHeader().setDefaultSectionSize(28)
        table.horizontalHeader().setStretchLastSection(True)
        table.horizontalHeader().setSectionResizeMode(0, table.horizontalHeader().ResizeMode.Stretch)
        return table

    @staticmethod
    def _selected_student_ids(table):
        return {
            table.item(index.row(), 1).data(Qt.ItemDataRole.UserRole)
            for index in table.selectionModel().selectedRows()
            if table.item(index.row(), 1) is not None
        }

    @staticmethod
    def _restore_student_selection(table, student_ids):
        selection_model = table.selectionModel()
        selection_model.clearSelection()
        for row in range(table.rowCount()):
            identity = table.item(row, 1).data(Qt.ItemDataRole.UserRole)
            if identity in student_ids:
                selection_model.select(
                    table.model().index(row, 0),
                    QItemSelectionModel.SelectionFlag.Select | QItemSelectionModel.SelectionFlag.Rows,
                )

    def refresh_all(self):
        self.summaries = self._load_summaries()
        self.refresh_overview()
        self.refresh_history()
        self.refresh_counselors()
        self.refresh_stats()

    def _load_summaries(self):
        session = SessionLocal()
        try:
            rows = calculate_awards(session)
            session.commit()
            return rows
        finally:
            session.close()

    @staticmethod
    def _writeup(student):
        return any(record.owl_writeup for record in student.pin_history if record.pin_awarded == "Owl")

    def _matches(self, student, award):
        query = self.search.text().lower().strip()
        if query and query not in f"{student.email} {student.student_id or ''} {student.full_name}".lower():
            return False
        if self.grade_filter.currentText() != "All Grades" and str(student.grade_level) != self.grade_filter.currentText():
            return False
        if self.award_filter.currentText() != "All Awards" and award != self.award_filter.currentText():
            return False
        if self.status_filter.currentText() == "Active Students Only" and student.status != "ACTIVE":
            return False
        if self.status_filter.currentText() == "Graduated Only" and student.status != "GRADUATED":
            return False
        return True

    def refresh_overview(self):
        if not hasattr(self, "student_table"):
            return
        selected_ids = self._selected_student_ids(self.student_table)
        self.student_table.setRowCount(0)
        visible_ids = set()
        for summary in self.summaries:
            student = summary["student"]
            award = summary["current_pin"] or "None"
            if not self._matches(student, award):
                continue
            row = self.student_table.rowCount()
            self.student_table.insertRow(row)
            values = ["", student.email, student.student_id or "", student.full_name, student.grade_level or "",
                      f"{summary['total_hours']:.1f}", award,
                      summary.get("admin_award_override") or "Calculated",
                      "Yes" if summary.get("admin_owl_override") else "No",
                      "Received" if self._writeup(student) else ("Pending" if award == "Owl" else "-")]
            for col, value in enumerate(values):
                self.student_table.setItem(row, col, QTableWidgetItem(str(value)))
            self.student_table.item(row, 1).setData(Qt.ItemDataRole.UserRole, student.id)
            visible_ids.add(student.id)
            select = self.student_table.item(row, 0)
            select.setFlags(select.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            select.setCheckState(
                Qt.CheckState.Checked if student.id in self._overview_checked_student_ids
                else Qt.CheckState.Unchecked
            )
            if award == "Owl" and not self._writeup(student):
                for col in range(self.student_table.columnCount()):
                    self.student_table.item(row, col).setBackground(QColor("#fff2bf"))
        self._overview_checked_student_ids.intersection_update(visible_ids)
        self._restore_student_selection(self.student_table, selected_ids)
        active = sum(summary["student"].status == "ACTIVE" for summary in self.summaries)
        self.status.setText(f"SQLite Connected | Active Students: {active} | Displayed: {self.student_table.rowCount()}")

    def refresh_history(self):
        if not hasattr(self, "history_table"):
            return
        students = [student for student in self._students() if student.pin_history]
        headers, rows = pin_history_matrix(students)
        self.history_table.setColumnCount(len(headers))
        self.history_table.setHorizontalHeaderLabels(headers)
        self.history_table.setRowCount(0)
        query = self.history_search.text().lower().strip()
        grade_filter = self.history_grade_filter.currentText()
        award_filter = self.history_award_filter.currentText()
        status_filter = self.history_status_filter.currentText()
        for student, values in zip(students, rows):
            if query and query not in f"{student.email} {student.student_id or ''} {student.full_name}".lower():
                continue
            if grade_filter != "All Grades" and str(student.grade_level) != grade_filter:
                continue
            if award_filter != "All Awards" and not any(
                record.pin_awarded == award_filter for record in student.pin_history
            ):
                continue
            if status_filter == "Active Students Only" and student.status != "ACTIVE":
                continue
            if status_filter == "Graduated Only" and student.status != "GRADUATED":
                continue
            row = self.history_table.rowCount()
            self._add_row(self.history_table, values)
            self.history_table.item(row, 0).setData(Qt.ItemDataRole.UserRole, student.id)

    def refresh_counselors(self):
        if not hasattr(self, "counselor_table"):
            return
        self.counselor_table.setRowCount(0)
        for summary in self._owl_candidates():
            student = summary["student"]
            row = self.counselor_table.rowCount()
            self._add_row(self.counselor_table, [student.full_name, student.student_id or "", student.grade_level or "",
                                                 student.counselor_email or "", "Received" if self._writeup(student) else "Pending"])
            self.counselor_table.item(row, 1).setData(Qt.ItemDataRole.UserRole, student.id)

    def _add_row(self, table, values):
        row = table.rowCount()
        table.insertRow(row)
        for col, value in enumerate(values):
            table.setItem(row, col, QTableWidgetItem(str(value)))

    def _students(self):
        session = SessionLocal()
        try:
            return (session.query(Student)
                    .options(selectinload(Student.submissions), selectinload(Student.pin_history))
                    .order_by(Student.full_name, Student.email).all())
        finally:
            session.close()

    def _owl_candidates(self):
        return [summary for summary in self.summaries if summary["current_pin"] == "Owl" and summary["student"].status == "ACTIVE"]

    def show_student_detail(self, row, _column):
        table = self.sender()
        if table is self.history_table:
            identity_item = table.item(row, 0)
        elif table is self.rubric_table or table is self.counselor_table:
            identity_item = table.item(row, 1)
        else:
            identity_item = self.student_table.item(row, 1)
        if identity_item is None:
            return
        student_id = identity_item.data(Qt.ItemDataRole.UserRole)
        summary = next((item for item in self.summaries if item["student"].id == student_id), None)
        if summary is None:
            return
        session = SessionLocal()
        try:
            student = (session.query(Student)
                       .options(selectinload(Student.submissions), selectinload(Student.pin_history))
                       .filter_by(id=student_id).one_or_none())
        finally:
            session.close()
        if student is None:
            return
        dialog = QDialog(self)
        dialog.setWindowTitle("Edit Student")
        dialog.setMinimumWidth(560)
        layout = QVBoxLayout(dialog)
        layout.addWidget(QLabel(f"<b>{student.full_name}</b> | {student.email}"))
        layout.addWidget(QLabel(f"ID: {student.student_id or '-'} | Grade: {student.grade_level or '-'} | Status: {student.status}"))
        form = QFormLayout()
        student_email = QLineEdit(student.email)
        parent_email = QLineEdit(student.parent_email or "")
        counselor_email = QLineEdit(student.counselor_email or "")
        total_hours = QDoubleSpinBox()
        total_hours.setRange(0, 1000000)
        total_hours.setDecimals(2)
        total_hours.setSingleStep(1)
        total_hours.setValue(summary["total_hours"])
        form.addRow("Student email", student_email)
        form.addRow("Parent email", parent_email)
        form.addRow("Counselor email", counselor_email)
        form.addRow("Total service hours", total_hours)
        layout.addLayout(form)
        award_label = QLabel(f"Calculated/current award: {summary['award_label'] or 'None'}")
        layout.addWidget(award_label)
        layout.addWidget(QLabel("Award override"))
        standard = QComboBox()
        standard.addItem("Calculated/Reset", "")
        for award in AWARD_ORDER:
            standard.addItem(award, award)
        current_standard = summary.get("admin_award_override") or ""
        if current_standard:
            standard.setCurrentIndex(max(0, standard.findData(current_standard)))
        owl = QCheckBox("Award Owl pin")
        owl.setChecked(bool(summary.get("admin_owl_override")))
        layout.addWidget(standard)
        layout.addWidget(owl)

        submissions_group = QGroupBox("Service submissions and uploaded files")
        submissions_layout = QVBoxLayout(submissions_group)
        submissions = sorted(
            student.submissions,
            key=lambda submission: (submission.school_year, submission.id),
            reverse=True,
        )
        if not submissions:
            submissions_layout.addWidget(QLabel("No service-hour submissions recorded."))
        for submission in submissions:
            submissions_layout.addWidget(QLabel(
                f"{html.escape(submission.school_year)} | {submission.hours_submitted:g} hours"
            ))
            urls = re.findall(r"https?://[^\s<>\"']+", submission.file_upload_url or "")
            urls = list(dict.fromkeys(url.rstrip(".,;)]}") for url in urls))
            displayed_urls = 0
            for url in urls:
                if QUrl(url).scheme().lower() not in {"http", "https"}:
                    continue
                upload_link = QLabel(
                    f'<a href="{html.escape(url, quote=True)}">{html.escape(url)}</a>'
                )
                upload_link.setOpenExternalLinks(True)
                submissions_layout.addWidget(upload_link)
                displayed_urls += 1
            if not displayed_urls:
                submissions_layout.addWidget(QLabel("No file upload URL"))
        layout.addWidget(submissions_group)

        def save_student_changes():
            updated_email = student_email.text().strip().lower()
            if not updated_email or "@" not in updated_email:
                QMessageBox.warning(dialog, "Invalid email", "Enter a valid student email address.")
                return
            session = SessionLocal()
            try:
                stored = session.query(Student).filter_by(id=student_id).one_or_none()
                if stored is None:
                    return
                duplicate = session.query(Student).filter(
                    Student.email == updated_email, Student.id != stored.id
                ).one_or_none()
                if duplicate is not None:
                    QMessageBox.warning(dialog, "Email already in use", "Another student already has this email address.")
                    return
                hours_changed = abs(float(total_hours.value()) - summary["total_hours"]) > 0.000001
                stored.email = updated_email
                stored.parent_email = parent_email.text().strip() or None
                stored.counselor_email = counselor_email.text().strip().lower() or None
                if hours_changed:
                    target_hours = float(total_hours.value())
                    remaining_hours = target_hours
                    submissions = (session.query(Submission)
                                   .filter_by(student_id=stored.id)
                                   .order_by(Submission.school_year.desc(), Submission.id.desc())
                                   .all())
                    for submission in submissions:
                        if remaining_hours <= 0:
                            submission.hours_submitted = 0
                            continue
                        if submission.hours_submitted > remaining_hours:
                            submission.hours_submitted = remaining_hours
                            remaining_hours = 0
                        else:
                            remaining_hours -= submission.hours_submitted
                    if remaining_hours > 0:
                        session.add(Submission(
                            student_id=stored.id,
                            school_year=current_academic_year(),
                            hours_submitted=remaining_hours,
                            file_upload_url="Manually adjusted total hours",
                        ))
                    current_year = current_academic_year()
                    if current_year:
                        (session.query(PinHistory)
                         .filter_by(student_id=stored.id, academic_year=current_year)
                         .filter(PinHistory.pin_awarded != "Owl")
                         .delete(synchronize_session=False))
                chosen_standard = standard.currentData()
                chosen_owl = owl.isChecked()
                override = session.query(AwardOverride).filter_by(student_id=stored.id).first()
                if not chosen_standard and not chosen_owl:
                    if override:
                        session.delete(override)
                    stored.admin_award_override = None
                    stored.owl_override = None
                    stored.owl_selected = False
                else:
                    if override is None:
                        override = AwardOverride(student_id=stored.id, award=chosen_standard or "Owl")
                        session.add(override)
                    override.standard_award = chosen_standard or None
                    override.owl_awarded = chosen_owl
                    override.award = chosen_standard or "Owl"
                    stored.admin_award_override = None
                    stored.owl_override = True if chosen_owl else None
                    stored.owl_selected = chosen_owl
                calculate_awards(session)
                session.commit()
            except Exception as error:
                session.rollback()
                QMessageBox.critical(dialog, "Student update failed", str(error))
                return
            finally:
                session.close()
            dialog.accept()
            self.refresh_all()

        buttons = QDialogButtonBox(
            QDialogButtonBox.StandardButton.Save | QDialogButtonBox.StandardButton.Close)
        buttons.accepted.connect(save_student_changes)
        buttons.rejected.connect(dialog.reject)
        layout.addWidget(buttons)
        dialog.exec()

    def _owl_rows(self, grades=None):
        eligible = [summary for summary in self.summaries if summary.get("hour_pin") == "Gold" and summary["student"].status == "ACTIVE"]
        if grades:
            eligible = [summary for summary in eligible if str(summary["student"].grade_level) in grades]
        eligible.sort(key=lambda summary: (summary["student"].owl_rubric_score is None,
                                           -(summary["student"].owl_rubric_score or 0), summary["student"].full_name.lower()))
        percentage = self.percent.value()
        target = math.ceil(len(eligible) * percentage / 100) if eligible else 0
        rows = []
        for index, summary in enumerate(eligible):
            score = summary["student"].owl_rubric_score
            rows.append((summary, score, index + 1, (index + 1) * 100 / len(eligible) if eligible else 0,
                         score is not None and index < target))
        return rows, target, percentage

    def _stats_award(self, summary):
        current_year = self._current_academic_year()
        current = next((year for year in summary["yearly"] if year["academic_year"] == current_year), None)
        if current is None:
            return ""
        return summary.get("award_label") or (summary["current_pin"] if summary["current_pin"] == "Owl" else current["pin"])

    def _current_academic_year(self):
        years = [year["academic_year"] for summary in self.summaries for year in summary["yearly"]]
        return max(years) if years else ""

    def _stats_matches(self, summary):
        student = summary["student"]
        award = self._stats_award(summary)
        query = self.stats_search.text().lower().strip()
        if query and query not in f"{student.email} {student.student_id or ''} {student.full_name}".lower():
            return False
        if self.stats_grade_filter.currentText() != "All Grades" and str(student.grade_level) != self.stats_grade_filter.currentText():
            return False
        if self.stats_status_filter.currentText() == "Active Students Only" and student.status != "ACTIVE":
            return False
        if self.stats_status_filter.currentText() == "Graduated Only" and student.status != "GRADUATED":
            return False
        award_filter = self.stats_award_filter.currentText()
        if award_filter == "Awarded This Year" and not award:
            return False
        if (award_filter not in {"Awarded This Year", "All Awards"}
            and award_filter not in award.split(" + ")):
            return False
        return True

    def refresh_stats(self):
        if not hasattr(self, "rubric_table"):
            return
        selected_ids = self._selected_student_ids(self.rubric_table)
        self.summaries = self._load_summaries()
        counts = Counter(self._stats_award(summary) or "None" for summary in self.summaries)
        rows, target, percentage = self._owl_rows()
        visible = [summary for summary in self.summaries if self._stats_matches(summary)]
        self.stats_label.setText(" | ".join(f"{award}: {counts.get(award, 0)}" for award in ("Owl", "Gold", "Silver", "Bronze", "First Year", "None"))
                                   + f"    | Eligible Gold: {len(rows)} | Owl slots at {percentage}%: {target} | Showing awards: {len(visible)}")
        self.rubric_table.blockSignals(True)
        self.rubric_table.setRowCount(0)
        for summary in visible:
            student = summary["student"]
            award = self._stats_award(summary)
            has_override = summary.get("admin_award_override") or summary.get("admin_owl_override")
            display_name = f"{student.full_name} *" if has_override else student.full_name
            values = ["No data" if student.owl_rubric_score is None else student.owl_rubric_score,
                      student.student_id or "", display_name, student.grade_level or "",
                      f"{summary['total_hours']:.1f}", award or "None", ""] + ["" for _ in AWARD_ORDER] + [""]
            self._add_row(self.rubric_table, values)
            row = self.rubric_table.rowCount() - 1
            self.rubric_table.item(row, 1).setData(Qt.ItemDataRole.UserRole, student.id)
            keep = self.rubric_table.item(row, 6)
            keep.setFlags(keep.flags() | Qt.ItemFlag.ItemIsUserCheckable)
            keep.setCheckState(Qt.CheckState.Checked if not has_override else Qt.CheckState.Unchecked)
            for offset, option in enumerate((*AWARD_ORDER, "Owl"), start=7):
                cell = self.rubric_table.item(row, offset)
                flags = cell.flags() | Qt.ItemFlag.ItemIsUserCheckable
                cell.setFlags(flags)
                selected = (summary.get("admin_award_override") == option
                            if option in AWARD_ORDER else summary.get("admin_owl_override", False))
                cell.setCheckState(Qt.CheckState.Checked if selected else Qt.CheckState.Unchecked)
        self.rubric_table.blockSignals(False)
        self._restore_student_selection(self.rubric_table, selected_ids)

    def _rubric_selection_changed(self, item):
        if item.column() < 6:
            return
        selected = item.checkState() == Qt.CheckState.Checked
        selected_rows = {index.row() for index in self.rubric_table.selectionModel().selectedRows()}
        selected_rows.add(item.row())
        student_ids = [self.rubric_table.item(row, 1).text() for row in selected_rows]
        standard_award = None
        owl_awarded = None
        if 7 <= item.column() <= 10 and selected:
            standard_award = AWARD_ORDER[item.column() - 7]
        elif item.column() == 11:
            owl_awarded = selected
        session = SessionLocal()
        try:
            students = session.query(Student).filter(Student.student_id.in_(student_ids)).all()
            for student in students:
                stored_override = (session.query(AwardOverride)
                                   .filter_by(student_id=student.id)
                                   .order_by(AwardOverride.id)
                                   .first())
                if item.column() == 6:
                    if stored_override is not None:
                        session.delete(stored_override)
                    student.admin_award_override = None
                    student.owl_override = None
                    student.owl_selected = False
                    continue
                existing_standard = stored_override.standard_award if stored_override else None
                if stored_override and not existing_standard and stored_override.award in AWARD_ORDER:
                    existing_standard = stored_override.award
                existing_owl = bool(stored_override and (stored_override.owl_awarded or stored_override.award == "Owl"))
                chosen_standard = standard_award if standard_award is not None else existing_standard
                chosen_owl = owl_awarded if owl_awarded is not None else existing_owl
                if chosen_standard is None and not chosen_owl:
                    if stored_override is not None:
                        session.delete(stored_override)
                else:
                    if stored_override is None:
                        stored_override = AwardOverride(student_id=student.id, award=chosen_standard or "Owl")
                        session.add(stored_override)
                    stored_override.standard_award = chosen_standard or None
                    stored_override.owl_awarded = chosen_owl
                    stored_override.award = chosen_standard or "Owl"
                student.admin_award_override = None
                student.owl_override = chosen_owl if owl_awarded is not None else None
                if owl_awarded is not None:
                    student.owl_selected = chosen_owl
                session.commit()
        finally:
            session.close()
        self.summaries = self._load_summaries()
        self.refresh_overview()
        self.refresh_counselors()
        self.refresh_stats()

    def _stats_cell_clicked(self, row, column):
        if column != 2:
            return
        student_id = self.rubric_table.item(row, 1).text()
        session = SessionLocal()
        try:
            student = session.query(Student).filter_by(student_id=student_id).one_or_none()
            if student is None:
                return
            override = (session.query(AwardOverride)
                        .filter_by(student_id=student.id)
                        .order_by(AwardOverride.id)
                        .first())
            if override is None:
                return
            answer = QMessageBox.question(
                self, "Reset award override",
                f"Reset {student.full_name} to the calculated award?",
                QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
                QMessageBox.StandardButton.No,
            )
            if answer != QMessageBox.StandardButton.Yes:
                return
            session.delete(override)
            student.admin_award_override = None
            student.owl_override = None
            session.commit()
        finally:
            session.close()
        self.refresh_all()

    def reset_all_award_overrides(self):
        answer = QMessageBox.question(
            self, "Reset all award overrides",
            "Reset every administrator award override to the calculated award?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        session = SessionLocal()
        try:
            session.query(AwardOverride).delete(synchronize_session=False)
            session.query(Student).update({Student.admin_award_override: None, Student.owl_override: None,
                                           Student.owl_selected: False},
                                          synchronize_session=False)
            session.commit()
        finally:
            session.close()
        self.refresh_all()

    def _sync_rubric_defaults(self, reserve_overrides=True):
        eligible = [summary for summary in self.summaries
                    if summary.get("hour_pin") == "Gold" and summary["student"].status == "ACTIVE"]
        eligible.sort(key=lambda summary: (summary["student"].owl_rubric_score is None,
                                           -(summary["student"].owl_rubric_score or 0),
                                           summary["student"].full_name.lower()))
        target = math.ceil(len(eligible) * self.percent.value() / 100) if eligible else 0
        manual_owl_ids = {summary["student"].id for summary in eligible if summary.get("admin_owl_override")}
        available_slots = max(0, target - len(manual_owl_ids)) if reserve_overrides else target
        candidates = [summary for summary in eligible
                  if summary["student"].id not in manual_owl_ids
                  and summary["student"].owl_rubric_score is not None]
        rubric_ids = {summary["student"].id for summary in candidates[:available_slots]}
        session = SessionLocal()
        changed = False
        try:
            for student in session.query(Student).filter_by(status="ACTIVE").all():
                summary = next((item for item in self.summaries if item["student"].id == student.id), None)
                if not summary or not summary.get("admin_owl_override"):
                    rubric_selected = student.id in rubric_ids
                    if student.owl_selected != rubric_selected:
                        student.owl_selected = rubric_selected
                        changed = True
            if changed:
                session.commit()
        finally:
            session.close()

    def _run_owl_simulation(self, reserve_overrides):
        self.summaries = self._load_summaries()
        self._sync_rubric_defaults(reserve_overrides=reserve_overrides)
        self.refresh_all()

    def simulate_owl_reserving_overrides(self):
        self._run_owl_simulation(reserve_overrides=True)

    def simulate_owl_full_slots(self):
        self._run_owl_simulation(reserve_overrides=False)

    def _choose_file(self, caption, filters):
        path, _ = QFileDialog.getOpenFileName(self, caption, str(Path.home()), filters)
        return path

    def import_hours(self):
        path = self._choose_file("Import service hours or 2027 pin history", "CSV/XLSX (*.csv *.xlsx *.xlsm)")
        if path:
            if is_student_award_history_file(path):
                self._run_import(import_student_award_history, path, "pin-history records")
            else:
                self._run_import(import_form_responses, path, "service submissions")

    def import_roster(self):
        path = self._choose_file("Import student roster", "CSV/XLSX (*.csv *.xlsx *.xlsm)")
        if not path:
            return
        confirmation = QMessageBox(self)
        confirmation.setWindowTitle("Import student roster")
        confirmation.setIcon(QMessageBox.Icon.Question)
        confirmation.setText("Choose whether to graduate active students missing from this file.")
        confirmation.setInformativeText(
            "Don't Graduate Missing keeps omitted students unchanged., merging data. "
            "Graduate Missing treats this file as the complete roster, overwriting data."
        )
        keep_missing_button = confirmation.addButton(
            "Don't Graduate Missing (MERGE)", QMessageBox.ButtonRole.NoRole
        )
        graduate_missing_button = confirmation.addButton(
            "Graduate Missing (OVERWRITE)", QMessageBox.ButtonRole.YesRole
        )
        confirmation.setDefaultButton(keep_missing_button)
        confirmation.exec()
        clicked_button = confirmation.clickedButton()
        if clicked_button not in {keep_missing_button, graduate_missing_button}:
            return
        self._run_import(
            import_student_directory,
            path,
            "roster records",
            graduate_missing=clicked_button is graduate_missing_button,
        )

    def export_full_backup(self):
        default_path = Path.home() / "Documents" / f"CSA_backup_{datetime.now():%Y%m%d_%H%M%S}.sqlite3"
        if not default_path.parent.exists():
            default_path = Path.home() / f"CSA_backup_{datetime.now():%Y%m%d_%H%M%S}.sqlite3"
        path, _ = QFileDialog.getSaveFileName(
            self, "Export full CSA database backup", str(default_path), "SQLite Database (*.sqlite3 *.db)"
        )
        if not path:
            return
        destination = Path(path)
        if not destination.suffix:
            destination = destination.with_suffix(".sqlite3")
        try:
            backup_path = export_database_backup(destination)
        except Exception as error:
            QMessageBox.critical(self, "Backup export failed", str(error))
            return
        self.status.setText(f"Full database backup exported: {backup_path}")
        QMessageBox.information(self, "Backup exported", f"Full CSA database backup saved to:\n{backup_path}")

    def import_full_backup(self):
        path = self._choose_file("Select a CSA database backup", "SQLite Database (*.sqlite3 *.db *.sqlite)")
        if not path:
            return
        answer = QMessageBox.warning(
            self,
            "Replace local database",
            "Importing this backup replaces all current local data, including students, hours, pin history, and overrides. Continue?",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if answer != QMessageBox.StandardButton.Yes:
            return
        try:
            restore_database_backup(path)
        except Exception as error:
            QMessageBox.critical(self, "Backup import failed", str(error))
            return
        self.refresh_all()
        self.status.setText(f"Full database backup restored: {path}")
        QMessageBox.information(self, "Backup imported", "The local database has been replaced with the selected backup.")

    def import_counselor(self):
        path = self._choose_file("Import counselor Google Form responses", "CSV/XLSX (*.csv *.xlsx *.xlsm)")
        if path:
            self._run_import(import_counselor_form_responses, path, "counselor responses")

    def _run_import(self, function, path, label, **options):
        try:
            count = function(path, **options)
            QMessageBox.information(self, "Import Complete", f"Imported {count} {label}.")
            self.refresh_all()
        except Exception as error:
            QMessageBox.critical(self, "Import Failed", str(error))

    def rollover(self):
        path = self._choose_file("Select the new roster for school-year rollover", "CSV/XLSX (*.csv *.xlsx *.xlsm)")
        if not path:
            return
        try:
            result = rollover_students(path)
            QMessageBox.information(self, "Rollover Complete",
                                    f"Updated {result['updated']} students by one grade.\n"
                                    f"Graduated {result['graduated']} grade 12 students.\n"
                                    f"Added {result['added']} new students.\n\n"
                                    "Awards are recalculated against the current academic-year submissions.")
            self.refresh_all()
        except Exception as error:
            QMessageBox.critical(self, "Rollover Failed", str(error))

    def _grades(self, title):
        dialog = GradeDialog(self, title)
        return dialog.grades() if dialog.exec() else set()

    def _award_message(self):
        return Path(AWARD_MESSAGE_FILE).read_text(encoding="utf-8") if Path(AWARD_MESSAGE_FILE).exists() else ""

    def edit_message(self):
        self.tabs.setCurrentIndex(4)
        self.message_editor.setFocus()

    def save_message(self):
        path = Path(AWARD_MESSAGE_FILE)
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(self.message_editor.toPlainText().rstrip() + "\n", encoding="utf-8")
        self.status.setText(f"Award message saved: {path}")

    def _smtp_settings(self):
        return dict(self.smtp_account)

    def open_smtp_settings(self):
        dialog = SMTPSettingsDialog(self, self.smtp_account)
        if dialog.exec():
            self.smtp_account = dialog.smtp_settings()

    def send_graph_grade_awards(self):
        self._start_graph_award_send("grade", "Grades 9-11 Service Awards", underclassmen_only=True)

    def send_graph_senior_awards(self):
        self._start_graph_award_send("senior", "Senior Service Pin Invitations", seniors_only=True)

    def send_graph_mhs_awards(self):
        self._start_graph_award_send("mhs_senior", "Senior MHS Awards Night Invitations", seniors_only=True)

    def send_graph_counselor_requests(self):
        rows = self._mail_merge_counselor_rows()
        if not rows:
            QMessageBox.information(self, "No recipients", "There are no active Owl recipients with counselor email addresses.")
            return
        self._start_graph_message_send(
            rows,
            "CSA Owl Pin write-up for {student_name}",
            "Counselor Owl Requests",
            body_template=(
                "Dear Counselor,\n\n{student_name} has earned an Owl Pin. Please submit a one-paragraph "
                "write-up here:\n{microsoft_form_url}\n\nThank you,\nCSA Team"
            ),
        )

    def _start_graph_award_send(self, template_key, invitation_label, seniors_only=False, underclassmen_only=False):
        settings = self._current_document_settings() if hasattr(self, "document_param_fields") else self.document_settings
        template_path = Path(settings["templates"][template_key]).expanduser()
        if not template_path.is_file():
            QMessageBox.critical(self, "Word template", f"Word template not found:\n{template_path}")
            return
        rows = self._student_email_rows(
            seniors_only=seniors_only,
            underclassmen_only=underclassmen_only,
            template_key=template_key,
        )
        if not rows:
            QMessageBox.information(self, "No recipients", "There are no active award recipients for this invitation.")
            return
        if any("@" not in str(row.get("recipient_email", "")) for row in rows):
            QMessageBox.warning(self, "Invalid recipient", "Every selected student must have a valid email address.")
            return
        try:
            template_tokens = set(re.findall(r"\{([^{}]+)\}", document_text(template_path)))
        except (OSError, ValueError) as error:
            QMessageBox.critical(self, "Word template", str(error))
            return
        missing_parameters = sorted(
            key for key in template_tokens & set(DOCUMENT_PARAMETER_KEYS)
            if any(not str(row.get(key, "")).strip() for row in rows)
        )
        if missing_parameters:
            QMessageBox.warning(
                self,
                "Invitation details missing",
                "Complete these fields in Document Settings before sending: " + ", ".join(missing_parameters),
            )
            return
        self._start_graph_message_send(
            rows, settings["subjects"][template_key], invitation_label, template_path=template_path
        )

    def _start_graph_message_send(self, rows, subject_template, invitation_label, template_path=None, body_template=""):
        dialog = GraphSendDialog(
            self, rows, subject_template, invitation_label,
            template_path=template_path, body_template=body_template,
        )
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        send_rows = dialog.send_rows
        if not send_rows:
            return
        self._set_graph_send_running(True)
        self.graph_send_progress.setRange(0, len(send_rows))
        self.graph_send_progress.setValue(0)
        self.graph_send_status.setText("Starting Microsoft sign-in...")
        self.graph_mail_worker = GraphMailSendWorker(
            send_rows, template_path, subject_template, invitation_label, body_template, self
        )
        self.graph_mail_worker.authentication_status.connect(self._set_graph_auth_status)
        self.graph_mail_worker.account_authenticated.connect(self._set_graph_account_email)
        self.graph_mail_worker.progress.connect(self._update_graph_send_progress)
        self.graph_mail_worker.completed.connect(self._finish_graph_send)
        self.graph_mail_worker.finished.connect(self._release_graph_worker)
        self.graph_mail_worker.start()

    def _set_graph_send_running(self, running):
        self.graph_send_running = running
        buttons = self.graph_send_buttons + [getattr(self, "counselor_graph_send_button", None)]
        for button in buttons:
            if button is None:
                continue
            button.setEnabled(not running)
        self.graph_sign_out_button.setEnabled(not running)

    def _set_graph_account_email(self, email):
        self.graph_account_email = email or None
        self.graph_account_status.setText(
            f"Signed in as {self.graph_account_email}" if self.graph_account_email else "Sign in when sending"
        )
        self.graph_account_status.setToolTip("")
        self.graph_sign_out_button.setVisible(bool(self.graph_account_email))
        self.graph_sign_out_button.setEnabled(not self.graph_send_running)

    def _refresh_graph_account_status(self):
        try:
            self._set_graph_account_email(get_signed_in_email())
        except Exception as error:
            self.graph_account_email = None
            self.graph_account_status.setText("Account status unavailable")
            self.graph_account_status.setToolTip(str(error))
            self.graph_sign_out_button.setVisible(False)

    def _sign_out_graph_account(self):
        try:
            sign_out_account()
            self._set_graph_account_email(None)
            self.graph_send_status.clear()
        except Exception as error:
            QMessageBox.warning(self, "Microsoft sign-out failed", str(error))

    def _set_graph_auth_status(self, message):
        self.graph_send_status.setText(message)

    def _update_graph_send_progress(self, current, total, message):
        self.graph_send_progress.setRange(0, max(total, 1))
        self.graph_send_progress.setValue(current)
        self.graph_send_status.setText(message)

    def _finish_graph_send(self, sent, total, summary):
        self._set_graph_send_running(False)
        self._refresh_graph_account_status()
        self.graph_send_progress.setRange(0, max(total, 1))
        self.graph_send_progress.setValue(sent)
        self.graph_send_status.setText(summary)
        self._notify_desktop(
            "Email sent" if sent == total else "Email send needs attention",
            summary.splitlines()[0],
        )
        if sent == total:
            QMessageBox.information(self, "Email sent", summary)
        else:
            QMessageBox.warning(self, "Email send finished", summary)

    def _release_graph_worker(self):
        self.graph_mail_worker = None

    @staticmethod
    def _merge_field_runs(field_name, source_run=None):
        def create_run():
            run = deepcopy(source_run._r) if source_run is not None else OxmlElement("w:r")
            for child in list(run):
                if child.tag != qn("w:rPr"):
                    run.remove(child)
            return run

        begin_run = create_run()
        begin = OxmlElement("w:fldChar")
        begin.set(qn("w:fldCharType"), "begin")
        begin_run.append(begin)

        instruction_run = create_run()
        instruction = OxmlElement("w:instrText")
        instruction.set(qn("xml:space"), "preserve")
        instruction.text = f" MERGEFIELD {field_name} "
        instruction_run.append(instruction)

        separate_run = create_run()
        separate = OxmlElement("w:fldChar")
        separate.set(qn("w:fldCharType"), "separate")
        separate_run.append(separate)

        result_run = create_run()
        placeholder = OxmlElement("w:t")
        placeholder.text = f"«{field_name}»"
        result_run.append(placeholder)

        end_run = create_run()
        end = OxmlElement("w:fldChar")
        end.set(qn("w:fldCharType"), "end")
        end_run.append(end)
        return [begin_run, instruction_run, separate_run, result_run, end_run]

    @classmethod
    def _add_merge_field(cls, paragraph, field_name):
        for run in cls._merge_field_runs(field_name):
            paragraph._p.append(run)

    @staticmethod
    def _template_text_run(text, source_run):
        run = deepcopy(source_run._r)
        for child in list(run):
            if child.tag != qn("w:rPr"):
                run.remove(child)
        for segment in re.split(r"([\n\t])", text):
            if segment == "\n":
                run.append(OxmlElement("w:br"))
            elif segment == "\t":
                run.append(OxmlElement("w:tab"))
            elif segment:
                text_element = OxmlElement("w:t")
                if segment[:1].isspace() or segment[-1:].isspace():
                    text_element.set(qn("xml:space"), "preserve")
                text_element.text = segment
                run.append(text_element)
        return run

    @classmethod
    def _replace_template_merge_fields(cls, document):
        def table_paragraphs(table):
            for row in table.rows:
                for cell in row.cells:
                    yield from cell.paragraphs
                    for nested_table in cell.tables:
                        yield from table_paragraphs(nested_table)

        paragraphs = list(document.paragraphs)
        for table in document.tables:
            paragraphs.extend(table_paragraphs(table))
        for section in document.sections:
            for story in (section.header, section.first_page_header, section.even_page_header,
                          section.footer, section.first_page_footer, section.even_page_footer):
                paragraphs.extend(story.paragraphs)
                for table in story.tables:
                    paragraphs.extend(table_paragraphs(table))

        for paragraph in paragraphs:
            for source_run in list(paragraph.runs):
                matches = list(re.finditer(r"\{([^{}]+)\}", source_run.text))
                if not matches:
                    continue
                if any(
                    child.tag not in {qn("w:rPr"), qn("w:t"), qn("w:br"), qn("w:tab")}
                    for child in source_run._r
                ):
                    raise ValueError("A Word template placeholder shares a run with non-text content.")
                replacements = []
                cursor = 0
                for match in matches:
                    if match.start() > cursor:
                        replacements.append(cls._template_text_run(source_run.text[cursor:match.start()], source_run))
                    replacements.extend(cls._merge_field_runs(match.group(1), source_run))
                    cursor = match.end()
                if cursor < len(source_run.text):
                    replacements.append(cls._template_text_run(source_run.text[cursor:], source_run))
                parent = source_run._r.getparent()
                insertion_index = parent.index(source_run._r)
                parent.remove(source_run._r)
                for offset, replacement in enumerate(replacements):
                    parent.insert(insertion_index + offset, replacement)

    @classmethod
    def _add_template_line(cls, document, line):
        paragraph = document.add_paragraph()
        cursor = 0
        for match in re.finditer(r"\{([^{}]+)\}", line):
            if match.start() > cursor:
                paragraph.add_run(line[cursor:match.start()])
            cls._add_merge_field(paragraph, match.group(1))
            cursor = match.end()
        if cursor < len(line):
            paragraph.add_run(line[cursor:])
        return paragraph

    def _write_mail_merge_package(self, name, rows, subject, body, template_path=None):
        if not rows:
            QMessageBox.information(self, "No recipients", "There are no matching recipients for this mail merge.")
            return
        default_folder = Path.home() / "Documents"
        if not default_folder.exists():
            default_folder = Path.home()
        selected_folder = QFileDialog.getExistingDirectory(
            self, "Choose folder for Word and Excel mail-merge files", str(default_folder)
        )
        if not selected_folder:
            return
        output = Path(selected_folder)
        workbook_path = output / f"csa_{name}.xlsx"
        document_path = output / f"csa_{name}.docx"
        fields = list(rows[0])
        workbook = Workbook()
        workbook.properties.creator = self.file_producer.text().strip()
        workbook.properties.lastModifiedBy = self.file_publisher.text().strip()
        workbook.properties.title = f"CSA {name.replace('_', ' ').title()} Mail Merge"
        workbook.properties.subject = "Community Service Awards mail merge data"
        workbook.properties.description = f"Produced by {self.file_producer.text().strip()}; published by {self.file_publisher.text().strip()}"
        sheet = workbook.active
        sheet.title = "Mail Merge Data"
        sheet.append(fields)
        for row in rows:
            sheet.append([row.get(field, "") for field in fields])
        sheet.freeze_panes = "A2"
        sheet.auto_filter.ref = sheet.dimensions
        for column in sheet.columns:
            width = min(max(max(len(str(cell.value or "")) for cell in column) + 2, 12), 55)
            sheet.column_dimensions[column[0].column_letter].width = width
        workbook.save(workbook_path)

        document = Document(str(template_path)) if template_path else Document()
        document.core_properties.title = f"CSA {name.replace('_', ' ').title()} Mail Merge"
        document.core_properties.author = self.file_producer.text().strip()
        document.core_properties.last_modified_by = self.file_publisher.text().strip()
        document.core_properties.subject = "Community Service Awards mail merge template"
        document.core_properties.comments = f"Producer: {self.file_producer.text().strip()} | Publisher: {self.file_publisher.text().strip()}"
        if template_path:
            self._replace_template_merge_fields(document)
        else:
            document.add_heading("Community Service Awards", level=1)
            self._add_template_line(document, f"Email subject: {subject}")
            document.add_paragraph()
            for line in body.splitlines() or [""]:
                self._add_template_line(document, line)
            document.add_paragraph()
            document.add_paragraph("Mail merge recipient field: ")
            self._add_merge_field(document.paragraphs[-1], "recipient_email")
        document.save(document_path)
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(workbook_path.resolve())))
        QDesktopServices.openUrl(QUrl.fromLocalFile(str(document_path.resolve())))
        self.status.setText(f"Created Word and Excel mail merge files in {output}")
        dialog = QMessageBox(self)
        dialog.setWindowTitle("Mail merge files created")
        dialog.setTextFormat(Qt.TextFormat.RichText)
        dialog.setText(
            f"Created and opened:<br>{document_path}<br>{workbook_path}<br><br>"
            "In Word, choose <b>Mailings &gt; Start Mail Merge &gt; E-mail Messages</b>, "
            "select the Excel file, and use <b>recipient_email</b> as the To field.<br><br>"
            "<a href='https://www.youtube.com/watch?v=rGG-In7PAEk'>"
            "Watch the Word/Excel mail merge tutorial</a>"
        )
        dialog.setTextInteractionFlags(Qt.TextInteractionFlag.TextBrowserInteraction)
        dialog.setStandardButtons(QMessageBox.StandardButton.Close)
        dialog.exec()

    def export_counselor_mail_merge(self):
        rows = self._mail_merge_counselor_rows()
        self._write_mail_merge_package(
            "counselors", rows, "CSA Owl Pin write-up for {student_name}",
            "Dear Counselor,\n\n{student_name} has earned an Owl Pin. Please submit a one-paragraph write-up here:\n{google_form_url}\n\nThank you,\nCSA Team",
        )

    def export_student_mail_merge(self):
        fallback = "Dear {student_name},\n\n{award_message}\n\nYou have qualified for the {award} Community Service Award with {total_hours} service hours.\n\nCSA Team"
        try:
            subject, body = self._award_document_content("grade", fallback)
        except (OSError, ValueError) as error:
            QMessageBox.critical(self, "Word template", str(error))
            return
        settings = self._current_document_settings() if hasattr(self, "document_param_fields") else self.document_settings
        template_path = Path(settings["templates"]["grade"]).expanduser() if settings["use_word_templates"] else None
        self._write_mail_merge_package(
            "students", self._student_email_rows(underclassmen_only=True), subject, body, template_path
        )

    def export_senior_mail_merge(self):
        fallback = "Dear {student_name},\n\nYou are invited to attend the Senior Awards Program to receive your {award} Service Pin. The program will take place on {event_date} at {event_time} in {event_location}.\n\nWe look forward to seeing you and your family.\n\nVery truly yours,\nJeffrey A. Freeman\nPrincipal\nMontclair High School"
        try:
            subject, body = self._award_document_content("senior", fallback)
        except (OSError, ValueError) as error:
            QMessageBox.critical(self, "Word template", str(error))
            return
        settings = self._current_document_settings() if hasattr(self, "document_param_fields") else self.document_settings
        template_path = Path(settings["templates"]["senior"]).expanduser() if settings["use_word_templates"] else None
        self._write_mail_merge_package(
            "seniors", self._student_email_rows(seniors_only=True), subject, body, template_path
        )

    @staticmethod
    def _replace_doc_paragraph(paragraph, text):
        if paragraph.runs:
            paragraph.runs[0].text = text
            for run in paragraph.runs[1:]:
                run.text = ""
        else:
            paragraph.add_run(text)

    def export_awards_names_docx(self):
        grades = self._grades("Choose the grade for the awards program names document")
        if not grades:
            return
        grades = sorted(grades)
        output_mode, accepted = QInputDialog.getItem(
            self,
            "Awards names document format",
            "Choose how to organize the selected grades:",
            ["Separate document per grade", "One document for all selected grades"],
            0,
            False,
        )
        if not accepted:
            return
        grade_groups = (
            [(grade, [grade]) for grade in grades]
            if output_mode == "Separate document per grade"
            else [(", ".join(grades), grades)]
        )
        settings = self._current_document_settings()
        template_path = Path(settings["templates"]["names"]).expanduser()
        if not template_path.is_file():
            QMessageBox.critical(self, "Word template", f"Names template not found:\n{template_path}")
            return
        output_path, _ = QFileDialog.getSaveFileName(
            self, "Save awards program names document", "csa_awards_names.docx", "Word document (*.docx)"
        )
        if not output_path:
            return
        try:
            base_path = Path(output_path)
            destinations = []
            for grade_label, grade_group in grade_groups:
                award_names = {award: [] for award in (*AWARD_ORDER, "Owl")}
                for summary in self.summaries:
                    student = summary["student"]
                    if str(student.grade_level) not in grade_group or student.status != "ACTIVE":
                        continue
                    service_award = summary.get("hour_pin") or ""
                    award_label = summary.get("award_label") or summary["current_pin"] or ""
                    if service_award in award_names:
                        award_names[service_award].append(student.full_name)
                    if "Owl" in award_label.split(" + ") and student.full_name not in award_names["Owl"]:
                        award_names["Owl"].append(student.full_name)

                document = Document(str(template_path))
                for paragraph in document.paragraphs:
                    if "<<" not in paragraph.text:
                        continue
                    replacement = re.sub(
                        r"<<([^<>]+)>>",
                        lambda match: (
                            grade_label if match.group(1).strip().upper() == "GRADE"
                            else ", ".join(award_names.get(match.group(1).strip(), []))
                        ),
                        paragraph.text,
                    )
                    self._replace_doc_paragraph(paragraph, replacement)
                destination = (
                    base_path if len(grade_groups) == 1
                    else base_path.with_name(
                        f"{base_path.stem}_grade_{grade_label}{base_path.suffix}"
                    )
                )
                document.save(destination)
                destinations.append(destination)
        except OSError as error:
            QMessageBox.critical(self, "Document export failed", str(error))
            return
        for destination in destinations:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(destination.resolve())))
        self.status.setText(
            f"Created awards program names document(s) for grades {', '.join(grades)}"
        )

    def _mail_merge_counselor_rows(self):
        rows = []
        for summary in self._owl_candidates():
            student = summary["student"]
            if not student.counselor_email:
                continue
            token = generate_counselor_token(student.id, student.counselor_email)
            rows.append({
                "recipient_email": student.counselor_email,
                "student_name": student.full_name,
                "student_id": student.student_id or "",
                "parent_email": student.parent_email or "",
                "grade": student.grade_level or "",
                "service_pin": "Owl",
                "google_form_url": build_counselor_google_form_url(student, token),
                "microsoft_form_url": build_counselor_microsoft_form_url(student, token),
                "jwt": token,
                "request_status": "Received" if self._writeup(student) else "Pending",
                "email_subject": f"CSA Owl Pin write-up for {student.full_name}",
            })
        return rows

    def test_smtp(self, settings=None, parent=None):
        settings = settings or self._smtp_settings()
        parent = parent or self
        if settings["use_tls"] and settings["use_ssl"]:
            QMessageBox.warning(parent, "SMTP security", "Choose STARTTLS or SSL, not both.")
            return
        try:
            test_smtp_connection(settings)
            QMessageBox.information(parent, "SMTP connection", "SMTP connection and authentication succeeded.")
        except Exception as error:
            QMessageBox.critical(parent, "SMTP connection failed", str(error))

    def _open_email_composer(self, title, rows, recipient_field, subject, body):
        if not rows:
            QMessageBox.information(self, "No recipients", "There are no matching recipients for this email preset.")
            return
        settings = self._smtp_settings()
        if settings["use_tls"] and settings["use_ssl"]:
            QMessageBox.warning(self, "SMTP security", "Choose STARTTLS or SSL, not both.")
            return
        dialog = EmailComposerDialog(self, title, rows, recipient_field, subject, body, settings)
        dialog.exec()

    def compose_counselor(self):
        rows = self._mail_merge_counselor_rows()
        self._open_email_composer(
            "Counselor Owl Request Composer", rows, "recipient_email",
            "CSA Owl Pin write-up for {student_name}",
            "Dear Counselor,\n\n{student_name} has earned an Owl Pin. Please submit a one-paragraph write-up here:\n{google_form_url}\n\nThank you,\nCSA Team",
        )

    def _student_email_rows(self, seniors_only=False, underclassmen_only=False, template_key="grade"):
        rows = []
        settings = self._current_document_settings() if hasattr(self, "document_param_fields") else self.document_settings
        for summary in self.summaries:
            student = summary["student"]
            if student.status != "ACTIVE" or not student.email or not summary["current_pin"]:
                continue
            if seniors_only and str(student.grade_level) != "12":
                continue
            if underclassmen_only and str(student.grade_level) not in {"9", "10", "11"}:
                continue
            rows.append({
                "recipient_email": student.email,
                "parent_email": student.parent_email or "",
                "student_email": student.email,
                "student_name": student.full_name,
                "student_id": student.student_id or "",
                "grade": student.grade_level or "",
                "service_pin": summary.get("award_label", summary["current_pin"]),
                "award": summary.get("award_label", summary["current_pin"]),
                "total_hours": f"{summary['total_hours']:.1f}",
                "award_message": self._award_message(),
                "counselor_email": student.counselor_email or "",
                "email_subject": f"CSA award result for {student.full_name}",
                **settings["params"],
            })
        return rows

    def _award_document_content(self, template_key, fallback_body):
        settings = self._current_document_settings() if hasattr(self, "document_param_fields") else self.document_settings
        if not settings["use_word_templates"]:
            return settings["subjects"][template_key], fallback_body
        path = Path(settings["templates"][template_key]).expanduser()
        if not path.is_file():
            raise FileNotFoundError(f"Word template not found: {path}")
        return settings["subjects"][template_key], document_text(path)

    def compose_student_awards(self):
        fallback = "Dear {student_name},\n\n{award_message}\n\nYou have qualified for the {award} Community Service Award with {total_hours} service hours.\n\nCSA Team"
        try:
            subject, body = self._award_document_content("grade", fallback)
        except (OSError, ValueError) as error:
            QMessageBox.critical(self, "Word template", str(error))
            return
        self._open_email_composer(
            "Grades 9-11 Award Email Composer",
            self._student_email_rows(underclassmen_only=True), "recipient_email", subject, body,
        )

    def compose_senior_awards(self):
        fallback = "Dear {student_name},\n\nYou are invited to attend the Senior Awards Program to receive your {award} Service Pin. The program will take place on {event_date} at {event_time} in {event_location}.\n\nWe look forward to seeing you and your family.\n\nVery truly yours,\nJeffrey A. Freeman\nPrincipal\nMontclair High School"
        try:
            subject, body = self._award_document_content("senior", fallback)
        except (OSError, ValueError) as error:
            QMessageBox.critical(self, "Word template", str(error))
            return
        self._open_email_composer(
            "Senior Service Pin Invitation Composer",
            self._student_email_rows(seniors_only=True, template_key="senior"), "recipient_email", subject, body,
        )

    def compose_senior_mhs_awards(self):
        fallback = "Dear {student_name} and family,\n\nCongratulations on your award. The MHS Awards Night will take place on {event_date} at {event_time} in {event_location}.\n\n{rsvp_instructions}\n{rsvp_url}\n\nVery truly yours,\nJeffrey A. Freeman\nPrincipal\nMontclair High School"
        try:
            subject, body = self._award_document_content("mhs_senior", fallback)
        except (OSError, ValueError) as error:
            QMessageBox.critical(self, "Word template", str(error))
            return
        self._open_email_composer(
            "Senior MHS Awards Night Invitation Composer",
            self._student_email_rows(seniors_only=True, template_key="mhs_senior"),
            "recipient_email", subject, body,
        )

    def export_awards(self):
        grades = self._grades("Choose grades for student award Autocrat export")
        if grades:
            self._save_awards(grades)

    def _save_awards(self, grades):
        path, _ = QFileDialog.getSaveFileName(self, "Export student award Autocrat CSV", "csa_autocrat_awards.csv", "CSV (*.csv)")
        if not path:
            return
        with open(path, "w", newline="", encoding="utf-8-sig") as file:
            writer = csv.writer(file)
            writer.writerow(["Recipient Email", "Student Name", "Student ID", "Grade", "Service Pin", "Total Hours", "Award Message", "Counselor Email"])
            for summary in self.summaries:
                student = summary["student"]
                if str(student.grade_level) in grades and summary["current_pin"]:
                    writer.writerow([student.email, student.full_name, student.student_id or "", student.grade_level or "",
                                     summary.get("award_label", summary["current_pin"]), summary["total_hours"], self._award_message(), student.counselor_email or ""])
        self.status.setText(f"Exported student Autocrat CSV: {path}")

    def export_counselor(self):
        grades = self._grades("Choose grades for counselor Autocrat export")
        if not grades:
            return
        path, _ = QFileDialog.getSaveFileName(self, "Export counselor Autocrat CSV", "csa_counselor_autocrat.csv", "CSV (*.csv)")
        if not path:
            return
        with open(path, "w", newline="", encoding="utf-8-sig") as file:
            writer = csv.writer(file)
            writer.writerow(["Counselor Email", "Student ID", "Student Name", "Grade", "Service Pin", "Google Form URL", "JWT", "Request Status"])
            for summary in self._owl_candidates():
                student = summary["student"]
                if str(student.grade_level) not in grades or not student.counselor_email:
                    continue
                token = generate_counselor_token(student.id, student.counselor_email)
                writer.writerow([student.counselor_email, student.student_id or "", student.full_name, student.grade_level or "",
                                 "Owl", build_counselor_google_form_url(student, token), token,
                                 "Received" if self._writeup(student) else "Pending"])
        self.status.setText(f"Exported counselor Autocrat CSV: {path}")

    def export_rubric(self):
        grades = self._grades("Choose grades for Owl rubric Autocrat export")
        if not grades:
            return
        path, _ = QFileDialog.getSaveFileName(self, "Export Owl rubric Autocrat CSV", "csa_owl_rubric_autocrat.csv", "CSV (*.csv)")
        if not path:
            return
        rows, target, percentage = self._owl_rows(grades)
        with open(path, "w", newline="", encoding="utf-8-sig") as file:
            writer = csv.writer(file)
            writer.writerow(["Rank", "Student ID", "Student Name", "Email", "Grade", "Owl Rubric Score", "Eligible Gold Students", "Top Percentage", "Owl Slots", "Group % of Eligible", "Top % of Eligible", "Group Gets Owl Pin"])
            for summary, score, rank, group_percent, gets_owl in rows:
                student = summary["student"]
                writer.writerow([rank, student.student_id or "", student.full_name, student.email, student.grade_level or "",
                                 "No data" if score is None else score, len(rows), percentage, target,
                                 f"{group_percent:.2f}%", f"{group_percent:.2f}%", "Yes" if gets_owl else "No"])
        self.status.setText(f"Exported Owl rubric Autocrat CSV: {path}")

    def export_history(self):
        path, _ = QFileDialog.getSaveFileName(self, "Export pin history CSV", "csa_pin_history.csv", "CSV (*.csv)")
        if not path:
            return
        headers, rows = pin_history_matrix(self._students())
        with open(path, "w", newline="", encoding="utf-8-sig") as file:
            writer = csv.writer(file)
            writer.writerow(headers)
            writer.writerows(rows)
        self.status.setText(f"Exported pin history CSV: {path}")

    def closeEvent(self, event):
        sync_workers = (
            getattr(self, "ms_cloud_sync_worker", None),
            getattr(self, "ms_counselor_sync_worker", None),
        )
        if any(worker is not None and worker.isRunning() for worker in sync_workers):
            QMessageBox.warning(
                self,
                "Microsoft import in progress",
                "Wait for the current Microsoft import to finish before closing the app.",
            )
            event.ignore()
            return
        worker = getattr(self, "graph_mail_worker", None)
        if worker is not None and worker.isRunning():
            QMessageBox.warning(
                self,
                "Email send in progress",
                "Wait for the current invitation send to finish before closing the app.",
            )
            event.ignore()
            return
        self._document_settings_save_timer.stop()
        self._persist_document_settings()
        if self.portal.server:
            self.portal.stop()
        super().closeEvent(event)

    def _overview_select_all(self, selected):
        if not hasattr(self, "student_table"):
            return
        self.student_table.blockSignals(True)
        for row in range(self.student_table.rowCount()):
            student_id = self.student_table.item(row, 1).data(Qt.ItemDataRole.UserRole)
            if selected:
                self._overview_checked_student_ids.add(student_id)
            else:
                self._overview_checked_student_ids.discard(student_id)
            self.student_table.item(row, 0).setCheckState(
                Qt.CheckState.Checked if selected else Qt.CheckState.Unchecked)
        self.student_table.blockSignals(False)

    def _overview_selection_changed(self, item):
        if item.column() != 0:
            return
        identity_item = self.student_table.item(item.row(), 1)
        if identity_item is None:
            return
        student_id = identity_item.data(Qt.ItemDataRole.UserRole)
        if student_id is None:
            return
        if item.checkState() == Qt.CheckState.Checked:
            self._overview_checked_student_ids.add(student_id)
        else:
            self._overview_checked_student_ids.discard(student_id)

    def apply_overview_batch(self):
        selected_ids = []
        for row in range(self.student_table.rowCount()):
            if self.student_table.item(row, 0).checkState() == Qt.CheckState.Checked:
                selected_ids.append(self.student_table.item(row, 2).text())
        if not selected_ids:
            QMessageBox.information(self, "Batch Override", "Select at least one student.")
            return
        standard_choice = self.overview_standard_batch.currentText()
        standard = "" if standard_choice in {"Keep/Calculated", "Reset Override"} else standard_choice
        owl_choice = self.overview_owl_batch.currentText()
        owl = None if owl_choice == "Keep Owl" else owl_choice == "Award Owl"
        session = SessionLocal()
        try:
            students = session.query(Student).filter(Student.student_id.in_(selected_ids)).all()
            for student in students:
                override = session.query(AwardOverride).filter_by(student_id=student.id).first()
                if standard_choice == "Reset Override":
                    if override:
                        session.delete(override)
                    student.admin_award_override = None
                    student.owl_override = None
                    student.owl_selected = False
                    continue
                existing_owl = bool(override and (override.owl_awarded or override.award == "Owl"))
                chosen_owl = existing_owl if owl is None else owl
                existing_standard = (override.standard_award if override else None)
                if override and existing_standard is None and override.award in AWARD_ORDER:
                    existing_standard = override.award
                chosen_standard = existing_standard if standard_choice == "Keep/Calculated" else standard
                if not chosen_standard and not chosen_owl:
                    if override:
                        session.delete(override)
                else:
                    if override is None:
                        override = AwardOverride(student_id=student.id, award=chosen_standard or "Owl")
                        session.add(override)
                    override.standard_award = chosen_standard or None
                    override.owl_awarded = chosen_owl
                    override.award = chosen_standard or "Owl"
                student.admin_award_override = None
                student.owl_override = True if chosen_owl else None
                student.owl_selected = chosen_owl
            session.commit()
        except Exception as error:
            session.rollback()
            QMessageBox.critical(self, "Batch Override", str(error))
            return
        finally:
            session.close()
        self.refresh_all()


def run():
    app = QApplication.instance() or QApplication([])
    app.setApplicationName("CSA Awards")
    app.setApplicationDisplayName("CSA Awards")
    app.setWindowIcon(QIcon(str(LOGO_PATH)))
    interrupted = False
    previous_sigint_handler = signal.getsignal(signal.SIGINT)

    def handle_interrupt(signum, frame):
        nonlocal interrupted
        interrupted = True
        app.quit()

    signal.signal(signal.SIGINT, handle_interrupt)
    try:
        window = CSADashboard()
        window.setWindowTitle("CSA Awards")
        window.setWindowIcon(QIcon(str(LOGO_PATH)))
        window.show()
        if interrupted:
            window.close()
            return 130
        exit_code = app.exec()
        return 130 if interrupted else exit_code
    finally:
        signal.signal(signal.SIGINT, previous_sigint_handler)


if __name__ == "__main__":
    raise SystemExit(run())
