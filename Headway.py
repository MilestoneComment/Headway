import os
import re
import shutil
import subprocess
import sys
import traceback
from datetime import datetime

try:
    import pythoncom
    import pywintypes
    import win32com.client as win32
    try:
        from win32com.client import constants as wc
    except Exception:
        wc = None
except ImportError:
    pythoncom = None
    pywintypes = None
    win32 = None
    wc = None

try:
    from pypdf import PdfWriter
except ImportError:
    PdfWriter = None

from PySide6.QtCore import QSettings
from PySide6.QtGui import QFont, QIcon
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QPlainTextEdit,
    QSizePolicy,
    QVBoxLayout,
    QWidget,
)


WD_HEADER_FOOTER_PRIMARY = 1
WD_ALERTS_NONE = 0
WD_DO_NOT_SAVE_CHANGES = 0
WD_SAVE_CHANGES = -1
WD_PAGE_BREAK = 7
WD_ALIGN_PARAGRAPH_CENTER = 1

# ---------------------------------------------------------------------------
# Watermark settings
# ---------------------------------------------------------------------------
WATERMARK_TEXT = "NOT FOR CONSTRUCTION"

# Pick the active look here. Compare them with watermark_test.py.
WATERMARK_PRESETS = {
    "Classic":   {"rgb": (192, 192, 192), "transparency": 0.50, "font": "Calibri"},
    "Assertive": {"rgb": (166, 166, 166), "transparency": 0.40, "font": "Calibri"},
    "RedAlert":  {"rgb": (192, 0, 0),     "transparency": 0.70, "font": "Calibri"},
    "Red20":     {"rgb": (192, 0, 0),     "transparency": 0.80, "font": "Calibri"},  # 20% opacity red
}
WATERMARK_PRESET = "Assertive"
WATERMARK_WIDTH_IN = 7.0
WATERMARK_HEIGHT_IN = 1.2
WATERMARK_ROTATION = 315

# Word's own watermark naming, so Word's "Remove Watermark" button also works
# and Headway can remove watermarks someone added by hand.
WATERMARK_PREFIX = "PowerPlusWaterMarkObject"

WD_EXPORT_FORMAT_PDF = 17

# Combined PDF name. {number} and {name} are read from the FIRST document
# (normally the division index), e.g. "Division 26 Electrical Specifications NFC.pdf"
NFC_PDF_NAME_FORMAT = "Division {number} {name} Specifications NFC.pdf"

# Standard MasterFormat names for the MEP divisions we issue.
DIVISION_NAMES = {
    "21": "Fire Suppression",
    "22": "Plumbing",
    "23": "HVAC",
    "25": "Integrated Automation",
    "26": "Electrical",
    "27": "Communications",
    "28": "Electronic Safety and Security",
}

MSO_TRUE = -1
MSO_FALSE = 0
MSO_TEXT_EFFECT1 = 0
WD_WRAP_NONE = 3
WD_RELATIVE_TO_PAGE = 1
WD_SHAPE_CENTER = -999995


def resource_path(relative_path):
    try:
        base_path = sys._MEIPASS
    except Exception:
        base_path = os.path.abspath(".")
    return os.path.join(base_path, relative_path)


APP_QSS = """
QWidget {
    background-color: #14171c;
    color: #e8eaed;
    font-family: "Segoe UI";
    font-size: 10pt;
}
QMainWindow {
    background-color: #101318;
}
QFrame#Card {
    background-color: #1b2027;
    border: 1px solid #2b313b;
    border-radius: 16px;
}
QLabel#TitleLabel {
    font-size: 19pt;
    font-weight: 700;
    color: #f4f6f8;
}
QLabel#SubTitleLabel {
    color: #aab3be;
    font-size: 10pt;
}
QLabel#SectionLabel {
    font-size: 11pt;
    font-weight: 600;
    color: #f0f3f6;
}
QLineEdit, QPlainTextEdit {
    background-color: #11151a;
    border: 1px solid #333a45;
    border-radius: 12px;
    padding: 10px 12px;
    selection-background-color: #3d6df2;
    color: #ffffff;
}
QLineEdit:disabled {
    background-color: #171b21;
    color: #7d8794;
    border: 1px solid #2a3038;
}
QPushButton {
    background-color: #2a313b;
    border: 1px solid #3b4552;
    border-radius: 12px;
    padding: 10px 16px;
    font-weight: 600;
}
QPushButton:hover {
    background-color: #313947;
}
QPushButton:pressed {
    background-color: #242b34;
}
QPushButton:disabled {
    background-color: #1a1f26;
    border: 1px solid #2a3038;
    color: #6b7280;
}
QPushButton#PrimaryButton {
    background-color: #4f46e5;
    border: 1px solid #6d65f2;
    color: white;
}
QPushButton#PrimaryButton:hover {
    background-color: #5d54f0;
}
QPushButton#BrowseButton {
    min-width: 110px;
}
QPushButton#CompactButton {
    padding: 6px 12px;
    min-width: 90px;
}
QCheckBox {
    spacing: 10px;
    color: #edf1f5;
}
QCheckBox::indicator {
    width: 13px;
    height: 13px;
    border-radius: 4px;
    border: 1px solid #4b5563;
    background: #11151a;
}
QCheckBox:disabled {
    color: #5f6873;
}
QCheckBox::indicator:disabled {
    background: #171b21;
    border: 1px solid #2a3038;
}
QCheckBox::indicator:checked {
    background: #4f46e5;
    border: 1px solid #7c74ff;
}
QRadioButton {
    spacing: 8px;
    color: #edf1f5;
}
QRadioButton::indicator {
    width: 13px;
    height: 13px;
    border-radius: 7px;
    border: 1px solid #4b5563;
    background: #11151a;
}
QRadioButton::indicator:checked {
    background: #4f46e5;
    border: 1px solid #7c74ff;
}
QLabel#HintLabel {
    color: #9ba6b2;
    font-size: 9pt;
}
QLabel#StatusBarLabel {
    background-color: #161b22;
    border: 1px solid #2b313b;
    border-radius: 12px;
    padding: 10px 12px;
    color: #c8d1db;
}
"""


class Card(QFrame):
    def __init__(self, parent=None):
        super(Card, self).__init__(parent)
        self.setObjectName("Card")
        self.setFrameShape(QFrame.StyledPanel)


class WordHeaderBatchTool(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("Headway")
        self.setWindowIcon(QIcon(resource_path("Headway.ico")))
        self.resize(980, 900)
        self.setMinimumSize(920, 860)

        self.log_file_path = None
        self._build_ui()
        self._apply_defaults()

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)

        outer = QVBoxLayout(central)
        outer.setContentsMargins(18, 18, 18, 18)
        outer.setSpacing(14)

        # Title card
        header_card = Card()
        header_layout = QVBoxLayout(header_card)
        header_layout.setContentsMargins(20, 18, 20, 18)
        header_layout.setSpacing(6)

        title = QLabel("Headway")
        title.setObjectName("TitleLabel")
        subtitle = QLabel(
            "Batch update Word headers from a master document, add or remove a NOT FOR CONSTRUCTION watermark, and optionally add an intentional blank page when the page count is odd."
        )
        subtitle.setObjectName("SubTitleLabel")
        subtitle.setWordWrap(True)
        header_layout.addWidget(title)
        header_layout.addWidget(subtitle)
        outer.addWidget(header_card)

        # Target folder picker card
        folder_card = Card()
        folder_layout = QVBoxLayout(folder_card)
        folder_layout.setContentsMargins(18, 16, 18, 16)
        folder_layout.setSpacing(10)

        folder_label = QLabel("Target Folder")
        folder_label.setObjectName("SectionLabel")
        folder_layout.addWidget(folder_label)

        folder_row = QHBoxLayout()
        folder_row.setSpacing(10)
        self.folder_edit = QLineEdit()
        self.folder_edit.setPlaceholderText("Select the folder containing the .docx files to update...")
        self.browse_folder_button = QPushButton("Browse...")
        self.browse_folder_button.setObjectName("BrowseButton")
        self.browse_folder_button.clicked.connect(self.browse_folder)
        folder_row.addWidget(self.folder_edit)
        folder_row.addWidget(self.browse_folder_button)
        folder_layout.addLayout(folder_row)

        folder_hint = QLabel(
            "Every .docx in this folder will be processed. Backups are created automatically before any changes."
        )
        folder_hint.setObjectName("HintLabel")
        folder_hint.setWordWrap(True)
        folder_layout.addWidget(folder_hint)
        outer.addWidget(folder_card)

        # Master document picker card
        master_card = Card()
        master_layout = QVBoxLayout(master_card)
        master_layout.setContentsMargins(18, 16, 18, 16)
        master_layout.setSpacing(10)

        master_label = QLabel("Master Document")
        master_label.setObjectName("SectionLabel")
        master_layout.addWidget(master_label)

        master_row = QHBoxLayout()
        master_row.setSpacing(10)
        self.master_edit = QLineEdit()
        self.master_edit.setPlaceholderText("Select the .docx whose header will be applied to every target file...")
        self.browse_master_button = QPushButton("Browse...")
        self.browse_master_button.setObjectName("BrowseButton")
        self.browse_master_button.clicked.connect(self.browse_master)
        master_row.addWidget(self.master_edit)
        master_row.addWidget(self.browse_master_button)
        master_layout.addLayout(master_row)

        master_hint = QLabel(
            "The primary header from this document is copied into every target. Tables, fonts, and formatting are preserved exactly as they appear."
        )
        master_hint.setObjectName("HintLabel")
        master_hint.setWordWrap(True)
        master_layout.addWidget(master_hint)
        outer.addWidget(master_card)

        # Middle row: Functions/Actions on left, Log on right
        middle_row = QHBoxLayout()
        middle_row.setSpacing(14)
        outer.addLayout(middle_row, 1)

        left_col = QVBoxLayout()
        left_col.setSpacing(8)
        middle_row.addLayout(left_col, 1)

        # Functions card
        function_card = Card()
        function_layout = QVBoxLayout(function_card)
        function_layout.setContentsMargins(18, 14, 18, 14)
        function_layout.setSpacing(8)

        function_label = QLabel("Functions")
        function_label.setObjectName("SectionLabel")
        function_layout.addWidget(function_label)

        self.update_header_check = QCheckBox("Update Header from Master")
        self.update_header_check.toggled.connect(self.update_master_state)
        self.add_blank_page_check = QCheckBox("Add blank page if total pages are odd")
        function_layout.addWidget(self.update_header_check)
        function_layout.addWidget(self.add_blank_page_check)

        divider = QFrame()
        divider.setFrameShape(QFrame.HLine)
        divider.setStyleSheet("color: #2b313b; background: #2b313b; max-height: 1px;")
        function_layout.addWidget(divider)

        self.nfc_pdf_check = QCheckBox(f'Watermark "{WATERMARK_TEXT}" + export combined PDF')
        self.nfc_pdf_check.toggled.connect(self.update_nfc_state)
        function_layout.addWidget(self.nfc_pdf_check)

        function_hint = QLabel("Use either option on its own, or run both together. Backups are made before any change.")
        self.function_hint = function_hint
        function_hint.setObjectName("HintLabel")
        function_hint.setWordWrap(True)
        # Reserve room for 3 wrapped lines so swapping hint text never clips.
        function_hint.setMinimumHeight(function_hint.fontMetrics().lineSpacing() * 3 + 6)
        function_layout.addWidget(function_hint)
        function_card.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
        left_col.addWidget(function_card)

        # Actions card
        action_card = Card()
        action_layout = QVBoxLayout(action_card)
        action_layout.setContentsMargins(14, 10, 14, 10)
        action_layout.setSpacing(6)

        action_label = QLabel("Actions")
        action_label.setObjectName("SectionLabel")
        action_layout.addWidget(action_label)

        button_row = QHBoxLayout()
        button_row.setSpacing(8)
        self.run_button = QPushButton("Run Batch Update")
        self.run_button.setObjectName("PrimaryButton")
        self.run_button.setStyleSheet("padding: 6px 12px;")
        self.run_button.clicked.connect(self.run_batch)
        self.clear_log_button = QPushButton("Clear Log")
        self.clear_log_button.setStyleSheet("padding: 6px 12px;")
        self.clear_log_button.clicked.connect(self.clear_log)
        button_row.addWidget(self.run_button)
        button_row.addWidget(self.clear_log_button)
        action_layout.addLayout(button_row)

        action_hint = QLabel(
            "Avoid copying during a batch run — Headway uses the clipboard internally."
        )
        action_hint.setObjectName("HintLabel")
        action_hint.setWordWrap(True)
        action_layout.addWidget(action_hint)
        action_card.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
        left_col.addWidget(action_card)

        # Settings card
        settings_card = Card()
        settings_layout = QVBoxLayout(settings_card)
        settings_layout.setContentsMargins(14, 10, 14, 10)
        settings_layout.setSpacing(6)

        settings_label = QLabel("Settings")
        settings_label.setObjectName("SectionLabel")
        settings_layout.addWidget(settings_label)

        default_folder_label = QLabel("Default Browse Location")
        default_folder_label.setObjectName("HintLabel")
        settings_layout.addWidget(default_folder_label)

        default_folder_row = QHBoxLayout()
        default_folder_row.setSpacing(8)
        self.default_folder_edit = QLineEdit()
        self.default_folder_edit.setReadOnly(True)
        self.default_folder_edit.setStyleSheet("padding: 5px 10px;")
        self.default_folder_edit.setText(self._default_path())
        self.change_default_button = QPushButton("Change...")
        self.change_default_button.setObjectName("BrowseButton")
        self.change_default_button.setStyleSheet("padding: 6px 12px;")
        self.change_default_button.clicked.connect(self.change_default_path)
        default_folder_row.addWidget(self.default_folder_edit)
        default_folder_row.addWidget(self.change_default_button)
        settings_layout.addLayout(default_folder_row)

        settings_card.setSizePolicy(QSizePolicy.Preferred, QSizePolicy.Fixed)
        left_col.addWidget(settings_card)

        left_col.addStretch(1)

        # Right column: Log only
        right_col = QVBoxLayout()
        right_col.setSpacing(14)
        middle_row.addLayout(right_col, 2)

        log_card = Card()
        log_layout = QVBoxLayout(log_card)
        log_layout.setContentsMargins(18, 16, 18, 16)
        log_layout.setSpacing(10)

        log_label = QLabel("Results")
        log_label.setObjectName("SectionLabel")
        log_layout.addWidget(log_label)

        self.log_box = QPlainTextEdit()
        self.log_box.setReadOnly(True)
        self.log_box.setMinimumHeight(150)
        self.log_box.setFont(QFont("Consolas", 10))
        log_layout.addWidget(self.log_box)
        right_col.addWidget(log_card, 1)

        self.status_label = QLabel("Ready.")
        self.status_label.setObjectName("StatusBarLabel")
        outer.addWidget(self.status_label)

    def _apply_defaults(self):
        self.update_header_check.setChecked(True)
        self.add_blank_page_check.setChecked(False)
        self.nfc_pdf_check.setChecked(False)
        self.update_nfc_state()

    def update_nfc_state(self):
        """Watermark PDF is a separate final step: lock out the other functions."""
        nfc = self.nfc_pdf_check.isChecked()
        if nfc:
            self.update_header_check.setChecked(False)
            self.add_blank_page_check.setChecked(False)
        self.update_header_check.setEnabled(not nfc)
        self.add_blank_page_check.setEnabled(not nfc)
        self.function_hint.setText("Separate final step: run headers and blank pages first. Your .docx files are NOT changed. Output is one watermarked PDF in the target folder." if nfc else "Use either option on its own, or run both together. Backups are made before any change.")
        self.update_master_state()

    def set_status(self, text):
        self.status_label.setText(text)

    def update_master_state(self):
        enabled = self.update_header_check.isChecked()
        self.master_edit.setEnabled(enabled)
        self.browse_master_button.setEnabled(enabled)

    def _default_path(self):
        settings = QSettings("Headway", "Headway")
        saved = settings.value("defaultBrowsePath", "")
        if saved and os.path.isdir(saved):
            return saved
        return os.path.expanduser("~/Documents")

    def change_default_path(self):
        new_path = QFileDialog.getExistingDirectory(
            self, "Choose Default Browse Location", self._default_path()
        )
        if new_path:
            settings = QSettings("Headway", "Headway")
            settings.setValue("defaultBrowsePath", new_path)
            self.default_folder_edit.setText(new_path)

    def browse_folder(self):
        folder = QFileDialog.getExistingDirectory(
            self, "Select Folder Containing Word Documents", self._default_path()
        )
        if folder:
            self.folder_edit.setText(folder)

    def browse_master(self):
        file_path, _ = QFileDialog.getOpenFileName(
            self,
            "Select Master Word Document",
            self._default_path(),
            "Word Documents (*.docx)"
        )
        if file_path:
            self.master_edit.setText(file_path)

    def clear_log(self):
        self.log_box.clear()
        self.set_status("Ready.")

    def log(self, message=""):
        timestamp = datetime.now().strftime("%H:%M:%S")
        line = f"[{timestamp}] {message}"
        self.log_box.appendPlainText(line)
        if self.log_file_path:
            try:
                with open(self.log_file_path, "a", encoding="utf-8") as f:
                    f.write(line + "\n")
            except Exception:
                pass
        QApplication.processEvents()

    def validate_inputs(self):
        folder = self.folder_edit.text().strip()
        master_path = self.master_edit.text().strip()
        do_header = self.update_header_check.isChecked()
        do_blank = self.add_blank_page_check.isChecked()
        do_nfc_pdf = self.nfc_pdf_check.isChecked()
        if do_nfc_pdf:
            # Separate function: never touch headers or blank pages here.
            do_header = False
            do_blank = False

        # QFileDialog returns paths with forward slashes. Convert to native
        # Windows separators before handing anything to Word COM.
        if folder:
            folder = os.path.normpath(folder)
        if master_path:
            master_path = os.path.normpath(master_path)

        if not folder:
            QMessageBox.critical(self, "Missing Folder", "Please select a target folder.")
            return None, None, None, None, None

        if not os.path.isdir(folder):
            QMessageBox.critical(self, "Invalid Folder", "The selected target folder does not exist.")
            return None, None, None, None, None

        if not do_header and not do_blank and not do_nfc_pdf:
            QMessageBox.critical(self, "No Function Selected", "Please select at least one function to run.")
            return None, None, None, None, None

        if do_header:
            if not master_path:
                QMessageBox.critical(self, "Missing Master", "Please select a master document.")
                return None, None, None, None, None
            if not os.path.isfile(master_path):
                QMessageBox.critical(self, "Invalid Master", "The selected master document does not exist.")
                return None, None, None, None, None
            if not master_path.lower().endswith(".docx"):
                QMessageBox.critical(self, "Invalid Master", "The master document must be a .docx file.")
                return None, None, None, None, None

        if win32 is None or pythoncom is None:
            QMessageBox.critical(
                self,
                "Missing Dependency",
                "pywin32 is not installed. Install it with: pip install pywin32"
            )
            return None, None, None, None, None

        if do_nfc_pdf and PdfWriter is None:
            QMessageBox.critical(
                self,
                "Missing Dependency",
                "pypdf is not installed. Install it with: pip install pypdf"
            )
            return None, None, None, None, None

        return folder, master_path, do_header, do_blank, do_nfc_pdf

    def get_docx_files(self, folder):
        files = []
        for name in os.listdir(folder):
            full_path = os.path.join(folder, name)
            if not os.path.isfile(full_path):
                continue
            if name.startswith("~$"):
                continue
            if name.lower().endswith(".docx"):
                files.append(full_path)
        files.sort(key=lambda p: os.path.basename(p).lower())
        return files

    def exclude_master_from_targets(self, files, master_path):
        if not master_path:
            return files
        master_normalized = os.path.normcase(os.path.abspath(master_path))
        return [
            f for f in files
            if os.path.normcase(os.path.abspath(f)) != master_normalized
        ]

    def create_backup_folder(self, source_folder):
        stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        backup_folder = os.path.join(source_folder, f"Backup_Before_Header_Update_{stamp}")
        os.makedirs(backup_folder, exist_ok=True)
        return backup_folder

    def backup_file(self, file_path, backup_folder):
        file_name = os.path.basename(file_path)
        backup_path = os.path.join(backup_folder, file_name)
        shutil.copy2(file_path, backup_path)
        return backup_path

    def format_exception(self, exc):
        parts = [f"{type(exc).__name__}: {exc}"]
        if pywintypes is not None and isinstance(exc, pywintypes.com_error):
            try:
                if len(exc.args) > 1 and exc.args[1]:
                    parts.append(f"COM message: {exc.args[1]}")
            except Exception:
                pass
            try:
                if len(exc.args) > 2 and exc.args[2]:
                    parts.append(f"COM details: {exc.args[2]}")
            except Exception:
                pass
        return " | ".join(parts)

    def set_header_from_master(self, target_doc, master_doc):
        """Copy the master's primary header into every section of the target doc.

        The master's primary header range is copied to the system clipboard,
        then pasted into each section's primary header in the target. This
        preserves tables, fonts, and all formatting because Word handles
        the paste natively (identical to a manual paste in Word).
        """
        # Re-fetch the master header range and re-copy each time. This is
        # defensive: any operation could theoretically clear the clipboard,
        # so we ensure it is fresh for every target document.
        master_header_range = master_doc.Sections(1).Headers(WD_HEADER_FOOTER_PRIMARY).Range
        master_header_range.Copy()

        section_count = target_doc.Sections.Count
        headers_written = 0

        for section_index in range(1, section_count + 1):
            section = target_doc.Sections(section_index)
            header = section.Headers(WD_HEADER_FOOTER_PRIMARY)

            # Break inheritance so this section gets its own copy of the
            # master header rather than inheriting from a previous section.
            try:
                header.LinkToPrevious = False
            except Exception:
                pass

            # Clear the existing header content, then paste the master's
            # content into the now-empty header range.
            target_range = header.Range
            target_range.Delete()
            target_range.Paste()
            headers_written += 1

        return section_count, headers_written

    def parse_division(self, doc_text, file_name):
        """Return (number, name) from the first document's text.

        Looks for, in order:
          1. "DIVISION 26 ELECTRICAL" (the index page title)
          2. "SECTION 26 0519 ..."    (a regular spec section)
          3. the filename, e.g. "26 0519 Title" or "00 DIVISION 26 ..."
        The name comes from DIVISION_NAMES when the number is known,
        otherwise from the title text found in the document.
        """
        number = None
        found_name = None

        match = re.search(r"DIVISION\s+(\d{2})\b[ \t\-\u2013\u2014:]*([A-Za-z][A-Za-z ,&/]*)?", doc_text, re.IGNORECASE)
        if match and match.group(1) != "00":
            number = match.group(1)
            if match.group(2):
                found_name = match.group(2).strip().title()

        if number is None:
            match = re.search(r"SECTION\s+(\d{2})\s?\d{2}\s?\d{2}", doc_text, re.IGNORECASE)
            if match:
                number = match.group(1)

        if number is None:
            stem = os.path.splitext(file_name)[0]
            match = re.search(r"DIVISION\s*(\d{2})", stem, re.IGNORECASE) or \
                re.match(r"\s*(\d{2})\s?\d{2}\s?\d{2}\b", stem)
            if match and match.group(1) != "00":
                number = match.group(1)

        if number is None:
            return None, None
        return number, DIVISION_NAMES.get(number, found_name or "")

    def detect_division_from_first_doc(self, word_app, first_file, temp_folder):
        """Open a read-only temp copy of the first document and read its title."""
        probe_folder = os.path.join(temp_folder, "_probe")
        os.makedirs(probe_folder, exist_ok=True)
        probe_path = self.copy_to_temp_for_edit(first_file, probe_folder)
        doc = word_app.Documents.Open(
            FileName=probe_path,
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
            Visible=False,
            NoEncodingDialog=True,
        )
        try:
            end = min(doc.Content.End, 4000)
            doc_text = doc.Range(0, end).Text or ""
        finally:
            doc.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
        return self.parse_division(doc_text, os.path.basename(first_file))

    def build_nfc_pdf_name(self, number, name, folder):
        if number:
            file_name = NFC_PDF_NAME_FORMAT.format(number=number, name=name).replace("  ", " ")
        else:
            file_name = f"{os.path.basename(folder)} Specifications NFC.pdf"
        # Strip characters Windows does not allow in filenames.
        return re.sub(r'[<>:"/\\|?*]', "", file_name).strip()

    def merge_pdfs(self, part_paths, output_path):
        """Combine the per-spec PDFs (already in filename order) into one file."""
        writer = PdfWriter()
        for part in part_paths:
            writer.append(part)
        page_total = len(writer.pages)
        with open(output_path, "wb") as f:
            writer.write(f)
        writer.close()
        return page_total

    def remove_watermark(self, doc):
        """Delete every header shape whose name starts with WATERMARK_PREFIX.

        HeaderFooter.Shapes returns header shapes for the whole document, so
        the first pass usually catches everything. Loop backwards because we
        delete while iterating.
        """
        removed = 0
        for section_index in range(1, doc.Sections.Count + 1):
            for header_kind in (1, 2, 3):
                shapes = doc.Sections(section_index).Headers(header_kind).Shapes
                for shape_index in range(shapes.Count, 0, -1):
                    try:
                        shape = shapes(shape_index)
                        if str(shape.Name).startswith(WATERMARK_PREFIX):
                            shape.Delete()
                            removed += 1
                    except Exception:
                        pass
        return removed

    def add_watermark(self, doc):
        """Stamp a diagonal watermark into each section's primary header.

        Removes any existing watermark first so it never stacks. Skips
        sections linked to the previous header (they already show it).
        The shape floats behind text, so pagination does not change.
        """
        self.remove_watermark(doc)
        preset = WATERMARK_PRESETS[WATERMARK_PRESET]
        r, g, b = preset["rgb"]
        added = 0

        for section_index in range(1, doc.Sections.Count + 1):
            header = doc.Sections(section_index).Headers(WD_HEADER_FOOTER_PRIMARY)
            if section_index > 1 and header.LinkToPrevious:
                continue

            shape = header.Shapes.AddTextEffect(
                MSO_TEXT_EFFECT1, WATERMARK_TEXT, preset["font"], 1,
                MSO_TRUE, MSO_FALSE, 0, 0, header.Range,
            )
            shape.Name = f"{WATERMARK_PREFIX}_NFC_{section_index}"
            shape.TextEffect.NormalizedHeight = MSO_FALSE
            shape.Line.Visible = MSO_FALSE
            shape.Fill.Visible = MSO_TRUE
            shape.Fill.Solid()
            shape.Fill.ForeColor.RGB = r + (g << 8) + (b << 16)
            shape.Fill.Transparency = preset["transparency"]
            shape.Rotation = WATERMARK_ROTATION

            shape.LockAspectRatio = MSO_FALSE
            shape.Width = WATERMARK_WIDTH_IN * 72
            shape.Height = WATERMARK_HEIGHT_IN * 72
            shape.LockAspectRatio = MSO_TRUE

            shape.WrapFormat.AllowOverlap = MSO_TRUE
            shape.WrapFormat.Type = WD_WRAP_NONE
            shape.RelativeHorizontalPosition = WD_RELATIVE_TO_PAGE
            shape.RelativeVerticalPosition = WD_RELATIVE_TO_PAGE
            shape.Left = WD_SHAPE_CENTER
            shape.Top = WD_SHAPE_CENTER
            added += 1

        return added

    def document_ends_with_intentional_blank_note(self, doc):
        try:
            content_text = doc.Content.Text.rstrip()
            target = "This page left blank intentionally"
            return content_text.endswith(target)
        except Exception:
            return False

    def repaginate_document(self, doc):
        try:
            doc.Repaginate()
        except Exception:
            pass

    def get_page_count(self, doc):
        self.repaginate_document(doc)
        try:
            if wc is not None:
                return int(doc.ComputeStatistics(wc.wdStatisticPages))
        except Exception:
            pass
        try:
            return int(doc.BuiltInDocumentProperties("Number of Pages"))
        except Exception:
            return None

    def append_intentional_blank_page(self, doc):
        if self.document_ends_with_intentional_blank_note(doc):
            return False, "Skipped blank page. Intentional blank-page note already exists at end of document."

        page_count = self.get_page_count(doc)
        if page_count is None:
            return False, "Could not determine page count."

        if page_count % 2 == 0:
            return False, f"No blank page added. Page count is already even: {page_count}."

        end_range = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
        end_range.InsertBreak(WD_PAGE_BREAK)

        note_range = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
        note_text = "This page left blank intentionally"
        note_range.InsertAfter(note_text)

        formatted_range = doc.Paragraphs.Last.Range
        try:
            formatted_range.ParagraphFormat.Alignment = WD_ALIGN_PARAGRAPH_CENTER
        except Exception:
            pass

        try:
            formatted_range.Font.Bold = True
        except Exception:
            pass

        try:
            formatted_range.Font.Italic = True
        except Exception:
            pass

        try:
            formatted_range.ParagraphFormat.SpaceBefore = 18
            formatted_range.ParagraphFormat.SpaceAfter = 0
        except Exception:
            pass

        new_count = self.get_page_count(doc)
        return True, f"Blank page added. Page count changed from {page_count} to {new_count}."

    def update_document(self, word_app, local_file_path, master_doc, do_header, do_blank, pdf_output_path=None):
        doc = None
        stage = "START"

        try:
            stage = "OPEN"
            doc = word_app.Documents.Open(
                FileName=local_file_path,
                ConfirmConversions=False,
                ReadOnly=False,
                AddToRecentFiles=False,
                Visible=False,
                NoEncodingDialog=True
            )

            section_count = doc.Sections.Count
            headers_written = 0
            blank_page_message = "Blank-page option not selected."
            watermark_message = "No watermark."

            if do_header and master_doc is not None:
                stage = "HEADER_COPY_PASTE"
                section_count, headers_written = self.set_header_from_master(doc, master_doc)

            # NFC PDF mode: watermark runs AFTER the header paste (which would
            # wipe it) and BEFORE the blank-page check. It floats behind text,
            # so it does not change the page count.
            if pdf_output_path:
                stage = "WATERMARK_ADD"
                stamped = self.add_watermark(doc)
                watermark_message = f"Watermark added to {stamped} section header(s)."

            if do_blank:
                stage = "BLANK_PAGE"
                _, blank_page_message = self.append_intentional_blank_page(doc)

            if pdf_output_path:
                # Export the temp copy to PDF and close WITHOUT saving. The
                # source .docx is never copied back, so it stays original.
                stage = "EXPORT_PDF"
                doc.ExportAsFixedFormat(
                    OutputFileName=pdf_output_path,
                    ExportFormat=WD_EXPORT_FORMAT_PDF,
                )
                stage = "CLOSE"
                doc.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
                doc = None
                return True, (
                    f"Exported to PDF. Sections: {section_count}, "
                    f"primary headers written: {headers_written}. {watermark_message} {blank_page_message}"
                )

            stage = "SAVE"
            doc.Save()

            stage = "CLOSE"
            doc.Close(SaveChanges=WD_SAVE_CHANGES)
            doc = None

            return True, (
                f"Updated successfully. Sections: {section_count}, "
                f"primary headers written: {headers_written}. {watermark_message} {blank_page_message}"
            )

        except Exception as exc:
            error_text = self.format_exception(exc)
            if doc is not None:
                try:
                    doc.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
                except Exception as close_exc:
                    error_text += f" | Close after failure also failed: {self.format_exception(close_exc)}"
            return False, f"{stage} FAILED: {error_text}"

    def create_temp_work_folder(self):
        base_temp = os.path.join(os.environ.get("TEMP", os.getcwd()), "Headway")
        stamp = datetime.now().strftime("%Y-%m-%d_%H-%M-%S")
        temp_folder = os.path.join(base_temp, f"run_{stamp}")
        os.makedirs(temp_folder, exist_ok=True)
        return temp_folder

    def copy_to_temp_for_edit(self, source_file_path, temp_folder):
        file_name = os.path.basename(source_file_path)
        temp_file_path = os.path.join(temp_folder, file_name)
        shutil.copy2(source_file_path, temp_file_path)
        return temp_file_path

    def copy_back_from_temp(self, temp_file_path, destination_file_path):
        shutil.copy2(temp_file_path, destination_file_path)

    def cleanup_temp_folder(self, temp_folder):
        try:
            if os.path.isdir(temp_folder):
                shutil.rmtree(temp_folder, ignore_errors=True)
        except Exception:
            pass

    def start_word_app(self):
        word_app = win32.DispatchEx("Word.Application")
        word_app.Visible = False
        word_app.DisplayAlerts = WD_ALERTS_NONE
        try:
            word_app.ScreenUpdating = False
        except Exception:
            pass
        try:
            word_app.AutomationSecurity = 3
        except Exception:
            pass
        return word_app

    def open_master_document(self, word_app, master_path):
        return word_app.Documents.Open(
            FileName=master_path,
            ConfirmConversions=False,
            ReadOnly=True,
            AddToRecentFiles=False,
            Visible=False,
            NoEncodingDialog=True
        )

    def run_batch(self):
        folder, master_path, do_header, do_blank, do_nfc_pdf = self.validate_inputs()
        if not folder:
            return

        files = self.get_docx_files(folder)

        # If the master happens to live inside the target folder, do not
        # try to update it as one of its own targets.
        if do_header and master_path:
            files = self.exclude_master_from_targets(files, master_path)

        if not files:
            QMessageBox.information(self, "No Files Found", "No .docx files were found to process in the selected folder.")
            return

        if do_nfc_pdf:
            plan_text = (
                "NFC PDF mode: your .docx files will NOT be changed. Each file is processed "
                "on a temp copy, watermarked, exported, and combined into one PDF."
            )
        else:
            plan_text = "The tool will create backup copies and then process each file using the selected functions."

        confirm = QMessageBox.question(
            self,
            "Confirm Batch Update",
            f"Found {len(files)} .docx file(s) to process.\n\n"
            f"{plan_text}\n\n"
            f"Do you want to continue?",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.Yes,
        )
        if confirm != QMessageBox.Yes:
            return

        self.log_box.clear()
        self.set_status("Processing...")

        success_count = 0
        fail_count = 0
        pdf_parts = []
        combined_ok = False
        temp_work_folder = self.create_temp_work_folder()
        combined_pdf_path = None  # NFC mode: named after Word reads the first document
        if do_nfc_pdf:
            # Leave nothing behind but the final PDF in the target folder.
            # The log and all working files live in the temp folder, which
            # is deleted when the run finishes.
            backup_folder = None
            output_folder = folder
            log_folder = temp_work_folder
        else:
            backup_folder = self.create_backup_folder(folder)
            output_folder = backup_folder
            log_folder = backup_folder
        self.log_file_path = os.path.join(log_folder, "log.txt")

        with open(self.log_file_path, "w", encoding="utf-8") as f:
            f.write("Headway Log\n")
            f.write("=" * 80 + "\n")

        self.log(f"Selected folder: {folder}")
        self.log(f"Master document: {master_path if do_header else '(not used)'}")
        if do_nfc_pdf:
            self.log("NFC PDF mode: source .docx files will NOT be modified or backed up.")
            self.log(f"Combined PDF will be saved in: {output_folder}")
        else:
            self.log(f"Backup folder created: {backup_folder}")
        self.log(f"Temporary local work folder: {temp_work_folder}")
        self.log(f"Log file: {self.log_file_path}")
        self.log(f"Update Header from Master selected: {do_header}")
        self.log(f"Watermark + combined PDF selected: {do_nfc_pdf} ({WATERMARK_TEXT}, preset {WATERMARK_PRESET})")
        self.log(f"Add blank page if odd selected: {do_blank}")
        self.log(f"Files found: {len(files)}")
        self.log("-" * 70)

        pythoncom.CoInitialize()
        word_app = None
        master_doc = None

        try:
            self.log("Starting fresh Microsoft Word COM instance...")
            word_app = self.start_word_app()
            self.log("Microsoft Word COM instance started successfully.")

            if do_header:
                self.log(f"Copying master document to local temp folder for safe access...")
                try:
                    local_master_path = self.copy_to_temp_for_edit(master_path, temp_work_folder)
                    self.log(f"Master copied to: {local_master_path}")
                except Exception as exc:
                    self.log(f"FATAL: Could not copy master to temp folder: {self.format_exception(exc)}")
                    raise

                self.log(f"Opening local master copy (read-only): {local_master_path}")
                try:
                    master_doc = self.open_master_document(word_app, local_master_path)
                    self.log("Master document opened successfully.")
                except Exception as exc:
                    self.log(f"FATAL: Could not open master document: {self.format_exception(exc)}")
                    self.log("Hint: confirm the master is not currently open in another Word window, "
                             "and that you have read access to the file.")
                    raise

            if do_nfc_pdf:
                self.log(f"Reading division from first document: {os.path.basename(files[0])}")
                try:
                    div_number, div_name = self.detect_division_from_first_doc(
                        word_app, files[0], temp_work_folder
                    )
                except Exception as exc:
                    div_number, div_name = None, None
                    self.log(f"  WARNING: could not read first document: {self.format_exception(exc)}")
                if div_number:
                    self.log(f"  Detected: Division {div_number} {div_name}")
                else:
                    self.log("  WARNING: no division found. Using the folder name instead.")
                combined_pdf_path = os.path.join(
                    output_folder, self.build_nfc_pdf_name(div_number, div_name, folder)
                )
                self.log(f"  Combined PDF will be: {os.path.basename(combined_pdf_path)}")
                self.log("-" * 70)

            for index, file_path in enumerate(files, start=1):
                file_name = os.path.basename(file_path)
                self.set_status(f"Processing {index} of {len(files)}: {file_name}")
                self.log(f"[{index}/{len(files)}] {file_name}")
                self.log(f"  Source path: {file_path}")

                if not do_nfc_pdf:
                    try:
                        backup_path = self.backup_file(file_path, backup_folder)
                        self.log(f"  BACKUP SUCCESS: {backup_path}")
                    except Exception as exc:
                        fail_count += 1
                        self.log(f"  BACKUP FAILED: {self.format_exception(exc)}")
                        self.log("")
                        continue

                try:
                    temp_file_path = self.copy_to_temp_for_edit(file_path, temp_work_folder)
                    self.log(f"  TEMP COPY SUCCESS: {temp_file_path}")
                except Exception as exc:
                    fail_count += 1
                    self.log(f"  TEMP COPY FAILED: {self.format_exception(exc)}")
                    self.log("")
                    continue

                part_pdf_path = (
                    os.path.join(temp_work_folder, f"part_{index:03d}.pdf") if do_nfc_pdf else None
                )
                ok, message = self.update_document(
                    word_app, temp_file_path, master_doc, do_header, do_blank, part_pdf_path
                )
                if not ok:
                    fail_count += 1
                    self.log(f"  UPDATE FAILED: {message}")
                    self.log("")
                    continue

                self.log(f"  UPDATE SUCCESS: {message}")

                if do_nfc_pdf:
                    # Nothing is copied back: the source .docx stays original.
                    pdf_parts.append(part_pdf_path)
                    success_count += 1
                    self.log("")
                    continue

                try:
                    self.copy_back_from_temp(temp_file_path, file_path)
                    success_count += 1
                    self.log("  COPY BACK SUCCESS: Updated file copied back to source location.")
                except Exception as exc:
                    fail_count += 1
                    self.log(f"  COPY BACK FAILED: {self.format_exception(exc)}")

                self.log("")

            if do_nfc_pdf:
                if pdf_parts:
                    self.set_status("Combining PDFs...")
                    self.log(f"Combining {len(pdf_parts)} PDF(s) into one file...")
                    try:
                        page_total = self.merge_pdfs(pdf_parts, combined_pdf_path)
                        combined_ok = True
                        self.log(f"COMBINED PDF SUCCESS: {combined_pdf_path} ({page_total} pages)")
                    except Exception as exc:
                        self.log(f"COMBINED PDF FAILED: {self.format_exception(exc)}")
                        self.log("Hint: if a PDF with that name is open in a PDF viewer, close it and run again.")
                else:
                    self.log("No PDFs were exported, so no combined PDF was created.")

        except Exception as exc:
            fatal_message = self.format_exception(exc)
            self.log("FATAL ERROR: Failed while starting or controlling Microsoft Word automation.")
            self.log(f"Reason: {fatal_message}")
            self.log(traceback.format_exc())
            remaining = len(files) - success_count - fail_count
            if remaining > 0:
                fail_count += remaining

        finally:
            try:
                if master_doc is not None:
                    self.log("Closing master document...")
                    master_doc.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
                    self.log("Master document closed.")
            except Exception as exc:
                self.log(f"WARNING: Failed to close master document cleanly: {self.format_exception(exc)}")
            try:
                if word_app is not None:
                    self.log("Closing Microsoft Word COM instance...")
                    word_app.Quit()
                    self.log("Microsoft Word COM instance closed.")
            except Exception as exc:
                self.log(f"WARNING: Failed to close Word cleanly: {self.format_exception(exc)}")
            pythoncom.CoUninitialize()
            self.log(f"Cleaning temporary local work folder: {temp_work_folder}")
            self.cleanup_temp_folder(temp_work_folder)

        self.log("-" * 70)
        self.log(f"Complete. Successes: {success_count}, Failures: {fail_count}")

        if do_nfc_pdf:
            if combined_ok:
                location_text = f"Combined PDF saved here:\n{combined_pdf_path}"
                if fail_count:
                    location_text += f"\n\nWARNING: the PDF is missing {fail_count} spec(s). Do not issue it."
            else:
                location_text = "Combined PDF was NOT created. See the log."
            if combined_ok and fail_count == 0:
                try:
                    subprocess.Popen(["explorer", "/select,", combined_pdf_path])
                except Exception:
                    pass
            log_text = "Details are in the Results panel (no log file is kept for watermark runs)."
        else:
            location_text = f"Backups saved here:\n{backup_folder}"
            log_text = f"Log file saved here:\n{self.log_file_path}"

        if fail_count == 0 and (not do_nfc_pdf or combined_ok):
            self.set_status(f"Done. {success_count} file(s) updated successfully.")
            QMessageBox.information(
                self,
                "Batch Complete",
                f"Finished successfully.\n\n"
                f"Updated files: {success_count}\n"
                f"Failed files: {fail_count}\n\n"
                f"{location_text}\n\n"
                f"{log_text}"
            )
        else:
            self.set_status(f"Done with issues. Successes: {success_count}, Failures: {fail_count}")
            QMessageBox.warning(
                self,
                "Batch Complete With Issues",
                f"The batch finished with some issues.\n\n"
                f"Updated files: {success_count}\n"
                f"Failed files: {fail_count}\n\n"
                f"See the log for details.\n\n"
                f"{location_text}\n\n"
                f"{log_text}"
            )


def main():
    app = QApplication(sys.argv)
    app.setWindowIcon(QIcon(resource_path("Headway.ico")))
    app.setStyleSheet(APP_QSS)
    window = WordHeaderBatchTool()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()