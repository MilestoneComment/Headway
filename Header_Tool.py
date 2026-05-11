import os
import shutil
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

from PySide6.QtCore import Qt
from PySide6.QtGui import QFont
from PySide6.QtWidgets import (
    QApplication,
    QCheckBox,
    QFileDialog,
    QFrame,
    QGridLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QPlainTextEdit,
    QSizePolicy,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)


WD_HEADER_FOOTER_PRIMARY = 1
WD_ALERTS_NONE = 0
WD_DO_NOT_SAVE_CHANGES = 0
WD_SAVE_CHANGES = -1
WD_PAGE_BREAK = 7
WD_ALIGN_PARAGRAPH_CENTER = 1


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
QLineEdit, QTextEdit, QPlainTextEdit {
    background-color: #11151a;
    border: 1px solid #333a45;
    border-radius: 12px;
    padding: 10px 12px;
    selection-background-color: #3d6df2;
    color: #ffffff;
}
QTextEdit:disabled, QLineEdit:disabled {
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
QCheckBox {
    spacing: 10px;
    color: #edf1f5;
}
QCheckBox::indicator {
    width: 18px;
    height: 18px;
    border-radius: 6px;
    border: 1px solid #4b5563;
    background: #11151a;
}
QCheckBox::indicator:checked {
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
        self.resize(980, 860)
        self.setMinimumSize(920, 780)

        self.log_file_path = None
        self._build_ui()
        self._apply_defaults()

    def _build_ui(self):
        central = QWidget()
        self.setCentralWidget(central)

        outer = QVBoxLayout(central)
        outer.setContentsMargins(18, 18, 18, 18)
        outer.setSpacing(14)

        header_card = Card()
        header_layout = QVBoxLayout(header_card)
        header_layout.setContentsMargins(20, 18, 20, 18)
        header_layout.setSpacing(6)

        title = QLabel("")
        title.setObjectName("TitleLabel")
        subtitle = QLabel(
            "Batch update Word headers and optionally add an intentional blank page when the page count is odd."
        )
        subtitle.setObjectName("SubTitleLabel")
        subtitle.setWordWrap(True)
        header_layout.addWidget(title)
        header_layout.addWidget(subtitle)
        outer.addWidget(header_card)

        folder_card = Card()
        folder_layout = QVBoxLayout(folder_card)
        folder_layout.setContentsMargins(18, 16, 18, 16)
        folder_layout.setSpacing(10)

        folder_label = QLabel("Folder")
        folder_label.setObjectName("SectionLabel")
        folder_layout.addWidget(folder_label)

        folder_row = QHBoxLayout()
        folder_row.setSpacing(10)
        self.folder_edit = QLineEdit()
        self.folder_edit.setPlaceholderText("Select the folder containing the .docx files...")
        self.browse_button = QPushButton("Browse...")
        self.browse_button.setObjectName("BrowseButton")
        self.browse_button.clicked.connect(self.browse_folder)
        folder_row.addWidget(self.folder_edit)
        folder_row.addWidget(self.browse_button)
        folder_layout.addLayout(folder_row)
        outer.addWidget(folder_card)

        middle_row = QHBoxLayout()
        middle_row.setSpacing(14)
        outer.addLayout(middle_row, 1)

        left_col = QVBoxLayout()
        left_col.setSpacing(14)
        middle_row.addLayout(left_col, 1)

        function_card = Card()
        function_layout = QVBoxLayout(function_card)
        function_layout.setContentsMargins(18, 16, 18, 16)
        function_layout.setSpacing(12)

        function_label = QLabel("Functions")
        function_label.setObjectName("SectionLabel")
        function_layout.addWidget(function_label)

        self.update_header_check = QCheckBox("Update Header")
        self.update_header_check.toggled.connect(self.update_header_text_state)
        self.add_blank_page_check = QCheckBox("Add blank page if total pages are odd")
        function_layout.addWidget(self.update_header_check)
        function_layout.addWidget(self.add_blank_page_check)

        function_hint = QLabel(
            "Use either option on its own, or run both together in a single pass."
        )
        function_hint.setObjectName("HintLabel")
        function_hint.setWordWrap(True)
        function_layout.addWidget(function_hint)
        left_col.addWidget(function_card)

        action_card = Card()
        action_layout = QVBoxLayout(action_card)
        action_layout.setContentsMargins(18, 16, 18, 16)
        action_layout.setSpacing(12)

        action_label = QLabel("Actions")
        action_label.setObjectName("SectionLabel")
        action_layout.addWidget(action_label)

        button_row = QHBoxLayout()
        button_row.setSpacing(10)
        self.run_button = QPushButton("Run Batch Update")
        self.run_button.setObjectName("PrimaryButton")
        self.run_button.clicked.connect(self.run_batch)
        self.clear_log_button = QPushButton("Clear Log")
        self.clear_log_button.clicked.connect(self.clear_log)
        button_row.addWidget(self.run_button)
        button_row.addWidget(self.clear_log_button)
        action_layout.addLayout(button_row)

        action_hint = QLabel(
            "Backups remain enabled for safety while you test and get comfortable with the tool."
        )
        action_hint.setObjectName("HintLabel")
        action_hint.setWordWrap(True)
        action_layout.addWidget(action_hint)
        left_col.addWidget(action_card)
        left_col.addStretch(1)

        right_col = QVBoxLayout()
        right_col.setSpacing(14)
        middle_row.addLayout(right_col, 2)

        header_input_card = Card()
        header_input_layout = QVBoxLayout(header_input_card)
        header_input_layout.setContentsMargins(18, 16, 18, 16)
        header_input_layout.setSpacing(10)

        header_input_label = QLabel("Header Text")
        header_input_label.setObjectName("SectionLabel")
        header_input_layout.addWidget(header_input_label)

        self.header_text = QTextEdit()
        self.header_text.setPlaceholderText(
            "Enter the header text here. Keep your spacing and line breaks the way you want them written into Word."
        )
        self.header_text.setMinimumHeight(220)
        header_input_layout.addWidget(self.header_text)

        header_hint = QLabel(
            "Current behavior updates only the primary header in each section."
        )
        header_hint.setObjectName("HintLabel")
        header_hint.setWordWrap(True)
        header_input_layout.addWidget(header_hint)
        right_col.addWidget(header_input_card, 1)

        log_card = Card()
        log_layout = QVBoxLayout(log_card)
        log_layout.setContentsMargins(18, 16, 18, 16)
        log_layout.setSpacing(10)

        log_label = QLabel("Results")
        log_label.setObjectName("SectionLabel")
        log_layout.addWidget(log_label)

        self.log_box = QPlainTextEdit()
        self.log_box.setReadOnly(True)
        self.log_box.setMinimumHeight(280)
        self.log_box.setFont(QFont("Consolas", 10))
        log_layout.addWidget(self.log_box)
        right_col.addWidget(log_card, 1)

        self.status_label = QLabel("Ready.")
        self.status_label.setObjectName("StatusBarLabel")
        outer.addWidget(self.status_label)

    def _apply_defaults(self):
        self.update_header_check.setChecked(True)
        self.add_blank_page_check.setChecked(False)
        self.update_header_text_state()

    def set_status(self, text):
        self.status_label.setText(text)

    def update_header_text_state(self):
        self.header_text.setEnabled(self.update_header_check.isChecked())

    def browse_folder(self):
        folder = QFileDialog.getExistingDirectory(self, "Select Folder Containing Word Documents")
        if folder:
            self.folder_edit.setText(folder)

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
        header_text = self.header_text.toPlainText().rstrip("\n")
        do_header = self.update_header_check.isChecked()
        do_blank = self.add_blank_page_check.isChecked()

        if not folder:
            QMessageBox.critical(self, "Missing Folder", "Please select a folder.")
            return None, None, None, None

        if not os.path.isdir(folder):
            QMessageBox.critical(self, "Invalid Folder", "The selected folder does not exist.")
            return None, None, None, None

        if not do_header and not do_blank:
            QMessageBox.critical(self, "No Function Selected", "Please select at least one function to run.")
            return None, None, None, None

        if do_header and not header_text.strip():
            QMessageBox.critical(self, "Missing Header", "Please enter the header text.")
            return None, None, None, None

        if win32 is None or pythoncom is None:
            QMessageBox.critical(
                self,
                "Missing Dependency",
                "pywin32 is not installed. Install it with: pip install pywin32"
            )
            return None, None, None, None

        return folder, header_text, do_header, do_blank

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

    def set_header_text(self, header, header_text):
        header.Range.Text = header_text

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
        if wc is not None:
            end_range.InsertBreak(wc.wdPageBreak)
        else:
            end_range.InsertBreak(WD_PAGE_BREAK)

        note_range = doc.Range(doc.Content.End - 1, doc.Content.End - 1)
        note_text = "This page left blank intentionally"
        note_range.InsertAfter(note_text)

        formatted_range = doc.Paragraphs.Last.Range
        try:
            if wc is not None:
                formatted_range.ParagraphFormat.Alignment = wc.wdAlignParagraphCenter
            else:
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

    def update_document(self, word_app, local_file_path, header_text, do_header, do_blank):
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
            header_count_written = 0
            blank_page_message = "Blank-page option not selected."

            if do_header:
                stage = "HEADER_WRITE"
                for section_index in range(1, section_count + 1):
                    section = doc.Sections(section_index)
                    header = section.Headers(WD_HEADER_FOOTER_PRIMARY)
                    try:
                        header.LinkToPrevious = False
                    except Exception:
                        pass
                    self.set_header_text(header, header_text)
                    header_count_written += 1

            if do_blank:
                stage = "BLANK_PAGE"
                _, blank_page_message = self.append_intentional_blank_page(doc)

            stage = "SAVE"
            doc.Save()

            stage = "CLOSE"
            doc.Close(SaveChanges=WD_SAVE_CHANGES)
            doc = None

            return True, (
                f"Updated successfully. Sections: {section_count}, "
                f"primary headers written: {header_count_written}. {blank_page_message}"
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
        base_temp = os.path.join(os.environ.get("TEMP", os.getcwd()), "WordHeaderBatchTool")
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

    def run_batch(self):
        folder, header_text, do_header, do_blank = self.validate_inputs()
        if not folder:
            return

        files = self.get_docx_files(folder)
        if not files:
            QMessageBox.information(self, "No Files Found", "No .docx files were found in the selected folder.")
            return

        confirm = QMessageBox.question(
            self,
            "Confirm Batch Update",
            f"Found {len(files)} .docx file(s).\n\n"
            f"The tool will create backup copies and then process each file using the selected functions.\n\n"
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
        backup_folder = self.create_backup_folder(folder)
        temp_work_folder = self.create_temp_work_folder()
        self.log_file_path = os.path.join(backup_folder, "log.txt")

        with open(self.log_file_path, "w", encoding="utf-8") as f:
            f.write("Word Batch Header Tool Log\n")
            f.write("=" * 80 + "\n")

        self.log(f"Selected folder: {folder}")
        self.log(f"Backup folder created: {backup_folder}")
        self.log(f"Temporary local work folder: {temp_work_folder}")
        self.log(f"Log file: {self.log_file_path}")
        self.log(f"Update Header selected: {do_header}")
        self.log(f"Add blank page if odd selected: {do_blank}")
        self.log(f"Header text entered: {repr(header_text)}")
        self.log(f"Files found: {len(files)}")
        self.log("-" * 70)

        pythoncom.CoInitialize()
        word_app = None

        try:
            self.log("Starting fresh Microsoft Word COM instance...")
            word_app = self.start_word_app()
            self.log("Microsoft Word COM instance started successfully.")

            for index, file_path in enumerate(files, start=1):
                file_name = os.path.basename(file_path)
                self.set_status(f"Processing {index} of {len(files)}: {file_name}")
                self.log(f"[{index}/{len(files)}] {file_name}")
                self.log(f"  Source path: {file_path}")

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

                ok, message = self.update_document(word_app, temp_file_path, header_text, do_header, do_blank)
                if not ok:
                    fail_count += 1
                    self.log(f"  UPDATE FAILED: {message}")
                    self.log("")
                    continue

                self.log(f"  UPDATE SUCCESS: {message}")

                try:
                    self.copy_back_from_temp(temp_file_path, file_path)
                    success_count += 1
                    self.log("  COPY BACK SUCCESS: Updated file copied back to source location.")
                except Exception as exc:
                    fail_count += 1
                    self.log(f"  COPY BACK FAILED: {self.format_exception(exc)}")

                self.log("")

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

        if fail_count == 0:
            self.set_status(f"Done. {success_count} file(s) updated successfully.")
            QMessageBox.information(
                self,
                "Batch Complete",
                f"Finished successfully.\n\n"
                f"Updated files: {success_count}\n"
                f"Failed files: {fail_count}\n\n"
                f"Backups saved here:\n{backup_folder}\n\n"
                f"Log file saved here:\n{self.log_file_path}"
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
                f"Backups saved here:\n{backup_folder}\n\n"
                f"Log file saved here:\n{self.log_file_path}"
            )


def main():
    app = QApplication(sys.argv)
    app.setStyleSheet(APP_QSS)
    window = WordHeaderBatchTool()
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()
