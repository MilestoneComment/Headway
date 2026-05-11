# Headway

**Headway** is a batch-processing tool for Microsoft Word documents that allows users to quickly update headers across multiple `.docx` files and optionally enforce even page counts by adding an intentional blank page.

Designed for consistency across standardized documents, Headway is ideal for engineering, construction, and documentation workflows where formatting must remain uniform across large sets of files.

---

## Features

**Batch Header Updates**

* Apply a user-defined header to all `.docx` files in a selected folder
* Updates the **primary header** across all sections
* Preserves document structure and formatting

**Optional Blank Page Insertion**

* Automatically adds a blank page **only if the total page count is odd**
* Ensures documents end on an even page count for printing standards
* Inserts the message:

> *This page left blank intentionally*

* Prevents duplicate blank pages on repeated runs

**Safe Processing**

* Creates a full backup of every file before modification
* Uses a local temp workspace to avoid network/file lock issues
* Writes a detailed log file for traceability

**Modern UI**

* Dark-mode interface
* Clean, structured layout
* Real-time logging and status updates

---

## Requirements

* Windows OS
* Microsoft Word (installed locally)
* Python (for development use only)

Dependencies:

* `PySide6`
* `pywin32`

---

## Installation (Development)

1. Install Python 3.12+
2. Install dependencies:

```bash
pip install PySide6 pywin32
```

3. Run the tool:

```bash
python Headway.py
```

---

## Build as Executable

To package Headway as a standalone `.exe`:

```bash
pyinstaller --noconfirm --windowed --onedir --name "Headway" --hidden-import=pythoncom --hidden-import=pywintypes Headway.py
```

The executable will be located in:

```
dist/Headway/
```

---

## How to Use

1. Launch **Headway**
2. Select a folder containing `.docx` files
3. Choose one or both options:

   * Update Header
   * Add blank page if total pages are odd
4. Enter header text (if applicable)
5. Click **Run Batch Update**

---

## Output

* Updated files overwrite originals
* Backups are stored in:

```
Backup_Before_Header_Update_<timestamp>/
```

* A log file is created:

```
log.txt
```

---

## Notes

* Only `.docx` files are processed
* Temporary Word files (`~$`) are ignored
* Word runs in the background during processing
* Existing formatting in pasted header text is preserved

---

## Future Improvements

* User control over blank page formatting and layout
* Header alignment tools (left / center / right zones)
* Preview of header before applying
* Custom templates and presets

---

## Author

Built for internal workflow optimization and document standardization.

---

## Disclaimer

Always review backups before widespread deployment. While Headway is designed to be safe and reliable, it modifies documents in place after backup.
