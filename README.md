# Headway

> Batch-update headers across all your Word documents in one click.

Headway is a Windows desktop tool that applies a user-defined header to every `.docx` file in a folder and optionally enforces even page counts for printing compliance — without touching anything else in the documents.

Built for engineering, construction, and documentation workflows where formatting must stay consistent across large document sets.

---

## Download

**[Download Headway_Setup.exe](https://github.com/MilestoneComment/Headway/releases/latest/download/Headway_Setup.exe)** — Windows installer, no Python required.

---

## Features

**Batch header updates**
- Apply a user-defined header to all `.docx` files in a selected folder
- Updates the primary header across all sections
- Preserves existing document structure and formatting

**Optional blank page insertion**
- Adds a blank page only if the total page count is odd
- Ensures documents end on an even page for duplex printing standards
- Inserts *"This page left blank intentionally"* — prevents duplicates on repeated runs

**Safe processing**
- Creates a full backup of every file before modification
- Uses a local temp workspace to avoid network / file-lock issues
- Writes a detailed log file for traceability

**Modern UI**
- Dark-mode interface
- Real-time logging and status updates

---

## Requirements

- Windows 10 or later
- Microsoft Word installed locally (required — Headway uses Word's COM interface)

---

## Getting Started (from source)

```bash
git clone https://github.com/MilestoneComment/Headway.git
cd Headway
pip install PySide6 pywin32
python Headway.py
```

---

## Build as executable

```bash
pyinstaller --clean Headway.spec
# output: dist/Headway/Headway.exe

"C:\Path\To\ISCC.exe" Headway.iss
# output: installer_output/Headway_Setup.exe
```

---

## Usage

1. Launch **Headway**
2. Select a folder containing `.docx` files
3. Choose one or both options:
   - **Update Header** — enter the header text to apply
   - **Add blank page if total pages is odd**
4. Click **Run Batch Update**

**Output:** Updated files overwrite originals. Backups are saved to `Backup_Before_Header_Update_<timestamp>/`. A full log is written to `log.txt`.

---

## Notes

- Only `.docx` files are processed; `.doc`, `.docm`, and temporary `~$` files are ignored
- Word runs in the background during processing — don't close it manually
- Existing formatting in pasted header text is preserved

---

## License

Headway is released under the [GNU Affero General Public License v3.0](LICENSE) (AGPL-3.0).

You are free to use, modify, and distribute this software under the terms of the AGPL v3. Any derivative work — including services that make this software available over a network — must also be released under AGPL v3.

For commercial or proprietary use, contact via the repository.

---

## Support

If Headway saved you time, consider [buying me a coffee](https://ko-fi.com/jonaheaton).  
Found a bug or want a feature? [Open an issue](https://github.com/MilestoneComment/Headway/issues).
