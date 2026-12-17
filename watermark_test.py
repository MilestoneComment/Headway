"""
watermark_test.py
-----------------
Standalone sandbox for Headway's "NOT FOR CONSTRUCTION" watermark.

What it does:
  1. You pick ONE spec .docx (dialog, or pass a path on the command line).
  2. It copies that file to a local temp folder (your original is never touched).
  3. It makes one stamped copy per preset (Classic / Assertive / RedAlert),
     saved as .docx AND .pdf so you can compare on screen and on paper.
  4. It runs a sanity test: Add twice (no stacking) then Remove (clean strip).
  5. It reports page counts before/after so you can confirm nothing reflowed.

Output folder:  Documents\\Headway_Watermark_Test\\<spec name>\\

Usage:
    python watermark_test.py
    python watermark_test.py "S:\\...\\26 05 19.docx"
    python watermark_test.py --text "PRELIMINARY"

Uses pywin32 / Word COM only (same as Headway). No python-docx.
"""

import argparse
import os
import shutil
import sys
import tempfile
import traceback

import pythoncom
import pywintypes
import win32com.client as win32


# ---------------------------------------------------------------------------
# Settings you will probably want to tweak while testing
# ---------------------------------------------------------------------------
WATERMARK_TEXT = "NOT FOR CONSTRUCTION"

PRESETS = {
    # name:        RGB color          transparency (0 = solid, 1 = invisible)
    "Classic":   {"rgb": (192, 192, 192), "transparency": 0.50, "font": "Calibri"},
    "Assertive": {"rgb": (166, 166, 166), "transparency": 0.40, "font": "Calibri"},
    "RedAlert":  {"rgb": (192, 0, 0),     "transparency": 0.70, "font": "Calibri"},
}

SHAPE_WIDTH_IN = 7.0    # length of the diagonal text block
SHAPE_HEIGHT_IN = 1.2   # thickness of the letters
ROTATION = 315          # 315 = rises from lower-left to upper-right (Word default)

# Word's own watermark naming, so Word's "Remove Watermark" button also works
WM_PREFIX = "PowerPlusWaterMarkObject"

DEFAULT_BROWSE = r"S:\Nauman & Zelinski\Projects"
OUTPUT_ROOT = os.path.join(os.path.expanduser("~"), "Documents", "Headway_Watermark_Test")


# ---------------------------------------------------------------------------
# Word constants
# ---------------------------------------------------------------------------
WD_HEADER_PRIMARY = 1
WD_HEADER_KINDS = (1, 2, 3)      # primary, first page, even pages
MSO_TEXT_EFFECT1 = 0             # plain WordArt style
WD_WRAP_NONE = 3
WD_REL_PAGE = 1                  # position relative to the page (true center)
WD_SHAPE_CENTER = -999995
WD_STAT_PAGES = 2
WD_FORMAT_DOCX = 16
WD_EXPORT_PDF = 17
MSO_TRUE = -1
MSO_FALSE = 0


def word_rgb(r, g, b):
    """Word COM wants colors as BGR packed into one int."""
    return r + (g << 8) + (b << 16)


def inches(x):
    return x * 72.0


# ---------------------------------------------------------------------------
# The two functions that will eventually move into Headway
# ---------------------------------------------------------------------------
def remove_watermark(doc):
    """Delete every shape whose name starts with WM_PREFIX from all headers.

    Note: HeaderFooter.Shapes returns header shapes for the WHOLE document,
    so the first pass usually catches everything. The extra loops are just
    belt-and-suspenders. Iterate backwards because we delete while looping.
    """
    removed = 0
    for i in range(1, doc.Sections.Count + 1):
        for kind in WD_HEADER_KINDS:
            shapes = doc.Sections(i).Headers(kind).Shapes
            for j in range(shapes.Count, 0, -1):
                try:
                    shp = shapes(j)
                    if str(shp.Name).startswith(WM_PREFIX):
                        shp.Delete()
                        removed += 1
                except pywintypes.com_error:
                    pass
    return removed


def add_watermark(doc, text=WATERMARK_TEXT, preset="Assertive"):
    """Stamp a diagonal watermark into each section's primary header.

    Always removes any existing watermark first, so running it twice
    never stacks two copies. Skips sections whose header is linked to
    the previous one (they already show the previous section's shape).
    """
    remove_watermark(doc)
    p = PRESETS[preset]
    added = 0

    for i in range(1, doc.Sections.Count + 1):
        header = doc.Sections(i).Headers(WD_HEADER_PRIMARY)
        if i > 1 and header.LinkToPrevious:
            continue

        shp = header.Shapes.AddTextEffect(
            MSO_TEXT_EFFECT1,   # PresetTextEffect
            text,               # Text
            p["font"],          # FontName
            1,                  # FontSize (scaled by Width/Height below)
            MSO_TRUE,           # FontBold
            MSO_FALSE,          # FontItalic
            0, 0,               # Left, Top (re-set to center below)
            header.Range,       # Anchor -> lives in this section's header
        )

        shp.Name = f"{WM_PREFIX}_NFC_{i}"
        shp.TextEffect.NormalizedHeight = MSO_FALSE
        shp.Line.Visible = MSO_FALSE
        shp.Fill.Visible = MSO_TRUE
        shp.Fill.Solid()
        shp.Fill.ForeColor.RGB = word_rgb(*p["rgb"])
        shp.Fill.Transparency = p["transparency"]
        shp.Rotation = ROTATION

        shp.LockAspectRatio = MSO_FALSE
        shp.Width = inches(SHAPE_WIDTH_IN)
        shp.Height = inches(SHAPE_HEIGHT_IN)
        shp.LockAspectRatio = MSO_TRUE

        shp.WrapFormat.AllowOverlap = MSO_TRUE
        shp.WrapFormat.Type = WD_WRAP_NONE
        shp.RelativeHorizontalPosition = WD_REL_PAGE
        shp.RelativeVerticalPosition = WD_REL_PAGE
        shp.Left = WD_SHAPE_CENTER
        shp.Top = WD_SHAPE_CENTER

        added += 1

    return added


def count_watermarks(doc):
    """Header Shapes collection is document-wide, so one pass is enough."""
    shapes = doc.Sections(1).Headers(WD_HEADER_PRIMARY).Shapes
    count = 0
    for j in range(1, shapes.Count + 1):
        try:
            if str(shapes(j).Name).startswith(WM_PREFIX):
                count += 1
        except pywintypes.com_error:
            pass
    return count


# ---------------------------------------------------------------------------
# Test harness helpers
# ---------------------------------------------------------------------------
def pick_file():
    """PySide6 file dialog (same framework as Headway)."""
    from PySide6.QtWidgets import QApplication, QFileDialog
    app = QApplication.instance() or QApplication(sys.argv)
    start = DEFAULT_BROWSE if os.path.isdir(DEFAULT_BROWSE) else os.path.expanduser("~")
    path, _ = QFileDialog.getOpenFileName(
        None, "Pick ONE spec to test the watermark on", start, "Word Documents (*.docx)"
    )
    return path


def page_count(doc):
    doc.Repaginate()
    return doc.ComputeStatistics(WD_STAT_PAGES)


def open_local_copy(word, src, workdir):
    """Same pattern as Headway: normalize, copy to local temp, open the copy."""
    src = os.path.normpath(src)
    tmp = os.path.join(workdir, os.path.basename(src))
    shutil.copy2(src, tmp)
    return word.Documents.Open(tmp, False, False, False)  # FileName, ConfirmConversions, ReadOnly, AddToRecentFiles


def save_outputs(doc, out_base):
    docx_path = os.path.normpath(out_base + ".docx")
    pdf_path = os.path.normpath(out_base + ".pdf")
    doc.SaveAs2(docx_path, WD_FORMAT_DOCX)
    doc.ExportAsFixedFormat(pdf_path, WD_EXPORT_PDF)
    return docx_path, pdf_path


# ---------------------------------------------------------------------------
# Main
# ---------------------------------------------------------------------------
def main():
    global WATERMARK_TEXT

    parser = argparse.ArgumentParser(description="Headway watermark sandbox")
    parser.add_argument("path", nargs="?", help="Spec .docx to test on")
    parser.add_argument("--text", default=WATERMARK_TEXT, help="Watermark text")
    args = parser.parse_args()
    WATERMARK_TEXT = args.text

    src = args.path or pick_file()
    if not src:
        print("No file picked. Exiting.")
        return
    src = os.path.normpath(src)
    stem = os.path.splitext(os.path.basename(src))[0]

    out_dir = os.path.join(OUTPUT_ROOT, stem)
    os.makedirs(out_dir, exist_ok=True)
    workdir = tempfile.mkdtemp(prefix="headway_wm_")

    print(f"\nSource : {src}")
    print(f"Output : {out_dir}")
    print(f"Text   : {WATERMARK_TEXT}\n")

    pythoncom.CoInitialize()
    word = win32.DispatchEx("Word.Application")
    word.Visible = False
    word.DisplayAlerts = 0

    try:
        # --- 1. One stamped copy per preset -------------------------------
        for name in PRESETS:
            doc = open_local_copy(word, src, workdir)
            try:
                before = page_count(doc)
                added = add_watermark(doc, WATERMARK_TEXT, name)
                after = page_count(doc)
                docx_path, pdf_path = save_outputs(doc, os.path.join(out_dir, f"{stem}_{name}"))
                flag = "OK" if before == after else "PAGE COUNT CHANGED!"
                print(f"[{name:<9}] sections stamped: {added} | pages {before} -> {after} {flag}")
            finally:
                doc.Close(False)

        # --- 2. Sanity test: add twice, then remove -----------------------
        print("\nSanity test (Assertive):")
        doc = open_local_copy(word, src, workdir)
        try:
            add_watermark(doc, WATERMARK_TEXT, "Assertive")
            first = count_watermarks(doc)
            add_watermark(doc, WATERMARK_TEXT, "Assertive")
            second = count_watermarks(doc)
            print(f"  after 1st add: {first} | after 2nd add: {second} "
                  f"{'OK (no stacking)' if first == second else 'STACKED!'}")

            removed = remove_watermark(doc)
            left = count_watermarks(doc)
            print(f"  removed: {removed} | remaining: {left} "
                  f"{'OK (clean)' if left == 0 else 'LEFTOVERS!'}")
            save_outputs(doc, os.path.join(out_dir, f"{stem}_Removed"))
        finally:
            doc.Close(False)

        print("\nDone. Opening the output folder...")
        os.startfile(out_dir)

    except Exception:
        traceback.print_exc()
    finally:
        word.Quit()
        pythoncom.CoUninitialize()
        shutil.rmtree(workdir, ignore_errors=True)


if __name__ == "__main__":
    main()
