"""
PDF -> Excel converter (GUI)
============================

A simple desktop app:
  1. Pick a text-based PDF.
  2. See a preview of the raw text it contains (helps you design extraction rules).
  3. Click "Convert to Excel" to extract the values you care about and save an .xlsx.

The actual "which values do I want" logic lives in extract_data() below.
It is intentionally left BLANK for now so you can run the GUI first.

----------------------------------------------------------------------
Requirements (install once):
    pip install pdfplumber pandas openpyxl
Run:
    python pdf_to_excel.py
----------------------------------------------------------------------
"""

import os
import re

# Tkinter is only needed for the desktop GUI. Guard the import so the
# extraction functions can still be reused on a headless server (e.g. the
# Streamlit web version) where Tk may not be installed.
try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, scrolledtext
    TK_OK = True
except Exception:  # noqa: BLE001
    TK_OK = False

# --- Soft imports: app still opens and explains itself if these are missing ---
try:
    import pdfplumber
    import pandas as pd
    LIBS_OK = True
    IMPORT_ERROR = ""
except Exception as e:  # noqa: BLE001
    LIBS_OK = False
    IMPORT_ERROR = str(e)


# ======================================================================
#  >>>  THIS IS WHERE YOU DEFINE WHAT TO EXTRACT  <<<
# ======================================================================
def _crop_text(page, top, bottom, x0, x1):
    """Return the text inside a vertical/horizontal band of the page."""
    return page.crop((x0, top, x1, bottom)).extract_text() or ""


def _raw_line_items(pdf):
    """
    Yield one raw dict per goods line item found in the PDF.

    The line items live on the "LEMBAR LANJUTAN" page(s). Their text columns
    overlap when read linearly, so instead of parsing raw text we slice each
    page into vertical bands by x-coordinate:

        x   0 - 210  : No / Pos Tarif / Uraian / Merk / Tipe / Negara
        x 210 - 398  : tax block (BM %, PPH %, PPN %)
        x 398 - 483  : Qty + Satuan
        x 483 - 560  : Nilai Pabean

    Each item occupies one row band, detected by the "Pos Tarif" label.
    Values are returned exactly as found (Merk/Tipe keep their labels, Qty
    keeps its raw "10,000.0000" form); callers format them as they wish.
    """
    counter = 0
    for page in pdf.pages:
        words = page.extract_words()
        # Each item row starts with a "Pos Tarif" label on the left side.
        starts = sorted(
            w["top"] for w in words
            if w["text"] == "Tarif" and w["x0"] < 60
        )
        if not starts:
            continue

        for i, top in enumerate(starts):
            bottom = starts[i + 1] - 1 if i + 1 < len(starts) else page.height
            top -= 2

            left = _crop_text(page, top, bottom, 0, 210)
            mid = _crop_text(page, top, bottom, 210, 398)
            qty_band = _crop_text(page, top, bottom, 398, 483)
            nilai_band = _crop_text(page, top, bottom, 483, 560)

            pos = re.search(r"Pos Tarif\s*:\s*(\d+)", left)
            uraian = re.search(r"Uraian\s*:\s*(.*?)\s*Merk\s*:", left, re.S)
            merk = re.search(r"(Merk\s*:\s*[^,]+)", left)
            tipe = re.search(r"(Tipe\s*:\s*[^,]+)", left)
            negara = re.search(r"Negara\s*:\s*([A-Za-z ]+?)\s*\(", left)

            bm = re.search(r"BM\s+([\d.]+%)", mid)
            pph = re.search(r"PPH\s+([\d.]+%)", mid)
            ppn = re.search(r"PPN\s+([\d.]+%)", mid)

            qty = re.search(r"([\d,]+\.\d+)", qty_band)
            sat = re.search(r"\(([A-Z]+)\)", qty_band)
            nilai = re.search(r"([\d,]+\.\d+)", nilai_band)

            counter += 1
            yield {
                "No": counter,
                "Pos Tarif": pos.group(1) if pos else "",
                "Uraian": re.sub(r"\s+", " ", uraian.group(1)).strip() if uraian else "",
                "Merk": merk.group(1).strip() if merk else "",
                "Tipe": tipe.group(1).strip() if tipe else "",
                "Negara Asal": negara.group(1).strip() if negara else "",
                "BM (%)": bm.group(1) if bm else "",
                "PPN (%)": ppn.group(1) if ppn else "",
                "PPH (%)": pph.group(1) if pph else "",
                "Qty": qty.group(1) if qty else "",
                "Satuan": sat.group(1) if sat else "",
                "Nilai Pabean": nilai.group(1) if nilai else "",
            }


def extract_data(pdf_path):
    """
    CONVERTER V1 — return the goods line items as a list of dicts
    (one dict = one Excel row), in the original/raw style: Merk and Tipe
    keep their "Merk:"/"Tipe:" labels and Qty keeps its raw form.
    """
    with pdfplumber.open(pdf_path) as pdf:
        return list(_raw_line_items(pdf))


def _strip_label(value):
    """'Merk: VIVO' -> 'VIVO'; 'Tipe: B-X3' -> 'B-X3'."""
    return re.sub(r"^\s*\w+\s*:\s*", "", value).strip()


def _qty_to_int(value):
    """'10,000.0000' -> '10000'; '5' -> '5'. Falls back to raw on failure."""
    if not value:
        return value
    try:
        return str(int(float(value.replace(",", ""))))
    except ValueError:
        return value


def extract_line_items_v2(pdf):
    """CONVERTER V2 line items: brand/type without labels, integer Qty."""
    rows = []
    for raw in _raw_line_items(pdf):
        row = dict(raw)
        row["Merk"] = _strip_label(row["Merk"])
        row["Tipe"] = _strip_label(row["Tipe"])
        row["Qty"] = _qty_to_int(row["Qty"])
        rows.append(row)
    return rows


def extract_summary(pdf):
    """
    CONVERTER V2 summary (page 1 header/totals) as a list of
    (label, value) pairs — becomes the second sheet in the V2 Excel file.
    """
    def grab(pat, text, flags=0, default=""):
        m = re.search(pat, text, flags)
        return m.group(1).strip() if m else default

    def int_str(s):                      # drop decimals, keep thousand commas
        return s.split(".")[0] if s else s

    def no_comma(s):
        return s.replace(",", "") if s else s

    def drop_dot0(s):                    # '17475.0' -> '17475'
        return s[:-2] if s.endswith(".0") else s

    t = pdf.pages[0].extract_text() or ""
    nomor    = grab(r"Nomor Pengajuan\s*:\s*(\S+)", t)
    hbl      = grab(r"House-BL/AWB\s*:\s*No\.?\s*(\S+?)\s+Tgl", t)
    valuta   = grab(r"Valuta\s*:\s*([A-Za-z]+)", t)
    ndpbm    = grab(r"US DOLLAR\s+([\d.,]+)", t) or grab(r"NDPBM[\s\S]*?([\d.,]+\.\d+)", t)
    nilai    = grab(r"\bNilai\s*:\s*([A-Za-z]+)", t)
    nilaicif = grab(r"\bNilai\s*:\s*[A-Za-z]+\s+([\d.,]+)", t)
    pabean   = grab(r"RP\s+([\d.,]+)", t)
    bm       = grab(r"\n37\.?\s*BM\s+([\d.,]+)", t)
    ppn      = grab(r"\n41\.?\s*PPN\s+([\d.,]+)", t)
    pph      = grab(r"\n43\.?\s*PPh\s+([\d.,]+)", t)
    total    = grab(r"\n44\.?\s*TOTAL\s+([\d.,]+)", t)

    return [
        ("Nomor Pengajuan", nomor),
        ("House-BL/AWB", hbl),
        ("Valuta", valuta),
        ("NDPBM", drop_dot0(ndpbm)),
        ("Nilai", nilai),
        ("Nilai CIF", no_comma(nilaicif)),
        ("Nilai Pabean total", ("RP " + pabean) if pabean else ""),
        ("BM", int_str(bm)),
        ("PPN", int_str(ppn)),
        ("PPh", int_str(pph)),
        ("Total", int_str(total)),
    ]


def extract_data_v2(pdf_path):
    """
    CONVERTER V2 — returns a dict with two pieces:
        {"items": [ {row}, ... ],          # -> Sheet1 (line items)
         "summary": [ (label, value), ...]}  # -> Sheet2 (document summary)
    """
    with pdfplumber.open(pdf_path) as pdf:
        return {
            "items": extract_line_items_v2(pdf),
            "summary": extract_summary(pdf),
        }
# ======================================================================


def get_pdf_text(pdf_path):
    """Pull all text from the PDF, used only for the on-screen preview."""
    chunks = []
    with pdfplumber.open(pdf_path) as pdf:
        for i, page in enumerate(pdf.pages, start=1):
            chunks.append(f"------ Page {i} ------")
            chunks.append(page.extract_text() or "(no extractable text on this page)")
            chunks.append("")
    return "\n".join(chunks)


class App:
    def __init__(self, root):
        self.root = root
        self.pdf_path = None

        root.title("PDF -> Excel Converter")
        root.geometry("760x560")
        root.minsize(620, 460)

        # --- Top bar: file selection ---------------------------------
        top = tk.Frame(root, padx=12, pady=12)
        top.pack(fill="x")

        tk.Button(top, text="Browse PDF...", command=self.browse_pdf,
                  width=14).pack(side="left")

        self.path_label = tk.Label(top, text="No file selected",
                                    anchor="w", fg="#555")
        self.path_label.pack(side="left", fill="x", expand=True, padx=10)

        # --- Preview pane --------------------------------------------
        mid = tk.Frame(root, padx=12)
        mid.pack(fill="both", expand=True)

        tk.Label(mid, text="PDF text preview (use this to plan what to extract):",
                 anchor="w").pack(fill="x")

        self.preview = scrolledtext.ScrolledText(mid, wrap="word",
                                                  font=("Courier", 10))
        self.preview.pack(fill="both", expand=True, pady=(4, 0))
        self.preview.insert("1.0", "Load a PDF to see its text here.")
        self.preview.configure(state="disabled")

        # --- Bottom bar: convert + status ----------------------------
        bottom = tk.Frame(root, padx=12, pady=12)
        bottom.pack(fill="x")

        self.convert_btn = tk.Button(bottom, text="Convert to Excel",
                                     command=self.convert, width=18,
                                     state="disabled")
        self.convert_btn.pack(side="left")

        self.status = tk.Label(bottom, text="", anchor="w", fg="#0a7")
        self.status.pack(side="left", fill="x", expand=True, padx=10)

        if not LIBS_OK:
            self.set_status(
                "Missing libraries. Run: pip install pdfplumber pandas openpyxl",
                error=True,
            )

    # --- helpers -----------------------------------------------------
    def set_status(self, msg, error=False):
        self.status.configure(text=msg, fg="#c00" if error else "#0a7")

    def set_preview(self, text):
        self.preview.configure(state="normal")
        self.preview.delete("1.0", "end")
        self.preview.insert("1.0", text)
        self.preview.configure(state="disabled")

    # --- actions -----------------------------------------------------
    def browse_pdf(self):
        if not LIBS_OK:
            messagebox.showerror("Missing libraries",
                                 f"Install required libraries first:\n\n"
                                 f"pip install pdfplumber pandas openpyxl\n\n"
                                 f"({IMPORT_ERROR})")
            return

        path = filedialog.askopenfilename(
            title="Select a PDF",
            filetypes=[("PDF files", "*.pdf"), ("All files", "*.*")],
        )
        if not path:
            return

        self.pdf_path = path
        self.path_label.configure(text=os.path.basename(path), fg="#000")
        self.convert_btn.configure(state="normal")
        self.set_status("Loading preview...")

        try:
            self.set_preview(get_pdf_text(path))
            self.set_status("PDF loaded. Ready to convert.")
        except Exception as e:  # noqa: BLE001
            self.set_preview(f"Could not read PDF:\n{e}")
            self.set_status("Failed to read PDF.", error=True)

    def convert(self):
        if not self.pdf_path:
            return

        self.set_status("Extracting...")
        try:
            records = extract_data(self.pdf_path)
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("Extraction error", str(e))
            self.set_status("Extraction failed.", error=True)
            return

        if not records:
            messagebox.showinfo(
                "Nothing extracted yet",
                "extract_data() returned no records.\n\n"
                "This is expected until you add your extraction logic "
                "in the extract_data() function.",
            )
            self.set_status("No records — add your logic in extract_data().",
                            error=True)
            return

        default_name = os.path.splitext(os.path.basename(self.pdf_path))[0] + ".xlsx"
        out_path = filedialog.asksaveasfilename(
            title="Save Excel file",
            defaultextension=".xlsx",
            initialfile=default_name,
            filetypes=[("Excel files", "*.xlsx")],
        )
        if not out_path:
            self.set_status("Save cancelled.")
            return

        try:
            pd.DataFrame(records).to_excel(out_path, index=False)
            self.set_status(f"Saved {len(records)} rows -> {os.path.basename(out_path)}")
            messagebox.showinfo("Done", f"Saved to:\n{out_path}")
        except Exception as e:  # noqa: BLE001
            messagebox.showerror("Save error", str(e))
            self.set_status("Failed to save Excel.", error=True)


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
