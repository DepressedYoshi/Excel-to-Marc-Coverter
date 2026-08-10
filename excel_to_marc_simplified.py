#!/usr/bin/env python3
"""
Excel → MARC21 XML Converter for Koha Library System
TTS Library — converts the custom spreadsheet format to Koha-compatible MARC XML.
Koha assigns biblionumbers; item barcodes are supplied by the spreadsheet.
"""

import os
import re
import csv
import sys
import warnings
import datetime
import threading
import traceback
import xml.etree.ElementTree as ET
from pathlib import Path

# ── suppress openpyxl "Unknown extension" noise ───────────────────────────────
warnings.filterwarnings("ignore", category=UserWarning, module="openpyxl")

# ── stdlib GUI ────────────────────────────────────────────────────────────────
import tkinter as tk
from tkinter import ttk, filedialog, messagebox, scrolledtext

try:
    import openpyxl
except ImportError:
    messagebox.showerror("Missing dependency", "Please install openpyxl:\n  pip install openpyxl")
    sys.exit(1)

# ─────────────────────────────────────────────────────────────────────────────
# MARC BUILDER
# ─────────────────────────────────────────────────────────────────────────────

MARC_NS = "http://www.loc.gov/MARC21/slim"

def _sf(parent, code, value):
    """Append a MARC subfield element."""
    value = str(value).strip() if value is not None else ""
    if value:
        sf = ET.SubElement(parent, f"{{{MARC_NS}}}subfield", code=code)
        sf.text = value
        return sf
    return None


def _df(record, tag, ind1=" ", ind2=" "):
    """Create and return a datafield element."""
    return ET.SubElement(record, f"{{{MARC_NS}}}datafield",
                         tag=tag, ind1=ind1, ind2=ind2)


def _cf(record, tag, value):
    """Append a controlfield element."""
    value = str(value).strip() if value is not None else ""
    if value:
        cf = ET.SubElement(record, f"{{{MARC_NS}}}controlfield", tag=tag)
        cf.text = value
        return cf
    return None


def _clean(val):
    """Return stripped string or empty string."""
    if val is None:
        return ""
    return str(val).strip()


def _barcode(val):
    """Normalize a spreadsheet barcode without inventing one.

    Numeric Excel cells may arrive as int/float values. Integer-valued floats are
    converted without a trailing ``.0``. Leading zeroes can only be preserved when
    the Excel barcode cell is stored as text, which is the recommended format.
    """
    if val is None:
        return ""
    if isinstance(val, bool):
        return str(val).strip()
    if isinstance(val, int):
        return str(val)
    if isinstance(val, float) and val.is_integer():
        return str(int(val))
    return str(val).strip()


def _year(raw):
    """Extract a 4-digit year from a messy year string like '2003，'."""
    raw = _clean(raw)
    m = re.search(r'\d{4}', raw)
    return m.group(0) if m else raw


def _date_only(raw):
    """
    Normalize a date value to YYYY-MM-DD (the only format Koha accepts in 952$d).
    Handles:
      - datetime strings  '2024-02-27 00:00:00'
      - ISO date strings  '2024-02-27'
      - US date strings   '02/18/2026'  (MM/DD/YYYY)
      - Excel date floats (openpyxl returns these as datetime objects)
      - Falls back to today if unparseable.
    """
    import datetime as _dt
    if raw is None:
        return _dt.date.today().strftime("%Y-%m-%d")
    # openpyxl may hand us a real datetime/date object
    if isinstance(raw, (_dt.datetime, _dt.date)):
        return raw.strftime("%Y-%m-%d")
    s = str(raw).strip()
    if not s:
        return _dt.date.today().strftime("%Y-%m-%d")
    # Strip time component if present
    s = s.split(" ")[0].split("T")[0]
    # Try YYYY-MM-DD
    if re.match(r'^\d{4}-\d{2}-\d{2}$', s):
        return s
    # Try MM/DD/YYYY
    m = re.match(r'^(\d{1,2})/(\d{1,2})/(\d{4})$', s)
    if m:
        return f"{m.group(3)}-{int(m.group(1)):02d}-{int(m.group(2)):02d}"
    # Try DD-MM-YYYY
    m = re.match(r'^(\d{1,2})-(\d{1,2})-(\d{4})$', s)
    if m:
        return f"{m.group(3)}-{int(m.group(2)):02d}-{int(m.group(1)):02d}"
    # Fallback: today
    return _dt.date.today().strftime("%Y-%m-%d")


def _build_008(year):
    """Build a MARC 008 fixed-length field."""
    today = datetime.date.today().strftime("%y%m%d")
    y = _year(year)[:4].ljust(4) if _year(year) else "    "
    # pos 0-5 entry date, 6 type 's', 7-10 year1, 11-14 year2 (blank), 15-17 country, 35-37 lang
    field = f"{today}s{y}    xx            000 0 chi d"
    return field[:40]  # exactly 40 chars


def _call_sort_key(call_num):
    """Turn a call number like 'BV4908.5 .W436 2116' into a sort key for 952$6."""
    cn = _clean(call_num).upper()
    cn = re.sub(r'\s+', '_', cn)
    cn = re.sub(r'[^A-Z0-9_.]', '_', cn)
    # Pad numeric part after letters
    cn = re.sub(r'([A-Z]+)(\d+)', lambda m: m.group(1) + m.group(2).zfill(15), cn)
    return cn


def build_marc_record(row, barcode_str):
    """
    Convert one spreadsheet row (dict) to an ET Element <record>.
    Returns the element or None if the row is empty.
    """
    title = _clean(row.get("Title (書名)"))
    if not title:
        return None  # skip blank rows

    record = ET.Element(f"{{{MARC_NS}}}record")

    # ── Leader ────────────────────────────────────────────────────────────────
    leader = ET.SubElement(record, f"{{{MARC_NS}}}leader")
    leader.text = "00000nam a2200000Ia 4500"

    # ── 008 ───────────────────────────────────────────────────────────────────
    year_pub = _clean(row.get("Year(出版年)"))
    _cf(record, "008", _build_008(year_pub))

    # ── 020 ISBN ──────────────────────────────────────────────────────────────
    isbn_raw = _clean(row.get("ISBN"))
    isbn2_a = _clean(row.get("ISBN/Bound (國際標準書號/裝訂)", ""))    # col 46
    isbn2_b = _clean(row.get("ISBN/Bound_2", ""))                       # col 47
    isbns = []
    for iv in [isbn_raw, isbn2_a, isbn2_b]:
        if iv and re.search(r'\d{9,13}', iv):
            isbns.append(iv)
    for isbn in isbns:
        df = _df(record, "020")
        _sf(df, "a", isbn)

    # ── 040 cataloguing language ──────────────────────────────────────────────
    df = _df(record, "040")
    _sf(df, "a", "TTS")
    _sf(df, "b", "chi")
    _sf(df, "c", "TTS")

    # ── 041 language ──────────────────────────────────────────────────────────
    lang = _clean(row.get("Language (語文)"))
    orig_lang = _clean(row.get("Original Language (原文)"))
    if lang or orig_lang:
        df = _df(record, "041", ind1="1" if orig_lang else "0")
        _sf(df, "a", lang or "chi")
        if orig_lang:
            _sf(df, "h", orig_lang)

    # ── 050 LC Call Number ────────────────────────────────────────────────────
    class_num = _clean(row.get("Class Number \xa0(LC 類號)"))
    item_num  = _clean(row.get("ItemNumber(作者號+年代)"))
    if class_num or item_num:
        df = _df(record, "050")
        _sf(df, "a", class_num)
        _sf(df, "b", item_num)

    # ── 100 Main Entry – Personal Author ──────────────────────────────────────
    author1 = _clean(row.get("Author 1 (著者 1)"))
    stmt    = _clean(row.get("Statement of Responsiblities (所有著者/編者/譯者)"))
    if author1:
        df = _df(record, "100", ind1="1")
        _sf(df, "a", author1)
    elif stmt:
        df = _df(record, "100", ind1="1")
        _sf(df, "a", stmt)

    # ── 110 Corporate Author ──────────────────────────────────────────────────
    corp = _clean(row.get("Corperate Author (團體作者)"))
    if corp:
        df = _df(record, "110", ind1="2")
        _sf(df, "a", corp)

    # ── 245 Title ─────────────────────────────────────────────────────────────
    subtitle = _clean(row.get("Subtitle (副書名)"))
    df = _df(record, "245", ind1="1" if (author1 or corp) else "0", ind2="0")
    full_title = title + (" : " + subtitle if subtitle else "")
    _sf(df, "a", title)
    if subtitle:
        _sf(df, "b", subtitle)
    if stmt:
        _sf(df, "c", stmt)

    # ── 246 Varying Form of Title (traditional/simplified alternate) ──────────
    alt_title    = _clean(row.get("Other Form of Title (另書名)"))
    alt_subtitle = _clean(row.get("Other Form of Subtitle (另副書名)"))
    if alt_title:
        df = _df(record, "246")
        _sf(df, "a", alt_title)
        if alt_subtitle:
            _sf(df, "b", alt_subtitle)

    # ── 250 Edition ───────────────────────────────────────────────────────────
    edition = _clean(row.get("Edition (版次)"))
    vol     = _clean(row.get("# of Part (冊號)"))
    if edition:
        df = _df(record, "250")
        _sf(df, "a", edition)

    # ── 260 Publication ───────────────────────────────────────────────────────
    place     = _clean(row.get("Place of Publication (出版地)"))
    publisher = _clean(row.get("Publisher (出版者)"))
    if place or publisher or year_pub:
        df = _df(record, "260")
        _sf(df, "a", place)
        _sf(df, "b", publisher)
        _sf(df, "c", _year(year_pub))

    # ── 300 Physical Description ──────────────────────────────────────────────
    extent = _clean(row.get("Extent (p #) (頁數)"))
    illus  = _clean(row.get("Illustration (圖表)"))
    dimens = _clean(row.get("Dimensions (大小規格)"))
    accomp = _clean(row.get("Accompanying material (附件)"))
    if extent or dimens:
        df = _df(record, "300")
        _sf(df, "a", extent)
        if illus:
            _sf(df, "b", illus)
        _sf(df, "c", dimens)
        if accomp:
            _sf(df, "e", accomp)

    # ── 440 / 490 Series ─────────────────────────────────────────────────────
    series    = _clean(row.get("Series (叢書名)"))
    series_no = _clean(row.get("Series #  (叢書號)"))
    if series:
        df = _df(record, "490", ind1="0")
        _sf(df, "a", series)
        if series_no:
            _sf(df, "v", series_no)

    # ── 500 General Note / Original Title ────────────────────────────────────
    note_orig = _clean(row.get("Note / Original Title (原書名)"))
    content   = _clean(row.get("Content Note (內容)"))
    local_note = _clean(row.get("Local Note (註記)", ""))
    for note in [note_orig, content, local_note]:
        if note:
            df = _df(record, "500")
            _sf(df, "a", note)

    # ── 504 / 505 Uniform Title (240) ────────────────────────────────────────
    ut = _clean(row.get("Uniform Title  (統一書名)"))
    if ut:
        df = _df(record, "240", ind1="1", ind2="0")
        _sf(df, "a", ut)

    # ── 650 Subject Headings ──────────────────────────────────────────────────
    for skey in ["Subject 1 (主題 1)", "Subject 2 (主題 2)", "Subject 3 (主題3)"]:
        subj = _clean(row.get(skey))
        if subj:
            df = _df(record, "650")
            _sf(df, "a", subj)

    # ── 700 Added Entry – Additional Authors / Translators ───────────────────
    for akey in ["Author 1 other name/Editor 1 (著者 1 另名 /編者1) ",
                 "Author 2 /Editor 2  (著者2/編者2)",
                 "Author 3 / Editor 3 (著者3/編者3)"]:
        a = _clean(row.get(akey))
        if a:
            df = _df(record, "700", ind1="1")
            _sf(df, "a", a)
            _sf(df, "e", "editor")

    for tkey in ["Translator 1 (譯者1)", "Translator 2 (譯者2)", "Translator 3 (譯者3)"]:
        t = _clean(row.get(tkey))
        if t:
            df = _df(record, "700", ind1="1")
            _sf(df, "a", t)
            _sf(df, "e", "translator")

    added_corp = _clean(row.get("Added Corperate Author (附加團體作者) "))
    if added_corp:
        df = _df(record, "710", ind1="2")
        _sf(df, "a", added_corp)

    # ── 942 Item type (Koha) ─────────────────────────────────────────────────
    # Sanitize item type: only 'CB' is a confirmed valid type in this Koha instance.
    # Unknown codes (e.g. 'C2') cause the entire import job to fail at record 0.
    VALID_ITEM_TYPES = {"CB"}
    item_type_raw = _clean(row.get("Koha Item Type (類型)", "CB"))
    item_type = item_type_raw if item_type_raw in VALID_ITEM_TYPES else "CB"

    df = _df(record, "942")
    _sf(df, "c", item_type)

    # ── 952 Holdings / Item data (Koha) ──────────────────────────────────────
    VALID_BRANCHES = {"TTS"}
    VALID_SHELVING  = {"GEN"}

    loc_perm_raw = _clean(row.get("Permanant Location (館藏所在)", "TTS"))
    loc_perm = loc_perm_raw if loc_perm_raw in VALID_BRANCHES else "TTS"

    loc_curr_raw = _clean(row.get("Current Location (目前所在)", ""))
    loc_curr = loc_curr_raw if loc_curr_raw in VALID_BRANCHES else loc_perm

    shelving_raw = _clean(row.get("Shelving Location (存放位置)", "GEN"))
    shelving = shelving_raw if shelving_raw in VALID_SHELVING else "GEN"
    cost      = _clean(row.get("Cost (價格) US$", ""))
    copy_no   = _clean(row.get("Copy Number (副本)", ""))
    full_call = _clean(row.get("Full Call Num (分+AC2+AC2:AC3)"))
    volume    = _clean(row.get("Volume", ""))
    input_date= _clean(row.get("Input Date (輸入日期)", ""))
    fmt       = _clean(row.get("Format (格式)", ""))

    today_str = datetime.date.today().strftime("%Y-%m-%d")

    # Normalize the date-acquired field to pure YYYY-MM-DD (Koha rejects datetime strings)
    date_acquired = _date_only(row.get("Input Date (輸入日期)", None)) if input_date else today_str

    df = _df(record, "952")
    # NOTE: 952$9 (itemnumber) is intentionally OMITTED — Koha auto-assigns it on import.
    #       Including it causes the import job to fail.
    _sf(df, "0", "0")
    _sf(df, "1", "0")
    _sf(df, "4", "0")
    _sf(df, "6", _call_sort_key(full_call))
    _sf(df, "7", "0")
    _sf(df, "a", loc_perm or "TTS")
    _sf(df, "b", loc_curr or loc_perm or "TTS")
    _sf(df, "c", shelving or "GEN")
    _sf(df, "d", date_acquired)   # YYYY-MM-DD only — no time component
    _sf(df, "g", cost)
    _sf(df, "l", "0")
    _sf(df, "o", full_call)
    _sf(df, "p", barcode_str)
    _sf(df, "r", datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"))
    _sf(df, "t", copy_no or "1")
    _sf(df, "v", volume)
    _sf(df, "w", today_str)
    _sf(df, "y", item_type or "CB")

    # NOTE: The 999 field (biblionumber) is intentionally OMITTED.
    # Koha auto-assigns the biblionumber during import. Including 999$c/$d
    # causes the import job to fail with a duplicate/conflict error.

    return record


# ─────────────────────────────────────────────────────────────────────────────
# CONVERSION CORE
# ─────────────────────────────────────────────────────────────────────────────

def load_existing_barcodes(path):
    """Load existing item barcodes from a lightweight Koha report export.

    Supported inputs:
      - CSV: a column named ``barcode`` (preferred); otherwise the first column
      - XLSX/XLSM: a column named ``barcode`` (preferred); otherwise the first column
      - TXT: one barcode per line
      - XML: legacy Koha MARC XML support; reads MARC 952$p

    Returns a set of barcode strings. If no file is supplied, returns an empty set.
    """
    existing_barcodes = set()
    if not path or not os.path.exists(path):
        return existing_barcodes

    suffix = Path(path).suffix.lower()

    try:
        if suffix in {".xlsx", ".xlsm"}:
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
            ws = wb.active
            rows = ws.iter_rows(values_only=True)
            header = next(rows, None)
            if not header:
                return existing_barcodes

            header_names = [_clean(v).lower() for v in header]
            try:
                barcode_col = header_names.index("barcode")
            except ValueError:
                barcode_col = 0

            for row in rows:
                if barcode_col < len(row):
                    bc = _barcode(row[barcode_col])
                    if bc:
                        existing_barcodes.add(bc)

        elif suffix == ".csv":
            with open(path, "r", encoding="utf-8-sig", newline="") as fin:
                reader = csv.reader(fin)
                header = next(reader, None)
                if not header:
                    return existing_barcodes

                header_names = [_clean(v).lower() for v in header]
                try:
                    barcode_col = header_names.index("barcode")
                except ValueError:
                    barcode_col = 0

                for row in reader:
                    if barcode_col < len(row):
                        bc = _barcode(row[barcode_col])
                        if bc:
                            existing_barcodes.add(bc)

        elif suffix == ".txt":
            with open(path, "r", encoding="utf-8-sig") as fin:
                for line in fin:
                    bc = line.strip()
                    if bc:
                        existing_barcodes.add(bc)

        elif suffix == ".xml":
            # Legacy compatibility for users who still have an old full Koha export.
            tree = ET.parse(path)
            root = tree.getroot()
            ns = {'m': MARC_NS}
            for record in root.findall('.//m:record', ns):
                for df in record.findall('m:datafield', ns):
                    if df.get('tag') == '952':
                        for sf in df:
                            if sf.get('code') == 'p' and sf.text:
                                bc = sf.text.strip()
                                if bc:
                                    existing_barcodes.add(bc)
        else:
            raise ValueError(
                "Unsupported barcode-check file type. Use CSV, XLSX/XLSM, TXT, or XML."
            )

    except Exception as e:
        raise ValueError(f"Could not read barcode-check file: {e}") from e

    return existing_barcodes


def convert_excel_to_marc(excel_path, output_path, barcode_check_path=None,
                           log_func=None, progress_func=None):
    """Convert the Excel catalogue to Koha-compatible MARC XML.

    Barcodes are read from the spreadsheet column ``Barcode (條碼)``.
    Biblionumbers are deliberately not generated or written; Koha assigns them
    when the MARC records are imported.

    Returns (success: bool, message: str, records_written: int).
    """

    def log(msg):
        if log_func:
            log_func(msg)

    # Optional duplicate protection against a small Koha barcode report.
    existing_barcodes = set()
    if barcode_check_path:
        log(f"Reading Koha barcode report: {barcode_check_path}")
        try:
            existing_barcodes = load_existing_barcodes(barcode_check_path)
        except ValueError as e:
            return False, str(e), 0
        log(f"  → Existing Koha barcodes loaded: {len(existing_barcodes)}")
    else:
        log("No Koha barcode report selected — checking duplicates within Excel only.")

    # ── Load Excel ──────────────────────────────────────────────────────────
    log(f"\nReading Excel file: {excel_path}")
    try:
        wb = openpyxl.load_workbook(excel_path, read_only=True, data_only=True)
        ws = wb.active
    except Exception as e:
        return False, f"Cannot open Excel file: {e}", 0

    rows_iter = ws.iter_rows(values_only=True)
    header_row = next(rows_iter, None)
    if header_row is None:
        return False, "Excel file appears empty.", 0

    # Rename duplicate ISBN/Bound column
    headers = list(header_row)
    seen = {}
    clean_headers = []
    for h in headers:
        h_str = str(h) if h is not None else ""
        if h_str in seen:
            seen[h_str] += 1
            clean_headers.append(f"{h_str}_{seen[h_str]}")
        else:
            seen[h_str] = 0
            clean_headers.append(h_str)

    # Map duplicate ISBN/Bound column
    for i, h in enumerate(clean_headers):
        if h == "ISBN/Bound (國際標準書號/裝訂)_1":
            clean_headers[i] = "ISBN/Bound_2"

    log(f"  → Columns detected: {len(clean_headers)}")

    if "Barcode (條碼)" not in clean_headers:
        return False, (
            "Required Excel column 'Barcode (條碼)' was not found.\n"
            "Add that column and enter each item's barcode before converting."
        ), 0

    # ── Build MARC XML tree ─────────────────────────────────────────────────
    ET.register_namespace("", MARC_NS)
    ET.register_namespace("xsi", "http://www.w3.org/2001/XMLSchema-instance")

    collection = ET.Element(f"{{{MARC_NS}}}collection")
    collection.set("xmlns:xsi", "http://www.w3.org/2001/XMLSchema-instance")
    collection.set("xsi:schemaLocation",
                   "http://www.loc.gov/MARC21/slim "
                   "http://www.loc.gov/standards/marcxml/schema/MARC21slim.xsd")

    records_written = 0
    skipped_blank = 0
    skipped_missing_barcode = 0
    skipped_existing_koha = 0
    skipped_sheet_dupes = 0
    seen_input_barcodes = set()

    all_data_rows = list(rows_iter)
    total = len(all_data_rows)

    for idx, data_row in enumerate(all_data_rows):
        if not any(v for v in data_row if v is not None):
            skipped_blank += 1
            if progress_func:
                progress_func(idx + 1, total)
            continue

        row_dict = dict(zip(clean_headers, data_row))
        title = _clean(row_dict.get("Title (書名)"))
        if not title:
            skipped_blank += 1
            if progress_func:
                progress_func(idx + 1, total)
            continue

        # Barcode is deliberately supplied by the client in Excel.
        barcode_str = _barcode(row_dict.get("Barcode (條碼)"))
        if not barcode_str:
            skipped_missing_barcode += 1
            if skipped_missing_barcode <= 10:
                log(f"  ⚠ Row {idx + 2}: skipped '{title}' — missing barcode")
            if progress_func:
                progress_func(idx + 1, total)
            continue

        # Prevent duplicates inside the same spreadsheet/import batch.
        if barcode_str in seen_input_barcodes:
            skipped_sheet_dupes += 1
            if skipped_sheet_dupes <= 10:
                log(f"  ⚠ Row {idx + 2}: skipped '{title}' — duplicate barcode {barcode_str} in Excel")
            if progress_func:
                progress_func(idx + 1, total)
            continue
        seen_input_barcodes.add(barcode_str)

        # Optional duplicate check against Koha's existing item barcodes.
        if barcode_str in existing_barcodes:
            skipped_existing_koha += 1
            if progress_func:
                progress_func(idx + 1, total)
            continue

        record_el = build_marc_record(row_dict, barcode_str)
        if record_el is None:
            skipped_blank += 1
            if progress_func:
                progress_func(idx + 1, total)
            continue

        collection.append(record_el)
        records_written += 1

        if progress_func:
            progress_func(idx + 1, total)

        if records_written % 50 == 0:
            log(f"  ... processed {records_written} records so far ...")

    # ── Write output ─────────────────────────────────────────────────────────
    log(f"\nWriting output to: {output_path}")
    try:
        _indent(collection)
        records_xml = ET.tostring(collection, encoding='unicode')
        records_xml = records_xml.replace(f' xmlns="{MARC_NS}"', '', 1)

        KOHA_HEADER = (
            '<?xml version="1.0" encoding="UTF-8"?>\n'
            '<collection\n'
            '  xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"\n'
            '  xsi:schemaLocation="http://www.loc.gov/MARC21/slim '
            'http://www.loc.gov/standards/marcxml/schema/MARC21slim.xsd"\n'
            f'  xmlns="{MARC_NS}">\n'
        )

        inner = re.sub(r'^<[^>]+>', '', records_xml, count=1).rstrip()
        if inner.endswith('</collection>'):
            inner = inner[:-len('</collection>')]

        with open(output_path, 'w', encoding='utf-8') as fout:
            fout.write(KOHA_HEADER)
            fout.write(inner)
            fout.write('\n</collection>\n')
    except Exception as e:
        return False, f"Failed to write output: {e}", records_written

    msg = (f"Done!\n"
           f"  Records converted          : {records_written}\n"
           f"  Existing Koha barcodes     : {skipped_existing_koha} (skipped)\n"
           f"  Duplicate Excel barcodes   : {skipped_sheet_dupes} (skipped)\n"
           f"  Missing barcodes           : {skipped_missing_barcode} (skipped)\n"
           f"  Blank/empty rows           : {skipped_blank} (skipped)\n"
           f"  Output file                : {output_path}\n\n"
           "Koha will assign the biblionumber during import.")
    log("\n" + msg)
    return True, msg, records_written


def _indent(elem, level=0):
    """Add pretty-print indentation in-place."""
    indent = "\n" + "  " * level
    if len(elem):
        if not elem.text or not elem.text.strip():
            elem.text = indent + "  "
        if not elem.tail or not elem.tail.strip():
            elem.tail = indent
        for child in elem:
            _indent(child, level + 1)
        if not child.tail or not child.tail.strip():
            child.tail = indent
    else:
        if level and (not elem.tail or not elem.tail.strip()):
            elem.tail = indent
    if not level:
        elem.tail = "\n"


# ─────────────────────────────────────────────────────────────────────────────
# GUI
# ─────────────────────────────────────────────────────────────────────────────

ACCENT    = "#2563EB"   # blue-600
ACCENT_H  = "#1D4ED8"   # blue-700
BG        = "#F8FAFC"
CARD      = "#FFFFFF"
BORDER    = "#E2E8F0"
TEXT      = "#1E293B"
MUTED     = "#64748B"
SUCCESS   = "#16A34A"
ERROR     = "#DC2626"
WARN      = "#D97706"
FONT_HEAD = ("Segoe UI", 13, "bold")
FONT_BODY = ("Segoe UI", 10)
FONT_MONO = ("Consolas", 9)


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Koha MARC Converter — TTS Library")
        self.configure(bg=BG)
        self.resizable(True, True)
        self.minsize(780, 620)
        self.geometry("900x720")

        self._excel_path    = tk.StringVar()
        self._barcode_check = tk.StringVar()
        self._output_path   = tk.StringVar()

        self._build_ui()
        self._center()

    # ── layout ───────────────────────────────────────────────────────────────

    def _center(self):
        self.update_idletasks()
        w, h = self.winfo_width(), self.winfo_height()
        x = (self.winfo_screenwidth()  - w) // 2
        y = (self.winfo_screenheight() - h) // 2
        self.geometry(f"+{x}+{y}")

    def _build_ui(self):
        # ── Header ────────────────────────────────────────────────────────────
        hdr = tk.Frame(self, bg=ACCENT, height=56)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(hdr, text="📚  Excel → MARC21 XML   |   Koha Library System",
                 bg=ACCENT, fg="white", font=("Segoe UI", 13, "bold"),
                 anchor="w", padx=18).pack(side="left", fill="y")

        # ── Main scrollable area ───────────────────────────────────────────────
        outer = tk.Frame(self, bg=BG)
        outer.pack(fill="both", expand=True, padx=18, pady=14)

        # Card: File Inputs
        self._card(outer, "📂  File Selection", self._file_section).pack(
            fill="x", pady=(0, 10))

        # Card: barcode / Koha ID rules
        self._card(outer, "🔢  Barcode & Koha ID Rules", self._barcode_rules_section).pack(
            fill="x", pady=(0, 10))

        # Card: Actions + progress
        self._card(outer, "⚙️  Convert", self._action_section).pack(
            fill="x", pady=(0, 10))

        # Log area
        log_frame = tk.LabelFrame(outer, text=" 📋  Log ", bg=BG,
                                  fg=MUTED, font=FONT_BODY,
                                  bd=1, relief="solid")
        log_frame.pack(fill="both", expand=True)
        self._log_box = scrolledtext.ScrolledText(
            log_frame, font=FONT_MONO, bg="#0F172A", fg="#94A3B8",
            insertbackground="white", height=12, wrap="word",
            relief="flat", bd=4)
        self._log_box.pack(fill="both", expand=True, padx=4, pady=4)
        self._log_box.tag_configure("ok",   foreground="#4ADE80")
        self._log_box.tag_configure("err",  foreground="#F87171")
        self._log_box.tag_configure("warn", foreground="#FBBF24")
        self._log_box.tag_configure("info", foreground="#7DD3FC")

    def _card(self, parent, title, builder):
        frame = tk.LabelFrame(parent, text=f"  {title}  ",
                              bg=CARD, fg=TEXT, font=("Segoe UI", 10, "bold"),
                              bd=1, relief="solid", padx=12, pady=10)
        builder(frame)
        return frame

    # ── File selection section ───────────────────────────────────────────────

    def _file_section(self, parent):
        self._file_row(parent, 0, "Excel Input (.xlsx):",
                       self._excel_path, self._browse_excel)
        self._file_row(parent, 1, "Koha Barcode Report (optional):",
                       self._barcode_check, self._browse_barcode_check)
        self._file_row(parent, 2, "Output MARC XML:",
                       self._output_path, self._browse_output, save=True)

        tk.Label(
            parent,
            text="Optional report formats: CSV, XLSX/XLSM, TXT, or legacy Koha XML. "
                 "Only barcodes are read.",
            bg=CARD, fg=MUTED, font=("Segoe UI", 9), anchor="w"
        ).grid(row=3, column=1, columnspan=2, sticky="w", pady=(2, 0))

    def _file_row(self, parent, row, label, var, cmd, save=False):
        tk.Label(parent, text=label, bg=CARD, fg=TEXT,
                 font=FONT_BODY, anchor="w").grid(
            row=row, column=0, sticky="w", pady=3, padx=(0, 8))
        ent = tk.Entry(parent, textvariable=var, width=52,
                       font=FONT_BODY, bg=BG, fg=TEXT,
                       relief="solid", bd=1)
        ent.grid(row=row, column=1, sticky="ew", pady=3)
        btn = tk.Button(parent, text="Browse…", font=FONT_BODY,
                        bg=ACCENT, fg="black", activebackground=ACCENT_H,
                        activeforeground="white", relief="flat",
                        padx=10, command=cmd, cursor="hand2")
        btn.grid(row=row, column=2, sticky="w", padx=(8, 0), pady=3)
        parent.columnconfigure(1, weight=1)

    def _browse_excel(self):
        p = filedialog.askopenfilename(
            title="Select Excel file",
            filetypes=[("Excel files", "*.xlsx *.xlsm"), ("All files", "*.*")])
        if p:
            self._excel_path.set(p)
            if not self._output_path.get():
                stem = Path(p).stem
                out = str(Path(p).parent / f"{stem}_MARC.xml")
                self._output_path.set(out)

    def _browse_barcode_check(self):
        p = filedialog.askopenfilename(
            title="Select optional Koha barcode report",
            filetypes=[
                ("Barcode report", "*.csv *.xlsx *.xlsm *.txt *.xml"),
                ("CSV files", "*.csv"),
                ("Excel files", "*.xlsx *.xlsm"),
                ("Text files", "*.txt"),
                ("Legacy Koha XML", "*.xml"),
                ("All files", "*.*")
            ])
        if p:
            self._barcode_check.set(p)
            try:
                count = len(load_existing_barcodes(p))
                self._log(f"Barcode report loaded: {count} existing barcodes found.", "ok")
            except Exception as e:
                self._log(f"Could not read barcode report: {e}", "err")

    def _browse_output(self):
        p = filedialog.asksaveasfilename(
            title="Save output MARC XML as",
            defaultextension=".xml",
            filetypes=[("XML files", "*.xml"), ("All files", "*.*")])
        if p:
            self._output_path.set(p)

    # ── Barcode / Koha ID rules ────────────────────────────────────────────

    def _barcode_rules_section(self, parent):
        rules = [
            "✓ Barcode comes from the Excel column: Barcode (條碼)",
            "✓ Missing barcodes are skipped and reported — no barcode is invented",
            "✓ Duplicate barcodes inside the Excel file are skipped automatically",
            "✓ Koha biblionumber is NOT written into MARC; Koha assigns it during import",
        ]
        for i, rule in enumerate(rules):
            tk.Label(parent, text=rule, bg=CARD, fg=TEXT,
                     font=FONT_BODY, anchor="w", justify="left").grid(
                row=i, column=0, sticky="w", pady=2)

        tk.Label(
            parent,
            text="Tip: format the Excel barcode column as Text if barcodes contain leading zeroes.",
            bg=CARD, fg=WARN, font=("Segoe UI", 9), anchor="w", justify="left"
        ).grid(row=len(rules), column=0, sticky="w", pady=(6, 0))

    # ── Action section ───────────────────────────────────────────────────────

    def _action_section(self, parent):
        btn_frame = tk.Frame(parent, bg=CARD)
        btn_frame.pack(fill="x")

        self._convert_btn = tk.Button(
            btn_frame, text="▶  Convert to MARC XML",
            font=("Segoe UI", 11, "bold"),
            bg=ACCENT, fg="black",
            activebackground=ACCENT_H, activeforeground="white",
            relief="flat", padx=20, pady=7,
            cursor="hand2", command=self._start_conversion)
        self._convert_btn.pack(side="left")

        tk.Button(btn_frame, text="🗑  Clear Log",
                  font=FONT_BODY, bg=BORDER, fg=TEXT,
                  activebackground="#CBD5E1", relief="flat",
                  padx=12, pady=7, cursor="hand2",
                  command=self._clear_log).pack(side="left", padx=10)

        tk.Button(btn_frame, text="📂  Open Output Folder",
                  font=FONT_BODY, bg=BORDER, fg=TEXT,
                  activebackground="#CBD5E1", relief="flat",
                  padx=12, pady=7, cursor="hand2",
                  command=self._open_folder).pack(side="left")

        self._progress = ttk.Progressbar(parent, mode="determinate",
                                         length=500)
        self._progress.pack(fill="x", pady=(10, 2))

        self._status_label = tk.Label(parent, text="Ready.", bg=CARD,
                                      fg=MUTED, font=FONT_BODY, anchor="w")
        self._status_label.pack(fill="x")

    # ── Conversion orchestration ──────────────────────────────────────────────

    def _start_conversion(self):
        excel = self._excel_path.get().strip()
        out = self._output_path.get().strip()
        barcode_check = self._barcode_check.get().strip() or None

        if not excel:
            messagebox.showwarning("Missing input", "Please select an Excel file.")
            return
        if not os.path.exists(excel):
            messagebox.showerror("File not found", f"Excel file not found:\n{excel}")
            return
        if barcode_check and not os.path.exists(barcode_check):
            messagebox.showerror("File not found", f"Barcode report not found:\n{barcode_check}")
            return
        if not out:
            messagebox.showwarning("Missing output", "Please specify an output file.")
            return

        self._convert_btn.config(state="disabled", text="⏳  Converting…")
        self._progress["value"] = 0
        self._status_label.config(text="Converting…", fg=MUTED)
        self._log("\n" + "─" * 60, "info")
        self._log(f"Starting conversion  {datetime.datetime.now():%Y-%m-%d %H:%M:%S}", "info")
        self._log("Biblionumbers will be assigned by Koha during import.", "info")

        def worker():
            try:
                ok, msg, n = convert_excel_to_marc(
                    excel_path=excel,
                    output_path=out,
                    barcode_check_path=barcode_check,
                    log_func=lambda m: self.after(0, lambda m=m: self._log(m)),
                    progress_func=lambda cur, tot: self.after(
                        0, lambda c=cur, t=tot: self._set_progress(c, t))
                )
                self.after(0, lambda: self._done(ok, msg, n))
            except Exception:
                tb = traceback.format_exc()
                self.after(0, lambda: self._done(False, tb, 0))

        threading.Thread(target=worker, daemon=True).start()

    def _done(self, ok, msg, n):
        self._convert_btn.config(state="normal", text="▶  Convert to MARC XML")
        self._progress["value"] = 100 if ok else 0
        if ok:
            self._status_label.config(
                text=f"✓  {n} records written successfully.", fg=SUCCESS)
            self._log(f"\n✓  Conversion complete — {n} records.", "ok")
            messagebox.showinfo("Done", f"Conversion complete!\n{n} records written to:\n{self._output_path.get()}")
        else:
            self._status_label.config(text="✗  Conversion failed.", fg=ERROR)
            self._log(f"\n✗  ERROR:\n{msg}", "err")
            messagebox.showerror("Conversion failed", msg[:500])

    def _set_progress(self, current, total):
        if total > 0:
            pct = int(current / total * 100)
            self._progress["value"] = pct
            self._status_label.config(text=f"Processing row {current} of {total}…",
                                       fg=MUTED)

    # ── Log helpers ──────────────────────────────────────────────────────────

    def _log(self, msg, tag=""):
        self._log_box.config(state="normal")
        if tag:
            self._log_box.insert("end", msg + "\n", tag)
        else:
            self._log_box.insert("end", msg + "\n")
        self._log_box.see("end")
        self._log_box.config(state="disabled")

    def _clear_log(self):
        self._log_box.config(state="normal")
        self._log_box.delete("1.0", "end")
        self._log_box.config(state="disabled")

    def _open_folder(self):
        out = self._output_path.get().strip()
        folder = str(Path(out).parent) if out else str(Path.home())
        if sys.platform == "win32":
            os.startfile(folder)
        elif sys.platform == "darwin":
            os.system(f'open "{folder}"')
        else:
            os.system(f'xdg-open "{folder}"')


# ─────────────────────────────────────────────────────────────────────────────
# ENTRY POINT
# ─────────────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    app = App()
    app.mainloop()
