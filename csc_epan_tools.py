#!/usr/bin/env python3
"""e-PAN PDF batch helper for CSC / PAN application work.

What it does (3 jobs in one run):

1. Reads a list of applicants from a CSV or XLSX file
   (columns: ack/coupon number, name, father's name, date of birth).
2. Copies the matching e-PAN PDFs into a new folder and renames them to
   NAME_FATHER_DDMMYYYY_ACK.pdf, so each file can be identified at a glance.
3. Tells you which PDFs are password protected (it only checks, it never
   removes or guesses a password), then packs everything into a ZIP, split
   into parts if the total is bigger than the size limit (20 MB by default).

Requires Python 3.8+. Only the standard library is used, except for .xlsx
lists, which need `openpyxl` (pip install openpyxl). CSV lists need nothing.

Originals are never modified: files are copied into the output folder.
"""

import argparse
import csv
import os
import re
import shutil
import sys
import zipfile
from datetime import date, datetime, timedelta

__version__ = "1.0.0"

ILLEGAL_CHARS = '<>:"/\\|?*'
MAX_NAME_PART = 40

# Header spellings seen on real CSC lists (matched after normalising).
ACK_KEYS = ("ack", "ackno", "acknowledgement", "acknowledgementno", "acknumber",
            "coupon", "couponno", "counpon", "application", "applicationno",
            "appno", "arn", "reference", "refno", "acknowledgmentno")
NAME_KEYS = ("name", "naam", "applicant", "applicantname", "fullname")
FATHER_KEYS = ("father", "fathername", "fathersname", "pita", "pitaname",
               "guardian", "guardianname", "careof")
DOB_KEYS = ("dob", "dateofbirth", "birthdate", "birth", "janm", "janmtithi",
            "dateofbirthddmmyyyy")


# --------------------------------------------------------------------------
# reading the list
# --------------------------------------------------------------------------

def norm_header(text):
    """'Father Name' -> 'fathername'"""
    return re.sub(r"[^a-z0-9]", "", str(text or "").lower())


def pick_column(headers, keys):
    """Return the index of the first header that matches one of `keys`."""
    normalised = [norm_header(h) for h in headers]
    for key in keys:
        for index, header in enumerate(normalised):
            if header == key:
                return index
    for key in keys:
        for index, header in enumerate(normalised):
            if header.startswith(key):
                return index
    return None


def read_csv_rows(path):
    with open(path, newline="", encoding="utf-8-sig") as handle:
        sample = handle.read(4096)
        handle.seek(0)
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",;\t")
        except csv.Error:
            dialect = csv.excel
        return [row for row in csv.reader(handle, dialect) if any(c.strip() for c in row)]


def read_xlsx_rows(path):
    try:
        from openpyxl import load_workbook
    except ImportError:
        sys.exit("XLSX list needs openpyxl. Run: pip install openpyxl\n"
                 "Or save the sheet as CSV and pass that file instead.")
    book = load_workbook(path, read_only=True, data_only=True)
    sheet = book.active
    rows = []
    for row in sheet.iter_rows(values_only=True):
        if row is None:
            continue
        values = ["" if cell is None else cell for cell in row]
        if any(str(value).strip() for value in values):
            rows.append(values)
    book.close()
    return rows


def read_list(path):
    """Return (applicants, column_map). Each applicant is a dict."""
    lower = path.lower()
    if lower.endswith((".xlsx", ".xlsm")):
        rows = read_xlsx_rows(path)
    elif lower.endswith(".xls"):
        sys.exit("Old .xls files are not supported. Save the sheet as .xlsx or .csv.")
    else:
        rows = read_csv_rows(path)
    if not rows:
        sys.exit("The list is empty: %s" % path)

    headers = rows[0]
    columns = {
        "ack": pick_column(headers, ACK_KEYS),
        "name": pick_column(headers, NAME_KEYS),
        "father": pick_column(headers, FATHER_KEYS),
        "dob": pick_column(headers, DOB_KEYS),
    }
    missing = [key for key, index in columns.items() if index is None]
    if missing:
        sys.exit("These columns were not found in the list: %s\n"
                 "Header row was: %s\n"
                 "Expected something like: ack, name, father, dob"
                 % (", ".join(missing), " | ".join(str(h) for h in headers)))

    applicants = []
    for row in rows[1:]:
        def cell(key):
            index = columns[key]
            return row[index] if index < len(row) else ""

        ack = str(cell("ack")).strip()
        if ack.endswith(".0"):
            ack = ack[:-2]
        if not ack:
            continue
        applicants.append({
            "ack": ack,
            "name": str(cell("name")).strip(),
            "father": str(cell("father")).strip(),
            "dob": cell("dob"),
        })
    return applicants, columns


# --------------------------------------------------------------------------
# dates and names
# --------------------------------------------------------------------------

def parse_dob(value):
    """Return a date, or None. Accepts text dates and Excel serial numbers."""
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (int, float)):
        serial = float(value)
        if 20000 < serial < 60000:  # Excel day count since 1899-12-30
            return date(1899, 12, 30) + timedelta(days=int(serial))
        text = str(int(serial))
    else:
        text = str(value).strip()
    text = text.replace("/", "-").replace(".", "-").replace(" ", "")
    match = re.match(r"^(\d{1,4})-(\d{1,2})-(\d{1,4})$", text)
    if not match:
        digits = re.sub(r"\D", "", text)
        if len(digits) == 8:
            text = digits
            if int(digits[:4]) > 1900:      # YYYYMMDD
                return safe_date(int(digits[:4]), int(digits[4:6]), int(digits[6:]))
            return safe_date(int(digits[4:]), int(digits[2:4]), int(digits[:2]))
        return None
    first, second, third = match.groups()
    if len(first) == 4:                     # YYYY-MM-DD
        return safe_date(int(first), int(second), int(third))
    return safe_date(int(third), int(second), int(first))   # DD-MM-YYYY


def safe_date(year, month, day):
    try:
        return date(year, month, day)
    except ValueError:
        return None


def clean_part(text, limit=MAX_NAME_PART):
    text = str(text or "").upper()
    for char in ILLEGAL_CHARS:
        text = text.replace(char, " ")
    text = re.sub(r"\s+", "_", text.strip())
    text = re.sub(r"_+", "_", text).strip("_.")
    return text[:limit].strip("_.")


def build_filename(applicant, dob):
    parts = [clean_part(applicant["name"]) or "NAME",
             clean_part(applicant["father"]) or "FATHER"]
    parts.append(dob.strftime("%d%m%Y") if dob else "DOB")
    parts.append(clean_part(applicant["ack"], 30) or "ACK")
    return "_".join(parts) + ".pdf"


# --------------------------------------------------------------------------
# password check (read only, never touches the password)
# --------------------------------------------------------------------------

def is_password_protected(path):
    """True when the PDF carries an /Encrypt entry (i.e. needs a password).

    A PDF that is encrypted has an /Encrypt reference in its trailer
    dictionary or in its cross-reference stream. We look for that marker and
    never try to open, decrypt or guess anything.
    """
    try:
        with open(path, "rb") as handle:
            handle.seek(0, os.SEEK_END)
            size = handle.tell()
            tail_size = min(size, 8192)
            handle.seek(size - tail_size)
            tail = handle.read()
            if b"/Encrypt" in tail:
                return True
            if size > tail_size:
                handle.seek(0)
                return b"/Encrypt" in handle.read()
            return False
    except OSError:
        return False


# --------------------------------------------------------------------------
# matching PDFs to the list
# --------------------------------------------------------------------------

def squash(text):
    return re.sub(r"[^a-z0-9]", "", str(text).lower())


def match_pdf(filename, applicants_by_key):
    """Find the applicant whose ack/coupon number appears in the file name."""
    haystack = squash(os.path.basename(filename))
    for key, applicant in applicants_by_key.items():
        if len(key) >= 5 and key in haystack:
            return applicant
    digits = re.sub(r"\D", "", os.path.basename(filename))
    for key, applicant in applicants_by_key.items():
        key_digits = re.sub(r"\D", "", key)
        if len(key_digits) >= 6 and key_digits in digits:
            return applicant
    return None


def collect_pdfs(folder):
    found = []
    for root, _dirs, files in os.walk(folder):
        for name in files:
            if name.lower().endswith(".pdf"):
                found.append(os.path.join(root, name))
    return sorted(found)


# --------------------------------------------------------------------------
# zip with size limit
# --------------------------------------------------------------------------

def build_zips(files, out_dir, base_name, max_bytes):
    """Write one ZIP, or several numbered parts, each under max_bytes."""
    parts = []
    current = []
    current_size = 0
    overhead = 200  # local header + central directory entry, roughly

    def flush(chunk, number):
        if not chunk:
            return
        suffix = "" if number == 1 and len(files) <= len(chunk) else "_part%d" % number
        path = os.path.join(out_dir, "%s%s.zip" % (base_name, suffix))
        with zipfile.ZipFile(path, "w", zipfile.ZIP_STORED) as archive:
            for item in chunk:
                archive.write(item, arcname=os.path.basename(item))
        parts.append(path)

    number = 1
    for item in files:
        size = os.path.getsize(item) + overhead
        if current and current_size + size > max_bytes:
            flush(current, number)
            number += 1
            current = []
            current_size = 0
        current.append(item)
        current_size += size
    flush(current, number)
    if len(parts) > 1:  # rename first part so the set is consistent
        first = parts[0]
        numbered = os.path.join(out_dir, "%s_part1.zip" % base_name)
        if first != numbered:
            os.replace(first, numbered)
            parts[0] = numbered
    return parts


# --------------------------------------------------------------------------
# main work
# --------------------------------------------------------------------------

def run(args):
    if not os.path.isfile(args.list):
        sys.exit("List file not found: %s" % args.list)
    if not os.path.isdir(args.pdf_dir):
        sys.exit("PDF folder not found: %s" % args.pdf_dir)

    applicants, _columns = read_list(args.list)
    by_key = {squash(applicant["ack"]): applicant for applicant in applicants}

    pdfs = collect_pdfs(args.pdf_dir)
    if not pdfs:
        sys.exit("No PDF files inside %s" % args.pdf_dir)

    os.makedirs(args.out_dir, exist_ok=True)
    renamed, unmatched, problems = [], [], []
    used_names = {}

    for pdf in pdfs:
        applicant = match_pdf(pdf, by_key)
        if applicant is None:
            unmatched.append(pdf)
            continue
        dob = parse_dob(applicant["dob"])
        if dob is None:
            problems.append((pdf, "date of birth could not be read: %r" % (applicant["dob"],)))
        target_name = build_filename(applicant, dob)
        if target_name in used_names:
            problems.append((pdf, "same name as %s" % used_names[target_name]))
            base, ext = os.path.splitext(target_name)
            target_name = "%s_2%s" % (base, ext)
        used_names[target_name] = pdf
        target = os.path.join(args.out_dir, target_name)
        if os.path.abspath(target) != os.path.abspath(pdf):
            if args.move:
                shutil.move(pdf, target)
            else:
                shutil.copy2(pdf, target)
        protected = is_password_protected(target)
        renamed.append({"source": pdf, "target": target,
                        "protected": protected, "applicant": applicant})

    matched_acks = {squash(item["applicant"]["ack"]) for item in renamed}
    missing = [applicant for applicant in applicants
               if squash(applicant["ack"]) not in matched_acks]

    report_path = args.report or os.path.join(args.out_dir, "report.csv")
    write_report(report_path, renamed, missing, unmatched, problems)

    protected = [item for item in renamed if item["protected"]]
    print("")
    print("Renamed / नाम बदले: %d" % len(renamed))
    print("Password protected / पासवर्ड वाली: %d" % len(protected))
    for item in protected:
        print("   - %s" % os.path.basename(item["target"]))
    if missing:
        print("Not found in the PDF folder / PDF नहीं मिली: %d" % len(missing))
        for applicant in missing:
            print("   - %s  %s" % (applicant["ack"], applicant["name"]))
    if unmatched:
        print("PDFs not in the list / लिस्ट में नाम नहीं: %d" % len(unmatched))
        for path in unmatched:
            print("   - %s" % os.path.basename(path))
    if problems:
        print("Please check / ध्यान दें: %d" % len(problems))
        for path, reason in problems:
            print("   - %s: %s" % (os.path.basename(path), reason))
    print("Report / रिपोर्ट: %s" % report_path)

    if not args.no_zip and renamed:
        max_bytes = int(args.max_size_mb * 1024 * 1024)
        zips = build_zips([item["target"] for item in renamed],
                          args.out_dir, args.zip_name, max_bytes)
        print("ZIP:")
        for path in zips:
            print("   - %s (%.1f MB)" % (path, os.path.getsize(path) / (1024.0 * 1024.0)))
        if len(zips) > 1:
            print("Total was bigger than %s MB, so it was split into %d parts."
                  % (args.max_size_mb, len(zips)))
    return 0 if not missing else 1


def write_report(path, renamed, missing, unmatched, problems):
    with open(path, "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(["status", "ack", "name", "father", "dob", "pdf_file",
                         "new_name", "password_protected", "note"])
        for item in renamed:
            applicant = item["applicant"]
            dob = parse_dob(applicant["dob"])
            writer.writerow(["renamed", applicant["ack"], applicant["name"],
                             applicant["father"],
                             dob.strftime("%d-%m-%Y") if dob else "",
                             os.path.basename(item["source"]),
                             os.path.basename(item["target"]),
                             "yes" if item["protected"] else "no", ""])
        for applicant in missing:
            writer.writerow(["pdf_not_found", applicant["ack"], applicant["name"],
                             applicant["father"], "", "", "", "", ""])
        for pdf in unmatched:
            writer.writerow(["not_in_list", "", "", "", "", os.path.basename(pdf),
                             "", "", ""])
        for pdf, reason in problems:
            writer.writerow(["check", "", "", "", "", os.path.basename(pdf),
                             "", "", reason])


def main(argv=None):
    parser = argparse.ArgumentParser(
        description="Rename e-PAN PDFs from a CSC list, flag password protected "
                    "files and pack them into 20 MB ZIP parts.")
    parser.add_argument("--list", required=True, help="CSV or XLSX list of applicants")
    parser.add_argument("--pdf-dir", default=".", help="folder with the downloaded e-PAN PDFs")
    parser.add_argument("--out-dir", default="renamed", help="folder for the renamed copies")
    parser.add_argument("--max-size-mb", type=float, default=20.0,
                        help="ZIP part size limit in MB (default 20)")
    parser.add_argument("--zip-name", default="epan_batch", help="ZIP file base name")
    parser.add_argument("--no-zip", action="store_true", help="skip the ZIP step")
    parser.add_argument("--move", action="store_true",
                        help="move the PDFs instead of copying them")
    parser.add_argument("--report", default=None, help="path of the CSV report")
    parser.add_argument("--version", action="version", version="%(prog)s " + __version__)
    args = parser.parse_args(argv)
    return run(args)


if __name__ == "__main__":
    sys.exit(main())
