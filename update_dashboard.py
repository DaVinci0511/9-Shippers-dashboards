#!/usr/bin/env python3
"""Import AVM shipment rows from an XLSX workbook into the standalone dashboard."""

import datetime as _datetime
import json
import math
import posixpath
import re
import subprocess
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path


SHEET_NAME = "SAMSUNG MONITORING 2026"
HTML_FILE = Path(__file__).resolve().with_name("index.html")
JSON_FILE = Path(__file__).resolve().with_name("data.json")
EXCEL_EPOCH = _datetime.datetime(1899, 12, 30)
XLSX_SHEET_NAME = "AVM - Aegistek, STL, FLEX"
INCLUDED_SHIPPERS = {
    "aegistek thailand",
    "stl technology co., ltd.",
    "flex power system technologies limited",
}
XLSX_COLUMNS = {
    "recorded_date": 1,
    "received_date": 2,
    "shipper": 3,
    "origin_country": 4,
    "origin_port": 5,
    "mode_of_shipment": 7,
    "invoice_no": 8,
    "po": 9,
    "shipment_no": 11,
    "container_no": 12,
    "carrier": 16,
    "consignee": 28,
    "destination_country": 29,
    "discharge_port": 30,
    "bl_no": 33,
    "etd": 34,
    "atd": 35,
    "eta": 36,
    "ata": 37,
    "vt_status": 38,
    "vt_date": 39,
    "work_week": 41,
    "remarks": 42,
}
COLUMNS = {
    "invoice_no": 7,
    "container_no": 12,
    "bl_no": 34,
    "etd": 35,
    "consignee": 29,
    "destination_country": 30,
    "discharge_port": 31,
    "eta": 37,
    "vt_status": 39,
    "vt_date": 41,
}
XLSX_NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "office_rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "package_rel": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def ensure_pyxlsb():
    try:
        import pyxlsb  # noqa: F401
    except ImportError:
        print("pyxlsb is not installed; installing it now...")
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", "pyxlsb"])
        except subprocess.CalledProcessError as exc:
            raise RuntimeError("Could not install pyxlsb. Install it with: py -m pip install pyxlsb") from exc
    try:
        from pyxlsb import open_workbook
    except ImportError as exc:
        raise RuntimeError("pyxlsb is still unavailable after installation.") from exc
    return open_workbook


def clean_text(value):
    """Convert spreadsheet cell values to clean display strings without losing text."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value)
    if isinstance(value, float):
        if not math.isfinite(value):
            return ""
        if value.is_integer():
            return str(int(value))
    text = str(value).strip()
    if text.lower() in {"nan", "nat", "none"}:
        return ""
    return text


def excel_date(value):
    """Convert XLSB serials or date-like values to an ISO calendar date."""
    if value is None or value == "":
        return ""
    if isinstance(value, _datetime.datetime):
        return value.date().isoformat()
    if isinstance(value, _datetime.date):
        return value.isoformat()
    if isinstance(value, bool):
        return clean_text(value)
    if isinstance(value, (int, float)):
        if not math.isfinite(value):
            return ""
        try:
            return (EXCEL_EPOCH + _datetime.timedelta(days=float(value))).date().isoformat()
        except (OverflowError, ValueError):
            return clean_text(value)
    text = clean_text(value)
    if not text:
        return ""
    if re.fullmatch(r"[+-]?\d+(?:\.\d+)?", text):
        try:
            serial = float(text)
            if math.isfinite(serial):
                return (EXCEL_EPOCH + _datetime.timedelta(days=serial)).date().isoformat()
        except (OverflowError, ValueError):
            return text
    # Preserve ISO dates already returned as strings; do not reinterpret meaningful text.
    if re.fullmatch(r"\d{4}-\d{2}-\d{2}", text):
        try:
            return _datetime.date.fromisoformat(text).isoformat()
        except ValueError:
            return text
    return text


def get_cell(row, index):
    try:
        return row[index].v
    except (IndexError, AttributeError, TypeError):
        return None


def is_header_record(record):
    def normalize(value):
        return re.sub(r"[^a-z0-9]", "", value.lower())

    bill_of_lading_headers = {
        "billoflading", "billofladingno", "billofladingnumber", "bl", "blno", "blnumber",
    }
    invoice_headers = {
        "invoice", "invoiceno", "invoicenumber", "shipperinvoice", "shippersinvoicenumber",
    }
    container_headers = {"container", "containerno", "containernumber"}
    labels = (
        normalize(record["bl_no"]) in bill_of_lading_headers,
        normalize(record["invoice_no"]) in invoice_headers,
        normalize(record["container_no"]) in container_headers,
    )
    return sum(labels) >= 2


def extract_records(sheet):
    records = []
    for row in sheet.rows():
        values = {key: get_cell(row, column) for key, column in COLUMNS.items()}
        country = clean_text(values["destination_country"])
        port = clean_text(values["discharge_port"])
        if country and port:
            destination = country + " (" + port + ")"
        else:
            destination = country or port

        record = {
            "bl_no": clean_text(values["bl_no"]),
            "invoice_no": clean_text(values["invoice_no"]),
            "container_no": clean_text(values["container_no"]),
            "consignee": clean_text(values["consignee"]),
            "destination": destination,
            "etd": excel_date(values["etd"]),
            "eta": excel_date(values["eta"]),
            "vt_status": clean_text(values["vt_status"]),
            "vt_date": excel_date(values["vt_date"]),
        }
        if is_header_record(record):
            continue
        if not any(record.values()):
            continue
        if not (record["bl_no"] or record["invoice_no"] or record["container_no"]):
            continue
        records.append(record)
    return records


def xlsx_cell_value(cell, shared_strings):
    value = cell.find("main:v", XLSX_NS)
    if cell.attrib.get("t") == "inlineStr":
        return "".join(text.text or "" for text in cell.findall(".//main:t", XLSX_NS))
    if value is None:
        return ""
    raw = value.text or ""
    if cell.attrib.get("t") == "s" and raw:
        return shared_strings[int(raw)]
    if cell.attrib.get("t") == "b":
        return "TRUE" if raw == "1" else "FALSE"
    return raw


def xlsx_column_number(cell_reference):
    letters = re.match(r"[A-Z]+", cell_reference.upper())
    if not letters:
        raise ValueError("Invalid spreadsheet cell reference: " + cell_reference)
    number = 0
    for letter in letters.group():
        number = number * 26 + ord(letter) - ord("A") + 1
    return number


def read_xlsx_records(path):
    namespace = XLSX_NS
    with zipfile.ZipFile(str(path)) as archive:
        names = archive.namelist()
        if "xl/workbook.xml" not in names or "xl/_rels/workbook.xml.rels" not in names:
            raise ValueError("The .xlsx file is missing its workbook metadata.")
        if "xl/sharedStrings.xml" in names:
            shared_xml = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            shared_strings = [
                "".join(text.text or "" for text in item.findall(".//main:t", namespace))
                for item in shared_xml.findall("main:si", namespace)
            ]
        else:
            shared_strings = []

        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        relationships = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        targets = {
            relationship.attrib["Id"]: relationship.attrib["Target"]
            for relationship in relationships.findall("package_rel:Relationship", namespace)
        }
        sheets = []
        for sheet in workbook.findall("main:sheets/main:sheet", namespace):
            relation_id = sheet.attrib["{" + namespace["office_rel"] + "}id"]
            target = targets.get(relation_id)
            if target:
                sheet_path = posixpath.normpath(target.lstrip("/"))
                if not sheet_path.startswith("xl/"):
                    sheet_path = posixpath.normpath(posixpath.join("xl", sheet_path))
                sheets.append((sheet.attrib["name"], sheet_path))

        selected = next((sheet for sheet in sheets if sheet[0] == XLSX_SHEET_NAME), None)
        if selected is None:
            available = ", ".join(name for name, _ in sheets) or "(none)"
            raise ValueError(
                "Required sheet '" + XLSX_SHEET_NAME + "' was not found. Available sheets: " + available
            )
        sheet_name, sheet_path = selected
        if sheet_path not in names:
            raise ValueError("The worksheet file is missing from the workbook: " + sheet_path)
        print("Reading worksheet: " + sheet_name)
        root = ET.fromstring(archive.read(sheet_path))
        worksheet_rows = root.findall(".//main:sheetData/main:row", namespace)
        records = []
        for row in worksheet_rows:
            cells = {}
            for cell in row.findall("main:c", namespace):
                column = xlsx_column_number(cell.attrib.get("r", ""))
                cells[column] = xlsx_cell_value(cell, shared_strings)
            shipper = clean_text(cells.get(XLSX_COLUMNS["shipper"]))
            if shipper.casefold() not in INCLUDED_SHIPPERS:
                continue

            values = {
                key: clean_text(cells.get(column))
                for key, column in XLSX_COLUMNS.items()
            }
            country = values.pop("destination_country")
            port = values.pop("discharge_port")
            values["destination"] = country + " (" + port + ")" if country and port else country or port
            for key in ("recorded_date", "received_date", "etd", "atd", "eta", "ata", "vt_date"):
                values[key] = excel_date(cells.get(XLSX_COLUMNS[key]))
            if not (values["bl_no"] or values["invoice_no"] or values["container_no"]):
                continue
            records.append(values)
    return records


def locate_embedded_array(html):
    """Find the array value of const EMBEDDED_DATA while respecting JS strings."""
    match = re.search(r"\bconst\s+EMBEDDED_DATA\s*=", html)
    if not match:
        raise ValueError("Could not find the declaration 'const EMBEDDED_DATA' in index.html.")
    start = match.end()
    while start < len(html) and html[start].isspace():
        start += 1
    if start >= len(html) or html[start] != "[":
        raise ValueError("'const EMBEDDED_DATA' must be initialized with an array.")

    depth = 0
    in_string = False
    escaped = False
    for position in range(start, len(html)):
        char = html[position]
        if in_string:
            if escaped:
                escaped = False
            elif char == "\\":
                escaped = True
            elif char == '"':
                in_string = False
            continue
        if char == '"':
            in_string = True
        elif char == "[":
            depth += 1
        elif char == "]":
            depth -= 1
            if depth == 0:
                end = position + 1
                while end < len(html) and html[end].isspace():
                    end += 1
                if end >= len(html) or html[end] != ";":
                    raise ValueError("Expected a semicolon after the EMBEDDED_DATA array.")
                return start, position + 1
    raise ValueError("Could not find the end of the EMBEDDED_DATA array.")


def update_html(records):
    if not HTML_FILE.is_file():
        raise FileNotFoundError("Dashboard file not found: " + str(HTML_FILE))
    with HTML_FILE.open("r", encoding="utf-8", newline="") as dashboard:
        original = dashboard.read()
    start, end = locate_embedded_array(original)
    serialized = json.dumps(records, ensure_ascii=False, indent=4).replace("<", "\\u003c")
    updated = original[:start] + serialized + original[end:]
    with HTML_FILE.open("w", encoding="utf-8", newline="") as dashboard:
        dashboard.write(updated)


def write_backup(records):
    with JSON_FILE.open("w", encoding="utf-8", newline="\n") as backup:
        backup.write(json.dumps(records, ensure_ascii=False, indent=2) + "\n")


def import_workbook(path):
    source = Path(path).expanduser()
    extension = source.suffix.lower()
    if extension not in {".xlsb", ".xlsx"}:
        raise ValueError("The input file must have an .xlsb or .xlsx extension: " + str(source))
    if not source.is_file():
        raise FileNotFoundError("Workbook not found: " + str(source))

    print("Opening workbook: " + str(source))
    if extension == ".xlsx":
        records = read_xlsx_records(source)
    else:
        open_workbook = ensure_pyxlsb()
        with open_workbook(str(source)) as workbook:
            sheet_names = list(workbook.sheets)
            if SHEET_NAME not in sheet_names:
                available = ", ".join(sheet_names) if sheet_names else "(none)"
                raise ValueError("Required sheet '" + SHEET_NAME + "' was not found. Available sheets: " + available)
            print("Reading worksheet: " + SHEET_NAME)
            with workbook.get_sheet(SHEET_NAME) as sheet:
                records = extract_records(sheet)

    print("Extracted " + str(len(records)) + " shipment record(s).")
    if extension == ".xlsx":
        counts = {}
        for record in records:
            counts[record["shipper"]] = counts.get(record["shipper"], 0) + 1
        for shipper in sorted(counts, key=str.casefold):
            print("  " + shipper + ": " + str(counts[shipper]) + " record(s)")
    update_html(records)
    write_backup(records)
    print("Updated dashboard data in: " + str(HTML_FILE))
    print("Wrote optional JSON backup to: " + str(JSON_FILE))
    print("Import complete. Open index.html or run start_dashboard_server.bat.")


def main():
    interactive = len(sys.argv) < 2
    try:
        path = sys.argv[1] if len(sys.argv) > 1 else input("Enter the path to the .xlsx or .xlsb workbook: ").strip().strip('"')
        if len(sys.argv) > 2:
            raise ValueError("Usage: py update_dashboard.py [path-to-workbook.xlsx-or-xlsb]")
        if not path:
            raise ValueError("No workbook path was provided.")
        import_workbook(path)
        return 0
    except (OSError, ValueError, RuntimeError) as exc:
        print("Import failed: " + str(exc), file=sys.stderr)
        return 1
    except Exception as exc:
        print("Import failed while reading the workbook: " + str(exc), file=sys.stderr)
        return 1
    finally:
        if interactive:
            try:
                input("Press Enter to close...")
            except EOFError:
                pass


if __name__ == "__main__":
    sys.exit(main())
