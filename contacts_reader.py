"""Local XLSX/CSV contact reader for Marz SMS. No network access is used."""
from __future__ import annotations

import csv
import io
import posixpath
import re
import zipfile
import xml.etree.ElementTree as ET
from typing import Iterable

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
MAX_INPUT_BYTES = 15 * 1024 * 1024
MAX_UNCOMPRESSED_XLSX_BYTES = 40 * 1024 * 1024

_DIGIT_MAP = str.maketrans(
    "۰۱۲۳۴۵۶۷۸۹٠١٢٣٤٥٦٧٨٩",
    "01234567890123456789",
)


def normalize_phone(value: object) -> str:
    """Return an Iranian mobile number as 09xxxxxxxxx, or empty string."""
    raw = str(value or "").translate(_DIGIT_MAP).strip()
    raw = raw.replace("\u200c", "").replace(" ", "")
    # Excel may store a numeric phone cell as e.g. 9123456789.0.
    if re.fullmatch(r"\d+\.0+", raw):
        raw = raw.split(".", 1)[0]
    digits = re.sub(r"\D", "", raw)
    if digits.startswith("0098") and len(digits) == 14:
        digits = "0" + digits[4:]
    elif digits.startswith("98") and len(digits) == 12:
        digits = "0" + digits[2:]
    elif digits.startswith("9") and len(digits) == 10:
        digits = "0" + digits
    return digits if re.fullmatch(r"09\d{9}", digits) else ""


def _column_index(cell_ref: str) -> int:
    match = re.match(r"[A-Z]+", str(cell_ref).upper())
    if not match:
        return 0
    value = 0
    for char in match.group(0):
        value = value * 26 + ord(char) - 64
    return value - 1


def _read_shared_strings(archive: zipfile.ZipFile) -> list[str]:
    try:
        root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    result: list[str] = []
    for item in root.findall(f"{{{MAIN_NS}}}si"):
        result.append("".join(node.text or "" for node in item.iter(f"{{{MAIN_NS}}}t")))
    return result


def _first_sheet_path(archive: zipfile.ZipFile) -> str:
    workbook = ET.fromstring(archive.read("xl/workbook.xml"))
    first_sheet = workbook.find(f".//{{{MAIN_NS}}}sheet")
    if first_sheet is None:
        raise ValueError("در فایل اکسل هیچ برگه‌ای پیدا نشد.")
    relationship_id = first_sheet.attrib.get(f"{{{REL_NS}}}id")
    relationships = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
    target = None
    for relation in relationships.findall(f"{{{PKG_REL_NS}}}Relationship"):
        if relation.attrib.get("Id") == relationship_id:
            target = relation.attrib.get("Target")
            break
    if not target:
        return "xl/worksheets/sheet1.xml"
    if target.startswith("/"):
        return target.lstrip("/")
    return posixpath.normpath(posixpath.join("xl", target))


def _read_xlsx_rows(data: bytes) -> list[list[str]]:
    try:
        archive = zipfile.ZipFile(io.BytesIO(data))
    except zipfile.BadZipFile as exc:
        raise ValueError("فایل انتخاب‌شده اکسل معتبر نیست.") from exc

    with archive:
        total_uncompressed = sum(item.file_size for item in archive.infolist())
        if total_uncompressed > MAX_UNCOMPRESSED_XLSX_BYTES:
            raise ValueError("حجم محتوای فایل اکسل بیش از حد مجاز است.")
        shared = _read_shared_strings(archive)
        try:
            sheet_path = _first_sheet_path(archive)
            sheet_root = ET.fromstring(archive.read(sheet_path))
        except KeyError as exc:
            raise ValueError("برگهٔ اول فایل اکسل خوانده نشد.") from exc
        except ET.ParseError as exc:
            raise ValueError("ساختار فایل اکسل خراب است.") from exc

        sheet_data = sheet_root.find(f"{{{MAIN_NS}}}sheetData")
        if sheet_data is None:
            return []

        rows: list[list[str]] = []
        for row_node in sheet_data.findall(f"{{{MAIN_NS}}}row"):
            values: dict[int, str] = {}
            max_column = -1
            for cell in row_node.findall(f"{{{MAIN_NS}}}c"):
                index = _column_index(cell.attrib.get("r", "A1"))
                max_column = max(max_column, index)
                cell_type = cell.attrib.get("t")
                if cell_type == "inlineStr":
                    value = "".join(node.text or "" for node in cell.iter(f"{{{MAIN_NS}}}t"))
                else:
                    node = cell.find(f"{{{MAIN_NS}}}v")
                    value = node.text if node is not None and node.text else ""
                    if cell_type == "s" and value:
                        try:
                            value = shared[int(value)]
                        except (ValueError, IndexError):
                            value = ""
                values[index] = value
            rows.append([values.get(index, "") for index in range(max_column + 1)])
        return rows


def _read_csv_rows(data: bytes) -> list[list[str]]:
    text = data.decode("utf-8-sig", errors="replace")
    try:
        dialect = csv.Sniffer().sniff(text[:4096], delimiters=",;\t")
    except csv.Error:
        dialect = csv.excel
    return [row for row in csv.reader(io.StringIO(text), dialect) if any(str(cell).strip() for cell in row)]


def _header_indexes(header: Iterable[str]) -> tuple[int, int, bool]:
    cells = [str(value or "").strip().lower() for value in header]
    phone_index = next(
        (i for i, value in enumerate(cells)
         if any(key in value for key in ("موبایل", "موبايل", "mobile", "phone", "تلفن", "همراه"))),
        None,
    )
    if phone_index is None:
        phone_index = next((i for i, value in enumerate(cells) if "شماره" in value), None)
    name_index = next((i for i, value in enumerate(cells) if "نام" in value or "name" in value), None)
    has_header = phone_index is not None or name_index is not None
    if phone_index is None:
        phone_index = 1 if len(cells) > 1 else 0
    if name_index is None:
        name_index = 0 if phone_index != 0 else (1 if len(cells) > 1 else 0)
    return name_index, phone_index, has_header


def read_contacts(data: bytes, filename: str = "contacts.xlsx") -> tuple[list[dict[str, str]], int, int]:
    """Return (valid unique contacts, invalid rows, duplicate rows)."""
    if len(data) > MAX_INPUT_BYTES:
        raise ValueError("حجم فایل بیش از ۱۵ مگابایت است.")
    if filename.lower().endswith(".csv"):
        rows = _read_csv_rows(data)
    elif filename.lower().endswith(".xlsx"):
        rows = _read_xlsx_rows(data)
    else:
        raise ValueError("فقط فایل Excel با پسوند xlsx یا فایل CSV قابل قبول است.")
    if not rows:
        raise ValueError("فایل خالی است یا در برگهٔ اول اطلاعاتی وجود ندارد.")

    name_index, phone_index, has_header = _header_indexes(rows[0])
    data_rows = rows[1:] if has_header else rows
    contacts: list[dict[str, str]] = []
    seen: set[str] = set()
    invalid = 0
    duplicates = 0

    for row in data_rows:
        raw_phone = row[phone_index] if phone_index < len(row) else ""
        raw_name = row[name_index] if name_index < len(row) else ""
        phone = normalize_phone(raw_phone)
        if not phone:
            if str(raw_name).strip() or str(raw_phone).strip():
                invalid += 1
            continue
        if phone in seen:
            duplicates += 1
            continue
        seen.add(phone)
        name = str(raw_name or "").strip() or "متقاضی"
        contacts.append({"name": name, "phone": phone})

    return contacts, invalid, duplicates
