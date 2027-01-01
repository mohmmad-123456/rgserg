import io
import unittest
import zipfile

from contacts_reader import normalize_phone, read_contacts


class ContactsReaderTests(unittest.TestCase):
    def test_phone_formats(self):
        self.assertEqual(normalize_phone("۰۹۱۲۳۴۵۶۷۸۹"), "09123456789")
        self.assertEqual(normalize_phone("+989123456789"), "09123456789")
        self.assertEqual(normalize_phone("00989123456789"), "09123456789")
        self.assertEqual(normalize_phone("9123456789"), "09123456789")
        self.assertEqual(normalize_phone("9123456789.0"), "09123456789")
        self.assertEqual(normalize_phone("12345"), "")

    def test_csv_header_and_duplicates(self):
        data = (
            "نام و نام خانوادگی,شماره موبایل\n"
            "علی,09123456789\n"
            "رضا,۰۹۱۲۳۴۵۶۷۸۹\n"
            "مینا,نامعتبر\n"
        ).encode("utf-8")
        contacts, invalid, duplicates = read_contacts(data, "sample.csv")
        self.assertEqual(contacts, [{"name": "علی", "phone": "09123456789"}])
        self.assertEqual(invalid, 1)
        self.assertEqual(duplicates, 1)

    def test_minimal_xlsx(self):
        files = {
            "xl/workbook.xml": (
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'
            ),
            "xl/_rels/workbook.xml.rels": (
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Target="worksheets/sheet1.xml" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"/>'
                '</Relationships>'
            ),
            "xl/worksheets/sheet1.xml": (
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<sheetData>'
                '<row r="1"><c r="A1" t="inlineStr"><is><t>نام و نام خانوادگی</t></is></c>'
                '<c r="B1" t="inlineStr"><is><t>شماره موبایل</t></is></c></row>'
                '<row r="2"><c r="A2" t="inlineStr"><is><t>علی</t></is></c>'
                '<c r="B2" t="inlineStr"><is><t>۰۹۱۲۳۴۵۶۷۸۹</t></is></c></row>'
                '</sheetData></worksheet>'
            ),
        }
        stream = io.BytesIO()
        with zipfile.ZipFile(stream, "w", zipfile.ZIP_DEFLATED) as archive:
            for path, content in files.items():
                archive.writestr(path, content)
        contacts, invalid, duplicates = read_contacts(stream.getvalue(), "sample.xlsx")
        self.assertEqual(contacts, [{"name": "علی", "phone": "09123456789"}])
        self.assertEqual((invalid, duplicates), (0, 0))

    def test_reject_unsupported_extension(self):
        with self.assertRaises(ValueError):
            read_contacts(b"hello", "contacts.xls")


if __name__ == "__main__":
    unittest.main()
