"""Run python -m unittest test_import_dates. No private rate sheets needed."""
import io
import unittest
import zipfile

import importer as m


class ImportDates(unittest.TestCase):
    def test_known_date_fields(self):
        for value in ("46377", "46377.625", "2026.12.21", "2026年12月21日",
                      "２０２６／１２／２１", "20261221", "生效时间：2026-12-21 08:00"):
            with self.subTest(value=value):
                self.assertEqual(m._price_date(value), "2026-12-21")
        self.assertEqual(m._price_date("2026/2/3"), "2026-02-03")
        for value in ("", "2701", "12.21", "2026-02-29", "2026.13.01",
                      "2026-12-21 至 2026-12-24", "999999", "NaN", "-46377"):
            self.assertEqual(m._price_date(value), "未识别")
        self.assertEqual(m._price_date("46377", serial=False), "未识别")

    def test_excel_dates_and_reordered_columns(self):
        for mode, serial in (("0", 46377), ("1", 44915)):
            with zipfile.ZipFile(io.BytesIO(), "w") as z:
                z.writestr("xl/workbook.xml",
                           f'<workbook xmlns="{m.MAIN_NS}"><workbookPr date1904="{mode}"/></workbook>')
                z.writestr("dir.xml", f"""<worksheet xmlns="{m.MAIN_NS}"><sheetData>
                    <row r="4"><c r="B4" t="s"><v>0</v></c><c r="G4" t="s"><v>1</v></c>
                    <c r="H4" t="s"><v>2</v></c></row>
                    <row r="5"><c r="B5"><f>TODAY()</f><v>{serial}</v></c>
                    <c r="G5" t="s"><v>3</v></c><c r="H5" t="s"><v>4</v></c></row>
                    </sheetData></worksheet>""")
                rows = m._read_sheet(z, ["生效 日期", "产品名称", "参考时效（工作日）",
                                        " 普货小包专线 ", "8-13"], "dir.xml")
                self.assertEqual(m._yuanpeng_directory_metadata(rows)["普货小包专线"],
                                 {"effectiveDate": "2026-12-21", "transitTime": "8-13"})

    def test_bad_or_conflicting_catalogue(self):
        head = (2, {3: "渠道名称", 6: "生效时间"})
        row = (3, {3: "普货小包专线", 6: "46377"})
        for rows in ([row], [head, (3, {3: "普货小包专线"})],
                     [head, row, (4, {3: "普货小包专线", 6: "46378"})],
                     [(2, {3: "渠道名称", 6: "生效时间", 8: "生效日期"}), row]):
            with self.assertRaises(m.ImportValidationError):
                m._yuanpeng_directory_metadata(rows)

    def test_other_carriers(self):
        self.assertEqual(m._one_effective_dates([(3, {3: "标准线", 7: "46377"})]),
                         {"标准线": "2026-12-21"})
        self.assertEqual(m._parse_ubi_date("46377.5"), "2026-12-21")
        self.assertEqual(m._extract_effective_date([(2, {3: "生效时间：", 4: "46377"})]),
                         "2026-12-21")
        self.assertEqual(m._yanwen_effective_date([(1, {1: "12345", 2: "2026/12/21"})]),
                         "2026-12-21")
        self.assertEqual(m._shangpai_catalogue([
            (1, {1: "产品名称", 2: "渠道代码", 3: "生效日期"}),
            (2, {1: "普货", 2: "ABC", 3: "46377"})], "目录")["ABC"][1], "2026-12-21")


if __name__ == "__main__":
    unittest.main()
