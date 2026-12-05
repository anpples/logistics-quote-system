"""Regression cases for Shangpai product codes, changing layouts and bad inputs."""

import io
import unittest
import zipfile
from unittest.mock import patch

from importer import ImportValidationError, parse_price_workbook


TITLE = "云途商派专线（特惠普货）"
CODE = "YTSPTHPH"
DATE = "2026-12-07"


def parse(catalogue, sheets):
    output = io.BytesIO()
    with zipfile.ZipFile(output, "w"):
        pass
    tables = {"本期目录": catalogue, **sheets}
    with (
        patch("importer._sheet_paths", return_value={name: name for name in tables}),
        patch("importer._load_shared_strings", return_value=[]),
        patch("importer._read_sheet_header", side_effect=lambda _, name, __: [
            row for number, row in tables[name] if number <= 12
        ]),
        patch("importer._read_sheet", side_effect=lambda _, __, name: tables[name]),
    ):
        return parse_price_workbook(output.getvalue())


def catalogue(*products):
    return [(5, {2: "产品名称", 3: "产品代码", 5: "生效日期"})] + [
        (row, {2: name, 3: code, 5: DATE}) for row, (name, code) in enumerate(products, 6)
    ]


def rates(code=CODE, price="82"):
    # Renamed tab, reordered columns, moved header, and full-width punctuation.
    return [
        (2, {2: f"产品代码：{code}\n生效时间：{DATE} 09:00"}),
        (6, {7: "国家／地区", 2: "参考时效", 3: "分区", 4: "重量（KG）",
             5: "进位制(KG)", 6: "最低计费重(KG)", 8: "挂号费(RMB/票)", 9: "运费(RMB/KG)"}),
        (7, {7: "美国", 2: "5-8", 4: "0＜W≤0.3KG", 8: "20", 9: price}),
    ]


class TestShangpaiImport(unittest.TestCase):
    def test_directory_driven_import_with_one_product_and_renamed_tab(self):
        (channel,) = parse(catalogue((TITLE, CODE)), {"改名后的费率页": rates()})
        self.assertEqual(channel["key"], "sp_us_economy_general")
        self.assertEqual(channel["effectiveDate"], DATE)
        (rate,) = channel["rates"]
        self.assertEqual((rate["sourceSheet"], rate["sourceRow"]), ("改名后的费率页", 7))
        self.assertEqual((rate["pricePerKg"], rate["registrationFee"]), (82, 20))

    def test_missing_listed_tariff_identifies_product(self):
        with self.assertRaisesRegex(ImportValidationError, "YTSPPH"):
            parse(catalogue((TITLE, CODE), ("标快普货", "YTSPPH")), {"费率": rates()})

    def test_duplicate_tariff_code_rejected(self):
        with self.assertRaisesRegex(ImportValidationError, "找到 2 张"):
            parse(catalogue((TITLE, CODE)), {"费率一": rates(), "费率二": rates()})

    def test_unknown_catalogue_product_needs_mapping(self):
        with self.assertRaisesRegex(ImportValidationError, "UNKNOWN123"):
            parse(catalogue((TITLE, CODE), ("其他产品", "UNKNOWN123")), {"费率": rates()})

    def test_invalid_rate_cannot_be_silently_skipped(self):
        with self.assertRaisesRegex(ImportValidationError, "第 7 行"):
            parse(catalogue((TITLE, CODE)), {"费率": rates(price="nan")})

    def test_actual_overlap_for_same_product_still_rejected(self):
        rows = rates() + [(8, {7: "美国", 4: "0.2＜W≤0.5KG", 8: "20", 9: "82"})]
        with self.assertRaisesRegex(ImportValidationError, "重叠"):
            parse(catalogue((TITLE, CODE)), {"费率": rows})


if __name__ == "__main__":
    unittest.main()
