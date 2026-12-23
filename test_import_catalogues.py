"""Run python -m unittest discover. Synthetic inputs only; no customer data."""
import json
from pathlib import Path
import unittest
from unittest.mock import patch
import io
import importer as m


class CatalogueChecks(unittest.TestCase):
    def test_typography_and_missing_tabs(self):
        for carrier, parser, groups in m._carrier_schemas():
            with self.subTest(carrier=carrier):
                names = [g[0] for g in groups]
                paths = {"  " + n.lower().replace("（", "(").replace("）", ")").replace("-", "—") + " ": str(i)
                         for i, n in enumerate(names)}
                resolved = m._resolve_sheet_names(paths)
                self.assertIs(m._identify_schema(resolved)[0], parser)
                self.assertEqual(set(resolved), set(names))
                del resolved[names[-1]]
                identified, hint = m._identify_schema(resolved)
                self.assertIsNone(identified)
                if len(names) >= 3:
                    self.assertIn(names[-1], hint)

    def test_ambiguous_and_distinct_services(self):
        with self.assertRaises(m.ImportValidationError):
            m._resolve_sheet_names({"普货小包专线": "A", " 普货小包专线 ": "B"})
        self.assertNotEqual(m._sheet_identity("专线-RM"), m._sheet_identity("专线"))
        self.assertNotEqual(m._sheet_identity("精选邮编"), m._sheet_identity("精选邮编PLUS"))
        names = {g[0]: str(i) for i, (_, _, groups) in enumerate(m._carrier_schemas()[:2]) for g in groups}
        with self.assertRaises(m.ImportValidationError):
            m._identify_schema(names)


class BrowserPreview(unittest.TestCase):
    def preview(self, current, incoming):
        # Exercise the same Python entry point that Pyodide executes in the UI.
        script = Path(__file__).with_name("web-importer.js").read_text("utf8")
        body = script.split("var resultText = await pyodide.runPythonAsync(")[1].split(chr(96))[1]
        env = dict(vars(m), parse_price_workbook=lambda _: incoming)
        with patch("builtins.open", side_effect=[io.BytesIO(b"fixture"), io.StringIO(json.dumps(current))]):
            exec(body.rsplit("_web_price_preview()", 1)[0], env)
            return json.loads(env["_web_price_preview"]())

    def test_preview_isolation(self):
        old = {"company": "A", "name": "route", "key": "a", "rates": [
            {"country": "英国", "minKg": 0, "maxKg": 1, "pricePerKg": 40, "registrationFee": 8}]}
        other = {"company": "B", "key": "b", "name": "manual", "rates": [
            {"country": "美国", "minKg": 0, "maxKg": 1, "pricePerKg": 30, "registrationFee": 3}]}
        changed = dict(old, rates=[dict(old["rates"][0], pricePerKg=38)])
        result = self.preview([old, other], [changed])
        self.assertTrue(result["ok"])
        self.assertEqual(result["channels"], [changed, other])
        self.assertEqual(result["summary"]["totalIncoming"], 1)
        self.assertEqual(result["summary"]["changed"], 1)
        self.assertEqual(len(result["channelSummaries"]), 1)
        for problem in ([], [changed, changed], [dict(changed, key="b")], [dict(changed, rates=[{}])]):
            self.assertFalse(self.preview([old, other], problem)["ok"])


if __name__ == "__main__":
    unittest.main()
