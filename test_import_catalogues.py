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
        env = dict(vars(m))
        def parse(content,review):
            if not incoming:
                m._block("empty")
            review.accept(incoming)
            return "A"
        with patch.object(m,"_review_book",parse), patch("builtins.open", side_effect=[
                io.BytesIO(b"fixture"), io.StringIO(json.dumps(current)),io.StringIO("{}")]):
            exec(body.rsplit("_web_price_preview()", 1)[0], env)
            return json.loads(env["_web_price_preview"]())

    def test_preview_isolation(self):
        old = {"company": "A", "name": "route", "key": "a", "effectiveDate":"2026-12-21", "rates": [
            {"sourceRow":4, "country": "英国", "minKg": 0, "maxKg": 1, "pricePerKg": 40, "registrationFee": 8}]}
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


class DynamicLayout(unittest.TestCase):
    def test_move_and_map(self):
        columns={1:"挂号费",2:"国家",3:"未知单价",4:"限重(KG)",5:"参考时效"}
        data=[(8,columns),(9,{1:"21",2:"法国",3:"36",4:"0-1",5:"3-8"})]
        with self.assertRaises(m.ImportValidationError):
            m._adapt("test",data,m._YP,m._ImportReview({}))
        review=m._ImportReview({"fields":{"test":{"columns":{"price":3}}}})
        self.assertEqual(m._adapt("test",data,m._YP,review)[1][1][4],"36")
        self.assertEqual(review.manual,["test"])
        columns[3]="运费(RMB/KG)"
        auto=m._adapt("test",data,m._YP,m._ImportReview({}))
        self.assertEqual(auto[1][1][2],"法国")
        self.assertEqual(auto[1][1][5],"21")
        with self.assertRaises(m.ImportValidationError):
            m._adapt("test",data,m._YP,m._ImportReview({"fields":{"test":{"columns":{"price":1}}}}))

    def test_one_layout_variants(self):
        for spec in (m._ONE_US,m._ONE,m._ONE_AU):
            header={i+2:m._NAMES[k].split("|")[0] for i,k in spec.items()}
            header[4]="对接代码"
            rows=[(9,header)]
            d=next(x for x in m.ONE_CHANNEL_DEFINITIONS if
                   (m._ONE_AU if x.get("layout")=="australia" else m._ONE_US if x.get("defaultCountry") else m._ONE)==spec)
            for j,zone in enumerate(["邮编一区","邮编二区","邮编三区","邮编四区"] if spec==m._ONE_AU else [""]):
                v={"code":d.get("sourceName",d["fullName"]) if not j else "", "country":"澳大利亚",
                   "weight":"0-1","price":"45","fee":"18","time":"6-9","zone":zone}
                rows.append((10+j,{i+2:v[k] for i,k in spec.items()}))
            adapted=m._adapt("test",rows,spec,m._ImportReview({}))
            ch,errors=m._extract_one_channel(d,adapted,{d["dateLookup"]:"2026-12-21"})
            self.assertFalse(errors)
            self.assertEqual(ch["rates"][0]["pricePerKg"],45)

    def test_ubi_pickup_and_header_shift(self):
        rows=[(6,{2:"大陆",7:"上门揽收",9:"自行送货"}),
              (7,{2:"国家",4:"分区",5:"公斤",7:"操作费",8:"每公斤",9:"操作费",10:"每公斤",11:"生效日期",12:"参考时效"}),
              (8,{2:"新西兰",5:"0",6:"1",7:"9",8:"40",9:"8",10:"35",11:"2026-12-21",12:"5-9"})]
        adapted=m._adapt("test",rows,m._UBI,m._ImportReview({}))
        self.assertEqual(adapted[2][1][12],"2026-12-21")
        self.assertEqual(adapted[2][1][7],"9")
        with self.assertRaises(m.ImportValidationError):
            m._adapt("test",rows,m._UBI,m._ImportReview({"fields":{"test":{"columns":{"fee":9,"price":10}}}}))

    def test_directory_conflict_does_not_publish_first(self):
        rows=[(4,{2:"产品名称",3:"产品代码",4:"生效时间"}),
              (5,{2:"甲",3:"A",4:"2026-12-21"}),(6,{2:"甲",3:"A",4:"2026-12-23"}),
              (7,{2:"乙",3:"B",4:"2026-12-21"})]
        review=m._ImportReview({})
        self.assertEqual(set(m._shangpai_catalogue(rows,"目录",review)),{"B"})
        self.assertTrue(review.problems)

    def test_hold_unrelated_and_absent(self):
        def ch(key,price):
            return dict(key=key,name=key,company="A",effectiveDate="2026-12-21",rates=[
                dict(country="法国",minKg=0,maxKg=1,sourceRow=4,pricePerKg=price,registrationFee=20)])
        old=[ch("a",35),ch("b",20),ch("c",19)]
        def parse(content,review):
            review.accept([ch("a",40),ch("b",25)])
            review.fail("c","invalid")
            return "A"
        with patch.object(m,"_review_book",parse):
            result=m.review_prices(b"x",old,{"skip":["b"]})
        self.assertTrue(result["review"]["ack"])
        self.assertEqual(result["channels"],[ch("a",40),*old[1:]])
        self.assertEqual(result["summary"]["removed"],0)


if __name__ == "__main__":
    unittest.main()
