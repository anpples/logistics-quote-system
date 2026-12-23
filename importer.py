from __future__ import annotations

import io
import json
import math
import re
import tempfile
import unicodedata
from collections import defaultdict
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET
import zipfile


MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
DOC_REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
NS = {"m": MAIN_NS, "r": DOC_REL_NS}
CELL_RE = re.compile(r"([A-Z]+)(\d+)")
WEIGHT_RE = re.compile(
    r"^\s*(\d+(?:\.\d+)?)\s*[＜<]\s*W\s*≤\s*(\d+(?:\.\d+)?)\s*(?:KG)?\s*$",
    re.IGNORECASE,
)
ONE_WEIGHT_RE = re.compile(
    r"^\s*(\d+(?:\.\d+)?)\s*(?:[-—–]|≤\s*W\s*≤)\s*"
    r"(\d+(?:\.\d+)?)\s*(?:KG)?\s*$",
    re.IGNORECASE,
)
PRICE_DATE_RE = re.compile(
    r"(?<!\d)(20\d{2})(?:\s*[年./-]\s*(\d{1,2})\s*[月./-]\s*(\d{1,2})日?|(\d{2})(\d{2}))(?!\d)"
)


class _SheetRows(list):
    """Carry Excel's workbook-local epoch without mutating numeric rate cells."""
    def __init__(self, book):
        super().__init__()
        props = ET.fromstring(book.read("xl/workbook.xml")).find("m:workbookPr", NS)
        self.date1904 = props is not None and props.get("date1904", "").lower() in ("1", "true")


def _price_date(value, rows=(), *, serial=True):
    """Only allow serials in known date fields. Never guess from price or file name."""
    text = unicodedata.normalize("NFKC", str(value or "")).strip()
    dates = set()
    for match in PRICE_DATE_RE.finditer(text):
        year, month, day, mm, dd = match.groups()
        try:
            dates.add(datetime(int(year), int(month or mm), int(day or dd)).date())
        except ValueError:
            return "未识别"
    if dates:
        return next(iter(dates)).isoformat() if len(dates) == 1 else "未识别"
    if serial and re.fullmatch(r"\d{5}(?:\.\d+)?", text):
        origin = datetime(1904, 1, 1) if getattr(rows, "date1904", False) else datetime(1899, 12, 30)
        day = origin + timedelta(days=int(text.split(".")[0]))
        if 2000 <= day.year <= 2099:
            return day.date().isoformat()
    return "未识别"

CHANNEL_DEFINITIONS = [
    {
        "key": "economy_general",
        "name": "云途特惠普货",
        "fullName": "云途全球专线挂号（特惠普货）",
        "cargoType": "普货",
    },
    {
        "key": "economy_battery",
        "name": "云途特惠带电",
        "fullName": "云途全球专线挂号（特惠带电）",
        "cargoType": "带电",
    },
    {
        "key": "standard_general",
        "name": "云途标快普货",
        "fullName": "云途全球专线挂号（标快普货）",
        "cargoType": "普货",
    },
    {
        "key": "standard_battery",
        "name": "云途标快带电",
        "fullName": "云途全球专线挂号（标快带电）",
        "cargoType": "带电",
    },
    {
        "key": "cosmetics",
        "name": "云途化妆品",
        "fullName": "云途全球化妆品类专线挂号",
        "cargoType": "化妆品",
    },
    {
        "key": "yt_clothing",
        "name": "云途服装专线",
        "fullName": "云途全球服装专线挂号",
        "cargoType": "服装",
    },
    {
        "key": "yt_eu_amz_general",
        "name": "云途欧洲AMZ特惠普货",
        "fullName": "云途欧洲专线（特惠普货）-AMZ",
        "cargoType": "普货",
    },
    {
        "key": "yt_eu_amz_battery",
        "name": "云途欧洲AMZ特惠带电",
        "fullName": "云途欧洲专线（特惠带电）-AMZ",
        "cargoType": "带电",
    },
    {
        "key": "yt_eu_amz_cosmetics",
        "name": "云途欧洲AMZ化妆品",
        "fullName": "云途欧洲化妆品专线-AMZ",
        "cargoType": "化妆品",
    },
    {
        "key": "yt_selected_general",
        "name": "云途精选普货",
        "fullName": "云途全球精选专线挂号（特惠普货）",
        "cargoType": "普货",
    },
    {
        "key": "yt_selected_battery",
        "name": "云途精选带电",
        "fullName": "云途全球精选专线挂号（特惠带电）",
        "cargoType": "带电",
    },
]

SHANGPAI_CHANNEL_DEFINITIONS = [
    {
        "key": "sp_us_standard_general",
        "name": "商派美国标快普货",
        "fullName": "云途全球商派专线（标快普货）",
        "cargoType": "普货",
    },
    {
        "key": "sp_us_standard_battery",
        "name": "商派美国标快带电",
        "fullName": "云途全球商派专线（标快带电）",
        "cargoType": "带电",
    },
    {
        "key": "sp_ca_standard_battery",
        "name": "商派加拿大标快带电",
        "fullName": "云途加拿大商派专线（标快带电）",
        "cargoType": "带电",
    },
    {
        "key": "sp_ca_standard_general",
        "name": "商派加拿大标快普货",
        "fullName": "云途加拿大商派专线（标快普货）",
        "cargoType": "普货",
    },
    {
        "key": "sp_us_a01_general",
        "name": "商派美国A01特惠普货",
        "fullName": "A01特惠普货",
        "cargoType": "普货",
    },
    {
        "key": "sp_us_a01_battery",
        "name": "商派美国A01带电",
        "fullName": "A01带电",
        "cargoType": "带电",
    },
    {
        "key": "sp_us_economy_general",
        "name": "商派美国特惠普货",
        "fullName": "云途商派专线（特惠普货）",
        "cargoType": "普货",
    },
    {
        "key": "sp_us_economy_battery",
        "name": "商派美国特惠带电",
        "fullName": "云途商派专线（特惠带电）",
        "cargoType": "带电",
    },
    {
        "key": "sp_ca_economy_general",
        "name": "商派加拿大特惠普货",
        "fullName": "云途加拿大商派专线（特惠普货）",
        "cargoType": "普货",
    },
    {
        "key": "sp_ca_economy_battery",
        "name": "商派加拿大特惠带电",
        "fullName": "云途加拿大商派专线（特惠带电）",
        "cargoType": "带电",
    },
]

SHANGPAI_PRODUCT_CODES = {
    "YTSPPH": "sp_us_standard_general",
    "YTSPDD": "sp_us_standard_battery",
    "YTCASPDD": "sp_ca_standard_battery",
    "YTCASPPH": "sp_ca_standard_general",
    "A01PH": "sp_us_a01_general",
    "A01DD": "sp_us_a01_battery",
    "YTSPTHPH": "sp_us_economy_general",
    "YTSPTHDD": "sp_us_economy_battery",
    "YTCASPTHPH": "sp_ca_economy_general",
    "YTCASPTHDD": "sp_ca_economy_battery",
}
SHANGPAI_DIRECTORY_LABELS = {
    1: ("产品名称", "渠道名称"),
    2: ("产品代码", "渠道代码"),
    3: ("生效时间", "生效日期"),
}

CHC_CHANNEL_DEFINITIONS = [
    {
        "key": "yt_chc_battery",
        "name": "云途CHC特惠带电",
        "fullName": "云途欧洲专线（特惠带电）-CHC",
        "cargoType": "带电",
        "company": "云途CHC",
        "parentCompany": "云途",
    },
    {
        "key": "yt_chc_general",
        "name": "云途CHC特惠普货",
        "fullName": "云途欧洲专线（特惠普货）-CHC",
        "cargoType": "普货",
        "company": "云途CHC",
        "parentCompany": "云途",
    },
    {
        "key": "yt_chc_cosmetics",
        "name": "云途CHC化妆品",
        "fullName": "云途欧洲化妆品专线-CHC",
        "cargoType": "化妆品",
        "company": "云途CHC",
        "parentCompany": "云途",
    },
]

WANBANG_SHEETS = [
    ("万邦专线挂号含电", "wb_registered_battery", "万邦专线挂号含电", "带电", "main"),
    ("万邦专线挂号普货", "wb_registered_general", "万邦专线挂号普货", "普货", "main"),
    ("万邦敏感货专线", "wb_sensitive", "万邦敏感货专线", "敏感货", "simple"),
    ("万邦化妆品专线 ", "wb_cosmetics", "万邦化妆品专线", "化妆品", "simple"),
    ("万邦特敏专线A", "wb_special_a", "万邦特敏专线A", "特敏A", "simple"),
    ("万邦特敏专线 B", "wb_special_b", "万邦特敏专线B", "特敏B", "simple"),
    ("万邦美国特惠专线 -精选邮编", "wb_us_zip", "万邦美国特惠专线-精选邮编", "", "us"),
    ("万邦美国特惠专线-精选邮编PLUS", "wb_us_zip_plus", "万邦美国特惠专线-精选邮编PLUS", "", "us"),
]

WANBANG_WEIGHT_RE = re.compile(
    r"^\s*(\d+(?:\.\d+)?)\s*[-—–~]\s*(\d+(?:\.\d+)?)\s*KG\s*$",
    re.IGNORECASE,
)

ONE_CHANNEL_DEFINITIONS = [
    {
        "key": "one_us_special_a",
        "name": "壹号美国特货A",
        "fullName": "美国专线小包特货A",
        "sheetName": "标准线（含税)",
        "dateLookup": "标准线",
        "cargoType": "特货A",
        "defaultCountry": "美国",
        "minimumWeightKg": 0,
        "volumeDivisor": 8000,
    },
    {
        "key": "one_us_p",
        "name": "壹号美国P价",
        "fullName": "美国专线小包P价",
        "sheetName": "标准线（含税)",
        "dateLookup": "标准线",
        "cargoType": "P普货",
        "defaultCountry": "美国",
        "minimumWeightKg": 0,
        "volumeDivisor": 8000,
    },
    {
        "key": "one_us_dp",
        "name": "壹号美国DP价",
        "fullName": "美国专线小包DP价",
        "sheetName": "标准线（含税)",
        "dateLookup": "标准线",
        "cargoType": "DP价",
        "defaultCountry": "美国",
        "minimumWeightKg": 0,
        "volumeDivisor": 6000,
    },
    {
        "key": "one_us_special_s",
        "name": "壹号美国特货S",
        "fullName": "美国专线小包特货S",
        "sheetName": "标准线（含税)",
        "dateLookup": "标准线",
        "cargoType": "特货S",
        "defaultCountry": "美国",
        "minimumWeightKg": 0,
        "volumeDivisor": 6000,
    },
    {
        "key": "one_uk_p",
        "name": "壹号英国P价",
        "fullName": "英国专线小包P价",
        "sheetName": "英国专线小包",
        "dateLookup": "英国专线小包P价",
        "cargoType": "P价",
        "minimumWeightKg": 0.05,
        "volumeDivisor": 8000,
    },
    {
        "key": "one_eu_special",
        "name": "壹号欧洲特货",
        "fullName": "欧洲专线小包特货",
        "sheetName": "欧洲专线小包",
        "dateLookup": "欧洲专线小包特货",
        "cargoType": "特货",
        "minimumWeightKg": 0.05,
        "volumeDivisor": 8000,
    },
    {
        "key": "one_eu_special_p",
        "name": "壹号欧洲特货P",
        "fullName": "欧洲专线小包特货P",
        "sheetName": "欧洲专线小包",
        "dateLookup": "欧洲专线小包特货P",
        "cargoType": "特货P",
        "minimumWeightKg": 0.05,
        "volumeDivisor": 6000,
    },
    {
        "key": "one_yifan_uk_special_a",
        "name": "壹号英国特货A",
        "fullName": "壹号-英国专线小包特货A",
        "sourceName": "英国专线小包特货A",
        "sheetName": "英国专线小包",
        "dateLookup": "英国专线小包特货A",
        "cargoType": "特货A",
        "minimumWeightKg": 0.05,
        "volumeDivisor": 8000,
    },
    {
        "key": "one_yifan_eu_special_a",
        "name": "壹号欧洲特货A",
        "fullName": "壹号-欧洲专线小包特货A",
        "sourceName": "欧洲专线小包特货A",
        "sheetName": "欧洲专线小包",
        "dateLookup": "欧洲专线小包特货A",
        "cargoType": "特货A",
        "minimumWeightKg": 0.05,
        "volumeDivisor": 6000,
    },
    {
        "key": "one_yifan_ca_special_a",
        "name": "壹号加拿大特货A",
        "fullName": "壹号-加拿大专线小包特货A",
        "sourceName": "加拿大专线小包特货A",
        "sheetName": "加拿大专线小包",
        "dateLookup": "加拿大专线小包特货A",
        "cargoType": "特货A",
        "defaultCountry": "加拿大",
        "minimumWeightKg": 0.05,
        "volumeDivisor": 8000,
    },
    {
        "key": "one_yifan_au_special_a",
        "name": "壹号澳大利亚特货A",
        "fullName": "壹号-澳大利亚专线小包特货A",
        "sourceName": "澳大利亚专线小包特货A",
        "sheetName": "澳大利亚专线小包",
        "dateLookup": "澳大利亚专线小包特货A",
        "cargoType": "特货A",
        "minimumWeightKg": 0.01,
        "volumeDivisor": 8000,
        "layout": "australia",
    },
    {
        "key": "one_yifan_us_special_swd",
        "name": "壹号美国特货SWD",
        "fullName": "壹号-美国专线小包特货SWD",
        "sourceName": "美国专线小包特货SWD",
        "sheetName": "WD渠道",
        "dateLookup": "WD渠道",
        "cargoType": "特货SWD",
        "defaultCountry": "美国",
        "minimumWeightKg": 0.05,
        "volumeDivisor": 8000,
    },
]

UBI_MAIN_CHANNEL_DEFINITIONS = [
    {
        "key": "ubi_au_post_general",
        "name": "UBI澳邮普货",
        "fullName": "全球专线（普货）澳大利亚-澳邮专线",
        "sheetName": "全球专线（普货）澳大利亚-澳邮专线",
        "country": "澳大利亚",
        "cargoType": "普货",
        "layout": "australia",
    },
    {
        "key": "ubi_au_post_battery",
        "name": "UBI澳邮带电",
        "fullName": "全球专线（带电）澳大利亚-澳邮专线",
        "sheetName": "全球专线（带电）澳大利亚-澳邮专线",
        "country": "澳大利亚",
        "cargoType": "带电",
        "layout": "australia",
    },
    {
        "key": "ubi_nz_general",
        "name": "UBI新西兰普货",
        "fullName": "全球专线（普货）-新西兰",
        "sheetName": "全球专线（普货）",
        "country": "新西兰",
        "cargoType": "普货",
        "layout": "country",
    },
    {
        "key": "ubi_nz_battery",
        "name": "UBI新西兰带电",
        "fullName": "全球专线（带电）-新西兰",
        "sheetName": "全球专线（带电）",
        "country": "新西兰",
        "cargoType": "带电",
        "layout": "country",
    },
]

UBI_CANADA_CHANNEL_DEFINITIONS = [
    {
        "key": "ubi_ca_special_general",
        "name": "UBI加拿大特价普货",
        "fullName": "UBI加拿大特价-华南普货（上门揽收）",
        "sheetName": "价格表-华南普货",
        "cargoType": "普货",
    },
    {
        "key": "ubi_ca_special_battery",
        "name": "UBI加拿大特价带电",
        "fullName": "UBI加拿大特价-华南带电（上门揽收）",
        "sheetName": "价格表-华南带电",
        "cargoType": "带电",
    },
]

YUANPENG_CHANNEL_DEFINITIONS = [
    {
        "key": "yp_standard_general",
        "name": "远朋普货小包",
        "fullName": "普货小包专线",
        "sheetName": "普货小包专线",
        "cargoType": "普货",
        "minimumWeightKg": 0.05,
    },
    {
        "key": "yp_standard_special",
        "name": "远朋特货小包",
        "fullName": "特货小包专线",
        "sheetName": "特货小包专线",
        "cargoType": "内电/膏体/化妆品",
        "minimumWeightKg": 0.05,
    },
    {
        "key": "yp_standard_general_f",
        "name": "远朋普F小包",
        "fullName": "普F小包专线",
        "sheetName": "普F小包专线",
        "cargoType": "F类普货",
        "minimumWeightKg": 0.05,
    },
    {
        "key": "yp_standard_special_f",
        "name": "远朋特F小包",
        "fullName": "特F小包专线",
        "sheetName": "特F小包专线",
        "cargoType": "F类特货",
        "minimumWeightKg": 0.05,
    },
    {
        "key": "yp_standard_battery",
        "name": "远朋纯电小包",
        "fullName": "纯电小包专线",
        "sheetName": "纯电小包专线",
        "cargoType": "纯电/香水",
        "minimumWeightKg": 0.05,
    },
    {
        "key": "yp_standard_sensitive",
        "name": "远朋特敏感小包",
        "fullName": "特敏感小包专线",
        "sheetName": "特敏感小包专线",
        "cargoType": "敏感货/食品",
        "minimumWeightKg": 0.05,
    },
    {
        "key": "yp_us_food",
        "name": "远朋美国食品小包",
        "fullName": "美国食品小包专线",
        "sheetName": "美国食品小包专线",
        "cargoType": "食品/保健品",
        "minimumWeightKg": 0.05,
    },
    {
        "key": "yp_nz_remote",
        "name": "远朋新西兰偏远",
        "fullName": "远朋新西兰偏远专线",
        "sheetName": "远朋新西兰偏远专线",
        "cargoType": "综合敏感货",
        "minimumWeightKg": 0.05,
    },
    {
        "key": "yp_fujian_eub_special",
        "name": "远朋福建E邮宝特货",
        "fullName": "福建E邮宝特货",
        "sheetName": "福建E邮宝特货",
        "cargoType": "纯电/敏感货",
        "minimumWeightKg": 0,
        "eubMinimums": True,
        "transitColumn": 0,
    },
    {
        "key": "yp_fujian_eub_us_special",
        "name": "远朋福建E邮宝美国特货",
        "fullName": "福建E邮宝美国特货",
        "sheetName": "福建E邮宝美国特货",
        "cargoType": "美国敏感货",
        "minimumWeightKg": 0,
        "eubMinimums": True,
        "transitColumn": 0,
    },
    {
        "key": "yp_guangzhou_eub_special",
        "name": "远朋广州E邮宝特货",
        "fullName": "广州E邮宝特货",
        "sheetName": "广州E邮宝特货",
        "cargoType": "内电/化妆品",
        "minimumWeightKg": 0,
        "eubMinimums": True,
        "transitColumn": 0,
    },
    {
        "key": "yp_uk_royal_sensitive",
        "name": "远朋英国皇家特敏感",
        "fullName": "远朋英国皇家特敏感",
        "sheetName": "特敏感小包专线",
        "dateLookup": "特敏感小包专线",
        "cargoType": "英国敏感货",
        "minimumWeightKg": 0.05,
        "countryFilter": {"英国"},
    },
]

YANWEN_CHANNEL_DEFINITIONS = [
    {
        "key": "yw_tracking_general",
        "name": "燕文专线追踪普货",
        "fullName": "南昌燕文-燕文专线追踪-普货",
        "sheetName": "燕文专线追踪-普货",
        "cargoType": "普货",
    },
    {
        "key": "yw_tracking_special",
        "name": "燕文专线追踪特货",
        "fullName": "南昌燕文-燕文专线追踪-特货",
        "sheetName": "燕文专线追踪-特货",
        "cargoType": "特货",
    },
    {
        "key": "yw_cosmetics",
        "name": "燕文化妆品专线",
        "fullName": "南昌燕文-燕文化妆品专线",
        "sheetName": "燕文化妆品专线",
        "cargoType": "化妆品",
    },
    {
        "key": "yw_air_registered_general",
        "name": "燕文航空挂号普货",
        "fullName": "南昌燕文-燕文航空挂号-普货",
        "sheetName": "燕文航空挂号-普货",
        "cargoType": "普货",
    },
    {
        "key": "yw_air_registered_special",
        "name": "燕文航空挂号特货",
        "fullName": "南昌燕文-燕文航空挂号-特货",
        "sheetName": "燕文航空挂号-特货",
        "cargoType": "特货",
    },
    {
        "key": "yw_small_light",
        "name": "燕文轻小件专线",
        "fullName": "南昌燕文-轻小件专线",
        "sheetName": "轻小件专线",
        "sheetAliases": ["轻小件专线-普货"],
        "cargoType": "普货",
    },
]

COUNTRY_ALIASES = {
    "捷克共和国": "捷克",
    "斯洛伐克共和国": "斯洛伐克",
    "马尔他": "马耳他",
    "阿联酋": "阿拉伯联合酋长国",
}


class ImportValidationError(Exception):
    def __init__(self, errors: list[str]):
        super().__init__("；".join(errors))
        self.errors = errors


def _column_number(reference: str) -> int:
    match = CELL_RE.fullmatch(reference)
    if not match:
        return 0
    number = 0
    for char in match.group(1):
        number = number * 26 + ord(char) - 64
    return number


def _clean_number(value: float) -> int | float:
    return int(value) if value.is_integer() else value


def _load_shared_strings(book: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in book.namelist():
        return []
    root = ET.fromstring(book.read("xl/sharedStrings.xml"))
    strings = []
    for item in root.findall(f"{{{MAIN_NS}}}si"):
        strings.append(
            "".join(text.text or "" for text in item.iter(f"{{{MAIN_NS}}}t"))
        )
    return strings


def _sheet_paths(book: zipfile.ZipFile) -> dict[str, str]:
    workbook = ET.fromstring(book.read("xl/workbook.xml"))
    relationships = ET.fromstring(book.read("xl/_rels/workbook.xml.rels"))
    rel_targets = {
        rel.attrib["Id"]: rel.attrib["Target"]
        for rel in relationships.findall(f"{{{REL_NS}}}Relationship")
    }
    result = {}
    for sheet in workbook.findall(".//m:sheets/m:sheet", NS):
        name = sheet.attrib["name"]
        rel_id = sheet.attrib[f"{{{DOC_REL_NS}}}id"]
        target = rel_targets[rel_id].lstrip("/")
        result[name] = target if target.startswith("xl/") else f"xl/{target}"
    return _resolve_sheet_names(result)


def _sheet_cell_text(cell: ET.Element, shared: list[str]) -> str:
    inline = cell.find("m:is", NS)
    if inline is not None:
        return "".join(text.text or "" for text in inline.iterfind(".//m:t", NS))
    raw = cell.findtext("m:v", default="", namespaces=NS)
    return shared[int(raw)] if raw and cell.attrib.get("t") == "s" else raw


def _read_sheet(
    book: zipfile.ZipFile, shared: list[str], sheet_path: str
) -> list[tuple[int, dict[int, str]]]:
    root = ET.fromstring(book.read(sheet_path))
    result = _SheetRows(book)
    for row in root.findall(".//m:sheetData/m:row", NS):
        values: dict[int, str] = {}
        for cell in row.findall("m:c", NS):
            reference = cell.attrib.get("r", "")
            value = _sheet_cell_text(cell, shared)
            if value:
                values[_column_number(reference)] = value
        result.append((int(row.attrib["r"]), values))
    return result


def _read_sheet_header(book: zipfile.ZipFile, path: str, shared: list[str]) -> list[dict[int, str]]:
    # Quote books contain large postal-code appendices. Read only the first
    # twelve rows to identify each sheet without loading those tables.
    rows: list[dict[int, str]] = []
    with book.open(path) as stream:
        for _, row in ET.iterparse(stream, events=("end",)):
            if row.tag != f"{{{MAIN_NS}}}row":
                continue
            if int(row.attrib["r"]) > 12:
                break
            rows.append({
                _column_number(cell.attrib["r"]): _sheet_cell_text(cell, shared)
                for cell in row.findall("m:c", NS)
            })
    return rows


def _extract_effective_date(rows: list[tuple[int, dict[int, str]]]) -> str:
    for row_number, values in rows:
        if row_number > 4:
            break
        for col, value in values.items():
            label = re.search(r"生效(?:时间|日期)\s*[：:]?\s*(.*)", value)
            if label:
                raw = label.group(1) or values.get(col + 1, "")
                date = _price_date(raw, rows)
                if date != "未识别":
                    return date
    return "未识别"


def _validate_header(
    definition: dict[str, str], rows: list[tuple[int, dict[int, str]]]
) -> list[str]:
    row_map = {row_number: values for row_number, values in rows}
    header = row_map.get(4, {})
    required = {
        2: "国家/地区",
        5: "重量",
        8: "运费",
        9: "挂号费",
    }
    errors = []
    for column, expected in required.items():
        if expected not in header.get(column, ""):
            errors.append(
                f"{definition['name']}：第4行第{column}列未识别为“{expected}”"
            )
    return errors


def _extract_channel(
    definition: dict[str, str],
    rows: list[tuple[int, dict[int, str]]],
) -> tuple[dict[str, Any], list[str]]:
    errors = _validate_header(definition, rows)
    rates = []
    suspicious_rows = []
    for source_row, values in rows:
        country = values.get(2, "").strip()
        weight_text = values.get(5, "").strip()
        price_text = values.get(8, "").strip()
        fee_text = values.get(9, "").strip()
        weight_match = WEIGHT_RE.match(weight_text)
        numeric_price_fee = False
        try:
            price = float(price_text)
            fee = float(fee_text)
            numeric_price_fee = True
        except ValueError:
            price = fee = 0.0
        if country and numeric_price_fee and weight_text and not weight_match:
            suspicious_rows.append(source_row)
            continue
        if not country or not weight_match or not numeric_price_fee:
            continue
        try:
            increment = float(values[6]) if values.get(6, "").strip() else 0.0
            minimum = float(values[7]) if values.get(7, "").strip() else 0.0
        except ValueError:
            errors.append(f"{definition['name']}：第 {source_row} 行进位制或最低计费重不是数字")
            continue
        rates.append(
            {
                "country": country,
                "zone": values.get(4, "").strip(),
                "transitTime": values.get(3, "").strip(),
                "minKg": _clean_number(float(weight_match.group(1))),
                "maxKg": _clean_number(float(weight_match.group(2))),
                "incrementKg": _clean_number(increment),
                "minimumWeightKg": _clean_number(minimum),
                "pricePerKg": _clean_number(price),
                "registrationFee": _clean_number(fee),
                "sourceSheet": definition["fullName"],
                "sourceRow": source_row,
            }
        )
    if suspicious_rows:
        errors.append(
            f"{definition['name']}：第 {', '.join(map(str, suspicious_rows[:10]))} "
            "行重量档位无法识别"
        )
    if not rates:
        errors.append(f"{definition['name']}：没有读取到有效费率")

    groups: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    keys = set()
    for rate in rates:
        key = (
            rate["country"],
            rate["zone"],
            rate["minKg"],
            rate["maxKg"],
        )
        if key in keys:
            errors.append(
                f"{definition['name']}：{rate['country']} {rate['zone']} "
                f"{rate['minKg']}-{rate['maxKg']}kg 档位重复"
            )
        keys.add(key)
        groups[(rate["country"], rate["zone"])].append(rate)

    normalized = []
    for (country, zone), group in groups.items():
        minimums = {
            float(item["minimumWeightKg"])
            for item in group
            if float(item["minimumWeightKg"]) > 0
        }
        if len(minimums) > 1:
            errors.append(
                f"{definition['name']}：{country} {zone} 出现多个最低计费重"
            )
        minimum = next(iter(minimums), 0.0)
        sorted_group = sorted(group, key=lambda item: (item["minKg"], item["maxKg"]))
        for previous, current in zip(sorted_group, sorted_group[1:]):
            if float(current["minKg"]) < float(previous["maxKg"]):
                errors.append(
                    f"{definition['name']}：{country} {zone} "
                    f"{current['sourceRow']} 行与上一档重叠"
                )
        for item in sorted_group:
            item["minimumWeightKg"] = _clean_number(minimum)
            normalized.append(item)

    return (
        {
            "key": definition["key"],
            "company": definition.get("company", "云途"),
            **(
                {"parentCompany": definition["parentCompany"]}
                if definition.get("parentCompany")
                else {}
            ),
            "name": definition["name"],
            "fullName": definition["fullName"],
            "cargoType": definition["cargoType"],
            "effectiveDate": _extract_effective_date(rows),
            "rates": normalized,
        },
        errors,
    )


def parse_yuntu_workbook(content: bytes) -> list[dict[str, Any]]:
    errors = []
    try:
        book = zipfile.ZipFile(io.BytesIO(content))
    except zipfile.BadZipFile as exc:
        raise ImportValidationError(["文件不是有效的 .xlsx 工作簿"]) from exc
    with book:
        try:
            paths = _sheet_paths(book)
            shared = _load_shared_strings(book)
        except (KeyError, ET.ParseError, zipfile.BadZipFile) as exc:
            raise ImportValidationError(["无法读取 Excel 工作簿结构"]) from exc
        missing = [
            definition["fullName"]
            for definition in CHANNEL_DEFINITIONS
            if definition["fullName"] not in paths
        ]
        if missing:
            raise ImportValidationError(
                ["缺少工作表：" + "、".join(missing)]
            )
        channels = []
        for definition in CHANNEL_DEFINITIONS:
            rows = _read_sheet(book, shared, paths[definition["fullName"]])
            channel, channel_errors = _extract_channel(definition, rows)
            channels.append(channel)
            errors.extend(channel_errors)
    if errors:
        raise ImportValidationError(errors)
    return channels


def _catalog_text(text: str) -> str:
    return re.sub(r"\s+", "", unicodedata.normalize("NFKC", text)).upper()


def _catalog_columns(
    headers: dict[int, str], labels: dict[int, tuple[str, ...]],
) -> dict[int, int]:
    normalized = {col: _catalog_text(value) for col, value in headers.items()}
    matched = {}
    for field, aliases in labels.items():
        columns = [col for col, value in normalized.items() if value in aliases]
        if len(columns) == 1:
            matched[field] = columns[0]
    return matched


def _shangpai_catalogue(
    rows: list[tuple[int, dict[int, str]]], sheet_name: str,
) -> dict[str, tuple[str, str]]:
    header = next(
        ((row, columns) for row, values in rows
         if len(columns := _catalog_columns(values, SHANGPAI_DIRECTORY_LABELS)) == 3),
        None,
    )
    if not header:
        raise ImportValidationError([f"{sheet_name}：找不到产品名称、产品代码和生效时间列"])
    header_row, columns = header
    entries = {}
    errors = []
    for row, values in rows:
        if row <= header_row:
            continue
        if any(_catalog_text(value) == "附件名称" for value in values.values()):
            break
        name = values.get(columns[1], "").strip()
        code = _catalog_text(values.get(columns[2], ""))
        if not name and not code:
            continue
        date = _price_date(values.get(columns[3], ""), rows)
        if not name or not code or date == "未识别":
            errors.append(f"{sheet_name}：第 {row} 行缺少产品名称、代码或有效日期")
        elif code in entries:
            errors.append(f"{sheet_name}：产品代码 {code} 重复")
        else:
            entries[code] = (name, date)
    if errors or not entries:
        raise ImportValidationError(errors or [f"{sheet_name}：没有有效产品条目"])
    return entries


def _extract_shangpai_channel(
    definition: dict[str, str], rows: list[tuple[int, dict[int, str]]], sheet_name: str, date: str,
) -> tuple[dict[str, Any], list[str]]:
    labels = {
        2: ("国家/地区", "国家或地区", "目的国家/地区", "国家"),
        3: ("参考时效", "参考时效(工作日)", "时效"),
        4: ("分区", "区域"),
        5: ("重量(KG)", "重量段(KG)", "重量区间(KG)"),
        6: ("进位制(KG)", "计费进位(KG)"),
        7: ("最低计费重(KG)", "最低计费重量(KG)"),
        8: ("运费(RMB/KG)", "运费(CNY/KG)", "公斤运费(RMB/KG)"),
        9: ("挂号费(RMB/票)", "挂号费(CNY/票)"),
    }
    header = next(
        ((row, cols) for row, values in rows[:12] if len(cols := _catalog_columns(values, labels)) == len(labels)),
        None,
    )
    if not header:
        return {}, [f"{sheet_name}：找不到完整的费率表头，请核对重量、运费和挂号费的单位"]
    header_row, columns = header
    canonical_rows = [(4, {col: aliases[0] for col, aliases in labels.items()})]
    expected_country = "加拿大" if definition["key"].startswith("sp_ca_") else "美国"
    errors = []
    for row, values in rows:
        if row <= header_row:
            continue
        fields = {col: values.get(source, "").strip() for col, source in columns.items()}
        weight = _catalog_text(fields[5])
        match = WEIGHT_RE.fullmatch(weight)
        if match or (fields[2] == expected_country and any(fields[col] for col in (5, 8, 9))):
            try:
                if not match or fields[2] != expected_country:
                    raise ValueError
                low, high = map(float, match.groups())
                numbers = [float(fields[col]) for col in (8, 9)]
                numbers += [float(fields[col]) for col in (6, 7) if fields[col]]
                if not 0 <= low < high or not all(math.isfinite(n) and n >= 0 for n in numbers):
                    raise ValueError
            except ValueError:
                errors.append(f"{sheet_name}：第 {row} 行国家、重量段或费率无效")
                continue
            fields[5] = weight
        canonical_rows.append((row, fields))
    channel, rate_errors = _extract_channel(definition, canonical_rows)
    for rate in channel["rates"]:
        rate["sourceSheet"] = sheet_name
    channel["effectiveDate"] = date
    return channel, errors + rate_errors


def parse_shangpai_workbook(
    content: bytes, *, allow_unrecognized: bool = False,
) -> list[dict[str, Any]]:
    errors = []
    try:
        book = zipfile.ZipFile(io.BytesIO(content))
    except zipfile.BadZipFile as exc:
        raise ImportValidationError(["文件不是有效的 .xlsx 工作簿"]) from exc
    with book:
        try:
            paths = _sheet_paths(book)
            shared = _load_shared_strings(book)
            heads = {name: _read_sheet_header(book, path, shared) for name, path in paths.items()}
        except (KeyError, ET.ParseError, zipfile.BadZipFile) as exc:
            raise ImportValidationError(["无法读取 Excel 工作簿结构"]) from exc
        definitions = {item["key"]: item for item in SHANGPAI_CHANNEL_DEFINITIONS}
        known_names = {_catalog_text(item["fullName"]) for item in definitions.values()}
        directory_candidates = []
        sheet_codes = {}
        for name, headers in heads.items():
            values = [_catalog_text(v) for row in headers for v in row.values()]
            codes = {
                match for value in values
                for match in re.findall(r"产品代码:([A-Z][A-Z0-9-]*)", value)
                # A newline before the date is stripped by normalization,
                # but the following Chinese field name delimits the code.
            }
            if codes:
                sheet_codes[name] = codes
            if any(len(_catalog_columns(row, SHANGPAI_DIRECTORY_LABELS)) == 3 for row in headers):
                directory_candidates.append(name)
        recognized = (
            any(codes & SHANGPAI_PRODUCT_CODES.keys() for codes in sheet_codes.values())
            or any(_catalog_text(name) in known_names for name in paths)
        )
        if not recognized and allow_unrecognized:
            return []
        if len(directory_candidates) != 1:
            raise ImportValidationError([
                "云途商派：找不到唯一的产品报价目录，请使用包含产品代码的完整官方价表"
            ])
        directory = directory_candidates[0]
        entries = _shangpai_catalogue(_read_sheet(book, shared, paths[directory]), directory)
        for name, codes in sheet_codes.items():
            for code in sorted((codes & SHANGPAI_PRODUCT_CODES.keys()) - entries.keys()):
                errors.append(f"{name}：产品 {code} 有费率页但未列在报价目录，请核对文件")
        channels = []
        for code, (name, date) in entries.items():
            key = SHANGPAI_PRODUCT_CODES.get(code)
            if key is None:
                errors.append(f"报价目录：{name}（{code}）是未配置的新产品，请先核对计费规则")
                continue
            base_definition = definitions[key]
            candidates = [sheet for sheet, codes in sheet_codes.items() if code in codes]
            if len(candidates) != 1 or sheet_codes[candidates[0]] != {code}:
                errors.append(f"报价目录：{name}（{code}）应对应唯一费率页，找到 {len(candidates)} 张")
                continue
            sheet = candidates[0]
            definition = {
                **base_definition,
                "company": "云途商派",
                "parentCompany": "云途",
            }
            rows = _read_sheet(book, shared, paths[sheet])
            page_date = _extract_effective_date(rows)
            if page_date != "未识别" and page_date != date:
                errors.append(f"{sheet}：目录日期 {date} 与费率页日期 {page_date} 不一致")
            channel, channel_errors = _extract_shangpai_channel(definition, rows, sheet, date)
            channels.append(channel)
            errors.extend(channel_errors)
    if errors:
        raise ImportValidationError(errors)
    return channels


def parse_chc_workbook(content: bytes) -> list[dict[str, Any]]:
    errors = []
    try:
        book = zipfile.ZipFile(io.BytesIO(content))
    except zipfile.BadZipFile as exc:
        raise ImportValidationError(["文件不是有效的 .xlsx 工作簿"]) from exc
    with book:
        try:
            paths = _sheet_paths(book)
            shared = _load_shared_strings(book)
        except (KeyError, ET.ParseError, zipfile.BadZipFile) as exc:
            raise ImportValidationError(["无法读取 Excel 工作簿结构"]) from exc
        missing = [
            definition["fullName"]
            for definition in CHC_CHANNEL_DEFINITIONS
            if definition["fullName"] not in paths
        ]
        if missing:
            raise ImportValidationError(["缺少工作表：" + "、".join(missing)])
        channels = []
        for definition in CHC_CHANNEL_DEFINITIONS:
            rows = _read_sheet(book, shared, paths[definition["fullName"]])
            channel, channel_errors = _extract_channel(definition, rows)
            channels.append(channel)
            errors.extend(channel_errors)
    if errors:
        raise ImportValidationError(errors)
    return channels


def _wanbang_subchannel(
    base_key: str, base_name: str, base_cargo: str,
    layout: str, product: str, product_code: str,
) -> tuple[str, str, str]:
    if layout == "us":
        if "特敏B" in product:
            suffix, cargo = "special_b", "特敏B"
        elif "敏感" in product:
            suffix, cargo = "sensitive", "敏感货"
        elif "服装" in product:
            suffix, cargo = "clothing", "服装"
        elif "含电" in product:
            suffix, cargo = "battery", "带电"
        elif "普货" in product:
            suffix, cargo = "general", "普货"
        else:
            raise ImportValidationError([f"{base_name}：未识别产品 {product}"])
        return f"{base_key}_{suffix}", product, cargo
    if layout == "main" and product_code.upper().endswith("-ZIP"):
        return f"{base_key}_au_post", product, base_cargo
    if product_code.upper() in {"EUSLR-RM", "EUSLPHR-RM", "WBSLHC-RM"}:
        return f"{base_key}_uk_rm", f"{base_name}-RM", base_cargo
    return base_key, base_name, base_cargo


def _wanbang_weight_floor(value: float) -> float:
    # The carrier prints the next one-gram bracket as 0.101-0.2 KG.
    # Quoting uses (0.100, 0.200] KG, without a gap below 0.101 KG.
    grams = round(value * 1000)
    if value > 0 and abs(value * 1000 - grams) < 1e-7 and grams % 10 == 1:
        return round(value - 0.001, 3)
    return value


def _extract_wanbang_sheet(
    definition: tuple[str, str, str, str, str],
    rows: list[tuple[int, dict[int, str]]], effective_date: str,
) -> list[dict[str, Any]]:
    sheet_name, base_key, base_name, base_cargo, layout = definition
    # Some formerly compact sheets now include a product-name column.
    expanded_header = any(
        values.get(8, "").strip() == "重量段"
        and "RMB/KG" in values.get(9, "").upper()
        and "操作费" in values.get(10, "")
        for _, values in rows[:10]
    )
    main_layout = layout in {"main", "us"} or expanded_header
    weight_col, price_col, fee_col = (8, 9, 10) if main_layout else (7, 8, 9)
    transit_col = 5 if main_layout else 3
    channels: dict[str, dict[str, Any]] = {}
    country = product = product_code = transit = zone = ""
    minimum = 0.0
    errors = []
    for row_number, values in rows:
        country_cell = values.get(2, "").strip()
        if country_cell.startswith("注意事项"):
            break
        weight_text = values.get(weight_col, "").strip()
        if weight_text == "重量段" and "试算" in values.get(price_col, ""):
            break  # Japanese trial-calculation table, not a second tariff.
        match = WANBANG_WEIGHT_RE.match(weight_text)
        if not match:
            continue
        try:
            price = float(values.get(price_col, ""))
            fee = float(values.get(fee_col, ""))
        except ValueError:
            errors.append(f"{sheet_name}：第 {row_number} 行费率不是数字")
            continue
        if country_cell:
            country = country_cell
            product = values.get(3, "").strip() if main_layout else base_name
            product_code = values.get(4, "").strip()
            transit = values.get(transit_col, "").strip()
            zone = ""
            minimum = 0.0
        elif values.get(transit_col, "").strip():
            transit = values[transit_col].strip()
        if main_layout and not country_cell and values.get(4, "").strip():
            # The country cell can span multiple products (e.g. UK regular and RM).
            product = values.get(3, "").strip()
            product_code = values[4].strip()
            zone = ""
            minimum = 0.0
        if not country:
            errors.append(f"{sheet_name}：第 {row_number} 行缺少国家")
            continue
        note = values.get(11 if main_layout else 10, "")
        zone_match = re.search(r"([1-4])区报价", note)
        if zone_match:
            zone = zone_match.group(1) + "区"
        if "50G起重" in note.upper():
            minimum = 0.05
        key, name, cargo = _wanbang_subchannel(
            base_key, base_name, base_cargo, layout, product, product_code
        )
        if key not in channels:
            channels[key] = {
                "key": key, "company": "万邦物流", "name": name,
                "fullName": name, "cargoType": cargo,
                "effectiveDate": effective_date, "rates": [],
            }
            if layout == "us":
                channels[key]["postalRestriction"] = "美国精选邮编，报价前须核对可发邮编"
        lower = _wanbang_weight_floor(float(match.group(1)))
        upper = float(match.group(2))
        if lower >= upper:
            errors.append(f"{sheet_name}：第 {row_number} 行重量段无效")
            continue
        is_japan_first_weight = layout == "main" and country == "日本"
        rate = {
            "country": country, "zone": zone if country == "澳大利亚" else "",
            "transitTime": transit,
            "minKg": _clean_number(lower), "maxKg": _clean_number(upper),
            "incrementKg": 0.5 if is_japan_first_weight else 0,
            "minimumWeightKg": 0.5 if is_japan_first_weight else minimum,
            "pricePerKg": 0 if is_japan_first_weight else _clean_number(price),
            "registrationFee": 0 if is_japan_first_weight else _clean_number(fee),
            "sourceSheet": sheet_name, "sourceRow": row_number,
        }
        if is_japan_first_weight:
            rate.update({
                "billingModel": "first_half_kg",
                "firstWeightFee": _clean_number(price),
                "continuationFee": _clean_number(fee),
            })
        channels[key]["rates"].append(rate)
    if errors:
        raise ImportValidationError(errors)
    if not channels or any(not channel["rates"] for channel in channels.values()):
        raise ImportValidationError([f"{sheet_name}：未读取到有效费率"])
    for channel in channels.values():
        grouped: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
        for rate in channel["rates"]:
            grouped[(rate["country"], rate["zone"])].append(rate)
        for (rate_country, rate_zone), group in grouped.items():
            group.sort(key=lambda item: (item["minKg"], item["maxKg"]))
            minimum_for_group = max(rate["minimumWeightKg"] for rate in group)
            for previous, current in zip(group, group[1:]):
                if current["minKg"] < previous["maxKg"] - 1e-9:
                    raise ImportValidationError([
                        f"{sheet_name}：{channel['name']}，{rate_country} "
                        f"{rate_zone} 重量段重叠（第 {previous['sourceRow']}、"
                        f"{current['sourceRow']} 行）"
                    ])
            for rate in group:
                rate["minimumWeightKg"] = minimum_for_group
    return list(channels.values())


def parse_wanbang_workbook(content: bytes) -> list[dict[str, Any]]:
    try:
        book = zipfile.ZipFile(io.BytesIO(content))
    except zipfile.BadZipFile as exc:
        raise ImportValidationError(["文件不是有效的 .xlsx 工作簿"]) from exc
    with book:
        try:
            paths = _sheet_paths(book)
            shared = _load_shared_strings(book)
        except (KeyError, ET.ParseError, zipfile.BadZipFile) as exc:
            raise ImportValidationError(["无法读取 Excel 工作簿结构"]) from exc
        missing = [name for name, *_ in WANBANG_SHEETS if name not in paths]
        if missing:
            raise ImportValidationError(["万邦缺少工作表：" + "、".join(missing)])
        directory = _read_sheet(book, shared, paths["总目录"])
        date_text = dict(directory).get(5, {}).get(2, "")
        effective_date = _price_date(date_text, directory)
        if effective_date == "未识别":
            raise ImportValidationError(["万邦总目录 B5：请检查生效日期，支持 Excel 日期或年/月/日"])
        channels = []
        for definition in WANBANG_SHEETS:
            rows = _read_sheet(book, shared, paths[definition[0]])
            parsed = _extract_wanbang_sheet(definition, rows, effective_date)
            expected_count = {"main": 2, "simple": 1, "us": 5}[definition[4]]
            core_count = sum(c["key"] != f"{definition[1]}_uk_rm" for c in parsed)
            if core_count != expected_count:
                raise ImportValidationError([
                    f"{definition[0]}：应有 {expected_count} 个基础计费产品，实际读取 {core_count} 个"
                ])
            channels.extend(parsed)
    keys = [channel["key"] for channel in channels]
    if len(keys) != len(set(keys)):
        raise ImportValidationError(["万邦报价表出现重复渠道标识"])
    for channel in channels:
        australia = [rate for rate in channel["rates"] if rate["country"] == "澳大利亚"]
        if australia and {rate["zone"] for rate in australia} != {
            "1区", "2区", "3区", "4区"
        }:
            raise ImportValidationError([f"{channel['name']}：澳大利亚四区报价不完整"])
    return channels


def _one_effective_dates(
    rows: list[tuple[int, dict[int, str]]],
) -> dict[str, str]:
    dates = {}
    for _, values in rows:
        lookup = values.get(3, "").strip()
        date = _price_date(values.get(7, ""), rows)
        if lookup and date != "未识别":
            dates[lookup] = date
    return dates


def _validate_one_header(
    definition: dict[str, Any],
    rows: list[tuple[int, dict[int, str]]],
) -> list[str]:
    header = dict(rows).get(7, {})
    if definition.get("defaultCountry"):
        required = {2: "对接代码", 3: "重量", 4: "运费", 5: "处理费"}
    else:
        required = {
            2: "对接代码",
            3: "国家",
            4: "重量",
            5: "运费",
            6: "处理费",
        }
    errors = []
    for column, expected in required.items():
        if expected not in header.get(column, ""):
            errors.append(
                f"{definition['name']}：{definition['sheetName']}第7行"
                f"第{column}列未识别为“{expected}”"
            )
    return errors


def _extract_one_australia_channel(
    definition: dict[str, Any],
    rows: list[tuple[int, dict[int, str]]],
    effective_dates: dict[str, str],
) -> tuple[dict[str, Any], list[str]]:
    errors = []
    header = dict(rows).get(7, {})
    required = {2: "对接代码", 3: "国家", 4: "分区", 5: "重量", 6: "运费", 7: "挂号费"}
    for column, expected in required.items():
        if expected not in header.get(column, ""):
            errors.append(
                f"{definition['name']}：{definition['sheetName']}第7行"
                f"第{column}列未识别为“{expected}”"
            )

    row_map = {row_number: values for row_number, values in rows}
    source_name = definition.get("sourceName", definition["fullName"])
    start_rows = [
        row_number
        for row_number, values in rows
        if values.get(2, "").strip() == source_name
    ]
    if len(start_rows) != 1:
        errors.append(
            f"{definition['name']}：应找到1个渠道区块，实际找到{len(start_rows)}个"
        )
        return (
            {
                "key": definition["key"],
                "company": "壹号物流",
                "name": definition["name"],
                "fullName": definition["fullName"],
                "cargoType": definition["cargoType"],
                "effectiveDate": effective_dates.get(definition["dateLookup"], "未识别"),
                "volumeDivisor": definition["volumeDivisor"],
                "rates": [],
            },
            errors,
        )

    start_row = start_rows[0]
    end_row = max(row_map, default=start_row)
    for row_number in range(start_row + 1, end_row + 1):
        if row_map.get(row_number, {}).get(2, "").strip():
            end_row = row_number - 1
            break

    zone_aliases = {
        "邮编一区": "1区",
        "邮编二区": "2区",
        "邮编三区": "3区",
        "邮编四区": "4区",
    }
    current_country = "澳大利亚"
    current_zone = ""
    raw_rates = []
    suspicious_rows = []
    for source_row in range(start_row, end_row + 1):
        values = row_map.get(source_row, {})
        if values.get(3, "").strip():
            raw_country = values[3].strip()
            current_country = COUNTRY_ALIASES.get(raw_country, raw_country)
        if values.get(4, "").strip():
            current_zone = zone_aliases.get(values[4].strip(), values[4].strip())
        weight_text = values.get(5, "").strip()
        weight_match = ONE_WEIGHT_RE.match(weight_text)
        try:
            price = float(values.get(6, "").strip())
            fee = float(values.get(7, "").strip())
            numeric_price_fee = True
        except ValueError:
            price = fee = 0.0
            numeric_price_fee = False
        if weight_text and numeric_price_fee and not weight_match:
            suspicious_rows.append(source_row)
            continue
        if not current_zone or not weight_match or not numeric_price_fee:
            continue
        raw_rates.append(
            {
                "country": current_country,
                "zone": current_zone,
                "transitTime": values.get(8, "").strip(),
                "rawMinKg": float(weight_match.group(1)),
                "maxKg": float(weight_match.group(2)),
                "pricePerKg": price,
                "registrationFee": fee,
                "sourceSheet": definition["sheetName"],
                "sourceRow": source_row,
            }
        )

    if suspicious_rows:
        errors.append(
            f"{definition['name']}：第 {', '.join(map(str, suspicious_rows[:10]))}"
            " 行重量档位无法识别"
        )
    if not raw_rates:
        errors.append(f"{definition['name']}：没有读取到有效费率")

    rates = []
    grouped: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    for rate in raw_rates:
        grouped[(rate["country"], rate["zone"])].append(rate)
    for (country, zone), group in grouped.items():
        sorted_group = sorted(group, key=lambda item: (item["rawMinKg"], item["maxKg"]))
        transit_time = next(
            (item["transitTime"] for item in sorted_group if item["transitTime"]),
            "",
        )
        previous_max = None
        for item in sorted_group:
            raw_min = item.pop("rawMinKg")
            min_kg = raw_min if previous_max is None else previous_max
            max_kg = item["maxKg"]
            if max_kg <= min_kg:
                errors.append(
                    f"{definition['name']}：{country}{zone}第{item['sourceRow']}行"
                    "重量上限不大于下限"
                )
                continue
            item.update(
                {
                    "transitTime": item["transitTime"] or transit_time,
                    "minKg": _clean_number(min_kg),
                    "maxKg": _clean_number(max_kg),
                    "incrementKg": 0.001,
                    "minimumWeightKg": _clean_number(float(definition["minimumWeightKg"])),
                    "pricePerKg": _clean_number(item["pricePerKg"]),
                    "registrationFee": _clean_number(item["registrationFee"]),
                }
            )
            previous_max = max_kg
            rates.append(item)

    effective_date = effective_dates.get(definition["dateLookup"], "未识别")
    if effective_date == "未识别":
        errors.append(f"{definition['name']}：目录中未识别到生效日期")
    return (
        {
            "key": definition["key"],
            "company": "壹号物流",
            "name": definition["name"],
            "fullName": definition["fullName"],
            "cargoType": definition["cargoType"],
            "effectiveDate": effective_date,
            "volumeDivisor": definition["volumeDivisor"],
            "rates": rates,
        },
        errors,
    )


def _extract_one_channel(
    definition: dict[str, Any],
    rows: list[tuple[int, dict[int, str]]],
    effective_dates: dict[str, str],
) -> tuple[dict[str, Any], list[str]]:
    if definition.get("layout") == "australia":
        return _extract_one_australia_channel(definition, rows, effective_dates)
    errors = _validate_one_header(definition, rows)
    row_map = {row_number: values for row_number, values in rows}
    source_name = definition.get("sourceName", definition["fullName"])
    start_rows = [
        row_number
        for row_number, values in rows
        if values.get(2, "").strip() == source_name
    ]
    if len(start_rows) != 1:
        errors.append(
            f"{definition['name']}：应找到1个渠道区块，实际找到{len(start_rows)}个"
        )
        return (
            {
                "key": definition["key"],
                "company": "壹号物流",
                "name": definition["name"],
                "fullName": definition["fullName"],
                "cargoType": definition["cargoType"],
                "effectiveDate": effective_dates.get(
                    definition["dateLookup"], "未识别"
                ),
                "volumeDivisor": definition["volumeDivisor"],
                "rates": [],
            },
            errors,
        )

    start_row = start_rows[0]
    end_row = max(row_map, default=start_row)
    for row_number in range(start_row + 1, end_row + 1):
        if row_map.get(row_number, {}).get(2, "").strip():
            end_row = row_number - 1
            break

    default_country = definition.get("defaultCountry", "")
    country_column = 0 if default_country else 3
    weight_column = 3 if default_country else 4
    price_column = 4 if default_country else 5
    fee_column = 5 if default_country else 6
    transit_column = 7 if default_country else 8
    current_country = default_country
    raw_rates = []
    suspicious_rows = []

    for source_row in range(start_row, end_row + 1):
        values = row_map.get(source_row, {})
        if country_column and values.get(country_column, "").strip():
            current_country = COUNTRY_ALIASES.get(
                values[country_column].strip(), values[country_column].strip()
            )
        weight_text = values.get(weight_column, "").strip()
        price_text = values.get(price_column, "").strip()
        fee_text = values.get(fee_column, "").strip()
        weight_match = ONE_WEIGHT_RE.match(weight_text)
        try:
            price = float(price_text)
            fee = float(fee_text)
            numeric_price_fee = True
        except ValueError:
            price = fee = 0.0
            numeric_price_fee = False
        if weight_text and numeric_price_fee and not weight_match:
            suspicious_rows.append(source_row)
            continue
        if not current_country or not weight_match or not numeric_price_fee:
            continue
        raw_rates.append(
            {
                "country": current_country,
                "zone": "",
                "transitTime": values.get(transit_column, "").strip(),
                "rawMinKg": float(weight_match.group(1)),
                "maxKg": float(weight_match.group(2)),
                "pricePerKg": price,
                "registrationFee": fee,
                "sourceSheet": definition["sheetName"],
                "sourceRow": source_row,
            }
        )

    if suspicious_rows:
        errors.append(
            f"{definition['name']}：第 {', '.join(map(str, suspicious_rows[:10]))}"
            " 行重量档位无法识别"
        )
    if not raw_rates:
        errors.append(f"{definition['name']}：没有读取到有效费率")

    groups: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for rate in raw_rates:
        groups[rate["country"]].append(rate)

    rates = []
    for country, group in groups.items():
        sorted_group = sorted(
            group, key=lambda item: (item["rawMinKg"], item["maxKg"])
        )
        transit_time = next(
            (
                item["transitTime"]
                for item in sorted_group
                if item["transitTime"]
            ),
            "",
        )
        previous_max = None
        for item in sorted_group:
            raw_min = item.pop("rawMinKg")
            min_kg = raw_min if previous_max is None else previous_max
            max_kg = item["maxKg"]
            if max_kg <= min_kg:
                errors.append(
                    f"{definition['name']}：{country}第{item['sourceRow']}行"
                    "重量上限不大于下限"
                )
                continue
            increment = 1.0 if default_country and max_kg > 5 else 0.001
            item.update(
                {
                    "transitTime": item["transitTime"] or transit_time,
                    "minKg": _clean_number(min_kg),
                    "maxKg": _clean_number(max_kg),
                    "incrementKg": _clean_number(increment),
                    "minimumWeightKg": _clean_number(
                        float(definition["minimumWeightKg"])
                    ),
                    "pricePerKg": _clean_number(item["pricePerKg"]),
                    "registrationFee": _clean_number(item["registrationFee"]),
                }
            )
            previous_max = max_kg
            rates.append(item)

    effective_date = effective_dates.get(definition["dateLookup"], "未识别")
    if effective_date == "未识别":
        errors.append(f"{definition['name']}：目录中未识别到生效日期")

    return (
        {
            "key": definition["key"],
            "company": "壹号物流",
            "name": definition["name"],
            "fullName": definition["fullName"],
            "cargoType": definition["cargoType"],
            "effectiveDate": effective_date,
            "volumeDivisor": definition["volumeDivisor"],
            "rates": rates,
        },
        errors,
    )


def parse_one_workbook(content: bytes) -> list[dict[str, Any]]:
    errors = []
    try:
        book = zipfile.ZipFile(io.BytesIO(content))
    except zipfile.BadZipFile as exc:
        raise ImportValidationError(["文件不是有效的 .xlsx 工作簿"]) from exc
    with book:
        try:
            paths = _sheet_paths(book)
            shared = _load_shared_strings(book)
        except (KeyError, ET.ParseError, zipfile.BadZipFile) as exc:
            raise ImportValidationError(["无法读取 Excel 工作簿结构"]) from exc
        required_sheets = {
            "目录",
            *(definition["sheetName"] for definition in ONE_CHANNEL_DEFINITIONS),
        }
        missing = sorted(required_sheets - paths.keys())
        if missing:
            raise ImportValidationError(["缺少工作表：" + "、".join(missing)])
        effective_dates = _one_effective_dates(
            _read_sheet(book, shared, paths["目录"])
        )
        rows_by_sheet = {
            sheet_name: _read_sheet(book, shared, paths[sheet_name])
            for sheet_name in required_sheets
            if sheet_name != "目录"
        }
        channels = []
        for definition in ONE_CHANNEL_DEFINITIONS:
            channel, channel_errors = _extract_one_channel(
                definition,
                rows_by_sheet[definition["sheetName"]],
                effective_dates,
            )
            channels.append(channel)
            errors.extend(channel_errors)
    if errors:
        raise ImportValidationError(errors)
    return channels


def _yuanpeng_directory_metadata(
    rows: list[tuple[int, dict[int, str]]],
) -> dict[str, dict[str, str]]:
    # Match headings, not absolute C/D/F positions. Only map configured services.
    headings = {
        1: ("渠道名称", "产品名称", "线路名称"),
        2: ("生效日期", "生效时间", "价格生效日期", "价格生效时间"),
        3: ("参考时效(工作日)", "参考时效", "时效(工作日)", "时效", "参考时效(天)"),
    }
    for header_row, values in rows:
        columns = _catalog_columns(values, headings)
        if {1, 2}.issubset(columns):
            break
    else:
        raise ImportValidationError(["远朋目录：需要唯一的渠道名称和生效日期列，请检查表头"])
    targets = {}
    for definition in YUANPENG_CHANNEL_DEFINITIONS:
        for key in (definition["fullName"], definition.get("dateLookup")):
            if key:
                targets[_catalog_text(key)] = key
    metadata, errors = {}, []
    for row, values in rows:
        if row <= header_row:
            continue
        name = targets.get(_catalog_text(values.get(columns[1], "")))
        if not name:
            continue
        raw = values.get(columns[2], "")
        date = _price_date(raw, rows)
        if date == "未识别":
            errors.append(f"第{row}行 {name}（{raw[:24] or '空白'}）")
            continue
        item = {"effectiveDate": date, "transitTime": values.get(columns.get(3), "").strip()}
        if name in metadata and metadata[name] != item:
            raise ImportValidationError([f"远朋目录第{row}行：{name} 重复且日期或时效不一致"])
        metadata[name] = item
    if errors:
        raise ImportValidationError([
            f"远朋目录第{columns[2]}列有{len(errors)}处日期无效：" + "、".join(errors[:3])
            + "。请使用 Excel 日期或 YYYY-MM-DD，并检查公式是否有结果。"
        ])
    return metadata


def _normalize_yuanpeng_country(raw_country: str) -> tuple[str, str]:
    zone_match = re.fullmatch(r"(?:澳洲|澳大利亚)([一二三四])区", raw_country)
    if zone_match:
        zone_number = {"一": "1区", "二": "2区", "三": "3区", "四": "4区"}
        return "澳大利亚", zone_number[zone_match.group(1)]
    return COUNTRY_ALIASES.get(raw_country, raw_country), ""


def _yuanpeng_minimum_weight(
    definition: dict[str, Any], country: str, first_min_kg: float
) -> float:
    configured = float(definition.get("minimumWeightKg", 0))
    if definition.get("eubMinimums"):
        if country in {"新西兰", "巴西", "日本", "哈萨克斯坦"}:
            configured = 0.05
        elif country == "乌克兰":
            configured = 0.01
    return max(configured, first_min_kg)


def _validate_yuanpeng_header(
    definition: dict[str, Any], rows: list[tuple[int, dict[int, str]]]
) -> list[str]:
    header = dict(rows).get(3, {})
    required = {2: "国家", 3: "限重", 4: "运费", 5: "挂号费"}
    errors = []
    for column, expected in required.items():
        if expected not in header.get(column, ""):
            errors.append(
                f"{definition['name']}：{definition['sheetName']}第3行"
                f"第{column}列未识别为“{expected}”"
            )
    return errors


def _extract_yuanpeng_channel(
    definition: dict[str, Any],
    rows: list[tuple[int, dict[int, str]]],
    directory_metadata: dict[str, dict[str, str]],
) -> tuple[dict[str, Any], list[str]]:
    errors = _validate_yuanpeng_header(definition, rows)
    lookup = definition.get("dateLookup", definition["fullName"])
    metadata = directory_metadata.get(definition["fullName"]) or directory_metadata.get(lookup, {})
    default_transit = metadata.get("transitTime", "")
    current_country = ""
    current_zone = ""
    raw_rates = []
    suspicious_rows = []
    continuation_countries = {"罗马尼亚", "斯洛文尼亚", "克罗地亚"}

    for source_row, values in rows:
        weight_text = values.get(3, "").strip()
        price_text = values.get(4, "").strip()
        fee_text = values.get(5, "").strip()
        weight_match = ONE_WEIGHT_RE.match(weight_text)
        try:
            price = float(price_text)
            fee = float(fee_text)
            numeric_price_fee = True
        except ValueError:
            price = fee = 0.0
            numeric_price_fee = False
        if weight_text and numeric_price_fee and not weight_match:
            suspicious_rows.append(source_row)
            continue
        if not weight_match or not numeric_price_fee:
            continue

        raw_min = float(weight_match.group(1))
        raw_country = values.get(2, "").strip()
        is_mislabeled_continuation = (
            raw_country == "爱尔兰"
            and raw_min >= 2
            and current_country in continuation_countries
            and definition["sheetName"] in {
                "普货小包专线",
                "特货小包专线",
                "普F小包专线",
                "特F小包专线",
                "纯电小包专线",
                "特敏感小包专线",
            }
        )
        if raw_country and not is_mislabeled_continuation:
            current_country, current_zone = _normalize_yuanpeng_country(raw_country)
        if not current_country:
            errors.append(f"{definition['name']}：第{source_row}行未识别国家")
            continue
        country_filter = definition.get("countryFilter")
        if country_filter and current_country not in country_filter:
            continue
        raw_rates.append(
            {
                "country": current_country,
                "zone": current_zone,
                "transitTime": values.get(
                    int(definition.get("transitColumn", 6)), ""
                ).strip(),
                "rawMinKg": raw_min,
                "maxKg": float(weight_match.group(2)),
                "pricePerKg": price,
                "registrationFee": fee,
                "sourceSheet": definition["sheetName"],
                "sourceRow": source_row,
            }
        )

    if suspicious_rows:
        errors.append(
            f"{definition['name']}：第 {', '.join(map(str, suspicious_rows[:10]))}"
            " 行重量档位无法识别"
        )
    if not raw_rates:
        errors.append(f"{definition['name']}：没有读取到有效费率")

    groups: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    for rate in raw_rates:
        groups[(rate["country"], rate["zone"])].append(rate)

    rates = []
    for (country, zone), group in groups.items():
        sorted_group = sorted(
            group, key=lambda item: (item["rawMinKg"], item["maxKg"])
        )
        transit_time = next(
            (item["transitTime"] for item in sorted_group if item["transitTime"]),
            default_transit,
        )
        minimum_weight = _yuanpeng_minimum_weight(
            definition, country, sorted_group[0]["rawMinKg"]
        )
        previous_max = None
        for item in sorted_group:
            raw_min = item.pop("rawMinKg")
            min_kg = raw_min if previous_max is None else previous_max
            max_kg = item["maxKg"]
            if max_kg <= min_kg:
                errors.append(
                    f"{definition['name']}：{country}{zone}第{item['sourceRow']}行"
                    "重量上限不大于下限"
                )
                continue
            item.update(
                {
                    "transitTime": item["transitTime"] or transit_time,
                    "minKg": _clean_number(min_kg),
                    "maxKg": _clean_number(max_kg),
                    "incrementKg": 0.001,
                    "minimumWeightKg": _clean_number(minimum_weight),
                    "pricePerKg": _clean_number(item["pricePerKg"]),
                    "registrationFee": _clean_number(item["registrationFee"]),
                }
            )
            previous_max = max_kg
            rates.append(item)

    effective_date = metadata.get("effectiveDate", "未识别")
    if effective_date == "未识别":
        errors.append(f"{definition['name']}：目录中未识别到生效日期")
    return (
        {
            "key": definition["key"],
            "company": "远朋物流",
            "name": definition["name"],
            "fullName": definition["fullName"],
            "cargoType": definition["cargoType"],
            "effectiveDate": effective_date,
            "rates": rates,
        },
        errors,
    )


def parse_yuanpeng_workbook(content: bytes) -> list[dict[str, Any]]:
    errors = []
    try:
        book = zipfile.ZipFile(io.BytesIO(content))
    except zipfile.BadZipFile as exc:
        raise ImportValidationError(["文件不是有效的 .xlsx 工作簿"]) from exc
    with book:
        try:
            paths = _sheet_paths(book)
            shared = _load_shared_strings(book)
        except (KeyError, ET.ParseError, zipfile.BadZipFile) as exc:
            raise ImportValidationError(["无法读取 Excel 工作簿结构"]) from exc
        required_sheets = {
            "目录",
            *(definition["sheetName"] for definition in YUANPENG_CHANNEL_DEFINITIONS),
        }
        missing = sorted(required_sheets - paths.keys())
        if missing:
            raise ImportValidationError(["缺少工作表：" + "、".join(missing)])
        directory_metadata = _yuanpeng_directory_metadata(
            _read_sheet(book, shared, paths["目录"])
        )
        rows_by_sheet = {
            sheet_name: _read_sheet(book, shared, paths[sheet_name])
            for sheet_name in required_sheets
            if sheet_name != "目录"
        }
        channels = []
        for definition in YUANPENG_CHANNEL_DEFINITIONS:
            channel, channel_errors = _extract_yuanpeng_channel(
                definition,
                rows_by_sheet[definition["sheetName"]],
                directory_metadata,
            )
            channels.append(channel)
            errors.extend(channel_errors)
    if errors:
        raise ImportValidationError(errors)
    return channels


def _yanwen_effective_date(
    rows: list[tuple[int, dict[int, str]]],
) -> str:
    for source_row, values in rows:
        if source_row > 4:
            break
        for value in values.values():
            date = _price_date(value, rows, serial=False)
            if date != "未识别":
                return date
    return "未识别"


def _yanwen_header_schema(values: dict[int, str]) -> dict[str, Any] | None:
    def find(label: str) -> int:
        return next(
            (
                column
                for column, value in values.items()
                if label in value.strip()
            ),
            0,
        )

    country = find("国家")
    weight = find("重量段")
    if not country or not weight:
        return None
    common = {
        "country": country,
        "zone": find("CountryCode") or find("分区"),
        "transit": find("参考时效"),
        "weight": weight,
    }
    first_weight = find("首重")
    continued_weight = find("续重")
    if first_weight and continued_weight:
        first_price = find("首重价格")
        continued_price = find("续重价格")
        handling_fee = find("处理费")
        if first_price and continued_price and handling_fee:
            return {
                **common,
                "mode": "step",
                "firstWeight": first_weight,
                "firstPrice": first_price,
                "continuedWeight": continued_weight,
                "continuedPrice": continued_price,
                "fee": handling_fee,
            }
        return None
    minimum = find("最小计费重量")
    price = find("公斤运费")
    fee = find("处理费")
    if minimum and price and fee:
        return {
            **common,
            "mode": "normal",
            "minimum": minimum,
            "price": price,
            "fee": fee,
        }
    return None


def _yanwen_legacy_transit_times(
    rows: list[tuple[int, dict[int, str]]],
) -> dict[str, str]:
    result = {}
    for _, values in rows:
        country = values.get(2, "").strip()
        transit = values.get(4, "").strip()
        if country and "工作日" in transit:
            result[COUNTRY_ALIASES.get(country, country)] = transit
    return result


def _normalize_yanwen_country(
    raw_country: str, country_code: str
) -> tuple[str, str]:
    zone = (
        country_code
        if re.fullmatch(r"(?:[一二三四五六七八九十]|\d+)区", country_code)
        else ""
    )
    chinese_zones = {
        "一": "1区",
        "二": "2区",
        "三": "3区",
        "四": "4区",
        "五": "5区",
        "六": "6区",
        "七": "7区",
        "八": "8区",
        "九": "9区",
        "十": "10区",
    }
    if zone and zone[:-1] in chinese_zones:
        zone = chinese_zones[zone[:-1]]
    return COUNTRY_ALIASES.get(raw_country, raw_country), zone


def _extract_yanwen_channel(
    definition: dict[str, Any],
    rows: list[tuple[int, dict[int, str]]],
) -> tuple[dict[str, Any], list[str]]:
    errors = []
    raw_rates = []
    suspicious_rows = []
    active_schema = None
    recognized_headers = 0
    legacy_transit_times = _yanwen_legacy_transit_times(rows)

    for source_row, values in rows:
        header_schema = _yanwen_header_schema(values)
        if header_schema:
            active_schema = header_schema
            recognized_headers += 1
            continue
        if source_row < 5 or not active_schema:
            continue
        country_text = values.get(active_schema["country"], "").strip()
        weight_text = values.get(active_schema["weight"], "").strip()
        weight_match = ONE_WEIGHT_RE.match(weight_text)
        if not country_text or not weight_text:
            continue
        country, zone = _normalize_yanwen_country(
            country_text,
            values.get(active_schema.get("zone", 0), "").strip(),
        )
        transit_time = (
            values.get(active_schema.get("transit", 0), "").strip()
            or legacy_transit_times.get(country, "")
        )

        if active_schema["mode"] == "normal":
            try:
                price = float(values.get(active_schema["price"], "").strip())
                fee = float(values.get(active_schema["fee"], "").strip())
                minimum = float(
                    values.get(active_schema["minimum"], "").strip()
                )
                numeric_rate = True
            except ValueError:
                price = fee = minimum = 0.0
                numeric_rate = False
            if numeric_rate and not weight_match:
                suspicious_rows.append(source_row)
                continue
            if not weight_match or not numeric_rate:
                continue
            raw_rates.append(
                {
                    "country": country,
                    "zone": zone,
                    "transitTime": transit_time,
                    "rawMinKg": float(weight_match.group(1)),
                    "maxKg": float(weight_match.group(2)),
                    "incrementKg": 0.001,
                    "minimumWeightKg": minimum,
                    "pricePerKg": price,
                    "registrationFee": fee,
                    "sourceSheet": definition["resolvedSheetName"],
                    "sourceRow": source_row,
                }
            )
            continue

        try:
            first_weight = float(
                values.get(active_schema["firstWeight"], "").strip()
            )
            first_price = float(
                values.get(active_schema["firstPrice"], "").strip()
            )
            continued_weight = float(
                values.get(active_schema["continuedWeight"], "").strip()
            )
            continued_price = float(
                values.get(active_schema["continuedPrice"], "").strip()
            )
            handling_fee = float(
                values.get(active_schema["fee"], "").strip()
            )
            numeric_step_rate = True
        except ValueError:
            first_weight = first_price = continued_weight = 0.0
            continued_price = handling_fee = 0.0
            numeric_step_rate = False
        if numeric_step_rate and not weight_match:
            suspicious_rows.append(source_row)
            continue
        if not weight_match or not numeric_step_rate:
            continue
        if first_weight <= 0 or continued_weight <= 0:
            errors.append(f"{definition['name']}：第{source_row}行首重或续重必须大于0")
            continue
        price_per_kg = continued_price / continued_weight
        fixed_fee = handling_fee + first_price - price_per_kg * first_weight
        country, zone = _normalize_yanwen_country(
            country_text,
            values.get(active_schema.get("zone", 0), "").strip(),
        )
        raw_rates.append(
            {
                "country": country,
                "zone": zone,
                "transitTime": transit_time,
                "rawMinKg": float(weight_match.group(1)),
                "maxKg": float(weight_match.group(2)),
                "incrementKg": continued_weight,
                "minimumWeightKg": first_weight,
                "pricePerKg": price_per_kg,
                "registrationFee": fixed_fee,
                "sourceSheet": definition["resolvedSheetName"],
                "sourceRow": source_row,
            }
        )

    if not recognized_headers:
        errors.append(
            f"{definition['name']}：{definition['resolvedSheetName']}未识别价格表头"
        )

    if suspicious_rows:
        errors.append(
            f"{definition['name']}：第 {', '.join(map(str, suspicious_rows[:10]))}"
            " 行重量档位无法识别"
        )
    if not raw_rates:
        errors.append(f"{definition['name']}：没有读取到有效费率")

    groups: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
    for rate in raw_rates:
        groups[(rate["country"], rate["zone"])].append(rate)

    rates = []
    for (country, zone), group in groups.items():
        sorted_group = sorted(
            group, key=lambda item: (item["rawMinKg"], item["maxKg"])
        )
        previous_max = None
        for item in sorted_group:
            raw_min = item.pop("rawMinKg")
            min_kg = raw_min if previous_max is None else previous_max
            max_kg = item["maxKg"]
            if max_kg <= min_kg:
                errors.append(
                    f"{definition['name']}：{country}{zone}第{item['sourceRow']}行"
                    "重量上限不大于下限"
                )
                continue
            item.update(
                {
                    "minKg": _clean_number(min_kg),
                    "maxKg": _clean_number(max_kg),
                    "incrementKg": _clean_number(float(item["incrementKg"])),
                    "minimumWeightKg": _clean_number(
                        float(item["minimumWeightKg"])
                    ),
                    "pricePerKg": _clean_number(float(item["pricePerKg"])),
                    "registrationFee": _clean_number(
                        float(item["registrationFee"])
                    ),
                }
            )
            previous_max = max_kg
            rates.append(item)

    effective_date = _yanwen_effective_date(rows)
    if effective_date == "未识别":
        errors.append(f"{definition['name']}：未识别到生效日期")
    return (
        {
            "key": definition["key"],
            "company": "燕文物流",
            "name": definition["name"],
            "fullName": definition["fullName"],
            "cargoType": definition["cargoType"],
            "effectiveDate": effective_date,
            "rates": rates,
        },
        errors,
    )


def parse_yanwen_workbook(content: bytes) -> list[dict[str, Any]]:
    errors = []
    try:
        book = zipfile.ZipFile(io.BytesIO(content))
    except zipfile.BadZipFile as exc:
        raise ImportValidationError(["文件不是有效的 .xlsx 工作簿"]) from exc
    with book:
        try:
            paths = _sheet_paths(book)
            shared = _load_shared_strings(book)
        except (KeyError, ET.ParseError, zipfile.BadZipFile) as exc:
            raise ImportValidationError(["无法读取 Excel 工作簿结构"]) from exc
        resolved_sheets = {}
        missing = []
        for definition in YANWEN_CHANNEL_DEFINITIONS:
            candidates = [
                definition["sheetName"],
                *definition.get("sheetAliases", []),
            ]
            resolved = next((name for name in candidates if name in paths), "")
            if resolved:
                resolved_sheets[definition["key"]] = resolved
            else:
                missing.append("/".join(candidates))
        if missing:
            raise ImportValidationError(["缺少工作表：" + "、".join(missing)])
        channels = []
        for definition in YANWEN_CHANNEL_DEFINITIONS:
            resolved_name = resolved_sheets[definition["key"]]
            resolved_definition = {
                **definition,
                "resolvedSheetName": resolved_name,
            }
            rows = _read_sheet(book, shared, paths[resolved_name])
            channel, channel_errors = _extract_yanwen_channel(
                resolved_definition, rows
            )
            channels.append(channel)
            errors.extend(channel_errors)
    if errors:
        raise ImportValidationError(errors)
    return channels


def _parse_ubi_date(value: str, rows=()) -> str:
    return _price_date(value, rows)


def _validate_ubi_main_header(
    definition: dict[str, Any], rows: list[tuple[int, dict[int, str]]]
) -> list[str]:
    row_map = dict(rows)
    errors = []
    if row_map.get(2, {}).get(2, "").strip() != "大陆":
        errors.append(f"{definition['name']}：第2行未识别为大陆价格表")
    if row_map.get(2, {}).get(7, "").strip() != "上门揽收":
        errors.append(f"{definition['name']}：第2行未识别到上门揽收价格")
    header = row_map.get(3, {})
    required = {5: "公斤", 7: "操作费", 8: "每公斤"}
    for column, expected in required.items():
        if expected not in header.get(column, ""):
            errors.append(
                f"{definition['name']}：第3行第{column}列未识别为“{expected}”"
            )
    return errors


def _ubi_channel_payload(
    definition: dict[str, Any], rates: list[dict[str, Any]], effective_date: str
) -> dict[str, Any]:
    return {
        "key": definition["key"],
        "company": "UBI",
        "name": definition["name"],
        "fullName": definition["fullName"],
        "cargoType": definition["cargoType"],
        "effectiveDate": effective_date,
        "rates": rates,
    }


def _extract_ubi_australia_channel(
    definition: dict[str, Any], rows: list[tuple[int, dict[int, str]]]
) -> tuple[dict[str, Any], list[str]]:
    errors = _validate_ubi_main_header(definition, rows)
    zone_aliases = {"一区": "1区", "二区": "2区", "三区": "3区", "四区": "4区"}
    current_zone = ""
    current_transit = ""
    raw_rates = []
    effective_date = "未识别"
    for source_row, values in rows:
        origin = values.get(2, "").strip()
        if source_row > 3 and origin in {"香港", "备注"}:
            break
        if source_row <= 3:
            continue
        if values.get(4, "").strip():
            current_zone = zone_aliases.get(
                values[4].strip(), values[4].strip()
            )
        if values.get(11, "").strip():
            current_transit = values[11].strip()
        try:
            raw_min = float(values.get(5, "").strip())
            max_kg = float(values.get(6, "").strip())
            registration_fee = float(values.get(7, "").strip())
            price_per_kg = float(values.get(8, "").strip())
        except ValueError:
            continue
        if not current_zone:
            errors.append(f"{definition['name']}：第{source_row}行未识别澳大利亚分区")
            continue
        row_date = _parse_ubi_date(values.get(12, ""), rows)
        if effective_date == "未识别" and row_date != "未识别":
            effective_date = row_date
        raw_rates.append(
            {
                "country": definition["country"],
                "zone": current_zone,
                "transitTime": current_transit,
                "rawMinKg": raw_min,
                "maxKg": max_kg,
                "pricePerKg": price_per_kg,
                "registrationFee": registration_fee,
                "sourceSheet": definition["sheetName"],
                "sourceRow": source_row,
            }
        )

    grouped: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for rate in raw_rates:
        grouped[rate["zone"]].append(rate)
    if set(grouped) != {"1区", "2区", "3区", "4区"}:
        errors.append(
            f"{definition['name']}：澳大利亚应包含1至4区，实际为"
            + "、".join(sorted(grouped))
        )
    rates = []
    for zone, group in grouped.items():
        previous_max = None
        for item in sorted(group, key=lambda rate: (rate["rawMinKg"], rate["maxKg"])):
            raw_min = item.pop("rawMinKg")
            min_kg = raw_min if previous_max is None else previous_max
            max_kg = float(item["maxKg"])
            if max_kg <= min_kg:
                errors.append(
                    f"{definition['name']}：{zone}第{item['sourceRow']}行重量档位异常"
                )
                continue
            item.update(
                {
                    "minKg": _clean_number(min_kg),
                    "maxKg": _clean_number(max_kg),
                    "incrementKg": 0.001,
                    "minimumWeightKg": 0.001,
                    "pricePerKg": _clean_number(float(item["pricePerKg"])),
                    "registrationFee": _clean_number(
                        float(item["registrationFee"])
                    ),
                }
            )
            rates.append(item)
            previous_max = max_kg
    if not rates:
        errors.append(f"{definition['name']}：没有读取到有效费率")
    if effective_date == "未识别":
        errors.append(f"{definition['name']}：未识别到生效日期")
    return _ubi_channel_payload(definition, rates, effective_date), errors


def _extract_ubi_country_channel(
    definition: dict[str, Any], rows: list[tuple[int, dict[int, str]]]
) -> tuple[dict[str, Any], list[str]]:
    errors = _validate_ubi_main_header(definition, rows)
    candidates = []
    current_origin = ""
    for source_row, values in rows:
        country_or_origin = values.get(2, "").strip()
        if country_or_origin in {"大陆", "香港"}:
            current_origin = country_or_origin
            continue
        if (
            current_origin != "大陆"
            or country_or_origin != definition["country"]
        ):
            continue
        try:
            min_kg = float(values.get(5, "").strip())
            max_kg = float(values.get(6, "").strip())
            registration_fee = float(values.get(7, "").strip())
            price_per_kg = float(values.get(8, "").strip())
        except ValueError:
            continue
        candidates.append(
            {
                "country": definition["country"],
                "zone": "",
                "transitTime": values.get(11, "").strip(),
                "minKg": _clean_number(min_kg),
                "maxKg": _clean_number(max_kg),
                "incrementKg": 0.001,
                "minimumWeightKg": 0.001,
                "pricePerKg": _clean_number(price_per_kg),
                "registrationFee": _clean_number(registration_fee),
                "sourceSheet": definition["sheetName"],
                "sourceRow": source_row,
                "effectiveDate": _parse_ubi_date(values.get(12, ""), rows),
            }
        )
    if len(candidates) != 1:
        errors.append(
            f"{definition['name']}：大陆价格表应找到1条{definition['country']}费率，"
            f"实际找到{len(candidates)}条"
        )
    rates = []
    effective_date = "未识别"
    if candidates:
        rate = candidates[0]
        effective_date = rate.pop("effectiveDate")
        rates.append(rate)
    if effective_date == "未识别":
        errors.append(f"{definition['name']}：未识别到生效日期")
    return _ubi_channel_payload(definition, rates, effective_date), errors


def parse_ubi_main_workbook(content: bytes) -> list[dict[str, Any]]:
    errors = []
    try:
        book = zipfile.ZipFile(io.BytesIO(content))
    except zipfile.BadZipFile as exc:
        raise ImportValidationError(["文件不是有效的 .xlsx 工作簿"]) from exc
    with book:
        try:
            paths = _sheet_paths(book)
            shared = _load_shared_strings(book)
        except (KeyError, ET.ParseError, zipfile.BadZipFile) as exc:
            raise ImportValidationError(["无法读取 Excel 工作簿结构"]) from exc
        required_sheets = {
            definition["sheetName"] for definition in UBI_MAIN_CHANNEL_DEFINITIONS
        }
        missing = sorted(required_sheets - paths.keys())
        if missing:
            raise ImportValidationError(["缺少工作表：" + "、".join(missing)])
        channels = []
        rows_by_sheet = {
            sheet_name: _read_sheet(book, shared, paths[sheet_name])
            for sheet_name in required_sheets
        }
        for definition in UBI_MAIN_CHANNEL_DEFINITIONS:
            rows = rows_by_sheet[definition["sheetName"]]
            if definition["layout"] == "australia":
                channel, channel_errors = _extract_ubi_australia_channel(
                    definition, rows
                )
            else:
                channel, channel_errors = _extract_ubi_country_channel(
                    definition, rows
                )
            channels.append(channel)
            errors.extend(channel_errors)
    if errors:
        raise ImportValidationError(errors)
    return channels


def _extract_ubi_canada_channel(
    definition: dict[str, Any],
    rows: list[tuple[int, dict[int, str]]],
    effective_date: str,
) -> tuple[dict[str, Any], list[str]]:
    row_map = dict(rows)
    errors = []
    if row_map.get(3, {}).get(2, "").strip() != "大陆":
        errors.append(f"{definition['name']}：第3行未识别为大陆价格表")
    if row_map.get(3, {}).get(4, "").strip() != "上门揽收":
        errors.append(f"{definition['name']}：第3行未识别到上门揽收价格")
    header = row_map.get(4, {})
    required = {2: "From", 3: "To", 4: "Per Item", 5: "Per Kg"}
    for column, expected in required.items():
        if expected not in header.get(column, ""):
            errors.append(
                f"{definition['name']}：第4行第{column}列未识别为“{expected}”"
            )

    raw_rates = []
    for source_row, values in rows:
        if source_row <= 4:
            continue
        try:
            raw_min = float(values.get(2, "").strip())
            max_kg = float(values.get(3, "").strip())
            registration_fee = float(values.get(4, "").strip())
            price_per_kg = float(values.get(5, "").strip())
        except ValueError:
            if raw_rates:
                break
            continue
        raw_rates.append(
            {
                "country": "加拿大",
                "zone": "",
                "transitTime": "",
                "rawMinKg": raw_min,
                "maxKg": max_kg,
                "pricePerKg": price_per_kg,
                "registrationFee": registration_fee,
                "sourceSheet": definition["sheetName"],
                "sourceRow": source_row,
            }
        )

    rates = []
    previous_max = None
    for item in raw_rates:
        raw_min = item.pop("rawMinKg")
        min_kg = raw_min if previous_max is None else previous_max
        max_kg = float(item["maxKg"])
        if max_kg <= min_kg:
            errors.append(
                f"{definition['name']}：第{item['sourceRow']}行重量档位异常"
            )
            continue
        item.update(
            {
                "minKg": _clean_number(min_kg),
                "maxKg": _clean_number(max_kg),
                "incrementKg": 0.001,
                "minimumWeightKg": 0.001,
                "pricePerKg": _clean_number(float(item["pricePerKg"])),
                "registrationFee": _clean_number(float(item["registrationFee"])),
            }
        )
        rates.append(item)
        previous_max = max_kg
    if not rates:
        errors.append(f"{definition['name']}：没有读取到有效费率")
    if effective_date == "未识别":
        errors.append(f"{definition['name']}：目录中未识别到生效日期")
    return (
        {
            "key": definition["key"],
            "company": "UBI加拿大特价",
            "parentCompany": "UBI",
            "name": definition["name"],
            "fullName": definition["fullName"],
            "cargoType": definition["cargoType"],
            "effectiveDate": effective_date,
            "rates": rates,
        },
        errors,
    )


def parse_ubi_canada_workbook(content: bytes) -> list[dict[str, Any]]:
    errors = []
    try:
        book = zipfile.ZipFile(io.BytesIO(content))
    except zipfile.BadZipFile as exc:
        raise ImportValidationError(["文件不是有效的 .xlsx 工作簿"]) from exc
    with book:
        try:
            paths = _sheet_paths(book)
            shared = _load_shared_strings(book)
        except (KeyError, ET.ParseError, zipfile.BadZipFile) as exc:
            raise ImportValidationError(["无法读取 Excel 工作簿结构"]) from exc
        required_sheets = {
            definition["sheetName"] for definition in UBI_CANADA_CHANNEL_DEFINITIONS
        }
        missing = sorted(required_sheets - paths.keys())
        if missing:
            raise ImportValidationError(["缺少工作表：" + "、".join(missing)])
        directory_name = next(
            (name for name in paths if name.strip() == "目录"), ""
        )
        if not directory_name:
            raise ImportValidationError(["缺少工作表：目录"])
        directory_rows = _read_sheet(book, shared, paths[directory_name])
        effective_date = next(
            (
                parsed
                for _, values in directory_rows
                for parsed in [_parse_ubi_date(values.get(7, ""), directory_rows)]
                if parsed != "未识别"
            ),
            "未识别",
        )
        channels = []
        for definition in UBI_CANADA_CHANNEL_DEFINITIONS:
            rows = _read_sheet(book, shared, paths[definition["sheetName"]])
            channel, channel_errors = _extract_ubi_canada_channel(
                definition, rows, effective_date
            )
            channels.append(channel)
            errors.extend(channel_errors)
    if errors:
        raise ImportValidationError(errors)
    return channels


def _sheet_identity(name: str) -> str:
    # Only typography is interchangeable. Preserve service suffixes (RM, PLUS,
    # battery, postcode groups) and never guess from fuzzy substring scores.
    return _catalog_text(name).translate(str.maketrans("‐‑‒–—−", "------"))


def _carrier_schemas():
    """One set of required sheet groups for recognition and diagnostics."""
    def required(names):
        return tuple((s,) for s in sorted(set(names)))

    return (
        ("云途", parse_yuntu_workbook, required(d["fullName"] for d in CHANNEL_DEFINITIONS)),
        ("云途CHC", parse_chc_workbook, required(d["fullName"] for d in CHC_CHANNEL_DEFINITIONS)),
        ("万邦", parse_wanbang_workbook, required(["总目录"] + [d[0] for d in WANBANG_SHEETS])),
        ("壹号", parse_one_workbook, required(["目录"] + [d["sheetName"] for d in ONE_CHANNEL_DEFINITIONS])),
        ("远朋", parse_yuanpeng_workbook, required(["目录"] + [d["sheetName"] for d in YUANPENG_CHANNEL_DEFINITIONS])),
        ("燕文", parse_yanwen_workbook, tuple(
            (d["sheetName"], *d.get("sheetAliases", [])) for d in YANWEN_CHANNEL_DEFINITIONS
        )),
        ("UBI", parse_ubi_main_workbook, required(d["sheetName"] for d in UBI_MAIN_CHANNEL_DEFINITIONS)),
        ("UBI加拿大", parse_ubi_canada_workbook, required(
            ["目录"] + [d["sheetName"] for d in UBI_CANADA_CHANNEL_DEFINITIONS]
        )),
    )


def _resolve_sheet_names(paths):
    expected = {name for _, _, groups in _carrier_schemas() for group in groups for name in group}
    by_id = defaultdict(set)
    for name in expected:
        by_id[_sheet_identity(name)].add(name)
    result, source = {}, {}
    for actual, path in paths.items():
        matches = by_id.get(_sheet_identity(actual), set())
        canonical = next(iter(matches)) if len(matches) == 1 else actual
        if canonical in result and canonical not in ("目录", "总目录"):
            raise ImportValidationError([
                f"工作表「{source[canonical]}」和「{actual}」对应同一渠道，请只保留一张有效费率页"
            ])
        if canonical in result:
            raise ImportValidationError([f"存在多个「{canonical}」，请确认有效目录"])
        result[canonical] = path
        source[canonical] = actual
    return result


def _identify_schema(paths):
    complete, partial = [], []
    for company, parser, groups in _carrier_schemas():
        missing = [group[0] for group in groups if not any(name in paths for name in group)]
        matched = len(groups) - len(missing)
        if not missing:
            complete.append((company, parser, groups))
        elif matched >= 2 and matched * 2 >= len(groups):
            partial.append((matched / len(groups), company, missing))
    if len(complete) > 1:
        raise ImportValidationError(["同时匹配多套价表：" + "、".join(c[0] for c in complete)
                                     + "。请分别导入各物流商的原表。"])
    if complete:
        company, parser, groups = complete[0]
        for group in groups:
            found = [name for name in group if name in paths]
            if len(found) > 1:
                raise ImportValidationError([company + "同一渠道有多张候选费率页：" + "、".join(found)])
        return parser, ""
    if partial:
        _, company, missing = max(partial)
        return None, f"疑似{company}价表，缺失或改名的工作表：" + "、".join(missing) + "。请核对原表，未更新任何价格。"
    return None, ""


def parse_price_workbook(content: bytes) -> list[dict[str, Any]]:
    try:
        with zipfile.ZipFile(io.BytesIO(content)) as book:
            paths = _sheet_paths(book)
    except (KeyError, ET.ParseError, zipfile.BadZipFile) as exc:
        raise ImportValidationError(["无法读取 Excel 工作簿结构，请使用完整的 .xlsx 原表"]) from exc
    parser, hint = _identify_schema(paths)
    if parser:
        return parser(content)
    # Shangpai has a variable catalogue and is identified by product codes.
    shangpai = parse_shangpai_workbook(content, allow_unrecognized=True)
    if shangpai:
        return shangpai
    raise ImportValidationError([hint or "无法识别物流公司，请检查是否为完整原表。前几张工作表："
                                 + "、".join(list(paths)[:5])])


def merge_company_channels(
    current: list[dict[str, Any]],
    incoming: list[dict[str, Any]],
) -> list[dict[str, Any]]:
    companies = {channel["company"] for channel in incoming}
    if len(companies) != 1:
        raise ImportValidationError(["单次更新只能包含一家物流公司"])
    company = next(iter(companies))
    first_index = next(
        (
            index
            for index, channel in enumerate(current)
            if channel.get("company") == company
        ),
        len(current),
    )
    retained = [
        channel for channel in current if channel.get("company") != company
    ]
    insertion_index = min(first_index, len(retained))
    return retained[:insertion_index] + incoming + retained[insertion_index:]


def _rate_key(channel_key: str, rate: dict[str, Any]) -> tuple[Any, ...]:
    return (
        channel_key,
        rate["country"],
        (rate.get("zone") or ""),
        rate["minKg"],
        rate["maxKg"],
    )


def _comparison_rates(channels: list[dict[str, Any]], label: str) -> dict:
    result = {}
    for channel in channels:
        name = channel.get("name") or channel.get("key") or "未命名渠道"
        if not channel.get("key") or not isinstance(channel.get("rates"), list):
            raise ImportValidationError([f"{label}：{name} 缺少渠道代码或费率列表"])
        for rate in channel["rates"]:
            missing = [field for field in ("country", "minKg", "maxKg")
                       if field not in rate or rate[field] in (None, "")]
            if missing:
                fields = "、".join(missing)
                line = rate.get("sourceRow") or "未知"
                raise ImportValidationError([f"{label}：{name} 第 {line} 行缺少字段 {fields}"])
            result[_rate_key(channel["key"], rate)] = (channel, rate)
    return result


def compare_channels(
    current: list[dict[str, Any]], incoming: list[dict[str, Any]]
) -> dict[str, Any]:
    current_map = _comparison_rates(current, "当前价格")
    incoming_map = _comparison_rates(incoming, "更新后价格")
    added_keys = incoming_map.keys() - current_map.keys()
    removed_keys = current_map.keys() - incoming_map.keys()
    common_keys = current_map.keys() & incoming_map.keys()
    compared_fields = [
        "pricePerKg",
        "registrationFee",
        "incrementKg",
        "minimumWeightKg",
        "transitTime",
        "billingModel",
        "firstWeightFee",
        "continuationFee",
    ]
    changed_keys = [
        key
        for key in common_keys
        if any(
            current_map[key][1].get(field) != incoming_map[key][1].get(field)
            for field in compared_fields
        )
    ]
    unchanged = len(common_keys) - len(changed_keys)

    details = []
    for change_type, keys, source in [
        ("新增", sorted(added_keys), incoming_map),
        ("删除", sorted(removed_keys), current_map),
        ("变更", sorted(changed_keys), incoming_map),
    ]:
        for key in keys[:200]:
            channel, rate = source[key]
            current_rate = current_map.get(key, (None, None))[1]
            incoming_rate = incoming_map.get(key, (None, None))[1]
            differences = []
            if change_type == "变更":
                for field in compared_fields:
                    old = current_rate.get(field)
                    new = incoming_rate.get(field)
                    if old != new:
                        differences.append(
                            {"field": field, "old": old, "new": new}
                        )
            details.append(
                {
                    "type": change_type,
                    "channel": channel["name"],
                    "country": rate["country"],
                    "zone": (rate.get("zone") or ""),
                    "tier": f"{rate['minKg']}＜W≤{rate['maxKg']} kg",
                    "differences": differences,
                }
            )
    return {
        "summary": {
            "added": len(added_keys),
            "removed": len(removed_keys),
            "changed": len(changed_keys),
            "unchanged": unchanged,
            "totalIncoming": len(incoming_map),
        },
        "details": details,
        "detailsTruncated": (
            len(added_keys) + len(removed_keys) + len(changed_keys) > len(details)
        ),
        "channelSummaries": [
            {
                "name": channel["name"],
                "effectiveDate": channel.get("effectiveDate") or "",
                "rateCount": len(channel["rates"]),
                "countryCount": len({rate["country"] for rate in channel["rates"]}),
            }
            for channel in incoming
        ],
    }


class PriceStore:
    def __init__(self, project_root: Path):
        self.root = project_root
        self.data_dir = project_root / "data"
        self.versions_dir = self.data_dir / "versions"
        self.current_path = self.data_dir / "current-prices.json"
        self.history_path = self.data_dir / "version-history.json"
        self.js_path = project_root / "channel-data.js"
        self.data_dir.mkdir(exist_ok=True)
        self.versions_dir.mkdir(exist_ok=True)
        self._ensure_initialized()

    def _atomic_json(self, path: Path, value: Any) -> None:
        with tempfile.NamedTemporaryFile(
            "w", encoding="utf-8", dir=path.parent, delete=False
        ) as handle:
            json.dump(value, handle, ensure_ascii=False, indent=2)
            temp_path = Path(handle.name)
        temp_path.replace(path)

    def _write_js(self, channels: list[dict[str, Any]]) -> None:
        payload = json.dumps(channels, ensure_ascii=False, separators=(",", ":"))
        content = (
            '(function(root){"use strict";root.LOGISTICS_CHANNELS='
            + payload
            + ";root.YUNTU_CHANNELS=root.LOGISTICS_CHANNELS"
            + ';})(typeof globalThis!=="undefined"?globalThis:this);\n'
        )
        with tempfile.NamedTemporaryFile(
            "w", encoding="utf-8", dir=self.root, delete=False
        ) as handle:
            handle.write(content)
            temp_path = Path(handle.name)
        temp_path.replace(self.js_path)

    def _channels_from_js(self) -> list[dict[str, Any]]:
        content = self.js_path.read_text(encoding="utf-8")
        marker = (
            "root.LOGISTICS_CHANNELS="
            if "root.LOGISTICS_CHANNELS=" in content
            else "root.YUNTU_CHANNELS="
        )
        start = content.index(marker) + len(marker)
        end_marker = (
            ";root.YUNTU_CHANNELS=root.LOGISTICS_CHANNELS"
            if marker == "root.LOGISTICS_CHANNELS="
            else ";})(typeof"
        )
        end = content.index(end_marker, start)
        return json.loads(content[start:end])

    def _ensure_initialized(self) -> None:
        if not self.current_path.exists():
            self._atomic_json(self.current_path, self._channels_from_js())
        if not self.history_path.exists():
            current = self.load_current()
            version_id = "initial-" + datetime.now().strftime("%Y%m%d-%H%M%S")
            self._atomic_json(self.versions_dir / f"{version_id}.json", current)
            self._atomic_json(
                self.history_path,
                {
                    "activeVersionId": version_id,
                    "versions": [
                        {
                            "id": version_id,
                            "appliedAt": datetime.now(timezone.utc).isoformat(),
                            "sourceFile": "当前物流价格快照",
                            "effectiveDates": sorted(
                                {date for channel in current if (date := channel.get("effectiveDate"))}
                            ),
                            "rateCount": sum(
                                len(channel["rates"]) for channel in current
                            ),
                            "action": "初始化",
                        }
                    ],
                },
            )

    def load_current(self) -> list[dict[str, Any]]:
        return json.loads(self.current_path.read_text(encoding="utf-8"))

    def history(self) -> dict[str, Any]:
        return json.loads(self.history_path.read_text(encoding="utf-8"))

    def _load_version(self, version_id: str) -> list[dict[str, Any]]:
        path = self.versions_dir / f"{version_id}.json"
        if not path.exists():
            raise ImportValidationError(["找不到价格版本快照"])
        return json.loads(path.read_text(encoding="utf-8"))

    @staticmethod
    def _company_channels(
        channels: list[dict[str, Any]], company: str
    ) -> list[dict[str, Any]]:
        return [
            channel for channel in channels if channel.get("company") == company
        ]

    @staticmethod
    def _company_summary(
        channels: list[dict[str, Any]], company: str
    ) -> dict[str, Any]:
        company_channels = PriceStore._company_channels(channels, company)
        parent_companies = {
            channel.get("parentCompany")
            for channel in company_channels
            if channel.get("parentCompany")
        }
        summary = {
            "company": company,
            "channelCount": len(company_channels),
            "rateCount": sum(
                len(channel["rates"]) for channel in company_channels
            ),
            "effectiveDates": sorted(
                {date for channel in company_channels if (date := channel.get("effectiveDate"))}
            ),
        }
        if len(parent_companies) == 1:
            summary["parentCompany"] = next(iter(parent_companies))
        return summary

    def version_overview(self) -> dict[str, Any]:
        history = self.history()
        previous_channels: list[dict[str, Any]] = []
        enriched = []
        snapshots: dict[str, list[dict[str, Any]]] = {}
        for entry in history["versions"]:
            snapshot = self._load_version(entry["id"])
            snapshots[entry["id"]] = snapshot
            companies = list(
                dict.fromkeys(
                    [channel.get("company", "未识别") for channel in previous_channels]
                    + [channel.get("company", "未识别") for channel in snapshot]
                )
            )
            detected_changes = [
                company
                for company in companies
                if self._company_channels(previous_channels, company)
                != self._company_channels(snapshot, company)
            ]
            changed_companies = entry.get("updatedCompanies") or detected_changes
            enriched_entry = dict(entry)
            enriched_entry["changedCompanies"] = changed_companies
            enriched_entry["companySummaries"] = [
                self._company_summary(snapshot, company)
                for company in changed_companies
                if self._company_channels(snapshot, company)
            ]
            enriched.append(enriched_entry)
            previous_channels = snapshot

        current = self.load_current()
        current_companies = list(
            dict.fromkeys(channel.get("company", "未识别") for channel in current)
        )
        statuses = []
        for company in current_companies:
            current_company_channels = self._company_channels(current, company)
            source_entry = None
            for entry in reversed(enriched):
                if company not in entry["changedCompanies"]:
                    continue
                snapshot = snapshots[entry["id"]]
                if (
                    self._company_channels(snapshot, company)
                    == current_company_channels
                ):
                    source_entry = entry
                    break
            summary = self._company_summary(current, company)
            statuses.append(
                {
                    **summary,
                    "versionId": source_entry["id"] if source_entry else "",
                    "sourceFile": (
                        source_entry["sourceFile"]
                        if source_entry
                        else "当前价格快照"
                    ),
                    "appliedAt": (
                        source_entry["appliedAt"] if source_entry else ""
                    ),
                }
            )

        return {
            "activeVersionId": history["activeVersionId"],
            "companyStatuses": statuses,
            "versions": list(reversed(enriched)),
        }

    def _activate(
        self,
        channels: list[dict[str, Any]],
        source_file: str,
        action: str,
        updated_companies: list[str],
    ) -> dict[str, Any]:
        version_id = datetime.now().strftime("%Y%m%d-%H%M%S-%f")
        self._atomic_json(self.versions_dir / f"{version_id}.json", channels)
        self._atomic_json(self.current_path, channels)
        self._write_js(channels)
        history = self.history()
        entry = {
            "id": version_id,
            "appliedAt": datetime.now(timezone.utc).isoformat(),
            "sourceFile": source_file,
            "effectiveDates": sorted(
                {date for channel in channels if (date := channel.get("effectiveDate"))}
            ),
            "rateCount": sum(len(channel["rates"]) for channel in channels),
            "action": action,
            "updatedCompanies": updated_companies,
        }
        history["activeVersionId"] = version_id
        history["versions"].append(entry)
        self._atomic_json(self.history_path, history)
        return entry

    def apply(
        self,
        channels: list[dict[str, Any]],
        source_file: str,
        updated_company: str,
    ) -> dict[str, Any]:
        return self._activate(
            channels, source_file, "导入", [updated_company]
        )

    def rollback(
        self, target_version_id: str, company: str
    ) -> dict[str, Any]:
        target_channels = self._load_version(target_version_id)
        target_company_channels = self._company_channels(
            target_channels, company
        )
        if not target_company_channels:
            raise ImportValidationError(
                [f"该历史版本中没有{company}价格"]
            )
        channels = merge_company_channels(
            self.load_current(), target_company_channels
        )
        return self._activate(
            channels,
            f"{company}恢复至 {target_version_id}",
            "恢复",
            [company],
        )
