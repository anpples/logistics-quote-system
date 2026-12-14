"""Regression coverage for mixed-carrier price preview snapshots."""
from importer import ImportValidationError, compare_channels, merge_company_channels


def channel(key, company, **meta):
    return {
        "key": key, "name": key, "company": company, **meta,
        "rates": [{
            "country": "美国", "minKg": 0.05, "maxKg": 0.1,
            "pricePerKg": 119, "registrationFee": 25,
        }],
    }


manual = channel("ytt_us_2701", "亚塔通")
original = channel("economy_general", "云途", effectiveDate="2026-12-07")
incoming = channel("economy_general", "云途", effectiveDate="2026-12-14")
incoming["rates"][0].update(pricePerKg=120, zone="")
current = [original, manual]
merged = merge_company_channels(current, [incoming])
result = compare_channels(current, merged)
assert merged == [incoming, manual]
assert result["summary"] == {
    "added": 0, "removed": 0, "changed": 1, "unchanged": 1, "totalIncoming": 2,
}
assert result["channelSummaries"][1]["effectiveDate"] == ""
assert result["details"][0]["zone"] == ""

invalid = channel("bad", "测试承运商")
del invalid["rates"][0]["minKg"]
try:
    compare_channels(current, [invalid])
except ImportValidationError as exc:
    assert "bad" in exc.errors[0] and "minKg" in exc.errors[0]
else:
    raise AssertionError("Incomplete rates must report an actionable error")

print("Mixed-carrier snapshot regressions passed")
