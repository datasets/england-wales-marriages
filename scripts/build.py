#!/usr/bin/env python3
"""Marriages in England and Wales since 1837, from the Office for National Statistics (standard library only).

python3 scripts/build.py            fetch the newest workbook into archive/ and build data/
python3 scripts/build.py --offline  rebuild from archive/
"""
import csv, datetime, hashlib, json, re, sys, time, urllib.request, zipfile
import xml.etree.ElementTree as ET
from pathlib import Path
ROOT = Path(__file__).resolve().parent.parent; RAW = ROOT / "archive" / "marriages.xlsx"
PAGE = "https://www.ons.gov.uk/peoplepopulationandcommunity/birthsdeathsandmarriages/marriagecohabitationandcivilpartnerships/datasets/marriagesinenglandandwales2013"
UA = {"User-Agent": "DataHub (+https://datahub.io)"}
N = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"; REL = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"

def get(url):
    for i in range(4):
        try:
            with urllib.request.urlopen(urllib.request.Request(url, headers=UA), timeout=120) as r: return r.read()
        except OSError:
            if i == 3: raise
            time.sleep(15 * (i + 1))

def fetch():
    """The dataset page lists the newest workbook first."""
    link = re.search(r'href="(/file\?uri=[^"]+\.xlsx)"', get(PAGE).decode("utf-8", "replace")); assert link, "no workbook on the ONS page"
    url = "https://www.ons.gov.uk" + link[1]; raw = get(url); assert raw[:2] == b"PK", "not a workbook"
    RAW.write_bytes(raw)
    (ROOT / "archive" / "sources.json").write_text(json.dumps({"page": PAGE, "url": url, "retrieved": datetime.date.today().isoformat(), "sha256": hashlib.sha256(raw).hexdigest()}, indent=2) + "\n")

def sheets(path):
    """{sheet name: rows of cell text}, standard library only."""
    z = zipfile.ZipFile(path); text = lambda e: "".join(t.text or "" for t in e.iter(N + "t"))
    shared = [text(s) for s in ET.fromstring(z.read("xl/sharedStrings.xml"))]
    rel = {r.get("Id"): r.get("Target").lstrip("/") for r in ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))}; out = {}
    for s in ET.fromstring(z.read("xl/workbook.xml")).iter(N + "sheet"):
        t = rel[s.get(REL)]; rows = out[s.get("name")] = []
        for r in ET.fromstring(z.read(t if t.startswith("xl/") else "xl/" + t)).iter(N + "row"):
            row = []
            for c in r.iter(N + "c"):
                col = 0
                for ch in re.match("[A-Z]+", c.get("r"))[0]: col = col * 26 + ord(ch) - 64
                v = c.find(N + "v"); row += [""] * (col - len(row))
                row[col - 1] = re.sub(r"\s+", " ", text(c) if c.get("t") == "inlineStr" else "" if v is None else shared[int(v.text)] if c.get("t") == "s" else v.text or "").strip()
            rows.append(row)
    return out

def num(v):
    """A figure to one decimal place; blank where ONS prints a marker such as [x]."""
    if v == "" or re.fullmatch(r"\[\w+\]", v): return ""
    return f"{round(float(v), 1):g}" if float(v) < 1000 else str(round(float(v)))

def table(book, name, title):
    """(heading, rows) of a sheet. The heading row is the one after the last single-cell line."""
    rows = [r for r in book[name] if any(r)]; assert title in rows[0][0], (name, "is now", rows[0][0])
    i = next(i for i, r in enumerate(rows) if sum(map(bool, r)) > 3); head = [re.sub(r"\s*\[note \d+\]", "", c) for c in rows[i]]
    return head, [r + [""] * (len(head) - len(r)) for r in rows[i + 1:]]

def write(name, rows):
    with open(ROOT / "data" / name, "w", newline="", encoding="utf-8") as h: w = csv.DictWriter(h, list(rows[0]), lineterminator="\n"); w.writeheader(); w.writerows(rows)
    print(name, len(rows))

if "--offline" not in sys.argv: fetch()
book = sheets(RAW)
def years(name, title, want):
    """{year: {column: figure}} for full calendar years. Part years and years ending in June (1837 to 1841) are dropped."""
    rows = [r for r in book[name] if any(r)]; assert title in rows[0][0], (name, rows[0][0]); i = next(i for i, r in enumerate(rows) if r[0] == "Year"); head = rows[i]; out = {}
    cols = {}
    for key, start in want.items(): (cols[key],) = [j for j, c in enumerate(head) if re.sub(r"\s*\[note \d+\]", "", c) == start]
    for r in rows[i + 1:]:
        if re.fullmatch(r"\d{4}", r[0]): assert int(r[0]) not in out, r[0]; out[int(r[0])] = {k: num(r[j]) for k, j in cols.items()}
        else: assert re.match(r"18(37|38|39|40|41) - ", r[0]), r[0]
    return out

a = years("1a", "Number of marriages by year", {"marriages": "All marriages", "opposite_sex": "Marriages of opposite-sex couples", "same_sex": "Marriages of same-sex couples"})
b = years("1b", "by year and type of ceremony", {"o": "All marriages of opposite-sex couples", "civil": "Civil ceremonies All", "religious": "Religious ceremonies All", "church_of_england": "Religious ceremonies Church of England and Church in Wales"})
c = years("10a", "Summary of opposite-sex marriage rates", {"people_marrying_per_1000": "All marriages Persons marrying per 1,000 population of all ages", "men_marrying_per_1000_unmarried": "All marriages Number of men marrying per 1,000 unmarried men aged 16 and over Men", "women_marrying_per_1000_unmarried": "All marriages Number of women marrying per 1,000 unmarried women aged 16 and over Women"})
e = years("6a", "Median age at marriage of opposite-sex partners", {"men": "All men", "women": "All women", "men_first": "All never married men", "women_first": "All never married women"})
f = years("7a", "Mean age at marriage of opposite-sex partners", {"men": "All men", "women": "All women", "men_first": "All never married men", "women_first": "All never married women"})
last = max(a); assert last >= 2023 and set(a) == set(range(min(a), last + 1)) and max(b) == max(c) == max(e) == max(f) == last, "tables end in different years"
out = []
for y in sorted(a):
    r = {"year": y, **a[y]}; assert not r["marriages"] or int(r["marriages"]) == int(r["opposite_sex"]) + int(r["same_sex"] or 0), y
    k = b.get(y, {}); assert k.get("o", "") == r["opposite_sex"] and (not k.get("civil") or int(k["civil"]) + int(k["religious"]) == int(k["o"])), (y, k)
    r.update({"civil_ceremonies": k.get("civil", ""), "religious_ceremonies": k.get("religious", ""), "church_of_england_and_wales": k.get("church_of_england", "")})
    r["religious_percent"] = f"{100 * int(k['religious']) / int(k['o']):.1f}" if k.get("religious") else ""
    r.update(c.get(y, dict.fromkeys(next(iter(c.values())), "")))
    if any(v for q, v in r.items() if q != "year"): out.append(r)
write("marriages.csv", out)
write("age-at-marriage.csv", [{"year": y, "sex": s, "median_age": e[y][k], "median_age_first_marriage": e[y][k + "_first"], "mean_age": f[y][k], "mean_age_first_marriage": f[y][k + "_first"]} for y in sorted(e) for s, k in (("Men", "men"), ("Women", "women")) if e[y][k]])
