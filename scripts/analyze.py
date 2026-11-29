"""Analyze the 22 mayoral election tables and emit self-contained static site data.

Requires numpy and openpyxl. To convert legacy XLS sources, install LibreOffice
and run with --convert (or supply the converted XLSX files in work/converted).
"""
import argparse
import hashlib
import json
import math
from collections import defaultdict
from fractions import Fraction
from pathlib import Path
import shutil
import subprocess

import numpy as np
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
SOURCE = ROOT / "source/全國投開票所一覽表/計票"
WORK = ROOT / "work"
DIST = ROOT / "site/dist"
THRESHOLD = 5.33
LOG_05 = -math.log10(0.05)
REVIEW_METHOD = dict(threshold=60)


def convert(sources):
    out = WORK / "converted"
    out.mkdir(parents=True, exist_ok=True)
    exe = shutil.which("soffice") or r"C:\Program Files\LibreOffice\program\soffice.com"
    profile = (WORK / "conversion-profile").as_uri()
    subprocess.run([exe, f"-env:UserInstallation={profile}", "--headless", "--convert-to",
                    "xlsx", "--outdir", str(out), *map(str, sources)], check=True)


def read_county(source):
    wb = load_workbook(WORK / "converted" / (source.stem + ".xlsx"), read_only=True, data_only=True)
    try:
        sheet = wb.active
        name = sheet.title
        rows = list(sheet.values)
    finally:
        wb.close()
    code = source.parent.name[:5]
    assert source.parent.name[5:] == name
    assert any(title in rows[0][0] for title in ("市長","縣長"))
    valid_col = next(i for i, v in enumerate(rows[1]) if v and "有效" in str(v))
    headers = [str(h).splitlines() for h in rows[2][3:valid_col]]
    assert [int(h[0]) for h in headers] == list(range(1,len(headers)+1))
    candidates = [h[1].strip() for h in headers]
    stations, expected, by_district = [], {}, defaultdict(list)
    for line, row in enumerate(rows[3:], 4):
        district, village, number = row[:3]
        if not district and not number:
            if village:
                assert stations and not any(v is not None for v in row[3:])
                stations[-1]["village"] += str(village).strip()
            else:
                assert not any(v is not None for v in row)
            continue
        counts = [int(str(x).replace(",", "")) for x in row[3:valid_col+3]]
        if district:
            assert not number and district not in expected
            current = str(district).strip()
            expected[current] = counts
            continue
        votes, (valid, invalid, cast) = counts[:-3], counts[-3:]
        assert min(counts) >= 0 and sum(votes) == valid and valid + invalid == cast, (name, line)
        by_district[current].append(counts)
        eligible = int(str(row[valid_col+6]).replace(",", ""))
        assert 0 <= cast <= eligible
        stations.append(dict(id=str(number).strip(), district=current, village=str(village or "").strip(), eligible=eligible,
                             valid=valid, invalid=invalid, cast=cast, votes=votes, row=line))
    assert stations and len({s["id"] for s in stations}) == len(stations)
    for district, counts in expected.items():
        assert np.sum(by_district[district],axis=0).tolist() == counts, (name,district)
    return dict(code=code,name=name,source=source.name,sha256=hashlib.sha256(source.read_bytes()).hexdigest(),
                candidates=candidates,stations=stations)


def tail_score(n, k, mean, rho):
    support = np.arange(n, dtype=float)
    ratio = np.log((n-support)/(support+1))
    if rho <= 1e-10:
        ratio += math.log(mean/(1-mean))
    else:
        concentration = (1-rho)/rho
        a, b = mean*concentration, (1-mean)*concentration
        ratio += np.log((support+a)/(n-support-1+b))
    logs = np.r_[0., np.cumsum(ratio)]
    tail = min(np.logaddexp.reduce(logs[:k+1]), np.logaddexp.reduce(logs[k:]))
    log_p = min(0., math.log(2) + tail - np.logaddexp.reduce(logs))
    return float(max(0., -log_p/math.log(10)))


def score_county(county):
    stations = county["stations"]
    groups = defaultdict(list)
    for i, s in enumerate(stations):
        if s["valid"]:
            groups[s["district"]].append(i)
    n = np.array([s["valid"] for s in stations])
    votes = np.array([s["votes"] for s in stations])
    shares = votes / np.maximum(n,1)[:,None]
    available = np.flatnonzero(n)
    for i, s in enumerate(stations):
        tests = []
        peers = np.array([j for j in groups[s["district"]] if j != i], dtype=int)
        for c, k in enumerate(s["votes"]):
            scope, ref = "district", peers
            if len(ref)<2 or np.all(votes[ref,c]==0) or np.all(votes[ref,c]==n[ref]):
                scope, ref = "county", available[available != i]
            if not n[i] or len(ref)<2 or np.all(votes[ref,c]==0) or np.all(votes[ref,c]==n[ref]):
                tests.append(None)
                continue
            rates = shares[ref,c]
            mu, inv = float(rates.mean()), float(np.mean(1/n[ref]))
            rho = max(0., (rates.var(ddof=1)/(mu*(1-mu))-inv)/(1-inv))
            if rho >= 1:  # Unsupported dispersion from a tiny, polarized group.
                tests.append(None)
                continue
            score = tail_score(s["valid"],k,mu,rho)
            if len(county["candidates"]) == 2 and c == 1 and tests[0]:
                score = tests[0]["score"]  # Complementary counts have identical two-sided tails.
            tests.append(dict(mean=mu,rho=float(rho),score=score,peers=len(ref),scope=scope))
        s["tests"] = tests


def holm(tests, key):
    ordered = sorted(tests,key=lambda t:-t["score"])
    running = math.inf
    for i,t in enumerate(ordered):
        running = max(0.,min(running,t["score"]-math.log10(len(ordered)-i)))
        t[key] = running


def summarize(county):
    stations = county["stations"]
    for s in stations:
        scored = [i for i,t in enumerate(s["tests"]) if t is not None]
        lead = max(scored,key=lambda i:s["tests"][i]["score"]) if scored else None
        s.update(leader=lead,score=None if lead is None else s["tests"][lead]["score"],
                 adjScore=None if lead is None else s["tests"][lead]["adjScore"])
    stations.sort(key=lambda s:(-(s["score"] if s["score"] is not None else -1),int(s["id"])))
    flagged = [s for s in stations if s["score"] is not None and s["score"] > THRESHOLD]
    totals = [sum(s["votes"][c] for s in stations) for c in range(len(county["candidates"]))]
    order = sorted(range(len(totals)),key=lambda c:-totals[c])
    winner, runner = order[:2]
    cast = sum(s["cast"] for s in flagged)
    impacts = []
    for c in order[1:]:
        swing = cast+sum(s["votes"][winner]-s["votes"][c] for s in flagged)
        gap = totals[winner]-totals[c]
        impacts.append(dict(candidate=c,gap=gap,maxSwing=swing,possible=bool(flagged and swing>=gap)))
    county["summary"] = dict(count=len(stations),scored=sum(s["score"] is not None for s in stations),
        flagged=len(flagged),significant=sum(s["adjScore"] is not None and s["adjScore"]>=LOG_05 for s in stations),
        flagValid=sum(s["valid"] for s in flagged),flagInvalid=sum(s["invalid"] for s in flagged),
        flagCast=cast,valid=sum(s["valid"] for s in stations),invalid=sum(s["invalid"] for s in stations),
        cast=sum(s["cast"] for s in stations),totals=totals,winner=winner,runner=runner,
        margin=totals[winner]-totals[runner],review=any(i["possible"] for i in impacts),impacts=impacts)


def compact(obj):
    return json.dumps(obj, ensure_ascii=False, separators=(",",":"),allow_nan=False)


def council_totals(source):
    """Municipal, plain-land and mountain constituencies can share a station."""
    book = load_workbook(WORK/"converted"/(source.stem+".xlsx"), read_only=True, data_only=True)
    totals = defaultdict(lambda: [0, 0])
    try:
        for sheet in book:
            rows = iter(sheet.values)
            next(rows)
            header = next(rows)
            col = next(i for i, label in enumerate(header) if "有效票數" in str(label))
            assert [str(label).strip()[0] for label in header[col:col+7]] == list("ABCDEFG")
            expected, observed, seen = {}, defaultdict(lambda: [0, 0]), set()
            for row in rows:
                label, _, number = row[:3]
                if not label and not str(number).isdigit():
                    continue
                a,b,cast,d,issued,unused,eligible = [int(str(x).replace(",","")) for x in row[col:col+7]]
                assert a+b == cast and cast+d == issued and issued+unused == eligible
                if label:
                    district = str(label).strip()
                    assert not number and district not in expected
                    expected[district] = [cast,eligible]
                    continue
                key = (district, int(number))
                assert key not in seen
                seen.add(key)
                for target in (observed[district], totals[key]):
                    target[0] += cast
                    target[1] += eligible
            assert expected == observed, (source.name, sheet.title)
    finally:
        book.close()
    return totals


def add_turnout(county, source):
    council = council_totals(source)
    county["councilSource"] = source.name
    method = county["reviewMethod"] = REVIEW_METHOD
    groups = defaultdict(lambda: [0, 0, 0])
    for s in county["stations"]:
        group = groups[s["district"]]
        group[0] += int(s["eligible"] > 0)
        group[1] += s["cast"]
        group[2] += s["eligible"]
    scored = priority = 0
    for s in county["stations"]:
        eligible, cast = s["eligible"], s["cast"]
        peers, peer_cast, peer_eligible = groups[s["district"]]
        peers -= int(eligible > 0)
        peer_cast -= cast
        peer_eligible -= eligible
        cc, ce = council.get((s["district"],int(s["id"])), (None,None))
        rate = Fraction(cast,eligible) if eligible else None
        peer_rate = Fraction(peer_cast,peer_eligible) if peer_eligible else None
        council_rate = Fraction(cc,ce) if ce else None
        turnout_gap = float(100*(1-rate/peer_rate)) if rate is not None and peer_rate else None
        gap = cc-cast if cc is not None else None
        pp = 100*(council_rate-rate) if council_rate is not None and rate is not None else None
        candidate_score = s["score"]
        score = None
        if turnout_gap is not None and candidate_score is not None:
            score = turnout_gap + candidate_score
            scored += 1
        passes = score is not None and score >= method["threshold"]
        priority += int(passes)
        s.update(turnoutPoints=turnout_gap,candidatePoints=candidate_score,reviewScore=score,
                 priorityReasons=["綜合覆核分數達門檻"] if passes else [])
        s["turnout"] = dict(eligible=eligible,councilEligible=ce,councilCast=cc,peers=peers,
            peerCast=peer_cast,peerEligible=peer_eligible,rate=rate,peerRate=peer_rate,
            relativeGap=turnout_gap,councilRate=council_rate,voteGap=gap,rateGap=pp)
        s["turnout"] = {k:float(v) if isinstance(v,Fraction) else v for k,v in s["turnout"].items()}
    county["summary"].update(reviewScored=scored,priority=priority)


def public_station(s):
    t = s["tests"][s["leader"]] if s["leader"] is not None else None
    return [s["id"],s["district"],s["village"],s["valid"],s["leader"],s["score"],s["adjScore"],
            s["votes"][s["leader"]] if t else None,t["mean"] if t else None,t["scope"] if t else None,
            s["invalid"],s["cast"],s["votes"],t["peers"] if t else None,s["priorityReasons"],s["turnout"],
            s["reviewScore"],s["turnoutPoints"],s["candidatePoints"]]


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--convert",action="store_true")
    args = parser.parse_args()
    sources = sorted(SOURCE.glob("*/縣表3-1-*.xls"))
    assert len(sources) == 22
    if args.convert:
        convert(sources + sorted(SOURCE.glob("*/縣表3-2-*.xls")))
    counties = [read_county(s) for s in sources]
    all_tests = []
    for county in counties:
        score_county(county)
        tests = [t for s in county["stations"] for t in s["tests"] if t is not None]
        holm(tests,"countyAdjScore")
        all_tests.extend(tests)
    holm(all_tests,"adjScore")
    for target in [WORK/"analysis", DIST/"data",DIST/"sources"]:
        target.mkdir(parents=True,exist_ok=True)
    overview, national, priority, review_top = [], [], [], []
    yunlin_examples = {}
    for county,source in zip(counties,sources):
        summarize(county)
        council_source, = source.parent.glob("縣表3-2-*.xls")
        add_turnout(county, council_source)
        code = county["code"]
        (WORK/"analysis"/f"{code}.json").write_text(compact(county),encoding="utf-8")
        brief = {k:v for k,v in county.items() if k!="stations"}
        overview.append(brief)
        public = [public_station(s) for s in county["stations"]]
        if code == "10009":
            yunlin_examples = {s[0]:s for s in public if s[0] in ("206","507")}
        (DIST/"data"/f"{code}.js").write_text(f'window.STATIONS["{code}"]='+compact(public)+";\n",encoding="utf-8")
        shutil.copyfile(source,DIST/"sources"/f"{code}.xls")
        shutil.copyfile(council_source,DIST/"sources"/f"{code}-council.xls")
        national.extend((code,s) for s in public[:10] if s[5] is not None)
        priority.extend((code,s) for s in public if s[14])
        scored = sorted((s for s in public if s[16] is not None),key=lambda s:(-s[16],int(s[0])))
        review_top.extend((code,s) for s in scored[:10])
    top = sorted(national,key=lambda x:(-x[1][5],x[0],int(x[1][0])))[:10]
    priority.sort(key=lambda item: (-item[1][16],item[0],int(item[1][0])))
    review_top.sort(key=lambda item: (-item[1][16],item[0],int(item[1][0])))
    atlas = dict(counties=overview,top=top,reviewTop=review_top[:10],priority=priority,tests=len(all_tests),cutoff=THRESHOLD,reviewMethod=REVIEW_METHOD,yunlinExamples=yunlin_examples)
    (DIST/"data/overview.js").write_text("window.ATLAS="+compact(atlas)+";\n",encoding="utf-8")
    print("Stations:",sum(c["summary"]["count"] for c in counties),"tests:",len(all_tests))
    for code,s in top:
        c = next(c for c in counties if c["code"]==code)
        print(c["name"],s[:5],c["candidates"][s[4]],s[5:9])
    print("Review:",[(c["name"],c["summary"]) for c in counties if c["summary"]["review"]])


if __name__ == "__main__":
    main()
