"""Independently verify exported data, national adjustment and sensitivity bounds."""
from collections import defaultdict
import hashlib
import json
import math
from fractions import Fraction
from pathlib import Path
import numpy as np
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
WEB = ROOT / "site/dist"
LOG10 = math.log(10)
FAC = np.r_[0., np.cumsum(np.log(np.arange(1, 10000)))]


def payload(p):
    return json.loads(p.read_text(encoding="utf-8").split("=",1)[1].rstrip(";\n"))


def independent_score(n, k, mean, rho):
    # Construct the mass from binomial coefficients and rising factorials.
    j = np.arange(n+1)
    mass = FAC[n] - FAC[j] - FAC[n-j]
    if rho <= 1e-10:
        mass += j*math.log(mean)+(n-j)*math.log1p(-mean)
    else:
        a, b = mean*(1/rho-1), (1-mean)*(1/rho-1)
        previous = np.arange(n)
        left = np.r_[0.,np.cumsum(np.log(a+previous))]
        right = np.r_[0.,np.cumsum(np.log(b+previous))]
        mass += left[j]+right[n-j]
    normal = np.logaddexp.reduce(mass)
    tail = min(np.logaddexp.reduce(mass[:k+1]),np.logaddexp.reduce(mass[k:]))
    return max(0.,(normal-tail-math.log(2))/LOG10)


def check_holm(pairs, key):
    # Step down in ascending p order. The running maximum of adjusted p
    # becomes a running minimum on the -log10 scale.
    ordered = sorted(pairs,key=lambda x:-x[0])
    running = float("inf")
    for i,(raw,t) in enumerate(ordered):
        running = min(running,max(0.,raw-math.log10(len(ordered)-i)))
        assert abs(t[key]-running)<2e-6, (t,running)


def check_review(county, stations, public, mayor_rows, mayor_valid_col):
    code = county["code"]
    source = next((ROOT/"source").rglob(county["councilSource"]))
    assert source.read_bytes() == (WEB/"sources"/(code+"-council.xls")).read_bytes()
    workbook = load_workbook(ROOT/"work/converted"/(source.stem+".xlsx"),read_only=True,data_only=True)
    council = defaultdict(lambda: [0,0])
    for sheet in workbook:
        rows = iter(sheet.values)
        next(rows)
        c = next(i for i,label in enumerate(next(rows)) if "有效票數" in str(label))
        for r in rows:
            if str(r[2]).isdigit():
                pair = council[int(r[2])]
                pair[0] += int(str(r[c+2]).replace(",",""))
                pair[1] += int(str(r[c+6]).replace(",",""))
    workbook.close()
    def eligible(s):
        return int(str(mayor_rows[s["row"]-1][mayor_valid_col+6]).replace(",",""))
    groups = defaultdict(lambda:[0,0,0])
    for s in stations:
        v = groups[s["district"]]
        v[0] += int(eligible(s)>0)
        v[1] += s["cast"]
        v[2] += eligible(s)
    scored = passed = 0
    for s,row in zip(stations,public):
        terms, t = row[14:16]
        pop, cast = eligible(s), s["cast"]
        cc, ce = council[int(s["id"])]
        n, c, g = groups[s["district"]]
        pc, pg = c-cast, g-pop
        turnout = Fraction(100*(pop*pc-cast*pg),pop*pc) if pop and pg and pc else None
        assert t["peers"]==n-int(pop>0) and [t["peerCast"],t["peerEligible"]]==[pc,pg]
        assert [t["eligible"],t["councilCast"],t["councilEligible"],t["voteGap"]]==[pop,cc,ce,cc-cast]
        assert t["relativeGap"]==(float(turnout) if turnout is not None else None)
        candidate = row[5]
        score = float(turnout)+candidate if turnout is not None and candidate is not None else None
        labels = ["綜合覆核分數達門檻"] if score is not None and score>=60 else []
        for exported,expected in zip(row[16:19],(score,turnout,candidate)):
            assert exported is None if expected is None else math.isclose(exported,float(expected),abs_tol=1e-12)
        scored += int(score is not None)
        passed += bool(labels)
        assert terms==s["priorityReasons"]==labels and s["turnout"]==t
    assert [scored,passed]==[county["summary"][key] for key in ("reviewScored","priority")]
    return [(code,row) for row in public if row[14]]


def main():
    atlas = payload(WEB/"data/overview.js")
    national, ranking, priority, review_ranking = [], [], [], []
    assert len(atlas["counties"]) == 22
    assert atlas["reviewMethod"] == {"threshold":60}
    for county in atlas["counties"]:
        code = county["code"]
        data = json.loads((ROOT/"work/analysis"/(code+".json")).read_text(encoding="utf-8"))
        raw = next((ROOT/"source").rglob(county["source"]))
        assert hashlib.sha256(raw.read_bytes()).hexdigest() == county["sha256"]
        assert raw.read_bytes() == (WEB/"sources"/(code+".xls")).read_bytes()
        workbook = load_workbook(ROOT/"work/converted"/(raw.stem+".xlsx"),read_only=True,data_only=True)
        original = list(workbook.active.values)
        workbook.close()
        stations=data["stations"]
        public=payload(WEB/"data"/(code+".js"))
        if code=="10009":
            assert atlas["yunlinExamples"]=={s[0]:s for s in public if s[0] in ("206","507")}
        assert len(stations)==len(public)==county["summary"]["count"]
        assert data["summary"]==county["summary"]
        districts=defaultdict(list)
        for s in stations:
            if s["valid"]: districts[s["district"]].append(s)
        n_candidates=len(county["candidates"])
        priority.extend(check_review(county,stations,public,original,3+n_candidates))
        review_ranking.extend((code,s) for s in public if s[16] is not None)
        assert [original[2][3+c].splitlines()[1] for c in range(n_candidates)]==county["candidates"]
        county_tests, flagged = [], []
        for s,visible in zip(stations,public):
            rawrow=original[s["row"]-1]
            vals=[int(str(x).replace(",","")) for x in rawrow[3:6+n_candidates]]
            assert vals==s["votes"]+[s["valid"],s["invalid"],s["cast"]]
            assert visible[0:4]==[s["id"],s["district"],s["village"],s["valid"]]
            assert visible[10:13]==[s["invalid"],s["cast"],s["votes"]]
            scores=[]
            others=[j for j in districts[s["district"]] if j is not s]
            for c,t in enumerate(s["tests"]):
                ref=others
                scope="district"
                if len(ref)<2 or all(j["votes"][c]==0 for j in ref) or all(j["votes"][c]==j["valid"] for j in ref):
                    ref=[j for j in stations if j is not s and j["valid"]]
                    scope="county"
                rates=[j["votes"][c]/j["valid"] for j in ref]
                mu=math.fsum(rates)/len(rates)
                h=math.fsum(1/j["valid"] for j in ref)/len(ref)
                variance=math.fsum((x-mu)**2 for x in rates)/(len(ref)-1)
                rho=max(0.,(variance/(mu*(1-mu))-h)/(1-h))
                assert t["scope"]==scope and t["peers"]==len(ref)
                assert math.isclose(mu,t["mean"],abs_tol=1e-13) and math.isclose(rho,t["rho"],abs_tol=1e-11)
                value=independent_score(s["valid"],s["votes"][c],mu,rho)
                assert abs(value-t["score"])<2e-6,(code,s["id"],c,value,t["score"])
                scores.append(value)
                county_tests.append((value,t))
            best=max(scores)
            assert abs(visible[5]-best)<2e-6 and abs(scores[visible[4]]-best)<2e-6
            assert visible[7]==s["votes"][visible[4]] and visible[8]==s["tests"][visible[4]]["mean"]
            assert visible[6]==s["tests"][visible[4]]["adjScore"]
            ranking.append((best,code,s["id"]))
            if best>5.33: flagged.append(s)
        assert all(public[i][5]>=public[i+1][5] for i in range(len(public)-1))
        check_holm(county_tests,"countyAdjScore")
        national+=county_tests
        stats=county["summary"]
        assert stats["flagged"]==len(flagged)
        assert stats["significant"]==sum(row[6]>=-math.log10(.05) for row in public)
        assert all(stats[key]==sum(s[source] for s in flagged) for key,source in
                   [("flagCast","cast"),("flagValid","valid"),("flagInvalid","invalid")])
        totals=[sum(s["votes"][c] for s in stations) for c in range(n_candidates)]
        order=sorted(range(n_candidates),key=lambda c:-totals[c])
        assert totals==stats["totals"] and stats["margin"]==totals[order[0]]-totals[order[1]]
        possible=False
        for entry in stats["impacts"]:
            c=entry["candidate"]
            base=totals.copy()
            for s in flagged:
                for i,k in enumerate(s["votes"]): base[i]-=k
                base[c]+=s["cast"]
            after=base[order[0]]-base[c]
            assert entry["gap"]-after==entry["maxSwing"]
            assert entry["possible"]==bool(flagged and after<=0)
            possible|=entry["possible"]
        assert stats["review"]==possible
    check_holm(national,"adjScore")
    assert atlas["tests"]==len(national)
    assert atlas["priority"]==[list(item) for item in sorted(priority,key=lambda item:(-item[1][16],item[0],int(item[1][0])))]
    assert atlas["reviewTop"]==[list(item) for item in sorted(review_ranking,key=lambda item:(-item[1][16],item[0],int(item[1][0])))[:10]]
    assert [(code,id) for _,code,id in sorted(ranking,reverse=True)[:10]]==[(c,s[0]) for c,s in atlas["top"]]
    print(f"Verified {len(ranking):,} stations, {len(national):,} candidate probabilities, 22 county reconciliations, both Holm families, national top ten, and every vote-margin bound.")


if __name__=="__main__":
    main()
