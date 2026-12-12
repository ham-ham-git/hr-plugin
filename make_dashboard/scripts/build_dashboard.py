#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""make_dashboard: hr-risk 결과 엑셀(+원본 인사데이터)로 단일 HTML 대시보드를 만든다.

사용:
  python build_dashboard.py --result 퇴직위험_결과_202605.xlsx [--raw 인사데이터.xlsx] [--out 출력폴더] [--force]

산출물(<out>/YYYYMM/):
  dashboard.html          HR 내부용 (이름·사번 표시, HR 메모 기능)
  dashboard_share.html    공유용 (가명 E001 형식, 읽기 전용)
  internal/pseudonym_map.json   원본 인사데이터가 있을 때만 생성, 공유 금지

필요 패키지: openpyxl (표준 라이브러리 외 유일한 의존성)
"""
import argparse
import json
import re
import sys
import webbrowser
from datetime import date, datetime
from pathlib import Path

try:
    import openpyxl
except ImportError:  # pragma: no cover
    sys.exit("openpyxl이 필요합니다: pip install openpyxl")

SKILL_DIR = Path(__file__).resolve().parent.parent
TEMPLATE = SKILL_DIR / "templates" / "dashboard_template.html"
DEFAULT_OUT = SKILL_DIR / "output"

RATING = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1}
RATING_INV = {v: k for k, v in RATING.items()}
GRADES = ["상", "중", "하", "산정 보류"]
MIN_UNIT = 10  # 집계 단위 최소 인원 (hr-risk 공개 제한과 동일)

HYPOTHESES = [
    {"signal": "초과근무 증가",
     "obs": "최근 확정 월의 초과근무를 본인의 과거 월별 수준과 비교합니다.",
     "counter": "팀 전체가 같이 늘어난 성수기 증가분은 팀 평균 변화를 빼서 제외합니다. 일시적 프로젝트일 수 있습니다."},
    {"signal": "평가 변화",
     "obs": "기준일까지 확정된 비교 가능한 평가의 변화를 봅니다.",
     "counter": "첫 평가이거나 척도가 달라졌으면 변화 판단을 보류합니다. 평가자 기준 변화는 알 수 없습니다."},
    {"signal": "근속기간",
     "obs": "기준일과 입사일의 차이로 구간을 나눕니다.",
     "counter": "구간별 실제 퇴사율이 입사 시기·조직에 따라 다른지는 과거 월 자료가 있어야 검증할 수 있습니다."},
]


# ---------------------------------------------------------------- 공통 유틸
def s(v):
    return None if v is None else str(v).strip()


def to_date(v):
    if isinstance(v, datetime):
        return v.date()
    if isinstance(v, date):
        return v
    if v is None:
        return None
    m = re.match(r"(\d{4})[-./](\d{1,2})[-./](\d{1,2})", str(v).strip())
    return date(int(m[1]), int(m[2]), int(m[3])) if m else None


def month_str(v):
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m")
    t = s(v)
    if not t:
        return None
    m = re.match(r"(\d{4})[-./]?(\d{1,2})", t)
    return f"{m[1]}-{int(m[2]):02d}" if m else None


def num(v):
    try:
        return float(v)
    except (TypeError, ValueError):
        return None


def mean(xs):
    xs = [x for x in xs if x is not None]
    return sum(xs) / len(xs) if xs else None


def r1(x):
    return None if x is None else round(x, 1)


def sheet_records(ws):
    it = ws.iter_rows(values_only=True)
    header = next(it, None)
    if not header:
        return []
    cols = [s(h) or "" for h in header]
    out = []
    for row in it:
        if all(v is None for v in row):
            continue
        out.append(dict(zip(cols, row)))
    return out


def find_sheet(wb, required):
    for ws in wb.worksheets:
        first = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), None)
        if first and set(required) <= {s(c) for c in first if c is not None}:
            return ws
    return None


# ---------------------------------------------------------------- 결과 엑셀 읽기
def table_from(ws, must):
    rows = list(ws.iter_rows(values_only=True))
    for i, r in enumerate(rows):
        cells = [s(c) or "" for c in r]
        if all(any(c == m for c in cells) for m in must):
            out = []
            for rr in rows[i + 1:]:
                first = s(rr[0]) if rr else None
                if not first or first.startswith("합계"):
                    break
                out.append(dict(zip(cells, rr)))
            return cells, out
    return None, []


def pick(rec, key):
    for h, v in rec.items():
        if key in h:
            return v
    return None


def read_result(path):
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb["월간 요약"] if "월간 요약" in wb.sheetnames else wb.worksheets[0]
    top, sections, lines = {}, {}, []
    title = notice = None
    cur = None
    seen_kv = False
    for row in ws.iter_rows(values_only=True):
        a = s(row[0]) if len(row) > 0 else None
        b = s(row[1]) if len(row) > 1 else None
        if not a and not b:
            continue
        if a and not b:
            if re.match(r"^\d+\.\s", a):
                lines.append(re.sub(r"^\d+\.\s*", "", a))
                continue
            if not seen_kv:
                if title is None:
                    title = a
                else:
                    notice = a
                continue
            cur = a
            sections[cur] = []
            continue
        seen_kv = True
        (top.__setitem__(a, b) if cur is None else sections[cur].append((a, b)))
    res = {"title": title, "notice": notice, "top": top, "sections": sections, "lines": lines}

    # 개인 시트(패턴 표), 조직 시트
    res["patterns"] = []
    res["org"] = []
    for sh in wb.worksheets:
        if "개인" in sh.title:
            hdr, recs = table_from(sh, ["위험 등급", "인원"])
            for r in recs:
                res["patterns"].append({
                    "grade": s(pick(r, "위험 등급")), "pattern": s(pick(r, "관찰 근거")) or s(pick(r, "구분")),
                    "n": pick(r, "인원"), "limit": s(pick(r, "해석 한계")), "ask": s(pick(r, "HR 확인"))})
        elif "조직" in sh.title:
            hdr, recs = table_from(sh, ["집계 단위"])
            for r in recs:
                res["org"].append({
                    "unit": s(pick(r, "집계 단위")), "n": pick(r, "대상 후보자"),
                    "ograde": s(pick(r, "조직 등급")), "band": s(pick(r, "상 비중")),
                    "inc": pick(r, "초과근무 증가"), "inc_ok": pick(r, "초과근무 판단"),
                    "dn": pick(r, "평가 하락"), "dn_ok": pick(r, "평가 판단"),
                    "ot_mean": pick(r, "초과근무 평균 변화"), "tenure": pick(r, "평균 근속"),
                    "rate": s(pick(r, "예상 퇴사율")), "basis": s(pick(r, "주요 근거")),
                    "action": s(pick(r, "팀 조치"))})
    return res


def sec(res, *keys):
    for name, items in res["sections"].items():
        if any(k in name for k in keys):
            return items
    return []


def parse_base(res):
    d = to_date(res["top"].get("기준일"))
    if d:
        return d
    sys.exit("결과 엑셀의 '월간 요약' 시트에서 기준일을 읽지 못했습니다.")


def parse_counts(res):
    t = res["top"].get("개인 등급별 인원", "")
    out = {}
    for g in ["상", "중", "하", "산정 보류"]:
        m = re.search(rf"{g}\s*(\d+)\s*명", t)
        out[g] = int(m[1]) if m else None
    return out


def parse_cfg(res):
    """결과 엑셀의 '임시 기준' 항목에서 점수·경계를 읽는다. 읽지 못하면 None(등급 산정 보류)."""
    crit = dict(sec(res, "기준"))
    sc = re.search(r"초과근무 증가\s*(\d+)점.*?평가 하락\s*(\d+)점.*?근속[^점]*?(\d+)점", crit.get("개인 점수", ""))
    gr = re.search(r"상:\s*(\d+)점 이상.*?중:\s*(\d+)점", crit.get("개인 등급 경계", ""))
    og = re.search(r"(\d+)%\s*이상이면 상.*?(\d+)%\s*이상이면 중", crit.get("조직 등급 경계", ""))
    ver = dict(sec(res, "버전"))
    th = re.search(r"([+-]?\d+(?:\.\d+)?)\s*시간", ver.get("신호 정의", ""))
    cfg = {"threshold": float(th[1].lstrip("+")) if th else 2.0}
    if sc and gr:
        cfg.update(w_ot=int(sc[1]), w_rt=int(sc[2]), w_tn=int(sc[3]), top=int(gr[1]), mid=int(gr[2]))
    else:
        cfg["no_grade"] = True
    if og:
        cfg["org_top"], cfg["org_mid"] = int(og[1]) / 100, int(og[2]) / 100
    return cfg


def parse_yyyymm(res, result_path, base):
    m = re.search(r"(20\d{2})[-_.]?(0[1-9]|1[0-2])", Path(result_path).stem)
    if m:
        return f"{m[1]}{m[2]}"
    m = re.search(r"(20\d{2})\s*년\s*(\d{1,2})\s*월", res.get("title") or "")
    if m:
        return f"{m[1]}{int(m[2]):02d}"
    y, mo = (base.year, base.month + 1) if base.month < 12 else (base.year + 1, 1)
    return f"{y}{mo:02d}"


# ---------------------------------------------------------------- 원본 인사데이터 계산
def tenure_band(y):
    return "1년 미만" if y < 1 else "1~2년" if y < 2 else "2~3년" if y < 3 else "3~5년" if y < 5 else "5년 이상"


def unit_labels(emps):
    """팀 10명 미만은 같은 본부끼리 합산한다. 예: 인사·재무·총무 -> 경영지원(인사·재무·총무)."""
    cnt, div = {}, {}
    for e in emps:
        cnt[e["team"]] = cnt.get(e["team"], 0) + 1
        div.setdefault(e["team"], e["division"] or "기타")
    small = {}
    for t, n in cnt.items():
        if n < MIN_UNIT:
            small.setdefault(div[t], []).append(t)
    label = {t: t for t in cnt}
    for d, teams in small.items():
        if len(teams) >= 2:
            short = lambda x: re.sub(r"(본부|팀)$", "", x)
            lab = f"{short(d)}({'·'.join(short(t) for t in sorted(teams))})"
            for t in teams:
                label[t] = lab
    return label


def check_same_month(wb, recs, base):
    """원본의 기준일이 결과 엑셀 기준일과 다르면 생성하지 않고 멈춘다(우회 옵션 없음).
    확인할 수 있는 기준일이 하나도 없으면 False를 돌려주고, 호출한 쪽이 화면에 경고를 남긴다."""
    found = {}
    asof = {to_date(r.get("as_of")) for r in recs if r.get("as_of") is not None} - {None}
    if asof:
        found["직원 시트 as_of 열"] = sorted(asof)
    if "개요" in wb.sheetnames:
        for row in wb["개요"].iter_rows(values_only=True):
            if row and s(row[0]) == "기준일" and to_date(row[1]):
                found["개요 시트 기준일"] = [to_date(row[1])]
    bad = {k: v for k, v in found.items() if any(d != base for d in v)}
    if bad:
        msg = ["기준일 불일치로 대시보드를 만들지 않았습니다.", f"  결과 엑셀 기준일: {base}"]
        msg += [f"  원본 인사데이터 기준일: {', '.join(map(str, v))} ({k})" for k, v in bad.items()]
        msg.append("같은 달 자료끼리 다시 지정해 주세요. 다른 달 자료는 섞지 않습니다.")
        print("\n".join(msg), file=sys.stderr)
        sys.exit(2)
    return bool(found)


def compute_rows(raw_path, base, cfg, notes, force):
    wb = openpyxl.load_workbook(raw_path, data_only=True)
    ews = find_sheet(wb, ["employee_id", "org_unit_name", "hire_date"])
    if ews is None:
        sys.exit("원본에서 직원 시트(employee_id, org_unit_name, hire_date 열)를 찾지 못했습니다.")
    recs = sheet_records(ews)
    if not check_same_month(wb, recs, base):
        notes["date_unverified"] = True
    emps = []
    for r in recs:
        eid, hire = s(r.get("employee_id")), to_date(r.get("hire_date"))
        if not eid or not hire or hire > base or "퇴" in (s(r.get("employment_status")) or ""):
            continue
        emps.append({"eid": eid, "name": s(r.get("name")) or eid, "team": s(r.get("org_unit_name")) or "미지정",
                     "division": s(r.get("division_name")), "hire": hire})
    lab = unit_labels(emps)
    bmonth = base.strftime("%Y-%m")

    # --- 근태: 기준월 이전 확정 월만 사용
    months, ot_by = [], {}
    aws = find_sheet(wb, ["employee_id", "pay_month", "overtime_hours"])
    if aws is None:
        notes["ot"] = "원본에 근태 시트(employee_id, pay_month, overtime_hours)가 없어 초과근무를 계산할 수 없음"
    else:
        allm = set()
        for r in sheet_records(aws):
            m, h = month_str(r.get("pay_month")), num(r.get("overtime_hours"))
            if m is None:
                continue
            allm.add(m)
            if h is not None and m < bmonth:
                ot_by.setdefault(s(r.get("employee_id")), {})[m] = h
        months = sorted(m for m in allm if m < bmonth)
        excl = sorted(m for m in allm if m >= bmonth)
        if excl:
            notes["trend_excluded"] = (f"{excl[0]}" + (f"~{excl[-1]}" if len(excl) > 1 else "") +
                                       ": 기준일 이후이거나 확정 시점을 알 수 없는 월이라 제외")
    recent, basem = months[-3:], months[:-3]

    # --- 평가: 기준일까지 확정된 주기만
    cur_c = prev_c = None
    rt_by = {}
    rws = find_sheet(wb, ["employee_id", "cycle_id", "final_rating", "finalized_at"])
    if rws is None:
        notes["rt"] = "원본에 평가 시트(employee_id, cycle_id, final_rating, finalized_at)가 없어 평가 변화를 계산할 수 없음"
    else:
        ok_rows, late = [], set()
        for r in sheet_records(rws):
            fd = to_date(r.get("finalized_at"))
            st = s(r.get("status"))
            if st and "확정" not in st:
                continue
            if fd is None:
                continue
            if fd <= base:
                ok_rows.append(r)
            else:
                late.add(s(r.get("cycle_id")))
        cycles = sorted({s(r.get("cycle_id")) for r in ok_rows})
        if late:
            notes["rt_excluded"] = f"평가 주기 {', '.join(sorted(late))}: 기준일 이후 확정이라 제외"
        if cycles:
            cur_c = cycles[-1]
            prev_c = cycles[-2] if len(cycles) > 1 else None
            for r in ok_rows:
                v = s(r.get("final_rating"))
                val = RATING.get(v.upper()) if v else None
                if val is None:
                    val = num(v)
                rt_by.setdefault(s(r.get("employee_id")), {})[s(r.get("cycle_id"))] = val

    # --- 인상률
    cp_by = {}
    cws = find_sheet(wb, ["employee_id", "effective_from", "change_pct"])
    if cws is None:
        notes["cp"] = "원본에 인상 이력 시트(employee_id, effective_from, change_pct)가 없어 인상률을 표시할 수 없음"
    else:
        for r in sheet_records(cws):
            ef, p = to_date(r.get("effective_from")), num(r.get("change_pct"))
            ra = to_date(r.get("recorded_at"))
            if ef is None or p is None or ef > base or (ra and ra > base):
                continue
            k = s(r.get("employee_id"))
            if k not in cp_by or ef > cp_by[k][0]:
                cp_by[k] = (ef, p)

    # --- 개인 지표
    rows = []
    for e in emps:
        h = ot_by.get(e["eid"], {})
        rv = [h[m] for m in recent if m in h]
        bv = [h[m] for m in basem if m in h]
        o = {"st": "보류", "recent": None, "base": None, "delta": None, "rel": None, "reason": None}
        if "ot" in notes:
            o["reason"] = "원본 근태가 없어 표시 불가"
        elif len(recent) >= 2 and len(rv) >= 2 and len(bv) >= 4:
            o.update(recent=mean(rv), base=mean(bv), delta=mean(rv) - mean(bv), st="계산")
        else:
            o["reason"] = f"비교 월 부족(최근 {len(rv)}개월·기준 {len(bv)}개월) — 0시간으로 대체하지 않음"
        rows.append({"e": e, "o": o})
    byteam = {}
    for x in rows:
        if x["o"]["st"] == "계산":
            byteam.setdefault(x["e"]["team"], []).append(x["o"]["delta"])
    for x in rows:
        o = x["o"]
        if o["st"] == "계산":
            o["rel"] = o["delta"] - mean(byteam[x["e"]["team"]])
            o["st"] = "증가" if o["rel"] >= cfg["threshold"] else "감소" if o["rel"] <= -cfg["threshold"] else "유사"

    out = []
    for x in rows:
        e, o = x["e"], x["o"]
        rr = rt_by.get(e["eid"], {})
        cur, prev = rr.get(cur_c), rr.get(prev_c) if prev_c else None
        t = {"st": "보류", "cur": None, "prev": None, "reason": None}
        if "rt" in notes:
            t["reason"] = "원본 평가가 없어 표시 불가"
        elif cur is None:
            t["reason"] = "기준일까지 확정된 평가 없음"
        elif prev is None:
            t.update(cur=cur, reason="직전 평가 없음(첫 평가) — 변화 비교 불가")
        else:
            t.update(cur=cur, prev=prev, st="하락" if cur < prev else "상승" if cur > prev else "유지")
        cp = cp_by.get(e["eid"])
        c = {"pct": cp[1] if cp else None,
             "reason": None if cp else (notes.get("cp") or "원본에 인상 이력 없음")}
        yrs = (base - e["hire"]).days / 365.25
        tb = tenure_band(yrs)
        score = grade = None
        if cfg.get("no_grade"):
            grade = "산정 보류"
        else:
            score = (cfg["w_ot"] if o["st"] == "증가" else 0) + (cfg["w_rt"] if t["st"] == "하락" else 0) + \
                    (cfg["w_tn"] if tb in ("1~2년", "2~3년") else 0)
            grade = "상" if score >= cfg["top"] else "중" if score == cfg["mid"] else "하"
        why = []
        if o["st"] == "증가":
            why.append(f"초과근무 증가 (팀 변화 제외 +{o['rel']:.1f}시간/월)")
        if t["st"] == "하락":
            why.append(f"평가 하락 ({RATING_INV.get(int(t['prev']), t['prev'])}→{RATING_INV.get(int(t['cur']), t['cur'])})")
        if tb in ("1~2년", "2~3년"):
            why.append("근속 1~3년")
        if not why:
            why.append("해당 신호 없음")
        held = [n for n, v in (("초과근무", o), ("평가", t)) if v["st"] == "보류"]
        hh = ot_by.get(e["eid"], {})
        out.append({"e": e, "unit": lab[e["team"]], "team": e["team"], "o": o, "t": t, "c": c, "tb": tb,
                    "yrs": yrs, "score": score, "grade": grade, "why": why, "held": held,
                    "ots": [hh.get(m) for m in months]})
    return out, months, recent, basem, cur_c, prev_c


def finalize(out, months, base, cfg):
    # 순위: 점수 내림차순, 동점은 같은 순위
    scored = sorted([x["score"] for x in out if x["score"] is not None], reverse=True)
    for x in out:
        x["rank"] = (1 + sum(1 for v in scored if v > x["score"])) if x["score"] is not None else None
    out.sort(key=lambda x: (-(x["score"] if x["score"] is not None else -1),
                            -(x["o"]["rel"] if x["o"]["rel"] is not None else -99), x["e"]["eid"]))
    ids = sorted(x["e"]["eid"] for x in out)
    w = max(3, len(str(len(ids))))
    pid = {eid: f"E{i + 1:0{w}d}" for i, eid in enumerate(ids)}
    oks = [x for x in out if x["o"]["recent"] is not None]
    cur = [x["t"]["cur"] for x in out if x["t"]["cur"] is not None]
    cps = [x["c"]["pct"] for x in out if x["c"]["pct"] is not None]
    comp = {"ot": r1(mean([x["o"]["recent"] for x in oks])),
            "rt": round(mean(cur), 2) if cur else None,
            "rt_label": RATING_INV.get(round(mean(cur))) if cur else None,
            "cp": r1(mean(cps))}
    units = {}
    for u in sorted({x["unit"] for x in out}):
        g = [x for x in out if x["unit"] == u]
        cu = [x["t"]["cur"] for x in g if x["t"]["cur"] is not None]
        units[u] = {"n": len(g), "ot": r1(mean([x["o"]["recent"] for x in g if x["o"]["recent"] is not None])),
                    "rt": round(mean(cu), 2) if cu else None,
                    "cp": r1(mean([x["c"]["pct"] for x in g if x["c"]["pct"] is not None]))}
    return pid, comp, units


def row_payload(x, pid, share):
    ten = round(round(x["yrs"] * 2) / 2, 1) if share else round(x["yrs"], 2)
    d = {"pid": pid, "unit": x["unit"], "grade": x["grade"], "score": x["score"], "rank": x["rank"],
         "ot": {"st": x["o"]["st"], "recent": r1(x["o"]["recent"]), "base": r1(x["o"]["base"]),
                "delta": r1(x["o"]["delta"]), "rel": r1(x["o"]["rel"]), "reason": x["o"]["reason"]},
         "rt": {"st": x["t"]["st"], "cur": x["t"]["cur"], "prev": x["t"]["prev"], "reason": x["t"]["reason"],
                "cur_l": RATING_INV.get(int(x["t"]["cur"])) if x["t"]["cur"] is not None else None,
                "prev_l": RATING_INV.get(int(x["t"]["prev"])) if x["t"]["prev"] is not None else None},
         "cp": {"pct": r1(x["c"]["pct"]), "reason": x["c"]["reason"]},
         "tb": x["tb"], "ten": ten, "why": x["why"], "held": x["held"],
         "ots": [r1(v) for v in x["ots"]]}
    if not share:
        d["name"], d["eid"] = x["e"]["name"], x["e"]["eid"]
    return d


# ---------------------------------------------------------------- 조립
def build(args):
    res = read_result(args.result)
    base = parse_base(res)
    yyyymm = parse_yyyymm(res, args.result, base)
    cfg = parse_cfg(res)
    counts = parse_counts(res)
    notes, warnings = {}, []
    total_txt = res["top"].get("대상 인원", "")
    m = re.search(r"(\d+)\s*명", total_txt)
    total = int(m[1]) if m else None

    payload_rows, months, comp, units = [], [], None, {}
    pid_map, built = {}, None
    if args.raw:
        rows, months, recent, basem, cur_c, prev_c = compute_rows(args.raw, base, cfg, notes, args.force)
        pid, comp, units = finalize(rows, months, base, cfg)
        calc = {g: sum(1 for x in rows if x["grade"] == g) for g in GRADES}
        mism = []
        if total is not None and total != len(rows):
            mism.append(f"대상 인원 결과 {total}명 ≠ 원본 {len(rows)}명")
        for g in GRADES:
            if counts.get(g) is not None and counts[g] != calc[g]:
                mism.append(f"{g} 결과 {counts[g]}명 ≠ 원본 계산 {calc[g]}명")
        for org in res["org"]:
            if isinstance(org["n"], int):
                n = sum(row["unit"] == org["unit"] for row in rows)
                if n != org["n"]:
                    mism.append(f"{org['unit']} 인원 불일치 ({n}명)")
        if mism:
            msg = "결과 엑셀과 원본 계산이 일치하지 않습니다: " + "; ".join(mism)
            if not args.force:
                sys.exit(msg + "\n같은 달 자료인지 확인하세요 (무시하려면 --force).")
            warnings.append(msg)
        if notes.pop("date_unverified", None):
            warnings.append("원본 인사데이터에서 기준일을 찾지 못해 결과 엑셀과 같은 달 자료인지 검증하지 못했습니다. 같은 달 자료인지 직접 확인하세요.")
        built = (rows, pid, recent, basem, cur_c, prev_c)
        for lbl in {x["unit"] for x in rows}:
            if res["org"] and lbl not in {o["unit"] for o in res["org"]}:
                warnings.append(f"집계 단위 '{lbl}'가 결과 엑셀 조직 시트에 없어 조직 등급을 표시하지 못합니다.")
    else:
        notes["rows"] = "원본 인사데이터가 제공되지 않아 직원별 정보를 표시할 수 없음"

    org_fixed = [dict(o) for o in res["org"]]
    meta_common = {
        "yyyymm": yyyymm, "base": base.isoformat(),
        "window": res["top"].get("90일 예측 기간"), "total": total if built is None else len(built[0]),
        "counts": counts, "org_counts": res["top"].get("조직 등급별 단위 수"),
        "org_rate": res["top"].get("조직 예상 퇴사율"), "title": res["title"], "notice": res["notice"],
        "grade_rule_missing": bool(cfg.get("no_grade")), "has_rows": built is not None,
        "notes": notes, "warnings": warnings, "months": months, "comp": comp, "units": units,
        "tenure_note_share": "공유본의 평균 근속은 0.5년 단위로 반올림한 값 기준",
    }
    detail = {
        "lines": res["lines"], "hypotheses": HYPOTHESES,
        "criteria": sec(res, "기준"), "validation": sec(res, "사후"), "limits": sec(res, "누락", "제한"),
        "version": sec(res, "버전"),
    }
    common = {"result_org": org_fixed, "patterns": res["patterns"], "detail": detail}

    def payload(mode):
        share = mode == "share"
        meta = dict(meta_common, mode=mode)
        d = dict(common, meta=meta, rows=[])
        if built:
            d["rows"] = [row_payload(x, built[1][x["e"]["eid"]], share) for x in built[0]]
        return d

    ver = {"internal": "dashboard.html", "share": "dashboard_share.html"}
    tpl = TEMPLATE.read_text(encoding="utf-8")
    outdir = Path(args.out) / yyyymm
    outdir.mkdir(parents=True, exist_ok=True)
    paths = {}
    for mode, fn in ver.items():
        title = f"HR 퇴직 위험 대시보드 · {yyyymm[:4]}-{yyyymm[4:]}" + (" (공유용)" if mode == "share" else "")
        js = json.dumps(payload(mode), ensure_ascii=False, separators=(",", ":"))
        js = js.replace("</", "<\\/").replace("\u2028", "\\u2028").replace("\u2029", "\\u2029")
        html = tpl.replace("__TITLE__", title).replace("__MODE__", mode).replace("__DATA__", js)
        # 자체 점검: 외부 주소 없음
        if re.search(r"https?://", html):
            sys.exit(f"{fn}: 외부 주소(http/https)가 포함되어 중단합니다.")
        if mode == "share" and built:
            for x in built[0]:
                if re.search(rf"(?<!\d){re.escape(x['e']['eid'])}(?!\d)", html) or (len(x["e"]["name"]) >= 2 and x["e"]["name"] in html):
                    sys.exit("공유용 파일에 이름·사번이 남아 있어 중단합니다. 스크립트를 점검하세요.")
        p = outdir / fn
        p.write_text(html, encoding="utf-8")
        paths[mode] = p
    if built:
        mp = outdir / "internal"
        mp.mkdir(exist_ok=True)
        (mp / "pseudonym_map.json").write_text(json.dumps(
            {"주의": "공유 금지 — 가명 ID와 이름·사번의 대응표입니다.", "yyyymm": yyyymm,
             "map": {built[1][x["e"]["eid"]]: {"employee_id": x["e"]["eid"], "name": x["e"]["name"]} for x in built[0]}},
            ensure_ascii=False, indent=1), encoding="utf-8")
    return yyyymm, base, built, paths, warnings, notes, counts


def main():
    ap = argparse.ArgumentParser(description="hr-risk 결과 엑셀로 HTML 대시보드 생성")
    ap.add_argument("--result", required=True, help="퇴직위험_결과_YYYYMM.xlsx (필수)")
    ap.add_argument("--raw", help="같은 달 원본 인사데이터 xlsx (선택, 직원별·추이 패널에 필요)")
    ap.add_argument("--out", default=str(DEFAULT_OUT), help="출력 폴더 (기본: make_dashboard/output)")
    ap.add_argument("--force", action="store_true", help="인원·등급 인원 불일치 경고만 무시하고 진행 (기준일 불일치는 무시할 수 없음)")
    ap.add_argument("--open", action="store_true", help="생성 직후 dashboard.html을 기본 브라우저로 연다")
    args = ap.parse_args()
    if not Path(args.result).exists():
        sys.exit(f"결과 엑셀을 찾을 수 없습니다: {args.result}")
    if args.raw and not Path(args.raw).exists():
        sys.exit(f"원본 인사데이터를 찾을 수 없습니다: {args.raw}")
    yyyymm, base, built, paths, warnings, notes, counts = build(args)
    print(f"기준월 {yyyymm} · 기준일 {base} · 모드: {'전체(원본 포함)' if built else '결과 파일만'}")
    if built:
        print("개인 등급:", {g: sum(1 for x in built[0] if x['grade'] == g) for g in GRADES})
    for k, p in paths.items():
        print(f"  {k:8s} → {p}")
    for w in warnings:
        print("경고:", w)
    for k, v in notes.items():
        print("표시 제한:", v)
    if args.open:
        ok = webbrowser.open(paths["internal"].resolve().as_uri())
        print("브라우저에서 열었습니다." if ok else f"브라우저를 열지 못했습니다. 직접 여세요: {paths['internal']}")


if __name__ == "__main__":
    main()
