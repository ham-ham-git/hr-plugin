#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""헤드리스 브라우저(playwright)로 생성된 대시보드를 점검한다.

사용: python smoke_test.py --dir <output/YYYYMM> [--shots <스크린샷 폴더>]
점검 항목: 콘솔 오류 없음, 5개 패널, 필터 연동, 점수 고정, 메모 저장·내보내기·불러오기, 공유본 식별정보 없음.
"""
import argparse, json, re, sys, tempfile
from pathlib import Path
from playwright.sync_api import sync_playwright

ap = argparse.ArgumentParser()
ap.add_argument("--channel", choices=["chrome","msedge"])
ap.add_argument("--dir", required=True)
ap.add_argument("--shots")
ap.add_argument("--result-only", action="store_true", help="원본 없이 생성한 결과 점검")
a = ap.parse_args()
d = Path(a.dir).resolve()
shots = Path(a.shots) if a.shots else None
if shots:
    shots.mkdir(parents=True, exist_ok=True)
fails = []


def check(cond, msg):
    print(("PASS " if cond else "FAIL ") + msg)
    if not cond:
        fails.append(msg)


def num(t):
    m = re.search(r"\d+", t or "")
    return int(m[0]) if m else None


with sync_playwright() as p:
    b = p.chromium.launch(channel=a.channel)
    for fn in ["dashboard.html", "dashboard_share.html"]:
        share = "share" in fn
        ctx = b.new_context(viewport={"width": 1400, "height": 900}, accept_downloads=True)
        pg = ctx.new_page()
        errs = []
        pg.on("pageerror", lambda e: errs.append(str(e)))
        pg.on("console", lambda m: errs.append(m.text) if m.type == "error" else None)
        pg.goto((d / fn).as_uri())
        tag = f"[{fn}] "
        check(not errs, tag + f"콘솔·페이지 오류 없음 {errs[:2]}")
        check(all(pg.locator(f"#p{i}").count() == 1 for i in range(1, 6)), tag + "5개 패널 존재")
        check(pg.locator("#p5d").get_attribute("open") is None, tag + "상세 분석 기본 접힘")
        cards = pg.locator("#p1b .card").all_inner_texts()
        if a.result_only:
            check(any("원본" in t for t in pg.locator("#p2b .reason").all_inner_texts()), tag + "직원 목록 비표시 사유 문구")
            check(pg.locator("#p4b .reason").count() == 1, tag + "추이 비표시 사유 문구")
            check(pg.locator("#fQ").is_disabled(), tag + "원본 없을 때 검색 비활성")
            pg.select_option("#fDept", index=1)
            check(pg.locator("#p3b tbody tr").count() >= 1, tag + "부서 필터가 조직 패널에 적용")
            if shots: pg.screenshot(path=str(shots / (fn[:-5] + "_resultonly.png")), full_page=True)
            ctx.close(); continue
        total_card = [t for t in cards if t.startswith("총인원")][0]
        check(num(total_card) == 186, tag + "총인원 186")
        g = {t.split("\n")[0]: num(t.split("\n")[1]) for t in cards if "위험 등급" in t.split("\n")[0]}
        check(g.get("위험 등급 · 상") == 24 and g.get("위험 등급 · 중") == 24 and g.get("위험 등급 · 하") == 138, tag + f"등급별 인원 24/24/138 {g}")
        # 점수 고정: 첫 행의 순위·점수, 부서 필터 전후 동일
        first_unit = pg.locator("#p2b tr.row").first.locator("td").nth(2).inner_text()
        before = pg.locator("#p2b tr.row").first.locator("td").first.inner_text()
        pg.select_option("#fDept", first_unit)
        after = pg.locator("#p2b tr.row").first.locator("td").first.inner_text()
        n_dept = num([t for t in pg.locator("#p1b .card").all_inner_texts() if t.startswith("총인원")][0])
        check(0 < n_dept < 186, tag + f"부서 필터 → 요약 연동({first_unit} {n_dept}명)")
        check(before == after, tag + "필터 전후 순위·점수 동일")
        check(all(first_unit in t for t in [pg.locator("#p3b tbody tr").first.inner_text()]) and pg.locator("#p3b .heat tbody tr").count() == 1, tag + "부서 필터 → 조직 패널 연동")
        pg.select_option("#fGrade", "상")
        gs = {t.split("\n")[0]: num(t.split("\n")[1]) for t in pg.locator("#p1b .card").all_inner_texts() if "위험 등급" in t.split("\n")[0]}
        check(gs.get("위험 등급 · 중") == 0 and gs.get("위험 등급 · 하") == 0, tag + "등급 필터 → 요약 연동")
        check(pg.locator("#p4b svg path").count() >= 1, tag + "추이 차트 선 표시")
        pg.click("#fReset")
        check(num([t for t in pg.locator("#p1b .card").all_inner_texts() if t.startswith("총인원")][0]) == 186, tag + "필터 초기화")
        # 추이 제외 구간 사유
        check("제외 구간" in pg.locator("#p4b").inner_text(), tag + "추이 제외 구간 사유 표시")
        # 빈칸 대신 사유
        check("첫 평가" in pg.locator("#p2b").inner_text(), tag + "비교 불가 값에 사유 표시")
        if share:
            html = (d / fn).read_text(encoding="utf-8")
            mp = json.loads((d / "internal" / "pseudonym_map.json").read_text(encoding="utf-8"))["map"]
            leaked = [v for v in mp.values() if v["employee_id"] in html or v["name"] in html]
            check(not leaked, tag + "이름·사번 없음")
            check(pg.locator("#fStatus").is_disabled(), tag + "확인 상태 필터 비활성(사유 표시)")
            check(pg.locator("#p2b input.in").count() == 0, tag + "메모 입력 없음")
            pg.fill("#fQ", "E001"); pg.wait_for_timeout(400)
            check(pg.locator("#p2b tr.row").count() == 1, tag + "가명 ID 검색")
            if shots: pg.screenshot(path=str(shots / "share.png"), full_page=True)
        else:
            mp = json.loads((d / "internal" / "pseudonym_map.json").read_text(encoding="utf-8"))["map"]
            pid, v = next(iter(mp.items()))
            pg.fill("#fQ", v["name"]); pg.wait_for_timeout(400)
            check(pg.locator("#p2b tr.row").count() == 1, tag + "이름 검색")
            pg.fill("#fQ", v["employee_id"]); pg.wait_for_timeout(400)
            check(pg.locator("#p2b tr.row").count() == 1, tag + "사번 검색")
            pg.fill("#fQ", ""); pg.wait_for_timeout(400)
            pg.click("#fReset")
            # 메모
            pg.locator("#p2b tr.row").first.locator('select[data-k="status"]').select_option("면담 예정")
            pg.locator("#p2b tr.row").first.locator('input[data-k="owner"]').fill("김담당")
            pg.locator("#p2b tr.row").first.locator('input[data-k="owner"]').dispatch_event("change")
            pg.locator("#p2b tr.row").first.locator('input[data-k="next"]').fill("2020-01-01")
            pg.locator("#p2b tr.row").first.locator('input[data-k="next"]').dispatch_event("change")
            check("기한 경과" in pg.locator("#p2b").inner_text(), tag + "차기 확인일 경과 강조")
            pg.select_option("#fStatus", "면담 예정")
            check(pg.locator("#p2b tr.row").count() == 1, tag + "확인 상태 필터 연동")
            check(num([t for t in pg.locator("#p1b .card").all_inner_texts() if t.startswith("총인원")][0]) == 1, tag + "확인 상태 필터 → 요약 연동")
            with pg.expect_download() as dl:
                pg.click("#btnExport")
            path = dl.value.path()
            data = json.loads(Path(path).read_text(encoding="utf-8"))
            check(list(data["memos"].values())[0]["owner"] == "김담당", tag + "메모 JSON 내보내기")
            check(not any(x in json.dumps(data, ensure_ascii=False) for x in [v["name"], v["employee_id"]]), tag + "내보낸 JSON에 이름·사번 없음")
            pg.reload()
            pg.select_option("#fStatus", "면담 예정")
            check(pg.locator("#p2b tr.row").count() == 1, tag + "새로고침 후에도 로컬 저장 유지")
            # 불러오기 충돌 → 모달
            data["memos"][next(iter(data["memos"]))]["owner"] = "박다른"
            tmp = Path(tempfile.mkdtemp()) / "m.json"; tmp.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")
            pg.set_input_files("#fileImport", str(tmp))
            pg.wait_for_selector("#modal:not([hidden])")
            pg.click("text=덮어쓰기")
            check(pg.locator("#p2b tr.row").first.locator('input[data-k="owner"]').input_value() == "박다른", tag + "불러오기 충돌 → 덮어쓰기")
            if shots: pg.screenshot(path=str(shots / "internal.png"), full_page=True)
        ctx.close()
    b.close()
print("\n실패 %d건" % len(fails))
sys.exit(1 if fails else 0)

