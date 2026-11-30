"""제안서에 넣을 품목을 바이어 조건으로 검사하고, 누락 자료 요청서를 만든다.

사용:
  python3 validate.py --buyer buyers/AMLI.json --products P01,P02 [--ship-date 2026-12-15]
                      [--fill-log 출력/xxx.fill_log.json] [--out-dir 출력]

결과 (out-dir):
  <날짜>_<바이어>_검증리포트.md     차단 / 경고 / 참고
  <날짜>_<바이어>_자료요청서.xlsx   담당 영역별로 비어 있는 자료 목록 (담당자가 바로 채울 수 있는 칸 포함)
종료코드: 차단 항목이 있으면 2, 아니면 0
"""
import argparse
import datetime as dt
import json
import os
import re
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from master import DEFAULT_MASTER, ROOT, add_months, blank, load_master, months_between, to_date  # noqa: E402

HANGUL = re.compile(r"[가-힣]")
EN_FIELDS = {"영문명", "한줄소개_EN", "상세설명_EN", "핵심성분_EN", "사용법_EN", "비고_EN", "대량할인조건_EN"}
PRICE_FIELDS = {"국내공급가_KRW", "EXW공급가_KRW", "FOB_1박스_USD", "FOB_1000개_USD", "최저공급가_KRW",
                "MOQ_박스", "대량할인조건_EN"}


def content_volume(text):
    """'30ml * 3ea', '120ml * 2ea + 50ml', 'Toner 120ml + Lotion 120ml + Cream 50ml' → 총 ml/g. 모르면 None."""
    if not text:
        return None
    total, found = 0.0, False
    for part in re.split(r"\+|/", str(text)):
        mo = re.search(r"(\d+(?:\.\d+)?)\s*(ml|g)\b", part, re.I)
        if not mo:
            continue
        v = float(mo.group(1))
        mul = re.search(r"[x*×]\s*(\d+)\s*(ea|개|포)?", part[mo.end():], re.I)
        total += v * (int(mul.group(1)) if mul else 1)
        found = True
    return total if found else None


class Report:
    def __init__(self):
        self.items = {"차단": [], "경고": [], "참고": []}
        self.requests = []

    def add(self, level, code, msg):
        self.items[level].append((code, msg))

    def request(self, code, name, field, why, current=None):
        self.requests.append({"code": code, "name": name, "field": field, "why": why, "current": current})


def owner_for(m, field):
    for o in m["owners"]:
        fields = [f.strip() for f in str(o.get("담당필드") or "").split(",")]
        for f in fields:
            if f == field or (f.endswith("*") and field.startswith(f[:-1])):
                return o
    return {"영역": "미지정", "담당자": "", "이메일": ""}


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--buyer", required=True)
    ap.add_argument("--products", required=True, help="P01,P02,…")
    ap.add_argument("--ship-date", help="예상 출고일 YYYY-MM-DD (기본: 오늘+30일)")
    ap.add_argument("--fill-log")
    ap.add_argument("--master", default=DEFAULT_MASTER)
    ap.add_argument("--out-dir", default=os.path.join(ROOT, "제안서에이전트", "출력"))
    ap.add_argument("--json-out", help="결과를 JSON 으로도 저장 (내부 사이트용)")
    ap.add_argument("--stem", help="결과 파일 이름 앞부분 (기본: 날짜_바이어)")
    a = ap.parse_args()

    m = load_master(a.master)
    buyer = json.load(open(a.buyer, encoding="utf-8"))
    codes = [c.strip() for c in a.products.split(",") if c.strip()]
    ship = to_date(a.ship_date) if a.ship_date else dt.date.today() + dt.timedelta(days=30)
    S = m["settings"]
    rate = S.get("환율_USD_KRW") or 0
    min_ratio = S.get("공급가_최저비율") or 0
    dev_limit = S.get("가격편차_경고") or 0.1
    price_field = buyer.get("price_field")
    lang = buyer.get("language", "ko")
    R = Report()
    stock_lots = []

    # 회사 정보
    for key, col in buyer.get("required_company_fields", []):
        row = m["company"].get(key)
        if not row or blank(row.get(col)):
            R.add("차단", "회사", f"회사정보 '{key}'({col}) 비어 있음")
            R.request("회사", "회사정보", f"{key} ({col})", f"{buyer['name']} 양식 필수")

    for code in codes:
        p = m["products"].get(code)
        pr = m["prices"].get(code, {})
        if not p:
            R.add("차단", code, "기초자료박스에 없는 제품코드")
            continue
        name = p.get("국문명")

        # 1) 필수 항목
        for f in buyer.get("required_product_fields", []):
            src = pr if f in PRICE_FIELDS else p
            if blank(src.get(f)):
                level = "차단" if f in buyer.get("blocking_fields", []) else "경고"
                R.add(level, code, f"{name}: '{f}' 비어 있음")
                R.request(code, name, f, f"{buyer['name']} 양식 필수")
        if price_field and blank(pr.get(price_field)):
            R.add("차단", code, f"{name}: 가격 '{price_field}' 없음")
            R.request(code, name, price_field, "공급가 확정 필요")

        # 2) 영문 칸에 한글
        if lang == "en":
            for f in EN_FIELDS:
                v = p.get(f) if f in p else pr.get(f)
                if isinstance(v, str) and HANGUL.search(v):
                    R.add("경고", code, f"{name}: 영문 칸 '{f}'에 한글이 섞여 있음")
            for f, v in p.items():
                if isinstance(v, str) and "[초안]" in v:
                    R.add("경고", code, f"{name}: '{f}'가 AI 초안 상태 — 담당자 확인 필요")
        for f, v in list(p.items()) + list(pr.items()):
            if f != "비고" and isinstance(v, str) and re.search(r"\bTBC\b|확인 필요", v):
                R.add("경고", code, f"{name}: '{f}'에 확인 안 된 값이 있음 — {v[:60]}")
                R.request(code, name, f, "값 확인 필요", v)

        # 3) 사용기한
        need = buyer.get("min_remaining_shelf_life_months")
        mfg, life = to_date(p.get("최신제조일")), p.get("총사용기한_개월")
        nxt = to_date(p.get("다음생산예정일"))
        if need and mfg and life:
            exp = add_months(mfg, int(life))
            left = months_between(ship, exp)
            if left < need:
                if nxt and months_between(ship, add_months(nxt, int(life))) >= need:
                    R.add("경고", code, f"{name}: 현재 로트(제조 {mfg}) 잔여 {left:.1f}개월 < {need}개월. "
                                         f"신규 생산분({nxt}) 기준으로 기재해야 함")
                else:
                    R.add("차단", code, f"{name}: 출고 {ship} 기준 잔여 사용기한 {left:.1f}개월 < {need}개월 "
                                         f"(제조 {mfg}, {life}개월)")
                    R.request(code, name, "다음생산예정일", f"잔여 사용기한 {need}개월 이상 로트 필요", mfg)
            elif left < need + 3:
                R.add("참고", code, f"{name}: 잔여 {left:.1f}개월 — 출고가 늦어지면 기준({need}개월) 미달 가능")
            if buyer.get("new_production_only") and mfg < dt.date.today() and not nxt:
                stock_lots.append(f"{code}({mfg})")
        elif need:
            R.request(code, name, "최신제조일", "사용기한 확인용", None)

        # 4) 가격 점검
        price = pr.get(price_field) if price_field else None
        retail = p.get("소비자가_KRW")
        if isinstance(price, (int, float)):
            if price_field.endswith("_USD") and rate:
                price_krw = price * rate
            else:
                price_krw = price
            dom = pr.get("국내공급가_KRW")
            if isinstance(dom, (int, float)) and price_krw < dom and price_field != "국내공급가_KRW":
                R.add("경고", code, f"{name}: 제안가 {price_krw:,.0f}원 < 국내 공급가 {dom:,.0f}원")
            if isinstance(retail, (int, float)) and retail and price_krw / retail < min_ratio:
                R.add("경고", code, f"{name}: 소비자가 대비 {price_krw / retail:.0%} — 기준 {min_ratio:.0%} 미만")
            floor = pr.get("최저공급가_KRW")
            if isinstance(floor, (int, float)) and price_krw < floor:
                R.add("차단", code, f"{name}: 최저공급가 {floor:,.0f}원 아래 — 관리자 승인 필요")
            fob = pr.get("FOB_1박스_USD")
            if isinstance(fob, (int, float)) and rate and not price_field.startswith("FOB"):
                fob_krw = fob * rate
                if abs(price_krw - fob_krw) / fob_krw > dev_limit:
                    R.add("참고", code, f"{name}: 해외 FOB 가격표 {fob}달러(≈{fob_krw:,.0f}원)와 "
                                         f"{(price_krw - fob_krw) / fob_krw:+.0%} 차이")
        if pr.get("비고"):
            R.add("참고", code, f"{name}: 가격 비고 — {pr['비고']}")
            if re.search(r"확인 필요|미정", str(pr["비고"])) and price_field:
                R.request(code, name, price_field, "가격 결정 필요 — " + str(pr["비고"])[:80], pr.get(price_field))

        # 5) 박스 무게 상식 검사
        vol = content_volume(p.get("용량"))
        units, kg = p.get("박스입수량"), p.get("박스중량_kg")
        if vol and isinstance(units, (int, float)) and isinstance(kg, (int, float)) and units:
            per = kg * 1000 / units
            if per < vol * 0.9:
                R.add("경고", code, f"{name}: 박스 {kg}kg ÷ {units}개 = 개당 {per:.0f}g < 내용물 {vol:.0f}ml/g. "
                                     f"입수량 또는 무게 확인")

    if stock_lots:
        R.add("경고", "생산", "바이어는 신규 생산분 기준을 요구하는데, 다음 품목은 이미 지난 제조일(재고 로트)만 있음: "
              + ", ".join(stock_lots) + " → 기초자료박스 '다음생산예정일'을 채우면 그 날짜 기준으로 다시 검사")

    # 6) 첨부 자료
    have = {f["구분"]: f for f in m["files"]}
    for kind in buyer.get("required_files", []):
        f = have.get(kind)
        ok = f and str(f.get("보유") or "").strip() in ("있음", "자동", "O", "o")
        if not ok:
            R.add("경고", "자료", f"첨부자료 '{kind}' 준비 안 됨 ({(f or {}).get('보유') or '목록에 없음'})")
            R.request("자료", "첨부파일", kind, f"{buyer['name']} 제출 자료", (f or {}).get("보유"))

    # 7) 채우기 로그
    if a.fill_log and os.path.exists(a.fill_log):
        log = json.load(open(a.fill_log, encoding="utf-8"))
        for x in log.get("validation_violations", []):
            R.add("차단", "양식", f"{x['cell']}: '{x['value']}'는 양식 허용값 {x['allowed']}에 없음")
        for x in log.get("missing", []):
            R.add("경고", "양식", f"{x['cell']}: 빈 칸으로 남음 ({', '.join(x['refs'])})")

    # 요청 중복 제거
    seen, reqs = set(), []
    for r in R.requests:
        k = (r["code"], r["field"])
        if k not in seen:
            seen.add(k)
            reqs.append(r)

    os.makedirs(a.out_dir, exist_ok=True)
    stem = a.stem or f"{dt.date.today():%y%m%d}_{buyer.get('short', buyer['name']).replace(' ', '')}"
    md = [f"# 검증 리포트 — {buyer['name']}", "",
          f"- 품목: {', '.join(codes)}", f"- 예상 출고일: {ship}", f"- 가격 기준: {price_field}",
          f"- 결과: 차단 {len(R.items['차단'])} · 경고 {len(R.items['경고'])} · 참고 {len(R.items['참고'])} · "
          f"자료요청 {len(reqs)}", ""]
    for lv, icon in (("차단", "⛔"), ("경고", "⚠️"), ("참고", "ℹ️")):
        if R.items[lv]:
            md.append(f"## {icon} {lv}")
            md += [f"- [{c}] {msg}" for c, msg in R.items[lv]]
            md.append("")
    md_path = os.path.join(a.out_dir, f"{stem}_검증리포트.md")
    open(md_path, "w", encoding="utf-8").write("\n".join(md))

    req_path = None
    if reqs:
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "자료요청"
        due = dt.date.today() + dt.timedelta(days=3)
        ws.append([f"자료 요청서 — {buyer['name']} 제안서 ({dt.date.today()})  ·  회신 기한 {due}"])
        ws.append(["노란 칸을 채워 회신해 주세요. 입력값은 기초자료박스에 반영됩니다."])
        head = ["No", "담당 영역", "담당자", "제품코드", "제품명", "필요한 항목", "이유", "현재 값", "입력 (여기에)"]
        ws.append(head)
        for i, r in enumerate(sorted(reqs, key=lambda r: (owner_for(m, r["field"])["영역"], r["code"])), 1):
            o = owner_for(m, r["field"]) if r["code"] != "자료" else {"영역": "자료파일", "담당자": ""}
            ws.append([i, o["영역"], o.get("담당자") or "", r["code"], r["name"], r["field"], r["why"],
                       str(r["current"]) if r["current"] is not None else "", ""])
        ws["A1"].font = Font(bold=True, size=13)
        for c in ws[3]:
            c.font = Font(bold=True, color="FFFFFFFF")
            c.fill = PatternFill("solid", fgColor="FF1F3A5F")
        for row in ws.iter_rows(min_row=4):
            row[-1].fill = PatternFill("solid", fgColor="FFFFF2CC")
            for c in row:
                c.alignment = Alignment(wrap_text=True, vertical="top")
        for col, w in zip("ABCDEFGHI", [5, 12, 10, 9, 32, 20, 30, 16, 40]):
            ws.column_dimensions[col].width = w
        req_path = os.path.join(a.out_dir, f"{stem}_자료요청서.xlsx")
        wb.save(req_path)

    if a.json_out:
        json.dump({"buyer": buyer["name"], "products": codes, "ship_date": str(ship), "price_field": price_field,
                   "items": {k: [{"code": c, "msg": m_} for c, m_ in v] for k, v in R.items.items()},
                   "requests": reqs, "report": md_path, "request_sheet": req_path},
                  open(a.json_out, "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
    print("\n".join(md))
    print(f"리포트: {md_path}")
    if req_path:
        print(f"자료요청서: {req_path}")
    sys.exit(2 if R.items["차단"] else 0)


if __name__ == "__main__":
    main()
