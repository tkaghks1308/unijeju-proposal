"""회신받은 자료요청서의 '입력' 칸 값을 기초자료박스에 반영한다.

사용: python3 apply_requests.py <회신된_자료요청서.xlsx> [--dry-run]
  - 입력 칸이 빈 행은 건너뛴다.
  - 제품코드 + '필요한 항목'(기초자료박스 열 이름)으로 제품/가격정책 시트의 칸을 찾는다.
  - 바뀌기 전 값과 후 값을 모두 출력한다. --dry-run 이면 저장하지 않는다.
  - 첨부파일(자료) 행은 자료파일 시트의 '보유'와 '파일경로'에 반영한다.
"""
import argparse
import datetime as dt
import os
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from master import DEFAULT_MASTER, to_date  # noqa: E402

DATE_FIELDS = {"최신제조일", "다음생산예정일"}
NUM_FIELDS = {"소비자가_KRW", "박스입수량", "박스중량_kg", "총사용기한_개월", "국내공급가_KRW", "EXW공급가_KRW",
              "FOB_1박스_USD", "FOB_1000개_USD", "최저공급가_KRW", "MOQ_박스"}


def convert(field, v):
    if field in DATE_FIELDS:
        d = to_date(v) if not isinstance(v, (dt.date, dt.datetime)) else (v.date() if isinstance(v, dt.datetime) else v)
        if d is None:
            raise ValueError(f"날짜 형식이 아님: {v}")
        return d
    if field in NUM_FIELDS and isinstance(v, str):
        s = v.replace(",", "").replace("원", "").replace("kg", "").replace("$", "").strip()
        n = float(s)
        return int(n) if n.is_integer() else n
    return v


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("reply")
    ap.add_argument("--master", default=DEFAULT_MASTER)
    ap.add_argument("--dry-run", action="store_true")
    a = ap.parse_args()

    rws = openpyxl.load_workbook(a.reply, data_only=True).worksheets[0]
    head_row = next(r for r in rws.iter_rows(min_row=1, max_row=10) if r[0].value == "No")
    head = [c.value for c in head_row]
    idx = {h: i for i, h in enumerate(head)}
    wb = openpyxl.load_workbook(a.master)
    sheets = {}
    for name in ("제품", "가격정책"):
        ws = wb[name]
        h = [c.value for c in ws[1]]
        sheets[name] = (ws, h, {r[0].value: r for r in ws.iter_rows(min_row=2) if r[0].value})
    files_ws = wb["자료파일"]

    applied, skipped = 0, []
    for row in rws.iter_rows(min_row=head_row[0].row + 1, values_only=True):
        val = row[idx["입력 (여기에)"]]
        if val in (None, ""):
            continue
        code, field = row[idx["제품코드"]], str(row[idx["필요한 항목"]]).strip()
        if code == "자료":
            for fr in files_ws.iter_rows(min_row=2):
                if fr[0].value == field:
                    print(f"자료파일 {field}: 보유 '{fr[3].value}' → '있음', 경로 → {val}")
                    fr[2].value, fr[3].value = str(val), "있음"
                    applied += 1
            continue
        target = None
        for name in ("제품", "가격정책"):
            ws, h, rows = sheets[name]
            if field in h and code in rows:
                target = (name, rows[code][h.index(field)])
                break
        if not target:
            skipped.append(f"{code} {field}: 기초자료박스에서 칸을 못 찾음 (값: {val})")
            continue
        try:
            new = convert(field, val)
        except ValueError as e:
            skipped.append(f"{code} {field}: {e}")
            continue
        cell = target[1]
        print(f"{target[0]} {code} {field}: {cell.value!r} → {new!r}")
        cell.value = new
        if field in DATE_FIELDS:
            cell.number_format = "yyyy-mm-dd"
        applied += 1

    for s in skipped:
        print("건너뜀: " + s)
    if a.dry_run:
        print(f"[미리보기] 반영 예정 {applied}건, 건너뜀 {len(skipped)}건 — 저장하지 않음")
    else:
        wb.save(a.master)
        print(f"반영 {applied}건, 건너뜀 {len(skipped)}건 → {a.master}")


if __name__ == "__main__":
    main()
