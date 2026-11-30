"""칸 연결표(mapping JSON)대로 기초자료박스 값을 바이어 양식에 채운다. 원본 서식은 그대로 둔다.

사용: python3 fill_form.py <양식.xlsx> <mapping.json> <결과.xlsx> [--products P01,P02] [--master 기초자료박스.xlsx]

mapping.json 형식
{
  "buyer": "AMLI Pharma",
  "products": ["P01", "P02"],         # 기본 품목 (--products 로 바꿀 수 있음)
  "date_format": "%Y.%m.%d",          # 선택. 날짜 기본 형식
  "tables": [                          # 품목 표: 품목마다 한 행씩 자동 반복
    {"sheet": "2. 제품·단가 Pricing", "first_row": 10, "max_rows": 40,
     "columns": {"A": "{no}", "B": "{product:{code}:국문명}", "H": "{price:{code}:EXW공급가_KRW}"}}
  ],
  "cells": [                           # 고정 위치 칸
    {"cell": "1. 업체정보 Company!B18", "value": "{company:회사명:국문} / {company:회사명:영문}"},
    {"cell": "2. 제품·단가 Pricing!H10", "value": "{price:P01:EXW공급가_KRW}"},
    {"cell": "2. 제품·단가 Pricing!K10", "value": "Subject to negotiation", "note": "고정 문구"},
    {"cell": "3. ...!G9", "value": "{product:P01:돼지유래}", "map": {"없음": "없음"}}
  ]
}
  - value 안의 {참조} 는 기초자료박스 값으로 바뀐다. 참조가 비어 있으면 칸을 비우고 '누락'으로 기록한다.
  - {참조} 없는 value 는 그대로 쓴다 (고정 문구, AI 가 쓴 문장 등).
  - map: 값 바꾸기 표 (예: 양식의 목록제한 값에 맞추기)
  - 수식이 있는 칸은 건너뛴다 ("force": true 로 덮어쓰기)

결과: <결과.xlsx> 와 <결과>.fill_log.json (채움 / 누락 / 건너뜀 / 목록제한 위반)
"""
import argparse
import json
import os
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from master import DEFAULT_MASTER, load_master, render  # noqa: E402


def allowed_values(ws, coord):
    for d in ws.data_validations.dataValidation:
        if d.type == "list" and coord in d.sqref and d.formula1 and d.formula1.startswith('"'):
            return [x.strip() for x in d.formula1.strip('"').split(",")]
    return None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("form")
    ap.add_argument("mapping")
    ap.add_argument("out")
    ap.add_argument("--master", default=DEFAULT_MASTER)
    ap.add_argument("--products", help="P01,P02,… (없으면 mapping 의 products)")
    a = ap.parse_args()

    m = load_master(a.master)
    spec = json.load(open(a.mapping, encoding="utf-8"))
    codes = [c.strip() for c in (a.products or ",".join(spec.get("products", []))).split(",") if c.strip()]
    cells = []
    # 품목 표: 품목 1개 = 1행. {code} 는 제품코드, {no} 는 순번으로 바뀐다
    # (표를 먼저 채우고, 고정 칸 cells 를 나중에 채워서 표 값을 덮어쓸 수 있게 한다)
    for tb in spec.get("tables", []):
        if len(codes) > tb.get("max_rows", 999):
            sys.exit(f"'{tb['sheet']}' 표는 최대 {tb['max_rows']}행 — 품목 {len(codes)}개")
        for i, code in enumerate(codes):
            r = tb["first_row"] + i
            for col, tpl in tb["columns"].items():
                item = {"cell": f"{tb['sheet']}!{col}{r}", "value": str(tpl).replace("{code}", code).replace("{no}", str(i + 1))}
                item.update({k: v for k, v in tb.get("options", {}).get(col, {}).items()})
                cells.append(item)
    overrides = {c["cell"] for c in spec.get("cells", [])}
    cells = [c for c in cells if c["cell"] not in overrides] + list(spec.get("cells", []))
    wb = openpyxl.load_workbook(a.form, rich_text=True)  # 칸 안의 글꼴 섞임(서식 있는 글)도 보존
    log = {"filled": [], "missing": [], "skipped_formula": [], "validation_violations": []}

    for item in cells:
        sheet, _, coord = item["cell"].rpartition("!")
        ws = wb[sheet]
        c = ws[coord]
        if isinstance(c.value, str) and c.value.startswith("=") and not item.get("force"):
            log["skipped_formula"].append(item["cell"])
            continue
        val, missing = render(m, str(item["value"]), item.get("date_format") or spec.get("date_format"),
                              item.get("number_format"))
        if missing:
            c.value = None
            log["missing"].append({"cell": item["cell"], "refs": missing, "label": item.get("label")})
            continue
        if item.get("map") and val in item["map"]:
            val = item["map"][val]
        if isinstance(val, str) and item.get("as_number"):
            try:
                val = float(val.replace(",", ""))
                val = int(val) if val.is_integer() else val
            except ValueError:
                pass
        c.value = val
        allowed = allowed_values(ws, coord)
        if allowed and val not in (None, "") and str(val) not in allowed:
            log["validation_violations"].append({"cell": item["cell"], "value": val, "allowed": allowed})
        log["filled"].append(item["cell"])

    os.makedirs(os.path.dirname(os.path.abspath(a.out)), exist_ok=True)
    wb.save(a.out)
    log_path = os.path.splitext(a.out)[0] + ".fill_log.json"
    json.dump(log, open(log_path, "w", encoding="utf-8"), ensure_ascii=False, indent=1, default=str)
    print(f"저장: {a.out}")
    print(f"채움 {len(log['filled'])}칸 · 누락 {len(log['missing'])}칸 · 수식 건너뜀 {len(log['skipped_formula'])}칸 · "
          f"목록제한 위반 {len(log['validation_violations'])}칸")
    for x in log["missing"]:
        print(f"  누락 {x['cell']}: {', '.join(x['refs'])}")
    for x in log["validation_violations"]:
        print(f"  목록제한 위반 {x['cell']}: '{x['value']}' (허용: {x['allowed']})")
    print(f"로그: {log_path}")


if __name__ == "__main__":
    main()
