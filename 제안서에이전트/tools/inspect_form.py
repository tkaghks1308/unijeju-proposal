"""바이어 엑셀 양식 구조를 읽어 JSON 으로 저장한다 (에이전트가 칸 연결을 정할 때 사용).

사용: python3 inspect_form.py <양식.xlsx> [--out 결과.json]

출력 내용
  - 시트별 글자가 있는 칸 (좌표, 값, 배경색, 수식 여부)
  - 채워야 할 것으로 보이는 빈 칸 (흰색/연한 배경 + 빈 칸, 또는 라벨 옆 빈 칸)
  - 표 머리글로 보이는 행
  - 목록 제한(데이터 유효성) — 이 값만 넣어야 함
"""
import argparse
import json
import sys

import openpyxl
from openpyxl.utils import get_column_letter

LIGHT = {"FFFFFFFF", "FFF7F9FB", "00000000", "FFFFFFF0", "FFFFFFCC", "FFFFF2CC", "FFFEF9E7"}


def fill_of(c):
    if c.fill is None or c.fill.fill_type is None:
        return None
    rgb = c.fill.fgColor.rgb
    return rgb if isinstance(rgb, str) else None


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("form")
    ap.add_argument("--out")
    ap.add_argument("--maxlen", type=int, default=200)
    a = ap.parse_args()

    wb = openpyxl.load_workbook(a.form)
    result = {"file": a.form, "sheets": []}
    for ws in wb.worksheets:
        merged = [str(r) for r in ws.merged_cells.ranges]
        merged_tail = set()
        for r in ws.merged_cells.ranges:
            for row in ws.iter_rows(min_row=r.min_row, max_row=r.max_row, min_col=r.min_col, max_col=r.max_col):
                for c in row[1:] if row[0].row == r.min_row else row:
                    merged_tail.add(c.coordinate)
        cells, header_rows, fillable = [], [], []
        for row in ws.iter_rows():
            texts = [c for c in row if isinstance(c.value, str) and c.value.strip() and not c.value.startswith("=")]
            if len(texts) >= 4:
                header_rows.append(row[0].row)
            for c in row:
                if c.coordinate in merged_tail:
                    continue
                v = c.value
                f = fill_of(c)
                if v is not None and str(v).strip() != "":
                    s = str(v)
                    cells.append({
                        "cell": c.coordinate,
                        "value": s[: a.maxlen] + ("…" if len(s) > a.maxlen else ""),
                        "formula": s.startswith("="),
                        "fill": f,
                    })
                elif f in LIGHT and f not in ("00000000",):
                    fillable.append(c.coordinate)
        # 라벨 바로 오른쪽 빈 칸도 후보로
        label_right = []
        for item in cells:
            col, row = openpyxl.utils.cell.coordinate_from_string(item["cell"])
            nxt = f"{get_column_letter(openpyxl.utils.column_index_from_string(col) + 1)}{row}"
            if nxt not in merged_tail and ws[nxt].value in (None, "") and not item["formula"]:
                label_right.append(nxt)
        dvs = [{"range": str(d.sqref), "allowed": d.formula1} for d in ws.data_validations.dataValidation]
        # 빈 입력칸을 열별 연속 구간으로 압축 (예: B10:B49)
        bycol = {}
        for coord in fillable:
            col, row = openpyxl.utils.cell.coordinate_from_string(coord)
            bycol.setdefault(col, []).append(row)
        ranges = []
        for col in sorted(bycol, key=openpyxl.utils.column_index_from_string):
            rows = sorted(bycol[col])
            start = prev = rows[0]
            for r in rows[1:] + [None]:
                if r is not None and r == prev + 1:
                    prev = r
                    continue
                ranges.append(f"{col}{start}" if start == prev else f"{col}{start}:{col}{prev}")
                if r is not None:
                    start = prev = r
        fillable = ranges
        result["sheets"].append({
            "name": ws.title,
            "dimensions": ws.dimensions,
            "header_rows": header_rows,
            "merged": merged,
            "data_validations": dvs,
            "fillable_empty_cells": fillable,
            "empty_right_of_label": sorted(set(label_right) - set(fillable)),
            "cells": cells,
        })

    js = json.dumps(result, ensure_ascii=False, indent=1)
    if a.out:
        open(a.out, "w", encoding="utf-8").write(js)
        print(f"저장: {a.out}")
    else:
        sys.stdout.write(js + "\n")
    for s in result["sheets"]:
        print(f"[{s['name']}] 글자칸 {len(s['cells'])}, 빈 입력칸 {len(s['fillable_empty_cells'])}, "
              f"머리글 행 {s['header_rows'][:5]}, 목록제한 {len(s['data_validations'])}", file=sys.stderr)


if __name__ == "__main__":
    main()
