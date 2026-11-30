"""엑셀·워드·HTML 파일을 PDF 로 바꾼다.

사용: python3 to_pdf.py <파일> [--out 결과.pdf] [--landscape] [--no-fit]
  .xlsx/.xls/.docx/.doc → LibreOffice (엑셀은 시트마다 가로 1페이지에 맞춤)
  .html                 → Chrome headless
"""
import argparse
import copy
import math
import os
import pathlib
import re
import shutil
import subprocess
import sys
import tempfile

SOFFICE = shutil.which("soffice") or "/Applications/LibreOffice.app/Contents/MacOS/soffice"
CHROME = "/Applications/Google Chrome.app/Contents/MacOS/Google Chrome"


HANGUL = re.compile(r"[가-힣ㄱ-ㅎ○]")


def _display_len(s):
    return sum(2 if HANGUL.match(ch) or ord(ch) > 0x2E80 else 1 for ch in s)


AGENT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
LO_PROFILE = os.path.join(AGENT, ".lo_profile")
KOREAN_FONT_FILES = ["/System/Library/Fonts/AppleSDGothicNeo.ttc", "/System/Library/Fonts/Supplemental/AppleGothic.ttf"]


def lo_profile():
    """이 맥의 LibreOffice 가 시스템 한글 폰트를 못 읽어 한글이 빠지는 문제 대응:
    전용 프로필의 user/fonts 에 한글 폰트를 넣어 두고 그 프로필로 변환한다."""
    fonts = os.path.join(LO_PROFILE, "user", "fonts")
    os.makedirs(fonts, exist_ok=True)
    for f in KOREAN_FONT_FILES:
        dst = os.path.join(fonts, os.path.basename(f))
        if os.path.exists(f) and not os.path.exists(dst):
            shutil.copy(f, dst)
    return pathlib.Path(LO_PROFILE).as_uri()  # 공백·한글 경로는 URL 인코딩 필요


def fix_row_heights(ws):
    """PDF 용 복사본에서만: 긴 줄바꿈 글이 잘리지 않게 행 높이를 늘린다."""
    from openpyxl.utils import get_column_letter
    merged = {}
    for r in ws.merged_cells.ranges:
        merged[(r.min_row, r.min_col)] = (r.min_col, r.max_col)
    for row in ws.iter_rows():
        need = 0
        for c in row:
            if not isinstance(c.value, str) or c.value.startswith("="):
                continue
            if c.alignment is not None and c.alignment.wrap_text:
                c1, c2 = merged.get((c.row, c.column), (c.column, c.column))
                width = sum((ws.column_dimensions[get_column_letter(i)].width or 8.43) for i in range(c1, c2 + 1))
                lines = sum(max(1, math.ceil(_display_len(ln) / max(width * 1.2, 1))) for ln in c.value.split("\n"))
                size = c.font.sz or 11
                need = max(need, lines * size * 1.3 + 6)
        if need:
            cur = ws.row_dimensions[row[0].row].height or 15
            if need > cur:
                ws.row_dimensions[row[0].row].height = min(need, 409)


def hide_empty_runs(ws, min_run=3):
    """PDF 용 복사본에서만: 값이 없는 행(수식만 있는 행 포함)이 3줄 이상 이어지면 숨겨서 빈 페이지를 없앤다.
    한 줄짜리 여백 행은 그대로 둔다."""
    def empty(row):
        return all(c.value is None or (isinstance(c.value, str) and (c.value.strip() == "" or c.value.startswith("=")))
                   for c in row)
    run = []
    for row in ws.iter_rows():
        if empty(row):
            run.append(row[0].row)
            continue
        if len(run) >= min_run:
            for r in run:
                ws.row_dimensions[r].hidden = True
        run = []


def fit_excel(src, dst, landscape):
    import openpyxl
    wb = openpyxl.load_workbook(src, rich_text=True)
    for ws in wb.worksheets:
        fix_row_heights(ws)
        hide_empty_runs(ws)
        ws.page_setup.orientation = "landscape" if landscape else ws.page_setup.orientation or "portrait"
        ws.page_setup.paperSize = ws.PAPERSIZE_A4
        ws.page_setup.fitToWidth = 1
        ws.page_setup.fitToHeight = 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
        ws.print_options.horizontalCentered = True
        ws.page_margins.left = ws.page_margins.right = 0.4
    wb.save(dst)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("src")
    ap.add_argument("--out")
    ap.add_argument("--landscape", action="store_true")
    ap.add_argument("--no-fit", action="store_true")
    a = ap.parse_args()
    src = os.path.abspath(a.src)
    out = os.path.abspath(a.out or os.path.splitext(src)[0] + ".pdf")
    ext = os.path.splitext(src)[1].lower()

    if ext == ".html":
        subprocess.run([CHROME, "--headless=new", "--disable-gpu", "--no-pdf-header-footer",
                        f"--print-to-pdf={out}", "file://" + src], check=True,
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    else:
        with tempfile.TemporaryDirectory() as tmp:
            work = src
            if ext in (".xlsx", ".xlsm") and not a.no_fit:
                work = os.path.join(tmp, os.path.basename(src))
                fit_excel(src, work, a.landscape)
            subprocess.run([SOFFICE, f"-env:UserInstallation={lo_profile()}", "--headless", "--convert-to", "pdf",
                            "--outdir", tmp, work], check=True,
                           stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
            produced = os.path.join(tmp, os.path.splitext(os.path.basename(work))[0] + ".pdf")
            shutil.move(produced, out)
    print(f"PDF: {out}")


if __name__ == "__main__":
    sys.exit(main())
