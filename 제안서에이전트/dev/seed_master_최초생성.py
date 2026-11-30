"""[1회용 · 다시 실행 금지] 처음 기초자료박스를 만들 때 쓴 스크립트 (기록 보관용).
다시 실행하면 그동안 화면·요청서로 고친 값이 모두 원본 값으로 되돌아간다.

One-off: merge the 4 legacy Excel files into 기초자료박스.xlsx (+ product images)."""
import datetime as dt
import os
import sys

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
SRC = os.path.join(ROOT, "원본자료") + "/"
AGENT = os.path.join(ROOT, "제안서에이전트") + "/"
OUT = os.path.join(ROOT, "기초자료박스.xlsx")
if os.path.exists(OUT) and "--force" not in sys.argv:
    sys.exit("기초자료박스.xlsx 가 이미 있습니다. 덮어쓰면 그동안 고친 값이 사라집니다. 정말 다시 만들려면 --force")
# 알려진 문제: v2 파일의 프리미엄 4종 공급가가 수식(=F14*0.25)으로 복사됨 → 2026-11-20 값으로 수정함 (개발노트 참고)

amli = openpyxl.load_workbook(SRC + "01. 260826_Supply_Proposal_UNIJEJU_CO.,LTD.xlsx")
fob = openpyxl.load_workbook(SRC + "데일리시_제안공급가격표_초안.xlsx").worksheets[0]
v2 = openpyxl.load_workbook(SRC + "유앤아이제주_공급제안_v2.xlsx").worksheets[0]
legacy = openpyxl.load_workbook(SRC + "20241107_유앤아이제주_프리미엄제품품목명세서리스트.xlsx").worksheets[0]

CODES = [f"P{i:02d}" for i in range(1, 13)]
# v2 row (No.1..12 -> rows 6..17) order
V2_ORDER = ["P06", "P01", "P02", "P04", "P03", "P05", "P07", "P08", "P09", "P10", "P11", "P12"]
# FOB draft rows 6..16
FOB_ORDER = ["P06", "P03", "P01", "P02", "P04", "P05", "P07", "P09", "P10", "P11", "P12"]
# AMLI pricing rows 10..15, content rows 9..14
AMLI_ORDER = ["P01", "P02", "P03", "P04", "P05", "P06"]

BASE = {
    "P01": ("데일리시 UV 퍼펙트 킬 선크림", "DAILISH UV Perfect Kill Sun Cream", "화장품", "기본"),
    "P02": ("데일리시 시크릿 볼륨 브레스트 크림", "DAILISH Secret Volume Breast Cream", "화장품", "기본"),
    "P03": ("데일리시 스프라우트 에너지 아이크림", "DAILISH Sprout Energy Eye Cream", "화장품", "기본"),
    "P04": ("데일리시 제주 나들이 마유 핸드크림 세트", "DAILISH Jeju Nadeuli Mayu Hand Cream Set", "화장품", "기본"),
    "P05": ("데일리시 아가리쿠스 소프트필 밸런싱 폼", "DAILISH Agaricus Softpeel Balancing Foam", "화장품", "기본"),
    "P06": ("데일리시 마유 프레시 세트", "DAILISH Mayu Fresh Set", "화장품", "기본"),
    "P07": ("데일리시 아쿠아 콜라겐 플러스", "DAILISH Aqua Collagen Plus", "식품", "기본"),
    "P08": ("제주한스푼", "Jeju One Spoon (Original Seasoning)", "식품", "기본"),
    "P09": ("아가리쿠스 엑소좀 스킨셀 부스터", "DAILISH Agaricus Exosome Skin Cell Booster", "화장품", "Golden Prestige"),
    "P10": ("아가리쿠스 퍼밍 코어 크림", "DAILISH Agaricus Firming Core Cream", "화장품", "Golden Prestige"),
    "P11": ("컴플리트 프로그램 앰플 세트", "DAILISH Complete Program Ampoule Set", "화장품", "Golden Prestige"),
    "P12": ("퓨어 콜라겐 100", "DAILISH Pure Collagen 100", "화장품", "Golden Prestige"),
}

PRODUCT_COLS = [
    "제품코드", "국문명", "영문명", "카테고리", "라인", "용량", "바코드", "HS코드", "소비자가_KRW",
    "박스입수량", "박스규격_cm", "박스중량_kg", "총사용기한_개월", "최신제조일", "다음생산예정일", "제조사",
    "한줄소개_EN", "상세설명_EN", "핵심성분_EN", "사용법_EN", "비고_EN", "상세설명_KR",
    "돼지유래", "휘발성알코올", "알코올함량_pct", "비건", "전성분_INCI", "인증", "이미지",
]
PRICE_COLS = [
    "제품코드", "국문명(참고)", "국내공급가_KRW", "EXW공급가_KRW", "FOB_1박스_USD", "FOB_1000개_USD",
    "최저공급가_KRW", "MOQ_박스", "대량할인조건_EN", "비고",
]

prod = {c: {k: None for k in PRODUCT_COLS} for c in CODES}
price = {c: {k: None for k in PRICE_COLS} for c in CODES}
for c in CODES:
    kr, en, cat, line = BASE[c]
    prod[c].update(제품코드=c, 국문명=kr, 영문명=en, 카테고리=cat, 라인=line, 제조사="UNIJEJU CO.,LTD")
    price[c].update({"제품코드": c, "국문명(참고)": kr})


def txt(v):
    if v is None:
        return None
    s = str(v).strip()
    return s or None


# --- v2: KR description, volume, retail, domestic supply
for i, c in enumerate(V2_ORDER):
    r = 6 + i
    prod[c]["상세설명_KR"] = txt(v2.cell(r, 4).value)
    if prod[c]["상세설명_KR"]:
        prod[c]["상세설명_KR"] = prod[c]["상세설명_KR"].replace("**", "")
    prod[c]["용량"] = txt(v2.cell(r, 5).value).replace("\n", " / ")
    prod[c]["소비자가_KRW"] = v2.cell(r, 6).value
    price[c]["국내공급가_KRW"] = v2.cell(r, 7).value

# --- FOB draft: certs, FOB prices, qty/ctn
for i, c in enumerate(FOB_ORDER):
    r = 6 + i
    certs = []
    for col, name in [(4, "US FDA MoCRA"), (5, "Vegan"), (6, "EU CPNP")]:
        v = txt(fob.cell(r, col).value)
        if v and v.startswith("●"):
            certs.append(name)
        elif v:
            certs.append(f"{name}({v})")
    etc = txt(fob.cell(r, 7).value)
    if etc:
        certs += [x.strip() for x in etc.replace("●", "").split("\n") if x.strip()]
    prod[c]["인증"] = "; ".join(certs) or None
    prod[c]["비건"] = "예" if txt(fob.cell(r, 5).value) == "●" else None
    msrp = fob.cell(r, 10).value
    price[c]["FOB_1박스_USD"] = round(msrp * 0.30, 2)
    price[c]["FOB_1000개_USD"] = round(msrp * 0.25, 2)
    prod[c]["박스입수량"] = prod[c]["박스입수량"] or fob.cell(r, 13).value
    price[c]["MOQ_박스"] = 1

# --- AMLI reply: verified per-item data for 6 items
pw = amli.worksheets[1]
cw = amli.worksheets[2]
for i, c in enumerate(AMLI_ORDER):
    r = 10 + i
    p = prod[c]
    p["용량"] = txt(pw.cell(r, 4).value)
    p["바코드"] = txt(pw.cell(r, 5).value)
    p["소비자가_KRW"] = pw.cell(r, 6).value
    p["박스입수량"] = pw.cell(r, 7).value
    price[c]["EXW공급가_KRW"] = pw.cell(r, 8).value
    price[c]["MOQ_박스"] = pw.cell(r, 10).value
    price[c]["대량할인조건_EN"] = txt(pw.cell(r, 11).value)
    d = txt(pw.cell(r, 12).value)
    p["최신제조일"] = dt.datetime.strptime(d, "%Y.%m.%d").date() if d else None
    p["총사용기한_개월"] = pw.cell(r, 13).value
    box = txt(pw.cell(r, 14).value)  # e.g. 54*33*18(cm) / 9.1(kg)
    if box:
        size, _, w = box.partition("/")
        p["박스규격_cm"] = size.replace("(cm)", "").replace("cm)", "").replace("cm", "").strip().replace("*", "×")
        p["박스중량_kg"] = float(w.replace("(kg)", "").strip())
    note = txt(pw.cell(r, 15).value)
    rc = 9 + i
    p["한줄소개_EN"] = txt(cw.cell(rc, 3).value)
    p["상세설명_EN"] = txt(cw.cell(rc, 4).value)
    p["핵심성분_EN"] = txt(cw.cell(rc, 5).value)
    p["사용법_EN"] = txt(cw.cell(rc, 6).value)
    p["돼지유래"] = "없음" if txt(cw.cell(rc, 7).value) == "No" else txt(cw.cell(rc, 7).value)
    alc = txt(cw.cell(rc, 8).value)
    p["휘발성알코올"] = "미함유" if alc == "No" else ("함유" if alc and alc.startswith("Yes") else alc)
    p["알코올함량_pct"] = txt(cw.cell(rc, 9).value)
    p["비고_EN"] = " ".join(x for x in [txt(cw.cell(rc, 10).value), note if c != "P04" else None] if x) or None
    if c == "P04":
        p["제조사"] = "Jeju Wooda Agricultural Corporation (제조) / UNIJEJU CO.,LTD (판매)"
        price[c]["비고"] = "새 생산 배치 2026년 10월 예정이라고 했음 → 실제 제조일 확인 필요"

# --- legacy 2024 list: English description for Aqua Collagen, food info for Jeju One Spoon
for r in range(1, legacy.max_row + 1):
    name = txt(legacy.cell(r, 4).value)
    if name == "Aqua Collagen Plus":
        prod["P07"]["상세설명_EN"] = txt(legacy.cell(r, 12).value)
        prod["P07"]["핵심성분_EN"] = txt(legacy.cell(r, 13).value)
        prod["P07"]["박스중량_kg"] = 11.3
food = openpyxl.load_workbook(SRC + "20241107_유앤아이제주_프리미엄제품품목명세서리스트.xlsx")["UNIJEJU_FOOD"]
for r in range(1, food.max_row + 1):
    if txt(food.cell(r, 3).value) == "제주한스푼" and "22 sticks" in str(food.cell(r, 4).value):
        row = [food.cell(r, c).value for c in range(1, food.max_column + 1)]
        vals = [txt(v) for v in row]
        prod["P08"]["바코드"] = "8809433641123"
        prod["P08"]["총사용기한_개월"] = 24
        prod["P08"]["상세설명_EN"] = next((v for v in vals if v and v.startswith("- It contains natural")), None)
        prod["P08"]["핵심성분_EN"] = next((v for v in vals if v and v.startswith("- Clean Jeju")), None)
        prod["P08"]["비고_EN"] = "Food item report no. 20200442628108"
        price["P08"]["FOB_1박스_USD"] = 5.3

price["P02"]["비고"] = "AMLI 회신 6,000원 < 국내 제안 8,000원 → 어느 쪽이 맞는지 확인 필요"
price["P06"]["비고"] = "AMLI 회신 28,000원 / 국내 제안 30,000원"

# --- images
os.makedirs(AGENT + "자료/이미지", exist_ok=True)
for img in fob._images:
    r, col = img.anchor._from.row + 1, img.anchor._from.col + 1
    if col == 2 and 6 <= r <= 16:
        c = FOB_ORDER[r - 6]
        fn = f"{c}.{img.format}"
        open(AGENT + "자료/이미지/" + fn, "wb").write(img._data())
        prod[c]["이미지"] = "제안서에이전트/자료/이미지/" + fn
    elif r == 17:
        open(AGENT + "자료/이미지/logo_dailish.png", "wb").write(img._data())
for img in v2._images:
    r, col = img.anchor._from.row + 1, img.anchor._from.col + 1
    if col == 2 and r == 13:
        open(AGENT + "자료/이미지/P08.png", "wb").write(img._data())
        prod["P08"]["이미지"] = "제안서에이전트/자료/이미지/P08.png"

# --- company
cs = amli.worksheets[0]
company = [
    ("회사명", "㈜유앤아이제주", "UNIJEJU CO.,LTD"),
    ("담당자", "김상훈 부장", "KIM SANG-HOON (Dept. Manager)"),
    ("이메일", "unijeju@naver.com", "unijeju@naver.com"),
    ("전화", "064-805-9887", "+82-64-805-9887"),
    ("공장주소_출고지", None, txt(cs["B21"].value)),
    ("브랜드", "데일리시", "DAILISH"),
    ("회사인증", None, txt(cs["B23"].value).split("\nIP portfolio")[0] if cs["B23"].value else None),
    ("지식재산", None, ("IP portfolio" + txt(cs["B23"].value).split("IP portfolio")[1]) if "IP portfolio" in str(cs["B23"].value) else None),
    ("수출국가", None, txt(cs["B24"].value)),
    ("홈페이지", "www.dailish.co.kr", "usa.dailish.co.kr"),
    ("사업자등록번호", None, None),
    ("은행계좌_KRW", None, None),
]

files = [
    ("견적서", "영문 견적서 (이 에이전트가 생성)", None, "자동"),
    ("카탈로그", "영문 제품 카탈로그 PDF", None, "확인 필요"),
    ("전성분표", "품목별 전성분 INCI (영문)", None, "확인 필요"),
    ("시험성적서", "시험성적서 · 인증서 사본", None, "확인 필요"),
    ("제품이미지", "누끼 이미지 (흰 배경, 고해상도)", "제안서에이전트/자료/이미지/", "일부 (저해상도)"),
    ("원본이미지", "한국어 없는 원본 · PSD/AI", None, "없음"),
    ("로고", "브랜드 로고 벡터 (AI/SVG/EPS)", None, "확인 필요"),
]

owners = [
    ("회사정보", "김상훈", "unijeju@naver.com", "회사정보 시트 전체"),
    ("가격", "", "", "국내공급가_KRW, EXW공급가_KRW, FOB_*, 최저공급가_KRW, 대량할인조건_EN, MOQ_박스"),
    ("생산·물류", "", "", "최신제조일, 다음생산예정일, 총사용기한_개월, 박스입수량, 박스규격_cm, 박스중량_kg, 바코드, HS코드"),
    ("품질·인증", "", "", "전성분_INCI, 돼지유래, 휘발성알코올, 알코올함량_pct, 비건, 인증"),
    ("마케팅·콘텐츠", "", "", "한줄소개_EN, 상세설명_EN, 핵심성분_EN, 사용법_EN, 상세설명_KR, 이미지"),
]

settings = [
    ("환율_USD_KRW", 1394, "FOB 달러 ↔ 원화 환산. 바이어에게 보내기 전 최신값으로"),
    ("FOB_기본비율", 0.30, "소비자가(USD MSRP) 대비 1박스 단가 비율"),
    ("FOB_대량비율", 0.25, "1,000개 이상 단가 비율"),
    ("공급가_최저비율", 0.18, "소비자가 대비 이보다 낮으면 경고"),
    ("가격편차_경고", 0.10, "채널 간 가격 차이가 이 비율 넘으면 경고"),
]

# --- write workbook
wb = openpyxl.Workbook()
HEAD = PatternFill("solid", fgColor="FF1F3A5F")
HFONT = Font(bold=True, color="FFFFFFFF")
WRAP = Alignment(wrap_text=True, vertical="top")


def sheet(title, header, rows, widths=None):
    ws = wb.create_sheet(title)
    ws.append(header)
    for row in rows:
        ws.append(list(row))
    for c in ws[1]:
        c.fill, c.font, c.alignment = HEAD, HFONT, Alignment(wrap_text=True, vertical="center")
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.alignment = WRAP
    ws.freeze_panes = "C2" if title == "제품" else "B2"
    for i, h in enumerate(header, 1):
        w = (widths or {}).get(h, 16)
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    return ws


guide = wb.active
guide.title = "안내"
for line in [
    "유앤아이제주 기초자료 박스",
    "",
    "제안서 에이전트는 이 파일의 값만 사용해 제안서를 채웁니다. 가격·날짜를 AI가 지어내지 않습니다.",
    "· 회사정보: 회사 공통 정보 (국문/영문)",
    "· 제품: 품목 1개 = 1행. 제품코드(P01…)로 다른 시트와 연결",
    "· 가격정책: 채널별 공급가. 비고에 확인 필요 사항",
    "· 자료파일: 바이어가 요구하는 첨부자료 보유 현황",
    "· 담당자: 누락 자료 요청을 받을 사람 (영역별)",
    "· 설정: 환율, 가격 비율, 경고 기준",
    "",
    "빈 칸 = 아직 모르는 값. 에이전트가 누락으로 잡아 자료요청서를 만듭니다.",
    f"최초 생성: {dt.date.today()} (기존 엑셀 4개 병합)",
]:
    guide.append([line])
guide.column_dimensions["A"].width = 100
guide["A1"].font = Font(bold=True, size=14)

sheet("회사정보", ["항목", "국문", "영문"], company, {"항목": 18, "국문": 30, "영문": 90})
ws = sheet("제품", PRODUCT_COLS, [[prod[c][k] for k in PRODUCT_COLS] for c in CODES],
           {"국문명": 30, "영문명": 34, "용량": 22, "바코드": 16, "한줄소개_EN": 40, "상세설명_EN": 60,
            "핵심성분_EN": 50, "사용법_EN": 40, "비고_EN": 40, "상세설명_KR": 60, "인증": 40, "이미지": 30,
            "전성분_INCI": 40, "제조사": 30, "제품코드": 9})
for row in ws.iter_rows(min_row=2):
    row[PRODUCT_COLS.index("최신제조일")].number_format = "yyyy-mm-dd"
    row[PRODUCT_COLS.index("다음생산예정일")].number_format = "yyyy-mm-dd"
    row[PRODUCT_COLS.index("바코드")].number_format = "@"
for col, opts in [("돼지유래", "없음,있음,확인 필요"), ("휘발성알코올", "미함유,함유,확인 필요"), ("비건", "예,아니오,확인 필요")]:
    L = openpyxl.utils.get_column_letter(PRODUCT_COLS.index(col) + 1)
    dv = DataValidation(type="list", formula1=f'"{opts}"', allow_blank=True)
    dv.add(f"{L}2:{L}500")
    ws.add_data_validation(dv)
sheet("가격정책", PRICE_COLS, [[price[c][k] for k in PRICE_COLS] for c in CODES],
      {"국문명(참고)": 30, "대량할인조건_EN": 30, "비고": 50, "제품코드": 9})
sheet("자료파일", ["구분", "설명", "파일경로", "보유"], files, {"설명": 40, "파일경로": 40})
sheet("담당자", ["영역", "담당자", "이메일", "담당필드"], owners, {"담당필드": 90})
sheet("설정", ["키", "값", "설명"], settings, {"키": 20, "설명": 60})
wb.save(OUT)
print("saved", OUT)
for c in CODES:
    print(c, {k: v for k, v in prod[c].items() if v in (None, "")}.keys().__len__(), "blank fields")
