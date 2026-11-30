"""기초자료박스.xlsx 를 읽어 dict 로 돌려주고, 참조 문자열을 값으로 바꿔 준다.

참조 형식
  product:P01:영문명          제품 시트
  price:P01:EXW공급가_KRW     가격정책 시트
  company:회사명:영문          회사정보 시트 (열: 국문 / 영문)
  setting:환율_USD_KRW        설정 시트
"""
import datetime as dt
import os
import re

import openpyxl

ROOT = os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__))))
DEFAULT_MASTER = os.path.join(ROOT, "기초자료박스.xlsx")

REF_RE = re.compile(r"\{([a-z]+:[^{}]+)\}")


def _rows(ws):
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []
    header = [str(h).strip() if h is not None else "" for h in rows[0]]
    out = []
    for r in rows[1:]:
        if all(v in (None, "") for v in r):
            continue
        out.append({header[i]: (r[i] if i < len(r) else None) for i in range(len(header)) if header[i]})
    return out


def blank(v):
    return v is None or (isinstance(v, str) and v.strip() == "")


def load_master(path=DEFAULT_MASTER):
    wb = openpyxl.load_workbook(path, data_only=True)
    m = {"path": path}
    m["products"] = {r["제품코드"]: r for r in _rows(wb["제품"]) if r.get("제품코드")}
    m["prices"] = {r["제품코드"]: r for r in _rows(wb["가격정책"]) if r.get("제품코드")}
    m["company"] = {r["항목"]: r for r in _rows(wb["회사정보"]) if r.get("항목")}
    m["files"] = _rows(wb["자료파일"])
    m["owners"] = _rows(wb["담당자"])
    m["settings"] = {r["키"]: r["값"] for r in _rows(wb["설정"]) if r.get("키")}
    return m


def resolve(m, ref):
    """참조 하나를 값으로. 없으면 None."""
    kind, _, rest = ref.partition(":")
    try:
        if kind == "product":
            code, field = rest.split(":", 1)
            return m["products"][code].get(field)
        if kind == "price":
            code, field = rest.split(":", 1)
            return m["prices"][code].get(field)
        if kind == "company":
            key, lang = rest.split(":", 1)
            return m["company"][key].get(lang)
        if kind == "setting":
            return m["settings"].get(rest)
    except KeyError:
        return None
    raise ValueError(f"알 수 없는 참조 종류: {ref}")


def fmt(v, date_format=None, number_format=None):
    if isinstance(v, (dt.date, dt.datetime)):
        return v.strftime(date_format or "%Y-%m-%d")
    if number_format and isinstance(v, (int, float)):
        return format(v, number_format)
    if isinstance(v, float) and v.is_integer():
        return int(v)
    return v


def render(m, template, date_format=None, number_format=None):
    """'{product:P01:박스규격_cm}cm / {product:P01:박스중량_kg}kg' 형태. 반환 (값, 빠진참조목록)."""
    refs = REF_RE.findall(template)
    missing = [r for r in refs if blank(resolve(m, r))]
    if missing:
        return None, missing
    if REF_RE.fullmatch(template.strip()):  # 단일 참조면 원래 타입 유지
        return fmt(resolve(m, refs[0]), date_format, number_format), []
    out = REF_RE.sub(lambda mo: str(fmt(resolve(m, mo.group(1)), date_format, number_format)), template)
    return out, []


DATE_FIELDS = {"최신제조일", "다음생산예정일"}
NUM_FIELDS = {"소비자가_KRW", "박스입수량", "박스중량_kg", "총사용기한_개월", "국내공급가_KRW", "EXW공급가_KRW",
              "FOB_1박스_USD", "FOB_1000개_USD", "최저공급가_KRW", "MOQ_박스"}


def convert(field, v):
    """화면·요청서에서 들어온 글자 값을 기초자료박스 형식(날짜·숫자)으로. 빈 값은 None."""
    if v is None or (isinstance(v, str) and v.strip() == ""):
        return None
    if field in DATE_FIELDS:
        d = to_date(v)
        if d is None:
            raise ValueError(f"{field}: 날짜 형식이 아님 ({v}) — 예: 2026-12-01")
        return d
    if field in NUM_FIELDS and isinstance(v, str):
        s = v.replace(",", "").replace("원", "").replace("kg", "").replace("$", "").replace("₩", "").strip()
        try:
            n = float(s)
        except ValueError:
            raise ValueError(f"{field}: 숫자가 아님 ({v})")
        return int(n) if n.is_integer() else n
    return v.strip() if isinstance(v, str) else v


def save_fields(sheet, key, fields, path=DEFAULT_MASTER):
    """기초자료박스 한 행(첫 열 = key)의 여러 칸을 저장. 바뀐 칸 목록 [(필드, 전, 후)] 반환."""
    wb = openpyxl.load_workbook(path)
    ws = wb[sheet]
    head = [c.value for c in ws[1]]
    changed = []
    for row in ws.iter_rows(min_row=2):
        if row[0].value != key:
            continue
        for f, v in fields.items():
            if f not in head:
                continue
            cell = row[head.index(f)]
            old = cell.value
            old_cmp = old.date() if isinstance(old, dt.datetime) else old
            if old_cmp != v and not (blank(old) and blank(v)):
                cell.value = v
                if f in DATE_FIELDS:
                    cell.number_format = "yyyy-mm-dd"
                changed.append((f, old, v))
        break
    else:
        raise KeyError(f"{sheet} 시트에 '{key}' 행이 없음")
    if changed:
        wb.save(path)
    return changed


def months_between(a, b):
    return (b.year - a.year) * 12 + (b.month - a.month) + (b.day - a.day) / 30.0


def add_months(d, n):
    y, mth = divmod(d.month - 1 + n, 12)
    import calendar
    day = min(d.day, calendar.monthrange(d.year + y, mth + 1)[1])
    return d.replace(year=d.year + y, month=mth + 1, day=day)


def to_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str) and v.strip():
        for f in ("%Y-%m-%d", "%Y.%m.%d", "%Y/%m/%d"):
            try:
                return dt.datetime.strptime(v.strip(), f).date()
            except ValueError:
                pass
    return None
