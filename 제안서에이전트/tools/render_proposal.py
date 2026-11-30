"""유앤아이제주 기본 제안서(templates/기본제안서.html)를 기초자료박스 값으로 채워 HTML·PDF 로 만든다.

사용:
  python3 render_proposal.py --products P01,P02,P06 --price exw --lang en \
      --buyer "AMLI Pharma" [--country Uzbekistan] [--terms terms.json] [--out 출력/파일명.pdf]

--price  domestic (국내공급가_KRW) | exw (EXW공급가_KRW) | fob (FOB_1박스_USD) | fob1000 (FOB_1000개_USD)
--lang   ko | en
--terms  거래조건 JSON {"인도조건": "...", "결제": "..."} (없으면 기본 문구)
가격이 비어 있는 품목은 'TBD/협의'로 표시하고 화면에 누락으로 알려 준다.
"""
import argparse
import base64
import datetime as dt
import html
import json
import mimetypes
import os
import subprocess
import sys

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from master import DEFAULT_MASTER, ROOT, blank, load_master  # noqa: E402

AGENT = os.path.join(ROOT, "제안서에이전트")
PRICE = {
    "domestic": ("국내공급가_KRW", "KRW"),
    "exw": ("EXW공급가_KRW", "KRW"),
    "fob": ("FOB_1박스_USD", "USD"),
    "fob1000": ("FOB_1000개_USD", "USD"),
}
T = {
    "ko": dict(title="제품 공급 제안서", to="{b} 귀중", company="회사 소개", terms="거래 조건", price="제품 · 공급가",
               products="제품 상세", head=["No", "이미지", "제품명", "용량", "소비자가", "공급가", "입수량", "MOQ"],
               tbd="협의", date="제안일", valid="유효기간", contact="담당", days="일",
               note="가격 기준: {basis} · 통화 {cur} · 부가세 별도(수출 시 영세율) · 발주 단위 = 박스",
               desc="상세설명_KR", name="국문명", cert="인증", how="사용법", key="핵심 성분", ctn="박스"),
    "en": dict(title="Supply Proposal", to="Prepared for {b}", company="Company Profile", terms="Terms of Trade",
               price="Products & Pricing", products="Product Details",
               head=["No", "Image", "Product", "Size", "KR Retail", "Unit Price", "Units/Ctn", "MOQ"],
               tbd="TBD", date="Date", valid="Valid until", contact="Contact", days="days",
               note="Price basis: {basis} · Currency {cur} · VAT zero-rated for export · Order unit = carton",
               desc="상세설명_EN", name="영문명", cert="Certifications", how="How to use", key="Key ingredients",
               ctn="ctn"),
}
BASIS = {"domestic": "국내 공급가", "exw": "EXW Jeju (ex-factory)", "fob": "FOB Korea", "fob1000": "FOB Korea, 1,000 pcs+"}
DEFAULT_TERMS = {
    "ko": {"인도조건": "협의", "결제": "발주 시 선금 50%, 출고 전 잔금 50%", "유통기한": "제조일로부터 36개월 (품목별 상이)",
           "최소발주": "품목당 1박스부터"},
    "en": {"Incoterms": "To be agreed", "Payment": "T/T 50% with order, 50% before shipment",
           "Shelf life": "36 months from manufacture (varies by item)", "MOQ": "From 1 carton per item"},
}
COMPANY_KEYS = [("회사명", "Company"), ("브랜드", "Brand"), ("공장주소_출고지", "Address"), ("회사인증", "Certifications"),
                ("지식재산", "IP"), ("수출국가", "Export markets"), ("홈페이지", "Website")]


def e(v):
    return html.escape("" if v is None else str(v))


def img_tag(path, cls=""):
    if blank(path):
        return ""
    full = path if os.path.isabs(path) else os.path.join(ROOT, path)
    if not os.path.exists(full):
        return ""
    mime = mimetypes.guess_type(full)[0] or "image/png"
    data = base64.b64encode(open(full, "rb").read()).decode()
    return f'<img class="{cls}" src="data:{mime};base64,{data}">'


def money(v, cur):
    if not isinstance(v, (int, float)):
        return None
    return f"₩{v:,.0f}" if cur == "KRW" else f"${v:,.2f}"


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--products", required=True)
    ap.add_argument("--price", choices=PRICE, default="exw")
    ap.add_argument("--lang", choices=T, default="en")
    ap.add_argument("--buyer", required=True)
    ap.add_argument("--country", default="")
    ap.add_argument("--terms")
    ap.add_argument("--valid-days", type=int, default=30)
    ap.add_argument("--master", default=DEFAULT_MASTER)
    ap.add_argument("--out")
    ap.add_argument("--html-only", action="store_true")
    a = ap.parse_args()

    m = load_master(a.master)
    t = T[a.lang]
    lang_col = "영문" if a.lang == "en" else "국문"
    field, cur = PRICE[a.price]
    codes = [c.strip() for c in a.products.split(",") if c.strip()]
    today = dt.date.today()
    missing = []

    def comp(key):
        row = m["company"].get(key, {})
        return row.get(lang_col) or row.get("영문") or row.get("국문")

    # 회사·조건
    ko_label = {"공장주소_출고지": "주소", "회사인증": "인증", "수출국가": "수출 국가"}
    company_rows = "".join(
        f"<tr><td>{e(ko_label.get(ko, ko) if a.lang == 'ko' else en)}</td><td>{e(comp(ko))}</td></tr>"
        for ko, en in COMPANY_KEYS if comp(ko))
    terms = json.load(open(a.terms, encoding="utf-8")) if a.terms else DEFAULT_TERMS[a.lang]
    term_rows = "".join(f"<tr><td>{e(k)}</td><td>{e(v)}</td></tr>" for k, v in terms.items())

    # 가격표
    rows = []
    for i, code in enumerate(codes, 1):
        p, pr = m["products"].get(code), m["prices"].get(code, {})
        if not p:
            missing.append(f"{code}: 제품 없음")
            continue
        price = money(pr.get(field), cur)
        if price is None:
            missing.append(f"{code} {p.get('국문명')}: {field}")
        moq = pr.get("MOQ_박스")
        moq_txt = f"{moq} {t['ctn']}" if moq else "-"
        rows.append(
            f"<tr><td class='c'>{i}</td><td class='c'>{img_tag(p.get('이미지'))}</td>"
            f"<td>{e(p.get(t['name']) or p.get('영문명'))}</td><td>{e(p.get('용량'))}</td>"
            f"<td class='num'>{e(money(p.get('소비자가_KRW'), 'KRW') or '-')}</td>"
            f"<td class='num'>{e(price) if price else '<span class=missing>' + t['tbd'] + '</span>'}</td>"
            f"<td class='num'>{e(p.get('박스입수량') or '-')}</td>"
            f"<td class='c'>{e(moq_txt)}</td></tr>")

    # 상세 카드
    cards = []
    for code in codes:
        p = m["products"].get(code)
        if not p:
            continue
        desc = p.get(t["desc"])
        if blank(desc):
            missing.append(f"{code} {p.get('국문명')}: {t['desc']}")
        tags = [x.strip() for x in str(p.get("인증") or "").split(";") if x.strip()]
        body = [f"<h3>{e(p.get(t['name']) or p.get('영문명'))}</h3>",
                f"<div class='sub'>{e(p.get('용량'))}{' · ' + e(p.get('한줄소개_EN')) if a.lang == 'en' and p.get('한줄소개_EN') else ''}</div>",
                "".join(f"<span class='tag'>{e(x)}</span>" for x in tags)]
        if desc:
            body.append(f"<p>{e(desc)}</p>")
        if a.lang == "en" and p.get("핵심성분_EN"):
            body.append(f"<p><span class='lbl'>{t['key']}</span><br>{e(p['핵심성분_EN'])}</p>")
        if a.lang == "en" and p.get("사용법_EN"):
            body.append(f"<p><span class='lbl'>{t['how']}</span><br>{e(p['사용법_EN'])}</p>")
        cards.append(f"<div class='card'>{img_tag(p.get('이미지')) or '<div></div>'}<div>{''.join(body)}</div></div>")

    contact = comp("담당자")
    meta = (f"<b>{e(comp('회사명'))}</b> · {e(comp('브랜드'))}<br>"
            f"{t['contact']}: {e(contact)} · {e(comp('이메일'))} · {e(comp('전화'))}<br>"
            f"{t['date']}: {today:%Y-%m-%d} · {t['valid']}: {today + dt.timedelta(days=a.valid_days):%Y-%m-%d}")
    to_line = t["to"].format(b=a.buyer + (f" ({a.country})" if a.country else ""))
    img_dir = os.path.join(AGENT, "자료", "이미지")
    logo = img_tag(os.path.join(img_dir, "logo_dailish.png"), "dailish")
    uni_logo = img_tag(os.path.join(img_dir, "site", "unijeju_logo.png"), "uni")
    # 표지 3기둥: unijeju.com 메인 'ABOUT US' 문구 그대로
    pillars_src = [
        ("icon_drop.png", "DAILISH", "Every day just like new skin", "피부는 매일 새롭게 태어나야 합니다"),
        ("icon_globe.png", "UNIJEJU", "Creative fusion product", "창조적 융합 MICE 상품"),
        ("icon_ribbon.png", "Certification", "Global DAILISH, To Develop UNIJEJU", "글로벌 DAILISH, 발전하는 UNIJEJU"),
    ]
    pillars = "".join(
        f"<div class='pillar'>{img_tag(os.path.join(img_dir, 'site', ic))}<div class='t'>{e(tt)}</div>"
        f"<div class='d'>'{e(en if a.lang == 'en' else ko)}'</div></div>" for ic, tt, en, ko in pillars_src)
    to_sub = (f"{len(codes)} products · {BASIS[a.price]} · {cur}" if a.lang == "en"
              else f"{len(codes)}개 품목 · {BASIS[a.price]} · {cur}")
    footer = (f"<span><b>{e(comp('회사명'))}</b> · {e(comp('공장주소_출고지') or '')}</span>"
              f"<span>T {e(comp('전화'))} · {e(comp('이메일'))}</span>")

    tpl = open(os.path.join(AGENT, "templates", "기본제안서.html"), encoding="utf-8").read()
    out_html = (tpl.replace("{{LANG}}", a.lang).replace("{{TITLE}}", t["title"]).replace("{{TO_LINE}}", e(to_line))
                .replace("{{TO_SUB}}", e(to_sub)).replace("{{UNI_LOGO}}", uni_logo).replace("{{PILLARS}}", pillars)
                .replace("{{FOOTER}}", footer)
                .replace("{{LOGO}}", logo).replace("{{COVER_META}}", meta)
                .replace("{{H_COMPANY}}", t["company"]).replace("{{COMPANY_ROWS}}", company_rows)
                .replace("{{H_TERMS}}", t["terms"]).replace("{{TERM_ROWS}}", term_rows)
                .replace("{{H_PRICE}}", t["price"]).replace("{{PRICE_HEAD}}", "".join(f"<th>{h}</th>" for h in t["head"]))
                .replace("{{PRICE_ROWS}}", "".join(rows))
                .replace("{{PRICE_NOTE}}", e(t["note"].format(basis=BASIS[a.price], cur=cur)))
                .replace("{{H_PRODUCTS}}", t["products"]).replace("{{PRODUCT_CARDS}}", "".join(cards)))

    out = a.out or os.path.join(AGENT, "출력", f"{today:%y%m%d}_{a.buyer.replace(' ', '')}_Proposal_UNIJEJU.pdf")
    os.makedirs(os.path.dirname(os.path.abspath(out)), exist_ok=True)
    html_path = os.path.splitext(out)[0] + ".html"
    open(html_path, "w", encoding="utf-8").write(out_html)
    print(f"HTML: {html_path}")
    if not a.html_only:
        subprocess.run([sys.executable, os.path.join(os.path.dirname(__file__), "to_pdf.py"), html_path, "--out", out],
                       check=True)
    if missing:
        print("누락 (제안서에 TBD/빈칸으로 표시됨):")
        for x in missing:
            print("  - " + x)


if __name__ == "__main__":
    main()
