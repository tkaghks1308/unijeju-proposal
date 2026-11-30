"""유앤아이제주 내부용 제안서 사이트.

실행: python3 제안서에이전트/web/app.py   →  http://127.0.0.1:5055
- 이 컴퓨터에서만 열린다(127.0.0.1). 다른 사람과 같이 쓰려면 README 참고.
- 모든 값은 기초자료박스.xlsx 에서 읽고, 화면에서 고친 값도 그 파일에 저장한다.
- 제안서 생성은 tools/ 의 스크립트(validate, render_proposal, fill_form, to_pdf)를 그대로 호출한다.
"""
import datetime as dt
import json
import os
import re
import subprocess
import sys
import uuid

from flask import Flask, abort, flash, redirect, render_template, request, send_from_directory, url_for

HERE = os.path.dirname(os.path.abspath(__file__))
AGENT = os.path.dirname(HERE)
TOOLS = os.path.join(AGENT, "tools")
OUT = os.path.join(AGENT, "출력")
BUYERS = os.path.join(AGENT, "buyers")
TMP = os.path.join(HERE, "_tmp")
sys.path.insert(0, TOOLS)
from master import DEFAULT_MASTER, blank, convert, load_master, save_fields  # noqa: E402

app = Flask(__name__)
app.secret_key = "unijeju-internal"
PY = sys.executable

PRICE_OPTS = [("exw", "EXW 제주공장도 (원화)", "EXW공급가_KRW"), ("fob", "FOB 1박스 (달러)", "FOB_1박스_USD"),
              ("fob1000", "FOB 1,000개 이상 (달러)", "FOB_1000개_USD"), ("domestic", "국내 공급가 (원화)", "국내공급가_KRW")]
DEFAULT_TERMS = {
    "en": "Incoterms: To be agreed\nPayment: T/T 50% with order, 50% before shipment\n"
          "Shelf life: 36 months from manufacture (varies by item)\nMOQ: From 1 carton per item",
    "ko": "인도조건: 협의\n결제: 발주 시 선금 50%, 출고 전 잔금 50%\n유통기한: 제조일로부터 36개월 (품목별 상이)\n최소발주: 품목당 1박스부터",
}
# 화면에서 보여줄 제품 필드 묶음
PRODUCT_GROUPS = [
    ("기본", ["국문명", "영문명", "카테고리", "라인", "용량", "바코드", "HS코드", "소비자가_KRW", "제조사", "이미지"]),
    ("생산·물류", ["박스입수량", "박스규격_cm", "박스중량_kg", "총사용기한_개월", "최신제조일", "다음생산예정일"]),
    ("영문 콘텐츠", ["한줄소개_EN", "상세설명_EN", "핵심성분_EN", "사용법_EN", "비고_EN"]),
    ("국문 콘텐츠", ["상세설명_KR"]),
    ("성분·인증", ["돼지유래", "휘발성알코올", "알코올함량_pct", "비건", "전성분_INCI", "인증"]),
]
PRICE_FIELDS = ["국내공급가_KRW", "EXW공급가_KRW", "FOB_1박스_USD", "FOB_1000개_USD", "최저공급가_KRW", "MOQ_박스",
                "대량할인조건_EN", "비고"]
LONG = {"상세설명_EN", "상세설명_KR", "핵심성분_EN", "사용법_EN", "비고_EN", "전성분_INCI", "인증", "한줄소개_EN", "비고"}
CHOICES = {"돼지유래": ["", "없음", "있음", "확인 필요"], "휘발성알코올": ["", "미함유", "함유", "확인 필요"],
           "비건": ["", "예", "아니오", "확인 필요"], "카테고리": ["화장품", "식품"]}
KEY_FIELDS = ["영문명", "용량", "소비자가_KRW", "박스입수량", "최신제조일", "총사용기한_개월", "한줄소개_EN", "상세설명_EN",
              "상세설명_KR", "전성분_INCI", "이미지"]


def completeness(p, pr):
    have = sum(0 if blank(p.get(f)) else 1 for f in KEY_FIELDS)
    prices = sum(0 if blank(pr.get(f)) else 1 for f in ("국내공급가_KRW", "EXW공급가_KRW", "FOB_1박스_USD"))
    total = len(KEY_FIELDS) + 3
    draft = any(isinstance(v, str) and ("[초안]" in v or re.search(r"\bTBC\b|확인 필요", v)) for v in p.values())
    return round((have + prices) / total * 100), draft


def buyers():
    out = []
    for f in sorted(os.listdir(BUYERS)):
        if f.endswith(".json") and not f.startswith("_") and "_mapping" not in f:
            b = json.load(open(os.path.join(BUYERS, f), encoding="utf-8"))
            mp = os.path.join(AGENT, "..", b.get("mapping", "")) if b.get("mapping") else None
            if mp and os.path.exists(os.path.normpath(mp)):
                b["_file"] = f
                b["_mapping_path"] = os.path.normpath(mp)
                out.append(b)
    return out


def outputs(limit=30):
    if not os.path.isdir(OUT):
        return []
    files = [f for f in os.listdir(OUT) if f.lower().endswith((".pdf", ".xlsx")) and not f.startswith("~")]
    files.sort(key=lambda f: os.path.getmtime(os.path.join(OUT, f)), reverse=True)
    return [{"name": f, "time": dt.datetime.fromtimestamp(os.path.getmtime(os.path.join(OUT, f))).strftime("%m-%d %H:%M")}
            for f in files[:limit]]


def safe_name(s):
    return re.sub(r"[^\w가-힣\-]+", "", s.replace(" ", ""))[:40] or "Buyer"


def unique_stem(stem):
    """같은 날 같은 바이어로 다시 만들면 _2, _3 … 을 붙여 기존 파일(승인본 등)을 덮어쓰지 않는다."""
    s, n = stem, 1
    while any(os.path.exists(os.path.join(OUT, s + ext)) for ext in (".pdf", ".xlsx")):
        n += 1
        s = f"{stem}_{n}"
    return s


def run(args):
    r = subprocess.run([PY] + args, capture_output=True, text=True, cwd=os.path.dirname(AGENT))
    return r.returncode, (r.stdout or "") + (r.stderr or "")


@app.context_processor
def inject():
    return {"today": dt.date.today().isoformat()}


# ---------------------------------------------------------------- 화면
@app.route("/")
def home():
    m = load_master()
    prods = []
    for code, p in m["products"].items():
        pr = m["prices"].get(code, {})
        pct, draft = completeness(p, pr)
        prods.append({"code": code, "p": p, "pr": pr, "pct": pct, "draft": draft})
    return render_template("home.html", prods=prods, price_opts=PRICE_OPTS, terms=DEFAULT_TERMS,
                           buyers=buyers(), outputs=outputs(8))


@app.route("/generate", methods=["POST"])
def generate():
    f = request.form
    codes = f.getlist("products")
    if not codes:
        flash("품목을 하나 이상 고르세요.")
        return redirect(url_for("home"))
    mode = f.get("mode", "basic")
    ship = f.get("ship_date") or (dt.date.today() + dt.timedelta(days=30)).isoformat()
    rid = dt.datetime.now().strftime("%y%m%d_%H%M%S_") + uuid.uuid4().hex[:4]
    os.makedirs(TMP, exist_ok=True)
    os.makedirs(OUT, exist_ok=True)
    result = {"id": rid, "mode": mode, "products": codes, "ship_date": ship, "files": [], "log": ""}

    if mode == "basic":
        buyer_name = f.get("buyer", "").strip() or "Buyer"
        lang, price = f.get("lang", "en"), f.get("price", "exw")
        price_field = dict((k, fld) for k, _, fld in PRICE_OPTS)[price]
        stem = unique_stem(f"{dt.date.today():%y%m%d}_{safe_name(buyer_name)}_Proposal_UNIJEJU")
        # 이번 생성용 검사 기준 (언어·가격 기준에 맞춤)
        req = (["영문명", "용량", "소비자가_KRW", "박스입수량", "한줄소개_EN", "상세설명_EN"] if lang == "en"
               else ["국문명", "용량", "소비자가_KRW", "박스입수량", "상세설명_KR"])
        profile = {"name": buyer_name, "short": safe_name(buyer_name), "language": lang, "price_field": price_field,
                   "min_remaining_shelf_life_months": int(f["min_shelf"]) if f.get("min_shelf") else None,
                   "required_company_fields": [["회사명", "영문" if lang == "en" else "국문"], ["이메일", "영문"]],
                   "required_product_fields": req, "blocking_fields": [price_field], "required_files": []}
        prof_path = os.path.join(TMP, rid + "_profile.json")
        json.dump(profile, open(prof_path, "w", encoding="utf-8"), ensure_ascii=False)
        terms = {}
        for line in f.get("terms", "").splitlines():
            if ":" in line:
                k, v = line.split(":", 1)
                terms[k.strip()] = v.strip()
        terms_path = os.path.join(TMP, rid + "_terms.json")
        json.dump(terms, open(terms_path, "w", encoding="utf-8"), ensure_ascii=False)
        val_json = os.path.join(TMP, rid + "_val.json")
        _, log1 = run([os.path.join(TOOLS, "validate.py"), "--buyer", prof_path, "--products", ",".join(codes),
                       "--ship-date", ship, "--out-dir", OUT, "--stem", stem, "--json-out", val_json])
        pdf = os.path.join(OUT, stem + ".pdf")
        rc, log2 = run([os.path.join(TOOLS, "render_proposal.py"), "--products", ",".join(codes), "--price", price,
                        "--lang", lang, "--buyer", buyer_name, "--country", f.get("country", ""),
                        "--terms", terms_path, "--valid-days", f.get("valid_days") or "30", "--out", pdf])
        html_tmp = os.path.splitext(pdf)[0] + ".html"
        if os.path.exists(html_tmp):
            os.replace(html_tmp, os.path.join(TMP, rid + ".html"))
        result.update(buyer=buyer_name, lang=lang, price_label=dict((k, l) for k, l, _ in PRICE_OPTS)[price],
                      log=log1 + log2)
        if rc == 0 and os.path.exists(pdf):
            result["files"].append(os.path.basename(pdf))
    else:
        b = next((x for x in buyers() if x["_file"] == mode), None)
        if not b:
            abort(400)
        stem = unique_stem(f"{dt.date.today():%y%m%d}_{b.get('short', 'Buyer')}_Supply_Proposal_UNIJEJU")
        mapping = json.load(open(b["_mapping_path"], encoding="utf-8"))
        notes = f.get("notes", "").strip()
        if notes and mapping.get("notes_cell"):
            mapping.setdefault("cells", []).append({"cell": mapping["notes_cell"], "value": notes})
        run_map = os.path.join(TMP, rid + "_mapping.json")
        json.dump(mapping, open(run_map, "w", encoding="utf-8"), ensure_ascii=False)
        xlsx = os.path.join(OUT, stem + ".xlsx")
        form = os.path.normpath(os.path.join(AGENT, "..", mapping.get("form") or b["form"]))
        rc, log1 = run([os.path.join(TOOLS, "fill_form.py"), form, run_map, xlsx, "--products", ",".join(codes)])
        fill_log = os.path.splitext(xlsx)[0] + ".fill_log.json"
        val_json = os.path.join(TMP, rid + "_val.json")
        _, log2 = run([os.path.join(TOOLS, "validate.py"), "--buyer", os.path.join(BUYERS, b["_file"]),
                       "--products", ",".join(codes), "--ship-date", ship, "--fill-log", fill_log,
                       "--out-dir", OUT, "--stem", stem, "--json-out", val_json])
        log3 = ""
        if rc == 0:
            _, log3 = run([os.path.join(TOOLS, "to_pdf.py"), xlsx, "--landscape"])
            result["files"] += [os.path.basename(xlsx)]
            if os.path.exists(os.path.splitext(xlsx)[0] + ".pdf"):
                result["files"].insert(0, stem + ".pdf")
        if os.path.exists(fill_log):
            os.replace(fill_log, os.path.join(TMP, rid + "_fill_log.json"))
        result.update(buyer=b["name"], lang=b.get("language"), price_label=b.get("price_field"), log=log1 + log2 + log3)

    if os.path.exists(val_json):
        v = json.load(open(val_json, encoding="utf-8"))
        result["validation"] = v
        if v.get("request_sheet"):
            result["files"].append(os.path.basename(v["request_sheet"]))
        if v.get("report"):
            result["report_md"] = open(v["report"], encoding="utf-8").read()
    json.dump(result, open(os.path.join(TMP, rid + ".json"), "w", encoding="utf-8"), ensure_ascii=False, default=str)
    return redirect(url_for("result", rid=rid))


@app.route("/result/<rid>")
def result(rid):
    p = os.path.join(TMP, re.sub(r"[^\w]", "", rid) + ".json")
    if not os.path.exists(p):
        abort(404)
    r = json.load(open(p, encoding="utf-8"))
    m = load_master()
    names = {c: m["products"].get(c, {}).get("국문명", c) for c in r["products"]}
    return render_template("result.html", r=r, names=names)


@app.route("/master")
def master_view():
    m = load_master()
    prods = []
    for code, p in m["products"].items():
        pr = m["prices"].get(code, {})
        pct, draft = completeness(p, pr)
        missing = [f for f in KEY_FIELDS if blank(p.get(f))]
        prods.append({"code": code, "p": p, "pr": pr, "pct": pct, "draft": draft, "missing": missing})
    return render_template("master.html", prods=prods, company=m["company"], files=m["files"], owners=m["owners"],
                           settings=m["settings"], master_path=DEFAULT_MASTER)


@app.route("/master/product/<code>", methods=["GET", "POST"])
def product_edit(code):
    m = load_master()
    if code not in m["products"]:
        abort(404)
    if request.method == "POST":
        errors, changes = [], []
        pf, prf = {}, {}
        for _, fields in PRODUCT_GROUPS:
            for fld in fields:
                if fld in request.form:
                    try:
                        pf[fld] = convert(fld, request.form[fld])
                    except ValueError as ex:
                        errors.append(str(ex))
        for fld in PRICE_FIELDS:
            if fld in request.form:
                try:
                    prf[fld] = convert(fld, request.form[fld])
                except ValueError as ex:
                    errors.append(str(ex))
        if errors:
            for x in errors:
                flash("저장 안 됨 — " + x)
            return redirect(url_for("product_edit", code=code))
        try:
            changes += save_fields("제품", code, pf)
            changes += save_fields("가격정책", code, prf)
        except PermissionError:
            flash("기초자료박스.xlsx 가 엑셀에서 열려 있어 저장하지 못했습니다. 엑셀을 닫고 다시 저장하세요.")
            return redirect(url_for("product_edit", code=code))
        flash(f"{code} 저장: {len(changes)}칸 변경" + (" — " + ", ".join(c[0] for c in changes) if changes else ""))
        return redirect(url_for("product_edit", code=code))
    p, pr = m["products"][code], m["prices"].get(code, {})
    pct, draft = completeness(p, pr)
    return render_template("product.html", code=code, p=p, pr=pr, groups=PRODUCT_GROUPS, price_fields=PRICE_FIELDS,
                           long=LONG, choices=CHOICES, pct=pct, codes=list(m["products"]))


@app.route("/master/company", methods=["POST"])
def company_edit():
    m = load_master()
    n = 0
    try:
        for key in m["company"]:
            for lang in ("국문", "영문"):
                fk = f"{key}|{lang}"
                if fk in request.form:
                    n += len(save_fields("회사정보", key, {lang: convert(key, request.form[fk])}))
        for o in m["owners"]:
            fields = {}
            for col in ("담당자", "이메일"):
                fk = f"owner|{o['영역']}|{col}"
                if fk in request.form:
                    fields[col] = convert(col, request.form[fk])
            n += len(save_fields("담당자", o["영역"], fields))
    except PermissionError:
        flash("기초자료박스.xlsx 가 엑셀에서 열려 있어 저장하지 못했습니다.")
        return redirect(url_for("master_view"))
    flash(f"회사정보·담당자 저장: {n}칸 변경")
    return redirect(url_for("master_view") + "#company")


@app.route("/outputs")
def outputs_view():
    return render_template("outputs.html", outputs=outputs(200))


@app.route("/files/<path:name>")
def files(name):
    return send_from_directory(OUT, name, as_attachment=request.args.get("dl") == "1")


@app.route("/preview/<rid>")
def preview(rid):
    return send_from_directory(TMP, re.sub(r"[^\w]", "", rid) + ".html")


@app.route("/img/<path:name>")
def img(name):
    if not name.startswith("제안서에이전트/자료/"):  # 이미지 폴더 밖은 열지 않음
        abort(404)
    return send_from_directory(os.path.dirname(AGENT), name)


if __name__ == "__main__":
    port = int(os.environ.get("PORT", 5055))
    app.run(host="127.0.0.1", port=port, debug=False)
