#!/usr/bin/env python3
"""HR 퇴직 위험 대시보드 생성 (외부 CDN 없는 단일 HTML 2종).

  python make_dashboard.py --results <결과 파일> \
      [--source <원본.xlsx>] [--salt 솔트] [--out-dir <출력폴더>]

출력: dashboard.html(담당자용, anon_id 포함) / dashboard_share.html(공유용, 개인 데이터 없음)
템플릿: ../assets/dashboard_template.html (생성 시 데이터를 삽입해 외부 파일 없는 단일 HTML로 만든다)
의존성: xlsx 입력 시에만 openpyxl (results.json만 쓰면 표준 라이브러리로 충분)
종료 코드: 0 정상, 1 입력 오류, 2 기준일 불일치, 3 익명 ID 매칭 실패
"""
import argparse, collections, datetime as dt, hashlib, json, os, re, sys
from pathlib import Path

DEFAULT_SALT = "hr-risk-default-salt"   # analyze.py 기본값과 동일해야 한다
MIN_ORG_N = 5
METRICS = ["ot_level", "ot_change", "rating_drop", "rating_low", "tenure", "attendance", "leave_low"]
RATING = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1}
GRADES4 = ("상", "중", "하", "미분류")
FORBIDDEN_KEYS ={"name", "employee_id", "이름", "사번"}
JSON_VAL_KEYS = {"by_grade", "feature_auc", "weights", "grade_cuts", "org_cuts"}


def die(msg, code=1):
    print("오류: " + msg, file=sys.stderr)
    sys.exit(code)


def need_openpyxl():
    try:
        import openpyxl
        return openpyxl
    except ImportError:
        die("엑셀 입력에는 openpyxl이 필요합니다. 준비된 파이썬 환경을 사용하거나 원본을 생략하고 results.json을 입력하세요.")


def to_date(v):
    if isinstance(v, dt.datetime):
        return v.date()
    if isinstance(v, dt.date):
        return v
    if isinstance(v, str) and v.strip():
        try:
            return dt.date.fromisoformat(v.strip()[:10])
        except ValueError:
            return None
    return None


def pay_month_key(v):
    """pay_month(datetime/date, 'YYYY-MM', 'YYYY-MM-DD') -> 연*12+월. 파싱 불가면 None."""
    if isinstance(v, dt.date):
        return v.year * 12 + v.month
    if isinstance(v, str):
        s = v.strip()
        try:
            y, m = int(s[:4]), int(s[5:7])
        except ValueError:
            return None
        return y * 12 + m if s[4:5] == "-" and 1 <= m <= 12 else None
    return None


def mean(xs):
    xs = [x for x in xs if x is not None]
    return sum(xs) / len(xs) if xs else None


def r1(v, nd=1):
    return None if v is None else round(v, nd)


def org_labels(employees):
    """(division, org_unit) 복합 키 -> 표시 라벨. 같은 부서명이 여러 본부에 있으면 '본부 / 부서'로 구분한다."""
    keys = {(e.get("division"), e.get("org_unit")) for e in employees}
    same = collections.Counter(k[1] for k in keys)
    txt = lambda v: "(미지정)" if v is None else str(v)
    return {k: txt(k[1]) if same[k[1]] == 1 else f"{txt(k[0])} / {txt(k[1])}" for k in keys}


def load_results(path):
    if path.lower().endswith(".json"):
        with open(path, encoding="utf-8") as f:
            d = json.load(f)
        return {"as_of": d["as_of"], "employees": d["employees"], "orgs": d["orgs"], "validation": d["validation"]}
    ox = need_openpyxl()
    wb = ox.load_workbook(path, data_only=True)
    for n in ("직원별", "조직별", "검증"):
        if n not in wb.sheetnames:
            die(f"결과 엑셀에 '{n}' 시트가 없습니다.")

    def rows(n):
        it = wb[n].iter_rows(values_only=True)
        head = next(it, None)
        if head is None:
            return []
        return [dict(zip(head, r)) for r in it if any(c is not None for c in r)]
    val = {}
    for r in rows("검증"):
        key, v = r.get("항목"), r.get("값")
        if key in JSON_VAL_KEYS and isinstance(v, str):
            try:
                v = json.loads(v)
            except json.JSONDecodeError as ex:
                die(f"검증 시트 '{key}' JSON 파싱 실패: {ex}")
        val[key] = v
    return {"as_of": str(val.get("as_of", "")), "employees": rows("직원별"), "orgs": rows("조직별"), "validation": val}


def check_results(res):
    if not res["as_of"]:
        die("결과 파일에서 기준일(as_of)을 찾을 수 없습니다.")
    for e in res["employees"]:
        bad = FORBIDDEN_KEYS & set(e)
        if bad:
            die(f"결과 파일에 직접 식별자 필드가 있습니다({', '.join(sorted(bad))}). 처리를 중단합니다.")
    if not res["employees"]:
        die("결과 파일에 직원 행이 없습니다.")
    ids = [e["anon_id"] for e in res["employees"]]
    if len(ids) != len(set(ids)):
        die("결과 파일의 anon_id가 중복됩니다.")
    if res["validation"].get("input_rows") not in (None, len(res["employees"])):
        die("결과 파일의 입력 행 수와 직원 행 수가 다릅니다(인원 누락 의심).")


def load_source(path, salt, res):
    """원본 엑셀 -> anon_id 기준 실제 지표/추이. employee_id는 해시 변환 직후 버리고, name 컬럼은 읽지 않는다."""
    ox = need_openpyxl()
    wb = ox.load_workbook(path, data_only=True, read_only=True)

    def rows(sheet, cols):
        if sheet not in wb.sheetnames:
            return []
        it = wb[sheet].iter_rows(values_only=True)
        head = next(it, None)
        if head is None:
            return []
        head = list(head)
        idx = {c: head.index(c) for c in cols if c in head}
        return [{c: (r[i] if i < len(r) else None) for c, i in idx.items()}
                for r in it if any(x is not None for x in r)]

    try:
        overview = rows("개요", ["항목", "내용"])
        emp_rows = rows("v_employees_current", ["employee_id", "as_of"])
        att_rows = rows("v_attendance_monthly", ["employee_id", "pay_month", "overtime_hours"])
        rev_rows = rows("hr_performance_reviews", ["employee_id", "status", "final_rating", "finalized_at"])
        comp_rows = rows("hr_compensation_history", ["employee_id", "effective_from", "change_pct"])
    finally:
        wb.close()

    # 기준일 확인
    src_asof = None
    for r in overview:
        if r.get("항목") == "기준일":
            src_asof = to_date(r.get("내용"))
    if src_asof is None and emp_rows:
        src_asof = to_date(emp_rows[0].get("as_of"))
    if src_asof is None:
        die("원본에서 기준일을 확인할 수 없습니다(개요 시트 '기준일' 또는 v_employees_current.as_of).")
    r_asof = to_date(res["as_of"])
    if r_asof is None:
        die(f"결과 파일의 기준일을 해석할 수 없습니다: {res['as_of']}")
    if src_asof != r_asof:
        die(f"기준일 불일치: 결과 파일 {r_asof} / 원본 {src_asof}. 같은 달의 결과와 원본을 사용하세요. 대시보드를 만들지 않고 중단합니다.", 2)
    cur_m = r_asof.year * 12 + r_asof.month

    def anon(eid):
        return "E-" + hashlib.sha256((salt + str(eid)).encode()).hexdigest()[:8]

    org = {e["anon_id"]: e["org_unit"] for e in res["employees"]}
    org_key = {e["anon_id"]: (e.get("division"), e["org_unit"]) for e in res["employees"]}
    valid = set(org)
    found = {anon(r["employee_id"]) for r in emp_rows} & valid
    if len(found) != len(valid):
        die(f"익명 ID 매칭 실패: 결과 {len(valid)}명 중 {len(found)}명만 원본과 일치합니다. --salt 값이 분석 때와 같은지 확인하세요.", 3)

    ot = collections.defaultdict(dict)           # anon -> {월키: 연장근로}
    for r in att_rows:
        a, mk = anon(r["employee_id"]), pay_month_key(r.get("pay_month"))
        if a in valid and mk is not None and mk <= cur_m and r.get("overtime_hours") is not None:   # 기준월 이후 제외
            ot[a][mk] = float(r["overtime_hours"])
    rate = {}
    for r in rev_rows:
        a, fd = anon(r["employee_id"]), to_date(r.get("finalized_at"))
        if a in valid and r.get("status") == "확정" and fd and fd <= r_asof and r.get("final_rating") in RATING:
            if a not in rate or fd >= rate[a][0]:
                rate[a] = (fd, r["final_rating"])
    raise_ = {}
    for r in comp_rows:
        a, ef = anon(r["employee_id"]), to_date(r.get("effective_from"))
        if a in valid and ef and ef <= r_asof and r.get("change_pct") is not None:
            if a not in raise_ or ef >= raise_[a][0]:
                raise_[a] = (ef, float(r["change_pct"]))

    actual = {}
    for a in valid:
        last3 = [ot[a][m] for m in range(cur_m - 2, cur_m + 1) if m in ot[a]]
        actual[a] = {"ot3": round(mean(last3), 1) if last3 else None,
                     "rating": rate[a][1] if a in rate else None,
                     "raise": round(raise_[a][1], 1) if a in raise_ else None}
    months = sorted({m for a in ot for m in ot[a]})
    label = lambda m: f"{(m - 1) // 12}-{(m - 1) % 12 + 1:02d}"
    headcount = collections.Counter(org_key.values())
    names = org_labels(res["employees"])
    shown = {a for a in valid if headcount[org_key[a]] >= MIN_ORG_N}      # 5명 이상 공개 부서 소속
    trend = {"months": [label(m) for m in months], "company": [], "company_visible": [], "depts": {}}
    for m in months:
        trend["company"].append(r1(mean([ot[a][m] for a in ot if m in ot[a]])))
        trend["company_visible"].append(r1(mean([ot[a][m] for a in ot if a in shown and m in ot[a]])))
    for k, n in headcount.items():
        if n < MIN_ORG_N:
            continue
        trend["depts"][names[k]] = [r1(mean([ot[a][m] for a in ot if org_key[a] == k and m in ot[a]]))
                                    for m in months]
    return {"actual": actual, "trend": trend, "source_as_of": src_asof.isoformat()}


def build(res, src, mode):
    O = res["orgs"]
    # 빈/결측/비표준 등급은 재예측 없이 '미분류'로만 정규화한다(행 누락 금지)
    E = [dict(e, grade=(e.get("grade").strip() if isinstance(e.get("grade"), str) else e.get("grade"))
              if (e.get("grade").strip() if isinstance(e.get("grade"), str) else e.get("grade")) in GRADES4[:3] else "미분류")
         for e in res["employees"]]
    key =lambda e: (e.get("division"), e.get("org_unit"))
    hc = collections.Counter(key(e) for e in E)
    hidden = {k for k, n in hc.items() if n < MIN_ORG_N}
    visible = [e for e in E if key(e) not in hidden]
    pool = visible if mode == "share" else E
    allm = {k: mean([e.get(k) for e in pool]) for k in METRICS}
    names = org_labels(E)
    D = {"mode": mode, "as_of": res["as_of"][:10], "has_source": src is not None,
         "company_metrics": {k: r1(v) for k, v in allm.items()},
         "validation": {k: res["validation"].get(k) for k in
                        ("label_available", "n", "positives", "auc", "by_grade", "feature_auc", "base_rate_pct",
                         "excluded_future_attendance_rows", "excluded_future_review_rows", "weights", "grade_cuts", "org_cuts")}}
    orgmeta = {(o.get("division"), o.get("org_unit")): o for o in O}
    depts = []
    for k in sorted(hc, key=lambda k: (k[1] or "", k[0] or "")):
        o = orgmeta.get(k, {})
        rows = [e for e in E if key(e) == k]
        item = {"name": names[k], "division": k[0], "hidden": k in hidden}
        if k not in hidden:
            ms = {m: mean([e.get(m) for e in rows]) for m in METRICS}
            item.update({"headcount": len(rows), "org_grade": o.get("org_grade"), "org_score": o.get("org_score"),
                         "avg_score": o.get("avg_score"),
                         "grades": {g: sum(e["grade"] == g for e in rows) for g in GRADES4},
                         "metrics": {m: r1(v) for m, v in ms.items()}})
        depts.append(item)
    D["depts"] = depts
    D["hidden_orgs"] = len(hidden)
    if mode == "share":
        D["total"] = len(pool)
        D["grades"] = {g: sum(e["grade"] == g for e in pool) for g in GRADES4}
        D["missing_n"] = sum(e.get("missing_flag") == "Y" for e in pool)
        D["hidden_note"] = len(E) - len(pool)
    else:
        D["total"] = len(E)
        D["missing_n"] = sum(e.get("missing_flag") == "Y" for e in E)
        emps = []
        for e in E:
            x = {k: e.get(k) for k in ("anon_id", "division", "org_unit", "grade", "score", "top_factors",
                                      "missing_flag", "missing_items", *METRICS)}
            x["dept"] = names[key(e)]
            if src:
                x["actual"] = src["actual"][e["anon_id"]]
            emps.append(x)
        D["employees"] = emps
        if src:
            ac = list(src["actual"].values())
            ratings = [RATING[a["rating"]] for a in ac if a["rating"]]
            D["company_actual"] = {"ot3": r1(mean([a["ot3"] for a in ac])),
                                   "rating": r1(mean(ratings), 2),
                                   "raise": r1(mean([a["raise"] for a in ac]))}
    if src:
        T = dict(src["trend"])
        visible_company = T.pop("company_visible")
        if mode == "share":
            T["company"] = visible_company      # 비공개 부서 인원은 회사 평균에서도 제외
        D["trend"] = T
    else:
        D["trend"] = None
    return D


TEMPLATE_PATH = Path(__file__).resolve().parent.parent / "assets" / "dashboard_template.html"
FULL_HTML = re.compile(r"<!--@FULL-->.*?<!--@/FULL-->", re.S)
FULL_JS = re.compile(r"/\*@FULL\*/.*?/\*@/FULL\*/", re.S)
FULL_MARKS = ("<!--@FULL-->", "<!--@/FULL-->", "/*@FULL*/", "/*@/FULL*/")


def load_template():
    try:
        return TEMPLATE_PATH.read_text(encoding="utf-8")
    except OSError as ex:
        die(f"대시보드 템플릿을 읽을 수 없습니다: {TEMPLATE_PATH} ({ex})")


def render(D):
    share = D["mode"] == "share"
    text = load_template()
    if share:
        text = FULL_JS.sub("", FULL_HTML.sub("", text))      # 개인 UI/JS는 생성 단계에서 제외
        nums = {"ORG": 2, "TREND": 3, "DETAIL": 4}
    else:
        for m in FULL_MARKS:
            text = text.replace(m, "")
        nums = {"ORG": 3, "TREND": 4, "DETAIL": 5}
    for k, v in nums.items():
        text = text.replace(f"__N_{k}__", str(v))
    data = (json.dumps(D, ensure_ascii=False).replace("</", "<\\/")
            .replace("\u2028", "\\u2028").replace("\u2029", "\\u2029"))
    out = text.replace("__DATA__", data)
    if share and "anon_id" in out:
        die("공유용 대시보드에 anon_id 문자열이 남았습니다. 생성을 중단합니다.")
    return out


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("--results", "--input", dest="results", required=True, help="퇴직위험_결과_YYYYMM.xlsx 또는 results.json")
    ap.add_argument("--source", default=None, help="(선택) 같은 달 원본 인사데이터 엑셀")
    ap.add_argument("--salt", default=DEFAULT_SALT, help="analyze.py 실행 때 쓴 --salt 와 같은 값")
    ap.add_argument("--out-dir", default=None, help="기본: 결과 파일이 있는 폴더")
    a = ap.parse_args()

    if not os.path.exists(a.results):
        die(f"결과 파일이 없습니다: {a.results}")
    res = load_results(a.results)
    check_results(res)
    src = None
    if a.source:
        if not os.path.exists(a.source):
            die(f"원본 파일이 없습니다: {a.source}")
        src = load_source(a.source, a.salt, res)      # 기준일 불일치/매칭 실패 시 여기서 중단(파일 생성 전)
    out = a.out_dir or os.path.dirname(os.path.abspath(a.results))
    pages = {"dashboard.html": render(build(res, src, "full")),
             "dashboard_share.html": render(build(res, src, "share"))}
    os.makedirs(out, exist_ok=True)
    for name, html_text in pages.items():             # 두 페이지가 모두 만들어진 뒤에만 기록
        with open(os.path.join(out, name), "w", encoding="utf-8") as f:
            f.write(html_text)
        print("saved:", os.path.join(out, name))
    if not src:
        print("안내: 원본 데이터 없음 - 실제 지표와 월별 추이 패널은 사유만 표시됩니다.")


if __name__ == "__main__":
    main()
