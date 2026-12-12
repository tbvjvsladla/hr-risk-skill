#!/usr/bin/env python3
"""HR 퇴직 위험 분석. 규칙 기반 가중합 점수 + 퇴사라벨 검증(검증 전용).

사용: python analyze.py --input 파일.xlsx [--as-of 2026-04-30] [--out output] [--salt 문자열]
의존성: openpyxl
"""
import argparse, collections, datetime as dt, hashlib, json, os, statistics, sys
import openpyxl

RATING = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1}
# 지표별 가중치(합 100). 결측 지표는 가용 지표 가중치로 재정규화한다.
WEIGHTS = {"ot_level": 25, "ot_change": 15, "rating_drop": 20, "rating_low": 10,
           "tenure": 15, "attendance": 10, "leave_low": 5}
GRADE_CUTS = {"상": 50, "중": 40}      # 점수 >= 50 상, >= 40 중, 그 외 하 (합성데이터 분포 기반 보정값)
ORG_CUTS = {"상": 38, "중": 33}        # 조직 종합점수 기준(보정값)
MIN_ORG_N = 5                           # 이 미만 조직은 지표 비공개
LABEL_SHEET = "퇴사라벨"


def clamp(x, lo=0.0, hi=100.0):
    return max(lo, min(hi, x))


def read_sheet(wb, name):
    if name not in wb.sheetnames:
        return []
    it = wb[name].iter_rows(values_only=True)
    head = next(it, None)
    if head is None:
        return []
    return [dict(zip(head, r)) for r in it if any(c is not None for c in r)]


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


def grade(score, cuts):
    return "상" if score >= cuts["상"] else "중" if score >= cuts["중"] else "하"


def auc(scores, labels):
    pos = [s for s, l in zip(scores, labels) if l == 1]
    neg = [s for s, l in zip(scores, labels) if l == 0]
    if not pos or not neg:
        return None
    w = sum((p > n) + 0.5 * (p == n) for p in pos for n in neg)
    return w / (len(pos) * len(neg))


def month_key(d):
    return d.year * 12 + d.month


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--as-of", default=None, help="기준일 YYYY-MM-DD (기본: 개요 시트 기준일)")
    ap.add_argument("--out", default="output")
    ap.add_argument("--salt", default=None, help="익명 ID 솔트(월간 비교 시 동일 값 유지)")
    a = ap.parse_args()

    wb = openpyxl.load_workbook(a.input, data_only=True)
    if a.as_of:
        as_of = to_date(a.as_of)
    else:
        as_of = None
        for r in read_sheet(wb, "개요"):
            if r.get("항목") == "기준일":
                as_of = to_date(r.get("내용"))
    if as_of is None:
        sys.exit("기준일을 확인할 수 없습니다. --as-of YYYY-MM-DD 로 지정하세요.")
    salt = a.salt or "hr-risk-default-salt"
    cur_m = month_key(as_of)

    emps = read_sheet(wb, "v_employees_current")
    if not emps:
        sys.exit("v_employees_current 시트가 없습니다.")
    ids = [str(e["employee_id"]) for e in emps]
    if len(ids) != len(set(ids)):
        sys.exit("직원 ID 중복")

    # 누출 방지: 기준일 이후 확정/발생 데이터는 모두 제거
    att = collections.defaultdict(dict)
    leak_att = 0
    for r in read_sheet(wb, "v_attendance_monthly"):
        mk = pay_month_key(r.get("pay_month"))
        if mk is None:
            continue
        if mk > cur_m:
            leak_att += 1
            continue
        att[str(r["employee_id"])][mk] = r
    rev = collections.defaultdict(list)
    leak_rev = 0
    for r in read_sheet(wb, "hr_performance_reviews"):
        if r.get("status") != "확정":
            continue
        fd = to_date(r.get("finalized_at"))
        if fd is None:
            continue
        if fd > as_of:
            leak_rev += 1
            continue
        if r.get("final_rating") not in RATING:
            continue
        rev[str(r["employee_id"])].append((fd, RATING[r["final_rating"]]))

    rows = []
    for e in emps:
        eid = str(e["employee_id"])
        feats = {}
        # 초과근무: 최근 3개월 수준 / 직전 6개월 대비 증가
        recent = [att[eid][m]["overtime_hours"] for m in range(cur_m - 2, cur_m + 1) if m in att[eid]]
        prior = [att[eid][m]["overtime_hours"] for m in range(cur_m - 8, cur_m - 2) if m in att[eid]]
        recent_avg, prior_avg = mean(recent), mean(prior)
        feats["ot_level"] = clamp(recent_avg / 30 * 100) if recent_avg is not None else None       # 월 30h = 100점
        feats["ot_change"] = (clamp(50 + (recent_avg - prior_avg) / 10 * 50)
                              if recent_avg is not None and prior_avg is not None else None)
        # 평가: 최근 확정 평가 하락 / 낮은 등급
        rs = sorted(rev[eid])
        feats["rating_low"] = clamp((5 - rs[-1][1]) / 4 * 100) if rs else None
        feats["rating_drop"] = clamp(50 + (rs[-2][1] - rs[-1][1]) * 25) if len(rs) >= 2 else None
        # 근속: 3~10년 고위험(샘플 퇴사자 집중), 1년 미만 낮음. 소표본(양성 22명) 근거이므로 매월 재검증
        ten = e.get("tenure_years")
        if ten is not None:
            ten = float(ten)
            feats["tenure"] = 20 if ten < 1 else 50 if ten < 3 else 80 if ten < 10 else 40  # 샘플 검증 결과: 1년 미만 낮고 3~10년 높음
        else:
            feats["tenure"] = None
        # 근태: 최근 3개월 결근+병가+지각 (일/회)
        last3 = [att[eid][m] for m in range(cur_m - 2, cur_m + 1) if m in att[eid]]
        feats["attendance"] = clamp(sum((x["absent_days"] or 0) + (x["sick_days"] or 0) + (x["late_count"] or 0) * 0.5
                                        for x in last3) / 5 * 100) if last3 else None
        g, u = e.get("annual_leave_granted"), e.get("annual_leave_used")
        feats["leave_low"] = clamp((1 - u / g) * 100) if g and u is not None else None

        avail = {k: v for k, v in feats.items() if v is not None}
        wsum = sum(WEIGHTS[k] for k in avail)
        score = sum(WEIGHTS[k] * v for k, v in avail.items()) / wsum if wsum else 45.0   # 가용 지표 0건: 중립(중) 구간
        rounded_score = round(score, 1)
        missing = [k for k in WEIGHTS if feats[k] is None]
        contrib = sorted(((WEIGHTS[k] * v / wsum, k) for k, v in avail.items()), reverse=True)[:2] if wsum else []
        rows.append({
            "_id": eid,
            "anon_id": "E-" + hashlib.sha256((salt + eid).encode()).hexdigest()[:8],
            "division": e.get("division_name"), "org_unit": e.get("org_unit_name"),
            "job_family": e.get("job_family"), "tenure_years": ten,
            "score": rounded_score, "grade": grade(rounded_score, GRADE_CUTS),
            "top_factors": ", ".join(k for _, k in contrib),
            "missing_flag": "Y" if missing else "N", "missing_items": ", ".join(missing),
            **{k: (round(v, 1) if v is not None else None) for k, v in feats.items()},
        })
    if len(rows) != len(emps):
        sys.exit("출력 행 수 불일치(인원 누락)")
    anon = [r["anon_id"] for r in rows]
    if len(set(anon)) != len(anon):
        sys.exit("익명 ID 충돌: 솔트 변경 필요")

    # 조직 집계 (division/org_unit에 None이 섞여도 정렬 가능하도록 키 보정)
    orgs = collections.defaultdict(list)
    for r in rows:
        orgs[(r["division"], r["org_unit"])].append(r)
    org_rows = []
    for (dv, ou), rs in sorted(orgs.items(), key=lambda kv: (kv[0][0] or "", kv[0][1] or "")):
        n = len(rs)
        hi = sum(x["grade"] == "상" for x in rs) / n
        avg = statistics.mean(x["score"] for x in rs)
        osc = 0.7 * avg + 0.3 * hi * 100
        rounded_osc = round(osc, 1)
        small = n < MIN_ORG_N
        org_rows.append({"division": dv, "org_unit": ou, "headcount": n,
                         "avg_score": None if small else round(avg, 1),
                         "high_count": None if small else sum(x["grade"] == "상" for x in rs),
                         "high_ratio_pct": None if small else round(hi * 100, 1),
                         "org_score": None if small else rounded_osc,
                         "org_grade": "비공개(소규모)" if small else grade(rounded_osc, ORG_CUTS)})

    # 검증: 퇴사라벨은 여기서만 사용
    val = {"label_available": False}
    labels = {str(r["employee_id"]): r for r in read_sheet(wb, LABEL_SHEET)}
    y = [int(labels[r["_id"]]["left"]) for r in rows if r["_id"] in labels]
    if y:
        s = [r["score"] for r in rows if r["_id"] in labels]
        by = {}
        for gname in ("상", "중", "하"):
            idx = [i for i, r in enumerate(x for x in rows if x["_id"] in labels) if r["grade"] == gname]
            by[gname] = {"n": len(idx), "left": sum(y[i] for i in idx),
                         "left_rate_pct": round(sum(y[i] for i in idx) / len(idx) * 100, 1) if idx else None}
        feat_auc = {}
        for k in WEIGHTS:
            pairs = [(r[k], labels[r["_id"]]["left"]) for r in rows if r[k] is not None and r["_id"] in labels]
            fa = auc([p[0] for p in pairs], [int(p[1]) for p in pairs])
            feat_auc[k] = round(fa, 3) if fa is not None else None
        miss_ids = [r for r in rows if r["missing_flag"] == "Y" and r["_id"] in labels]
        total_auc = auc(s, y)
        val = {"label_available": True, "n": len(y), "positives": sum(y),
               "auc": round(total_auc, 3) if total_auc is not None else None, "by_grade": by, "feature_auc": feat_auc,
               "base_rate_pct": round(sum(y) / len(y) * 100, 1),
               "missing_n": len(miss_ids)}
    val.update({"input_rows": len(emps), "output_rows": len(rows),
                "excluded_future_attendance_rows": leak_att, "excluded_future_review_rows": int(leak_rev),
                "as_of": as_of.isoformat(), "weights": WEIGHTS, "grade_cuts": GRADE_CUTS, "org_cuts": ORG_CUTS})

    # 출력: 직접 식별자 제외
    os.makedirs(a.out, exist_ok=True)
    ym = as_of.strftime("%Y%m")
    pub = [{k: v for k, v in r.items() if not k.startswith("_")} for r in rows]
    pub.sort(key=lambda r: -r["score"])
    out = openpyxl.Workbook()
    def put(ws, data):
        if data:
            ws.append(list(data[0].keys()))
            for d in data:
                ws.append(list(d.values()))
    put(out.active, pub); out.active.title = "직원별"
    put(out.create_sheet("조직별"), org_rows)
    vs = out.create_sheet("검증")
    vs.append(["항목", "값"])
    for k, v in val.items():
        vs.append([k, json.dumps(v, ensure_ascii=False) if isinstance(v, (dict, list)) else v])
    xlsx = os.path.join(a.out, f"퇴직위험_결과_{ym}.xlsx")
    out.save(xlsx)
    with open(os.path.join(a.out, "results.json"), "w", encoding="utf-8") as f:
        json.dump({"as_of": as_of.isoformat(), "employees": pub, "orgs": org_rows, "validation": val},
                  f, ensure_ascii=False, indent=1)

    cnt = collections.Counter(r["grade"] for r in pub)
    top_orgs = sorted((o for o in org_rows if o["org_score"] is not None), key=lambda o: -o["org_score"])[:3]
    md = [f"# 퇴직 위험 요약 ({as_of})", "",
          f"- 분석 대상 {len(pub)}명 전원 포함 (결측 처리 {sum(r['missing_flag']=='Y' for r in pub)}명)",
          f"- 개인 등급: 상 {cnt['상']} / 중 {cnt['중']} / 하 {cnt['하']}",
          "- 위험 상위 조직: " + ", ".join(f"{o['org_unit']}({o['org_score']})" for o in top_orgs)]
    if val["label_available"]:
        auc_txt = "-" if val["auc"] is None else val["auc"]
        md.append(f"- 검증(퇴사라벨, 검증 전용): AUC {auc_txt}, 등급별 퇴사율 " +
                  ", ".join(f"{g} " + ("-" if v["left_rate_pct"] is None else f"{v['left_rate_pct']}%")
                            for g, v in val["by_grade"].items()) +
                  f" (전체 {val['base_rate_pct']}%)")
        counter = [(k, v) for k, v in val["feature_auc"].items() if v is not None and v < 0.5]
        md.append("- 반례 지표(AUC 0.5 미만, 가설과 반대 방향): " +
                  (", ".join(f"{k}({v})" for k, v in counter) if counter else "없음"))
    md += ["", "한계: 퇴사자 수십 명 이하의 소표본에 맞춘 보정값이므로 매월 재검증이 필요하다. "
           "점수는 확률이 아닌 우선순위 참고용이다.",
           "", "※ 규칙 기반 참고 지표이며 개인 평가·불이익 근거로 사용하지 않는다. 직접 식별자는 출력에 포함하지 않음."]
    with open(os.path.join(a.out, f"요약_{ym}.md"), "w", encoding="utf-8") as f:
        f.write("\n".join(md) + "\n")
    print("\n".join(md)); print("saved:", xlsx)


if __name__ == "__main__":
    main()
