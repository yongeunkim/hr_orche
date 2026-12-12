#!/usr/bin/env python3
"""hr-risk: 인사 데이터 엑셀로 퇴직 위험(확인 우선순위) 점수와 등급을 계산한다.

사용법:
  python3 hr-risk/scripts/hr_risk.py --input <원본.xlsx> [--out-dir <폴더>] [--json <01_analyst.json 경로>]

결과 (out-dir 안):
  퇴직위험_결과_YYYYMM.xlsx   직원별_위험 · 조직별_요약 · 월별_초과근무 · 분석_설명 · 메타
  요약_YYYYMM.md              3줄 요약 + 점수 의미 안내
  내부용_키매핑_YYYYMM.csv    분석키 ↔ 사번·이름 (내부 전용. 공유·업로드 금지)

원칙:
  - 대상: v_employees_current 의 기준일 현재 직원 전원(재직+휴직). 한 명도 빼지 않는다.
  - 기준일 이후 기록과 '퇴사라벨' 시트는 쓰지 않는다.
  - 성별·나이·병가·설문 미응답 등 민감 속성은 점수 입력으로 쓰지 않는다.
  - 점수는 확률이 아니라 HR이 먼저 확인할 순서다.
"""
import argparse, json, os, sys
from datetime import datetime, timedelta

import pandas as pd

# ---------------- 설정 (매달 같은 기준을 쓴다) ----------------
HIGH_CUT, MID_CUT = 40, 25          # 상 ≥ 40, 중 25~39, 하 < 25
RATING = {"S": 5, "A": 4, "B": 3, "C": 2, "D": 1}
NEVER_READ = {"퇴사라벨"}            # 미래 정보(정답) 시트
SENSITIVE = ["name", "sex", "birth_date", "age", "sick_days", "marital_status",
             "residence_district", "education", "nationality"]
ACTIONS = {
    "업무강도": "업무량·초과근무 원인 점검(팀장 1:1)",
    "평가하락": "평가 피드백·성장 경로 면담",
    "보상": "보상 수준·인상 이력 검토",
    "승진보류": "승진 요건·경력 개발 계획 논의",
    "초기근속": "온보딩·적응 상태 확인",
    "계약만료": "계약 갱신·전환 의사 확인",
    "온콜": "온콜 순번 부담 재배분 검토",
}


def die(msg):
    print(f"[hr-risk] 중단: {msg}", file=sys.stderr)
    sys.exit(2)


def load(path):
    if not os.path.exists(path):
        die(f"입력 파일이 없습니다: {path}")
    xl = pd.ExcelFile(path)
    if "v_employees_current" not in xl.sheet_names:
        die("v_employees_current 시트가 없습니다. 인사 데이터 원본 엑셀이 맞는지 확인하세요.")
    sheets = {s: xl.parse(s) for s in xl.sheet_names if s not in NEVER_READ}
    as_of = None
    if "개요" in sheets:
        ov = sheets["개요"]
        hit = ov[ov.iloc[:, 0].astype(str).str.strip() == "기준일"]
        if len(hit):
            as_of = pd.to_datetime(str(hit.iloc[0, 1])[:10])
    if as_of is None:
        v = pd.to_datetime(sheets["v_employees_current"]["as_of"]).dropna().unique()
        if len(v) != 1:
            die("기준일을 읽을 수 없습니다('개요' 시트의 기준일 또는 as_of 열).")
        as_of = pd.Timestamp(v[0])
    return sheets, as_of


def analyze(sheets, as_of):
    emp = sheets["v_employees_current"].copy()
    emp["employee_id"] = emp["employee_id"].astype(str)
    emp = emp.drop_duplicates("employee_id").reset_index(drop=True)
    ids = set(emp["employee_id"])
    ym = as_of.strftime("%Y-%m")
    log = {"기준일": as_of.strftime("%Y-%m-%d"), "제외한_기준일이후_기록": {}}

    def past(df, col, sheet):
        df = df.copy()
        df["employee_id"] = df["employee_id"].astype(str)
        d = pd.to_datetime(df[col], errors="coerce")
        n_future = int((d > as_of).sum())
        log["제외한_기준일이후_기록"][sheet] = n_future
        return df[(d <= as_of) & df["employee_id"].isin(ids)]

    # --- 근태: pay_month ≤ 기준월
    att = sheets.get("v_attendance_monthly", pd.DataFrame(columns=["employee_id", "pay_month", "overtime_hours"])).copy()
    att["employee_id"] = att["employee_id"].astype(str)
    log["제외한_기준일이후_기록"]["v_attendance_monthly"] = int((att["pay_month"].astype(str) > ym).sum())
    att = att[(att["pay_month"].astype(str) <= ym) & att["employee_id"].isin(ids)]
    att = att.drop_duplicates(["employee_id", "pay_month"])
    months = sorted(att["pay_month"].astype(str).unique())
    recent3, prior6 = months[-3:], months[-9:-3]
    ot_recent = att[att.pay_month.isin(recent3)].groupby("employee_id")["overtime_hours"].mean()
    ot_prior = att[att.pay_month.isin(prior6)].groupby("employee_id")["overtime_hours"].mean()
    att_months = att.groupby("employee_id").size()

    # --- 평가: finalized_at ≤ 기준일
    rv = past(sheets.get("hr_performance_reviews", pd.DataFrame(columns=["employee_id", "finalized_at", "final_rating"])),
              "finalized_at", "hr_performance_reviews")
    rv = rv.sort_values("finalized_at")
    last_r = rv.groupby("employee_id")["final_rating"].last()
    prev_r = rv.groupby("employee_id")["final_rating"].apply(lambda s: s.iloc[-2] if len(s) >= 2 else None)

    # --- 보상: effective_from ≤ 기준일
    cp = past(sheets.get("hr_compensation_history", pd.DataFrame(columns=["employee_id", "effective_from"])),
              "effective_from", "hr_compensation_history").sort_values("effective_from")
    cur = cp.groupby("employee_id").last()
    raises = cp[cp["change_reason"] == "정기인상"].groupby("employee_id")["change_pct"].last()
    band_pos = ((cur["base_annual_krw10k"] - cur["band_min_krw10k"]) /
                (cur["band_max_krw10k"] - cur["band_min_krw10k"]).replace(0, pd.NA)).astype(float)

    # --- 승진 심사: decided_at ≤ 기준일, 최근 2년 보류
    pr = past(sheets.get("hr_promotion_reviews", pd.DataFrame(columns=["employee_id", "decided_at", "result"])),
              "decided_at", "hr_promotion_reviews")
    pr = pr[pd.to_datetime(pr["decided_at"]) > as_of - timedelta(days=730)]
    holds = pr[pr["result"] == "보류"].groupby("employee_id").size()

    # --- 온콜: 최근 180일
    oc = past(sheets.get("hr_oncall_shifts", pd.DataFrame(columns=["employee_id", "week_start"])),
              "week_start", "hr_oncall_shifts")
    oc = oc[pd.to_datetime(oc["week_start"]) > as_of - timedelta(days=180)]
    oncall = oc.groupby("employee_id").size()

    # --- 인사발령: 기준일 이후 퇴사 기록은 세기만 하고 쓰지 않는다
    if "hr_personnel_actions" in sheets:
        past(sheets["hr_personnel_actions"], "effective_date", "hr_personnel_actions")

    df = emp[["employee_id", "name", "division_name", "org_unit_name", "job_family", "grade_title",
              "employment_type", "employment_status", "tenure_years", "contract_end_date"]].copy()
    m = lambda s: df["employee_id"].map(s)
    df["ot_recent"] = m(ot_recent).round(1)
    df["ot_delta"] = (m(ot_recent) - m(ot_prior)).round(1)
    df["att_months"] = m(att_months).fillna(0).astype(int)
    df["rating_last"] = m(last_r)
    df["rating_prev"] = m(prev_r)
    df["raise_pct"] = m(raises)
    df["band_pos"] = m(band_pos).round(2)
    df["promo_holds"] = m(holds).fillna(0).astype(int)
    df["oncall_6m"] = m(oncall).fillna(0).astype(int)
    ced = pd.to_datetime(df["contract_end_date"], errors="coerce")
    df["contract_days"] = (ced - as_of).dt.days

    # 회사 평균·기준 (비교용)
    avg = {
        "ot_recent": df["ot_recent"].mean(), "ot_delta": df["ot_delta"].mean(),
        "raise_pct": df["raise_pct"].mean(), "oncall_6m": df["oncall_6m"].mean(),
    }
    p80_ot = df["ot_recent"].quantile(0.8)
    p60_ot = df["ot_recent"].quantile(0.6)
    p20_raise = df["raise_pct"].quantile(0.2)
    p80_oncall = df["oncall_6m"].quantile(0.8)

    scores, grades, reasons, acts = [], [], [], []
    for _, r in df.iterrows():
        # 근거 부족 → 미분류 (등급을 지어내지 않는다)
        if r["att_months"] < 3 and pd.isna(r["rating_last"]):
            scores.append(None); grades.append("미분류")
            reasons.append("근태 3개월 미만·확정 평가 없음 → 판단 근거 부족")
            acts.append("데이터 보완 후 다음 달 재확인"); continue
        pts, why, tags = 0, [], []
        if pd.notna(r["ot_recent"]):
            if r["ot_recent"] >= p80_ot:
                pts += 20; why.append(f"최근3개월 초과근무 {r['ot_recent']:.1f}h (전사 {avg['ot_recent']:.1f}h)"); tags.append("업무강도")
            elif r["ot_recent"] >= p60_ot:
                pts += 10; why.append(f"최근3개월 초과근무 {r['ot_recent']:.1f}h (전사 {avg['ot_recent']:.1f}h)"); tags.append("업무강도")
        if pd.notna(r["ot_delta"]):
            if r["ot_delta"] >= 5:
                pts += 15; why.append(f"초과근무 +{r['ot_delta']:.1f}h 증가"); tags.append("업무강도")
            elif r["ot_delta"] >= 2:
                pts += 8; why.append(f"초과근무 +{r['ot_delta']:.1f}h 증가"); tags.append("업무강도")
        if pd.notna(r["rating_last"]) and pd.notna(r["rating_prev"]):
            drop = RATING.get(r["rating_prev"], 3) - RATING.get(r["rating_last"], 3)
            if drop >= 2:
                pts += 15; why.append(f"평가 {r['rating_prev']}→{r['rating_last']} 하락"); tags.append("평가하락")
            elif drop == 1:
                pts += 10; why.append(f"평가 {r['rating_prev']}→{r['rating_last']} 하락"); tags.append("평가하락")
        if r["rating_last"] in ("C", "D"):
            pts += 5; why.append(f"최근 평가 {r['rating_last']}"); tags.append("평가하락")
        if pd.notna(r["raise_pct"]) and r["raise_pct"] <= p20_raise:
            pts += 10; why.append(f"최근 인상률 {r['raise_pct']:.1f}% (전사 {avg['raise_pct']:.1f}%)"); tags.append("보상")
        if pd.notna(r["band_pos"]) and r["band_pos"] < 0.25:
            pts += 5; why.append(f"급여 밴드 하단(위치 {r['band_pos']:.2f})"); tags.append("보상")
        if r["promo_holds"] >= 2:
            pts += 12; why.append(f"승진 보류 {r['promo_holds']}회"); tags.append("승진보류")
        elif r["promo_holds"] == 1:
            pts += 8; why.append("승진 보류 1회"); tags.append("승진보류")
        if pd.notna(r["tenure_years"]) and r["tenure_years"] < 2:
            pts += 8; why.append(f"근속 {r['tenure_years']:.1f}년(초기)"); tags.append("초기근속")
        if pd.notna(r["contract_days"]) and 0 <= r["contract_days"] <= 90:
            pts += 10; why.append(f"계약 만료 D-{int(r['contract_days'])}"); tags.append("계약만료")
        if r["oncall_6m"] >= max(p80_oncall, 1):
            pts += 5; why.append(f"최근6개월 온콜 {r['oncall_6m']}회 (전사 {avg['oncall_6m']:.1f}회)"); tags.append("온콜")
        pts = min(pts, 100)
        scores.append(pts)
        grades.append("상" if pts >= HIGH_CUT else "중" if pts >= MID_CUT else "하")
        reasons.append(" · ".join(why) if why else "두드러진 신호 없음")
        acts.append(" / ".join(dict.fromkeys(ACTIONS[t] for t in tags)) if tags else "정기 면담 유지")
    df["score"], df["grade"], df["reason"], df["action"] = scores, grades, reasons, acts

    # 분석키 (사번·이름 대신)
    df = df.sort_values(["score", "employee_id"], ascending=[False, True], na_position="last").reset_index(drop=True)
    df["key"] = [f"R-{i+1:04d}" for i in range(len(df))]
    df["rank"] = [i + 1 if pd.notna(s) else None for i, s in enumerate(df["score"])]
    return df, att, months, avg, log, dict(p80_ot=p80_ot, p20_raise=p20_raise)


def hypotheses(df):
    """가설별 검증: 신호가 있는 사람/없는 사람의 등급 분포 + 반례."""
    rows = []
    cls = df[df["grade"] != "미분류"]
    checks = [
        ("H1 초과근무 증가", cls["ot_delta"] >= 2),
        ("H2 평가 하락", cls["reason"].str.contains("하락")),
        ("H3 낮은 인상률·밴드 하단", cls["reason"].str.contains("인상률|밴드")),
        ("H4 승진 보류", cls["promo_holds"] >= 1),
        ("H5 초기 근속(<2년)", cls["tenure_years"] < 2),
        ("H6 계약 만료 90일 이내", cls["contract_days"].between(0, 90)),
        ("H7 온콜 부담", cls["reason"].str.contains("온콜")),
    ]
    for name, mask in checks:
        n = int(mask.sum())
        hi = int((cls[mask]["grade"] == "상").sum())
        rows.append({"가설": name, "해당 인원": n, "그중 상": hi,
                     "해당 비율(%)": round(100 * n / max(len(cls), 1), 1),
                     "해석": "신호가 흔함(점수 기여 큼)" if n > len(cls) * 0.4 else "선별적 신호" if n else "해당 없음"})
    return pd.DataFrame(rows)


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--input", required=True)
    ap.add_argument("--out-dir", default=".")
    ap.add_argument("--json", help="CONTRACT.md 형식의 01_analyst.json 을 쓸 경로(선택)")
    a = ap.parse_args()

    sheets, as_of = load(a.input)
    df, att, months, avg, log, cuts = analyze(sheets, as_of)
    yyyymm = as_of.strftime("%Y%m")
    os.makedirs(a.out_dir, exist_ok=True)
    result = os.path.join(a.out_dir, f"퇴직위험_결과_{yyyymm}.xlsx")
    summary = os.path.join(a.out_dir, f"요약_{yyyymm}.md")
    keymap = os.path.join(a.out_dir, f"내부용_키매핑_{yyyymm}.csv")

    n = {g: int((df["grade"] == g).sum()) for g in ("상", "중", "하", "미분류")}
    total = len(df)
    assert sum(n.values()) == total, "합계 불일치"

    out = pd.DataFrame({
        "분석키": df["key"], "확인순위": df["rank"], "위험점수": df["score"], "위험등급": df["grade"],
        "본부": df["division_name"], "조직": df["org_unit_name"], "직군": df["job_family"],
        "직급": df["grade_title"], "고용형태": df["employment_type"], "재직상태": df["employment_status"],
        "근속연수": df["tenure_years"], "최근3개월_평균초과근무(h)": df["ot_recent"],
        "초과근무_증가폭(h)": df["ot_delta"], "직전평가": df["rating_prev"], "최근평가": df["rating_last"],
        "최근인상률(%)": df["raise_pct"], "밴드위치(0~1)": df["band_pos"], "승진보류(2년)": df["promo_holds"],
        "계약만료_잔여일": df["contract_days"], "온콜(6개월)": df["oncall_6m"],
        "판단근거": df["reason"], "권장조치(HR 확인)": df["action"],
    })
    org = (df.groupby(["division_name", "org_unit_name"])
           .agg(인원=("key", "size"), 상=("grade", lambda s: (s == "상").sum()), 중=("grade", lambda s: (s == "중").sum()),
                하=("grade", lambda s: (s == "하").sum()), 미분류=("grade", lambda s: (s == "미분류").sum()),
                평균초과근무=("ot_recent", "mean"), 평균증가폭=("ot_delta", "mean"), 평균인상률=("raise_pct", "mean"),
                평균점수=("score", "mean"))
           .reset_index().rename(columns={"division_name": "본부", "org_unit_name": "조직"}))
    org["상_비율(%)"] = (100 * org["상"] / org["인원"]).round(1)
    org = org.round(2).sort_values("상_비율(%)", ascending=False)
    att2 = att.merge(df[["employee_id", "division_name"]], on="employee_id")
    monthly = (att2.groupby(["pay_month", "division_name"])["overtime_hours"].mean().round(2)
               .unstack().reset_index().rename(columns={"pay_month": "월"}))
    hyp = hypotheses(df)
    excl = log["제외한_기준일이후_기록"]
    notes = pd.DataFrame({"항목": [
        "기준일", "질문 정의", "분석 대상", "점수의 의미", "등급 기준", "미분류 기준", "사용한 신호",
        "쓰지 않은 정보(민감)", "쓰지 않은 정보(미래)", "제외한 기준일 이후 기록", "한계",
        "유지 우선순위", "원본 파일"], "내용": [
        log["기준일"],
        "기준일 이후 90일 이내 자발적 퇴사 가능성이 높은 순서를 정한다",
        f"v_employees_current 기준일 현재 직원 전원 {total}명(재직+휴직)",
        "점수는 퇴사 확률이 아니다. HR이 먼저 확인할 순서다",
        f"상 ≥ {HIGH_CUT}, 중 {MID_CUT}~{HIGH_CUT-1}, 하 < {MID_CUT} (0~100점, 고정 기준선)",
        "근태 3개월 미만이고 확정 평가가 없으면 등급을 매기지 않고 미분류",
        "초과근무 수준·증가폭, 평가 하락, 인상률·밴드 위치, 승진 보류, 근속, 계약 만료, 온콜",
        "이름·사번·성별·나이·생년월일·병가·설문 응답 여부·혼인·거주지·학력",
        "'퇴사라벨' 시트는 열지 않음. 기준일 이후 근태·평가·발령·보상 기록 제외",
        ", ".join(f"{k} {v}건" for k, v in excl.items()),
        "합성 데이터·규칙 기반 점수로 실제 퇴사를 맞히는지 검증되지 않음. 가중치는 HR 판단으로 조정 필요. 개인 사정(가족, 건강 등)은 반영되지 않음",
        "꼭 붙잡아야 할 인재 판단은 HR이 별도로 정한다(점수에 합치지 않음)",
        os.path.basename(a.input)]})
    meta = pd.DataFrame({"key": ["as_of", "total", "high", "mid", "low", "unclassified", "source"],
                         "value": [log["기준일"], total, n["상"], n["중"], n["하"], n["미분류"], os.path.basename(a.input)]})
    with pd.ExcelWriter(result, engine="openpyxl") as w:
        out.to_excel(w, sheet_name="직원별_위험", index=False)
        org.to_excel(w, sheet_name="조직별_요약", index=False)
        monthly.to_excel(w, sheet_name="월별_초과근무", index=False)
        hyp.to_excel(w, sheet_name="가설_검증", index=False)
        notes.to_excel(w, sheet_name="분석_설명", index=False)
        meta.to_excel(w, sheet_name="메타", index=False)
    df[["key", "employee_id", "name"]].rename(columns={"key": "분석키"}).to_csv(keymap, index=False, encoding="utf-8-sig")

    top_org = org.iloc[0]
    top_sig = hyp.sort_values("그중 상", ascending=False).iloc[0]["가설"]
    lines = [
        f"1. 기준일 {log['기준일']} 직원 {total}명 중 상 {n['상']}명 · 중 {n['중']}명 · 하 {n['하']}명 · 미분류 {n['미분류']}명.",
        f"2. 상 비중이 가장 높은 조직은 {top_org['본부']} {top_org['조직']}(상 {int(top_org['상'])}/{int(top_org['인원'])}명)이고, 상 등급에서 가장 많이 보인 신호는 {top_sig}이다.",
        f"3. 상 등급 {n['상']}명은 이번 달 팀장 1:1과 HR 확인을 먼저 진행하고, 미분류 {n['미분류']}명은 데이터 보완 후 다시 본다.",
    ]
    with open(summary, "w", encoding="utf-8") as f:
        f.write(f"# 퇴직 위험 요약 ({log['기준일']})\n\n" + "\n".join(lines) + "\n\n"
                "> 점수는 퇴사 확률이 아니라 HR이 먼저 확인할 순서입니다. 꼭 붙잡아야 할 인재 판단은 HR이 따로 정합니다.\n")

    contract = {"as_of": log["기준일"], "total": total, "high": n["상"], "mid": n["중"], "low": n["하"],
                "unclassified": n["미분류"], "result_file": result, "summary_file": summary, "label_sheet_used": False}
    if a.json:
        os.makedirs(os.path.dirname(a.json) or ".", exist_ok=True)
        with open(a.json, "w", encoding="utf-8") as f:
            json.dump(contract, f, ensure_ascii=False, indent=1)
    print(json.dumps(contract, ensure_ascii=False))
    print("\n".join(lines))


if __name__ == "__main__":
    main()
