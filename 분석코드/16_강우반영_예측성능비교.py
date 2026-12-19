# -*- coding: utf-8 -*-
"""
16_강우반영_예측성능비교.py

[목적]  (기말발표 질의 보완, 방향 3)
  "시간대·구간별로 비를 다르게 반영할 근거"가 실제 예측에서도 의미가 있는지 확인한다.
  특히 15번 결과(같은 시간대 안에서는 속도에 비례해 줄어드는 모양)를 바탕으로
  ① 비 효과를 km/h로 빼는 방식(덧셈)과 ② %로 곱하는 방식(곱셈) 중
  어느 쪽이 강우 시 속도를 더 잘 예측하는지 비교한다.

[검증 설계]
  주 평가 : 2024~2025년으로 학습 → 2026년 예측 (시간 순서를 지킨 검증)
  보조 평가: 연도 교차검증 (한 해씩 빼고 나머지 두 해로 학습, 3회)
  ※ 비 여부는 그 시간의 실제 관측값을 사용한다.
    → '강우 정보가 정확히 주어졌을 때' 비를 어떻게 반영하는 것이 나은지를 보는 비교이며,
      실제 기상예보 오차까지 포함한 실시간 예측 성능은 아니다.

[비교 모형]  공통 기준: 링크×시간 + 월(6·7·8월) + 요일 고정효과
  ※ 연도×월 고정효과는 학습에 없는 연도(2026)를 예측할 수 없어 '월'만 사용
  덧셈(km/h) 모형 : 속도 = 기준 + 비 효과
     L0 비 미반영 | L1 비 효과 1개 | L2 시간대별 6개 | L3 링크×시간대별 60개
  곱셈(%) 모형    : log(속도) = 기준 + 비 효과  → 예측 = exp(적합값) × 보정계수
     G0 비 미반영 | G1 비 효과 1개 | G2 시간대별 6개 | G3 링크×시간대별 60개
     보정계수: Duan smearing = 학습자료 exp(잔차)의 평균 (log 되돌릴 때 생기는 과소예측 보정)

[평가 지표]
  MAE(평균절대오차), RMSE(평균제곱근오차), 편향(예측 − 실제의 평균), 단위 km/h
  - 강우 관측만 따로 계산 (주 지표: 강우 관측 MAE). 강우 관측은 전체의 약 9%라
    전체 오차에서는 차이가 묻힌다.
  - 비강우 관측 오차도 함께 보고 (비 반영 방식이 비강우 예측을 해치지 않는지 확인)

[미리 정한 비교]  (차이 = 앞 모형 − 뒤 모형, 음수면 앞 모형의 오차가 작음)
  D1 L2 − L0 : 시간대별 비 반영이 비 미반영보다 나은가
  D2 L2 − L1 : 시간대별 반영이 일괄 반영보다 나은가
  D3 L3 − L2 : 링크×시간대별 반영이 시간대별보다 나은가
  D4 G2 − L2 : % 반영(곱셈)이 km/h 반영(덧셈)보다 나은가   ← 주 비교
  D5 (G2 − G0) − (L2 − L0) : 각 방식의 '비 미반영 대비 개선폭' 비교
                             (log/수준 기준모형 자체의 차이를 빼고 비 반영 방식만 비교)
  불확실성: 2026년 강우일을 단위로 한 짝지은 부트스트랩(같은 날짜를 모든 모형에 동일 적용),
           95% 백분위수 신뢰구간

[주의]
  - 2026년 강우일 수가 적으면 차이의 신뢰구간이 넓다.
  - 세분화한 모형(L3, G3)은 학습 자료가 적어 오히려 예측이 나빠질 수 있다(과적합).
  - 예측이 좋아져도 비의 인과효과를 밝힌 것은 아니다.

[입력]  전처리데이터/테헤란로_평일_분석자료.csv
[출력]  분석결과/예측비교_2026검증_지표.csv
        분석결과/예측비교_2026검증_시간대별.csv
        분석결과/예측비교_2026검증_차이.csv
        분석결과/예측비교_연도교차검증.csv
"""

from pathlib import Path
import time

import numpy as np
import pandas as pd

# ============================================================
# 0. 경로 및 설정
# ============================================================
folder = Path(
    r"C:\Users\user\Desktop\연구실\강우 통행속도 변동성 분석"
)
data_folder = folder / "전처리데이터"
result_folder = folder / "분석결과"
result_folder.mkdir(exist_ok=True)

periods = ["심야·새벽", "오전 첨두", "주간 비첨두", "오후 첨두", "혼잡 해소", "야간 비첨두"]
TEST_YEAR = 2026
B_BOOT = 5000          # 짝지은 날짜 부트스트랩 반복 수
SEED = 42

t_start = time.time()

# ============================================================
# 1. 자료 불러오기 (07·15번과 동일한 처리)
# ============================================================
df = pd.read_csv(
    data_folder / "테헤란로_평일_분석자료.csv",
    encoding="utf-8-sig",
    dtype={"링크아이디": str}
)
df = df[df["통행속도"].notna() & df["서초강우구분"].isin(["강우", "비강우"])].copy()

df["date"] = pd.to_datetime(df["일자"])
df["year"] = df["date"].dt.year
df["month"] = df["date"].dt.month
df["weekday"] = df["date"].dt.dayofweek
df["speed"] = df["통행속도"].astype(float)
df["rain"] = (df["서초강우구분"] == "강우").astype(int)
df["시작시간대"] = df["시작시간대"].astype(int)
df["link_hour"] = df["링크아이디"] + "_" + df["시작시간대"].astype(str)
df["period"] = pd.cut(df["시작시간대"], bins=[0, 7, 10, 16, 19, 21, 24],
                      labels=periods, right=False)
df = df.sort_values(["date", "링크아이디", "시작시간대"]).reset_index(drop=True)
if (df["speed"] <= 0).any():
    raise ValueError("0 이하 속도가 있어 log 변환을 할 수 없습니다.")

print(f"분석 관측수: {len(df):,} | 강우 관측수: {int(df['rain'].sum()):,} | 날짜 수: {df['date'].nunique()}")
print("\n[연도별 관측수 / 강우 관측수 / 강우일 수]")
yr = df.groupby("year").agg(관측수=("speed", "size"), 강우관측수=("rain", "sum"),
                            날짜수=("date", "nunique"))
yr["강우일수"] = df[df["rain"] == 1].groupby("year")["date"].nunique()
print(yr.to_string())

# ============================================================
# 2. 설계행렬 (전체 자료 기준으로 범주를 고정해 학습·검증의 열을 일치시킴)
# ============================================================
def make_dummies(series, drop_first):
    """범주형 변수를 0/1 더미 행렬로 변환한다."""
    cat = pd.Categorical(series)
    mat = np.zeros((len(series), len(cat.categories)))
    mat[np.arange(len(series)), cat.codes] = 1.0
    return mat[:, 1:] if drop_first else mat


FE = np.hstack([make_dummies(df["link_hour"], False),
                make_dummies(df["month"], True),
                make_dummies(df["weekday"], True)])
rain = df["rain"].to_numpy(dtype=float)
is_per = {p: (df["period"] == p).to_numpy(dtype=float) for p in periods}
links = sorted(df["링크아이디"].unique())
is_link = {lk: (df["링크아이디"] == lk).to_numpy(dtype=float) for lk in links}

RAIN_COLS = {
    "0": None,
    "1": rain[:, None],
    "2": np.column_stack([rain * is_per[p] for p in periods]),
    "3": np.column_stack([rain * is_link[lk] * is_per[p] for lk in links for p in periods]),
}
MODEL_DESC = {"0": "비 미반영", "1": "비 효과 1개", "2": "시간대별 6개", "3": "링크×시간대별 60개"}

y_kmh = df["speed"].to_numpy(dtype=float)
y_log = np.log(y_kmh)
year = df["year"].to_numpy()
date_codes = pd.factorize(df["date"])[0]
period_arr = df["period"].astype(str).to_numpy()


def design(key):
    rc = RAIN_COLS[key]
    return FE if rc is None else np.hstack([rc, FE])


def fit_predict(key, family, tr, te):
    """학습(tr)으로 추정하고 검증(te) 관측의 속도(km/h)를 예측한다."""
    X = design(key)
    Xtr = X[tr]
    rc = RAIN_COLS[key]
    if rc is not None:
        empty = int(np.sum(rc[tr].sum(axis=0) == 0))
        if empty:
            print(f"    ※ {family}{key}: 학습 자료에 강우 관측이 없는 비 열 {empty}개 (계수 0으로 처리)")
    yt = y_kmh if family == "L" else y_log
    b, *_ = np.linalg.lstsq(Xtr, yt[tr], rcond=None)
    if family == "L":
        return X[te] @ b
    resid = yt[tr] - Xtr @ b
    smear = float(np.mean(np.exp(resid)))
    return np.exp(X[te] @ b) * smear


def metrics(pred, true, mask):
    e = pred[mask] - true[mask]
    return {"MAE": np.mean(np.abs(e)), "RMSE": np.sqrt(np.mean(e ** 2)), "편향": np.mean(e),
            "관측수": int(mask.sum())}


model_keys = [(f, k) for f in ["L", "G"] for k in ["0", "1", "2", "3"]]

# ============================================================
# 3. 주 평가: 2024~2025 학습 → 2026 예측
# ============================================================
print("\n" + "=" * 70)
print(f"주 평가: {year.min()}~{TEST_YEAR - 1} 학습 → {TEST_YEAR} 예측")
print("=" * 70)
tr = year < TEST_YEAR
te = year == TEST_YEAR
y_te = y_kmh[te]
rain_te = rain[te] == 1
per_te = period_arr[te]
date_te = date_codes[te]

preds = {}
rows = []
for fam, key in model_keys:
    name = fam + key
    preds[name] = fit_predict(key, fam, tr, te)
    for label, mask in [("강우", rain_te), ("비강우", ~rain_te), ("전체", np.ones_like(rain_te))]:
        rows.append({"모형": name, "방식": "덧셈(km/h)" if fam == "L" else "곱셈(%)",
                     "비 반영": MODEL_DESC[key], "구분": label,
                     **metrics(preds[name], y_te, mask)})
met = pd.DataFrame(rows)

for label in ["강우", "비강우", "전체"]:
    sub = met[met["구분"] == label]
    print(f"\n[{label} 관측 예측오차, km/h]  (관측수 {sub['관측수'].iloc[0]:,})")
    print(sub[["모형", "방식", "비 반영", "MAE", "RMSE", "편향"]]
          .to_string(index=False, float_format=lambda v: f"{v:.4f}"))

# 시간대별 강우 관측 MAE
prow = []
for p in periods:
    m = rain_te & (per_te == p)
    r = {"시간대": p, "강우관측수": int(m.sum())}
    for fam, key in model_keys:
        r[fam + key] = np.mean(np.abs(preds[fam + key][m] - y_te[m])) if m.any() else np.nan
    prow.append(r)
per_tab = pd.DataFrame(prow)
print("\n[시간대별 강우 관측 MAE (km/h)]")
print(per_tab.to_string(index=False, float_format=lambda v: f"{v:.3f}"))

# ============================================================
# 4. 미리 정한 비교: 강우일 단위 짝지은 부트스트랩
# ============================================================
print("\n" + "=" * 70)
print("미리 정한 비교 (강우 관측 MAE 차이, 음수 = 앞 모형이 더 정확)")
print("=" * 70)

rain_dates = np.unique(date_te[rain_te])
n_rd = len(rain_dates)
print(f"{TEST_YEAR}년 강우일 수: {n_rd}일 (부트스트랩 단위)")

# 날짜별 강우 관측의 절대오차 합·개수 (모형별)
pos = {d: i for i, d in enumerate(rain_dates)}
idx_rd = np.array([pos[d] for d in date_te[rain_te]])
cnt = np.bincount(idx_rd, minlength=n_rd).astype(float)
abs_sum = {nm: np.bincount(idx_rd, weights=np.abs(preds[nm][rain_te] - y_te[rain_te]),
                           minlength=n_rd) for nm in preds}

comparisons = [
    ("D1", "L2 − L0", {"L2": 1, "L0": -1}, "시간대별 비 반영 vs 비 미반영"),
    ("D2", "L2 − L1", {"L2": 1, "L1": -1}, "시간대별 반영 vs 일괄 반영"),
    ("D3", "L3 − L2", {"L3": 1, "L2": -1}, "링크×시간대별 vs 시간대별"),
    ("D4", "G2 − L2", {"G2": 1, "L2": -1}, "% 반영(곱셈) vs km/h 반영(덧셈)  ← 주 비교"),
    ("D5", "(G2−G0) − (L2−L0)", {"G2": 1, "G0": -1, "L2": -1, "L0": 1},
     "비 미반영 대비 개선폭: % 방식 vs km/h 방식"),
]

rng = np.random.default_rng(SEED)
boot_idx = rng.integers(0, n_rd, size=(B_BOOT, n_rd))
boot_cnt = cnt[boot_idx].sum(axis=1)
boot_mae = {nm: abs_sum[nm][boot_idx].sum(axis=1) / boot_cnt for nm in preds}
obs_mae = {nm: abs_sum[nm].sum() / cnt.sum() for nm in preds}

drows = []
for code, label, w, desc in comparisons:
    est = sum(c * obs_mae[nm] for nm, c in w.items())
    bt = sum(c * boot_mae[nm] for nm, c in w.items())
    lo, hi = np.percentile(bt, [2.5, 97.5])
    share = float(np.mean(bt < 0))
    drows.append({"비교": code, "식": label, "설명": desc, "MAE차이": est,
                  "CI하한": lo, "CI상한": hi, "앞모형이_나은_비율": share})
dtab = pd.DataFrame(drows)
print(dtab.to_string(index=False, float_format=lambda v: f"{v:.4f}"))
print("  ※ 신뢰구간이 0을 포함하면 두 방식의 예측 성능 차이가 확인되지 않은 것")
print("  ※ 앞모형이_나은_비율: 부트스트랩 반복 중 앞 모형의 MAE가 더 작았던 비율 (참고)")

# ============================================================
# 5. 보조 평가: 연도 교차검증 (3회)
# ============================================================
print("\n" + "=" * 70)
print("보조 평가: 연도 교차검증 (한 해씩 검증, 나머지 두 해로 학습)")
print("=" * 70)
cv_rows = []
for ty in sorted(np.unique(year)):
    tr_cv, te_cv = year != ty, year == ty
    yt = y_kmh[te_cv]
    rmask = rain[te_cv] == 1
    print(f"  검증 연도 {ty}: 강우 관측 {int(rmask.sum()):,}건")
    for fam, key in model_keys:
        pr = fit_predict(key, fam, tr_cv, te_cv)
        cv_rows.append({"검증연도": ty, "모형": fam + key, **metrics(pr, yt, rmask)})
cv = pd.DataFrame(cv_rows)
cv_wide = cv.pivot(index="모형", columns="검증연도", values="MAE")
# 3개 연도 합산 강우 관측 MAE (관측수 가중)
cv["절대오차합"] = cv["MAE"] * cv["관측수"]
pooled = cv.groupby("모형")[["절대오차합", "관측수"]].sum()
cv_wide["합산"] = pooled["절대오차합"] / pooled["관측수"]
cv_wide = cv_wide.loc[[f + k for f, k in model_keys]]
print("\n[강우 관측 MAE (km/h): 연도별 검증 / 합산]")
print(cv_wide.to_string(float_format=lambda v: f"{v:.4f}"))
print("\n[합산 기준 미리 정한 비교 (참고, 신뢰구간 없음)]")
for code, label, w, desc in comparisons:
    est = sum(c * cv_wide.loc[nm, "합산"] for nm, c in w.items())
    print(f"  {code} {label:<20}: {est:+.4f}  ({desc})")

# ============================================================
# 6. 저장
# ============================================================
met.to_csv(result_folder / "예측비교_2026검증_지표.csv", index=False, encoding="utf-8-sig")
per_tab.to_csv(result_folder / "예측비교_2026검증_시간대별.csv", index=False, encoding="utf-8-sig")
dtab.to_csv(result_folder / "예측비교_2026검증_차이.csv", index=False, encoding="utf-8-sig")
cv_wide.reset_index().to_csv(result_folder / "예측비교_연도교차검증.csv", index=False,
                             encoding="utf-8-sig")
print(f"\n저장 폴더: {result_folder}")
print(f"전체 소요시간: {time.time() - t_start:.0f}초")
