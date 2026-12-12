# -*- coding: utf-8 -*-
"""
10_이분산_회귀분석.py

[목적]
  평균 통행속도와 '조건부 분산'을 동시에 모형화하는 가우시안 위치-척도(location-scale)
  이분산 회귀모형으로, 강우 여부와 조건부 분산의 연관성을 추정한다.
  이번 단계에서는 분산모형의 강우 효과를 '전체 1개 계수'로만 추정한다.
  (분산모형의 강우×6개 시간대 확장은 다음 단계에서 진행)

[모형]
  평균모형 : speed_i = x_i'β + e_i
  분산모형 : log(σ_i²) = z_i'α ,   e_i ~ N(0, σ_i²)

  - M1 : 평균모형 강우 = 전체 rain 1개   /  분산모형 강우 = 전체 rain 1개
  - M2 : 평균모형 강우 = rain × 6개 시간대 /  분산모형 강우 = 전체 rain 1개
  두 모형 모두 평균·분산모형에 링크×시간대, 연도×월, 요일 고정효과를 포함한다.
  M1과 M2를 비교하여, 평균모형 설정(시간대별 강우 효과 반영 여부)에 따라
  분산모형 강우 계수가 얼마나 달라지는지 확인한다.

[추정 방법]
  가우시안 최우추정(ML). 다음 두 단계를 로그우도가 수렴할 때까지 번갈아 반복한다.
  (Aitkin 1987 방식의 교대 최대화 / 반복 가중최소제곱)
   1) 분산(σ²)을 고정하고 가중치 1/σ²로 평균모형을 WLS 추정  → β의 정확한 조건부 최대화
   2) 평균(잔차 e)을 고정하고 Fisher scoring으로 분산모형 α 추정
      α ← α + (Z'Z)^(-1) Z'(e²/σ² − 1)   (+ 로그우도가 감소하면 step 절반)
  log(잔차²)에 OLS를 한 번 적용하는 방식과는 다르다.

[표준오차]
  - 모형기반 SE : 정규분포 가정이 맞을 때만 타당 (꼬리가 두꺼우면 분산계수 SE가 과소추정됨)
  - 날짜 군집 강건 SE (주 분석) : 정규성 가정 없이 준최우(QML) 샌드위치 추정
  - 주(week) 군집 강건 SE (보조) : 연속된 날짜 간 상관 가능성 점검용. 군집 수가 적어 불안정할 수 있음
  t분포 자유도 = 군집 수 − 1  (07·08번 코드의 use_t=True 와 같은 방식)
  소표본 보정 = G/(G−1) × (N−1)/(N−K)   (statsmodels cluster 기본 보정과 동일한 형태)

[해석]
  분산모형 강우 계수 a
   - 조건부 분산 상대변화율(%) = [exp(a) − 1] × 100
   - 조건부 SD 상대변화율(%)  = [exp(a/2) − 1] × 100
  기초통계의 SD 차이(km/h), CV 차이(%p)와 같은 지표가 아니다.

[입력]  전처리데이터/테헤란로_평일_분석자료.csv
[출력]  분석결과/이분산회귀_전체강우_계수.csv
        분석결과/이분산회귀_전체강우_진단.csv
        분석결과/이분산회귀_분산강우계수_날짜영향도.csv
        분석결과/이분산회귀_M2_관측별_잔차.csv
"""

from pathlib import Path
import time

import numpy as np
import pandas as pd
from scipy import stats
from scipy.linalg import cho_factor, cho_solve

# ============================================================
# 0. 경로 및 기본 설정
# ============================================================
folder = Path(
    r"C:\Users\user\Desktop\연구실\강우 통행속도 변동성 분석"
)
data_folder = folder / "전처리데이터"
result_folder = folder / "분석결과"
result_folder.mkdir(exist_ok=True)

periods = [
    "심야·새벽",
    "오전 첨두",
    "주간 비첨두",
    "오후 첨두",
    "혼잡 해소",
    "야간 비첨두"
]

# 07번 분석과 동일한 표본인지 확인하기 위한 기대값
EXPECTED_N = 44770
EXPECTED_RAIN = 3890
REF_OLS_RAIN_COEF = -0.618875   # 07번 전체 고정효과 회귀분석 강우 계수

MAX_OUTER_ITER = 500     # 평균·분산 교대 추정 최대 반복 수
MAX_INNER_ITER = 100     # 분산모형 Fisher scoring 최대 반복 수
TOL_LL = 1e-10           # 로그우도 상대 변화 수렴 기준
TOL_PARAM = 1e-7         # 모수 변화 수렴 기준

t_start = time.time()

# ============================================================
# 1. 자료 불러오기 및 변수 생성
# ============================================================
df = pd.read_csv(
    data_folder / "테헤란로_평일_분석자료.csv",
    encoding="utf-8-sig",
    dtype={"링크아이디": str}
)

# 서초 기준 유효자료만 사용 (통행속도 존재 + 강우/비강우 판단 가능)
n_raw = len(df)
df = df[
    df["통행속도"].notna()
    & df["서초강우구분"].isin(["강우", "비강우"])
].copy()

df["date"] = pd.to_datetime(df["일자"])
df["speed"] = df["통행속도"].astype(float)
df["rain"] = (df["서초강우구분"] == "강우").astype(int)
df["시작시간대"] = df["시작시간대"].astype(int)
df["link_hour"] = df["링크아이디"] + "_" + df["시작시간대"].astype(str)
df["year_month"] = df["date"].dt.strftime("%Y-%m")
df["weekday"] = df["date"].dt.dayofweek

df["period"] = pd.cut(
    df["시작시간대"],
    bins=[0, 7, 10, 16, 19, 21, 24],
    labels=periods,
    right=False
)

# 군집 변수: 날짜(주 분석), 연도-ISO주(보조)
iso = df["date"].dt.isocalendar()
df["week"] = df["date"].dt.year.astype(str) + "-W" + iso["week"].astype(str).str.zfill(2)

# 행 순서를 고정 (결과 재현성)
df = df.sort_values(["date", "링크아이디", "시작시간대"]).reset_index(drop=True)

N = len(df)
n_rain = int(df["rain"].sum())
print("=" * 70)
print("1. 분석자료")
print("=" * 70)
print(f"원본 파일 행 수         : {n_raw:,}")
print(f"분석 관측수             : {N:,}  (기대값 {EXPECTED_N:,})")
print(f"강우 관측수             : {n_rain:,}  (기대값 {EXPECTED_RAIN:,})")
print(f"분석 날짜 수            : {df['date'].nunique()}")
print(f"주(week) 군집 수        : {df['week'].nunique()}")
print(f"링크×시간대 집단 수     : {df['link_hour'].nunique()}")
if N != EXPECTED_N or n_rain != EXPECTED_RAIN:
    print("※ 경고: 07번 분석 표본과 관측수가 다릅니다. 결과 해석 전에 자료를 확인하세요.")

# ============================================================
# 2. 설계행렬 생성 (더미변수를 numpy 배열로 직접 생성)
# ============================================================
def make_dummies(series, prefix, drop_first):
    """범주형 변수를 0/1 더미 행렬로 변환한다."""
    cat = pd.Categorical(series)
    mat = np.zeros((len(series), len(cat.categories)))
    mat[np.arange(len(series)), cat.codes] = 1.0
    names = [f"{prefix}[{c}]" for c in cat.categories]
    if drop_first:
        return mat[:, 1:], names[1:]
    return mat, names


# 고정효과 블록: 링크×시간대(전체 수준, 절편 역할) + 연도×월(기준 1개 제외) + 요일(기준 1개 제외)
D_lh, n_lh = make_dummies(df["link_hour"], "link_hour", drop_first=False)
D_ym, n_ym = make_dummies(df["year_month"], "year_month", drop_first=True)
D_wd, n_wd = make_dummies(df["weekday"], "weekday", drop_first=True)
FE = np.hstack([D_lh, D_ym, D_wd])
fe_names = n_lh + n_ym + n_wd
del D_lh, D_ym, D_wd

# 강우 변수
rain = df["rain"].to_numpy(dtype=float)
rain_period = np.column_stack([
    rain * (df["period"] == p).to_numpy(dtype=float) for p in periods
])
rain_period_names = [f"rain×{p}" for p in periods]

y = df["speed"].to_numpy(dtype=float)

# 분산모형 설계행렬 (M1·M2 공통): 전체 rain + 고정효과
Z = np.hstack([rain[:, None], FE])
z_names = ["rain"] + fe_names

# 평균모형 설계행렬
X_m1 = np.hstack([rain[:, None], FE])
X_m2 = np.hstack([rain_period, FE])
x_names_m1 = ["rain"] + fe_names
x_names_m2 = rain_period_names + fe_names

# 완전 다중공선성 확인
for name, mat in [("평균모형 M1", X_m1), ("평균모형 M2", X_m2), ("분산모형", Z)]:
    rank = np.linalg.matrix_rank(mat)
    print(f"{name} 설계행렬: 열 {mat.shape[1]}개, rank {rank}"
          + ("" if rank == mat.shape[1] else "  ※ 경고: rank 부족"))

# 군집 코드
date_codes = pd.factorize(df["date"])[0]
week_codes = pd.factorize(df["week"])[0]


# ============================================================
# 3. 가우시안 위치-척도 모형 추정 함수
# ============================================================
def loglik(e2, eta):
    """가우시안 로그우도. e2 = 잔차², eta = log(σ²)."""
    return -0.5 * np.sum(np.log(2 * np.pi) + eta + e2 * np.exp(-eta))


def fit_location_scale(y, X, Z):
    """평균(WLS)과 로그분산(Fisher scoring)을 교대로 최대화하여 ML 추정한다."""
    ZtZ_c = cho_factor(Z.T @ Z)

    # (1) 초기값: 동분산 OLS
    beta = np.linalg.solve(X.T @ X, X.T @ y)
    beta_ols = beta.copy()
    e = y - X @ beta
    # 분산 초기값: 모든 관측의 log(σ²) = log(평균 잔차²)
    alpha = cho_solve(ZtZ_c, Z.T @ np.full(len(y), np.log(np.mean(e ** 2))))
    eta = Z @ alpha

    ll_old = loglik(e ** 2, eta)
    history = [ll_old]
    converged = False

    for it in range(1, MAX_OUTER_ITER + 1):
        beta_prev, alpha_prev = beta.copy(), alpha.copy()

        # (2) 분산 고정 → 평균모형 WLS (가중치 1/σ²)
        w = np.exp(-eta)
        Xw = X * w[:, None]
        beta = np.linalg.solve(Xw.T @ X, Xw.T @ y)
        del Xw
        e = y - X @ beta
        e2 = e ** 2

        # (3) 평균 고정 → 분산모형 Fisher scoring
        ll_in = loglik(e2, eta)
        for _ in range(MAX_INNER_ITER):
            u = e2 * np.exp(-eta) - 1.0
            delta = cho_solve(ZtZ_c, Z.T @ u)
            step = 1.0
            while True:
                alpha_try = alpha + step * delta
                eta_try = Z @ alpha_try
                ll_try = loglik(e2, eta_try)
                if ll_try >= ll_in - 1e-12 or step < 1e-8:
                    break
                step *= 0.5
            alpha, eta, ll_in = alpha_try, eta_try, ll_try
            if np.max(np.abs(step * delta)) < 1e-10:
                break

        ll_new = ll_in
        history.append(ll_new)
        d_ll = abs(ll_new - ll_old) / (abs(ll_old) + 1.0)
        d_par = max(np.max(np.abs(beta - beta_prev)), np.max(np.abs(alpha - alpha_prev)))
        ll_old = ll_new
        if d_ll < TOL_LL and d_par < TOL_PARAM:
            converged = True
            break

    # 수렴 지점의 스코어(1차 조건) 확인: 0에 가까워야 함
    w = np.exp(-eta)
    r2 = e2 * w
    score_beta = X.T @ (e * w)
    score_alpha = 0.5 * Z.T @ (r2 - 1.0)
    ll_hist = np.array(history)

    return {
        "beta": beta, "alpha": alpha, "beta_ols": beta_ols,
        "e": e, "eta": eta, "loglik": ll_new,
        "n_iter": it, "converged": converged,
        "ll_monotone": bool(np.all(np.diff(ll_hist) >= -1e-6)),
        "max_abs_score_beta": float(np.max(np.abs(score_beta))),
        "max_abs_score_alpha": float(np.max(np.abs(score_alpha))),
    }


# ============================================================
# 4. 표준오차 계산 함수 (모형기반 / 군집 강건 샌드위치)
# ============================================================
def inference(fit, X, Z, idx_b, idx_a, cluster_list):
    """
    관심 모수(평균모형 idx_b, 분산모형 idx_a)에 대한 공분산 행렬을 계산한다.
    가우시안 위치-척도 모형의 기대정보행렬은 평균·분산 블록이 분리(block-diagonal)되므로
      A_β = X'WX (W = 1/σ²),  A_α = ½ Z'Z
    관측별 스코어
      s_β,i = x_i e_i / σ_i²,  s_α,i = ½ z_i (e_i²/σ_i² − 1)
    관심 모수의 관측별 영향함수 ψ_i = A^(-1) s_i 를 군집별로 합산하여 샌드위치 분산을 구한다.
    """
    e, eta = fit["e"], fit["eta"]
    w = np.exp(-eta)
    r2 = e ** 2 * w
    n = len(e)
    k_total = X.shape[1] + Z.shape[1]

    Ainv_b = np.linalg.inv((X * w[:, None]).T @ X)
    Ainv_a = np.linalg.inv(0.5 * (Z.T @ Z))

    # 관심 모수 영향함수 (n × q)
    psi_b = (X * (e * w)[:, None]) @ Ainv_b[:, idx_b]
    psi_a = (0.5 * Z * (r2 - 1.0)[:, None]) @ Ainv_a[:, idx_a]
    psi = np.hstack([psi_b, psi_a])

    q_b = len(idx_b)
    cov_model = np.zeros((psi.shape[1], psi.shape[1]))
    cov_model[:q_b, :q_b] = Ainv_b[np.ix_(idx_b, idx_b)]
    cov_model[q_b:, q_b:] = Ainv_a[np.ix_(idx_a, idx_a)]

    out = {"cov_model": cov_model, "psi": psi}
    for label, codes in cluster_list:
        G = codes.max() + 1
        psi_g = np.zeros((G, psi.shape[1]))
        np.add.at(psi_g, codes, psi)
        c = G / (G - 1) * (n - 1) / (n - k_total)
        out[label] = {"cov": c * psi_g.T @ psi_g, "G": G, "psi_g": psi_g}
    return out


def t_summary(coef, se, df_t):
    """t통계량, 양측 p-value, 95% 신뢰구간."""
    t = coef / se
    p = 2 * stats.t.sf(np.abs(t), df_t)
    q = stats.t.ppf(0.975, df_t)
    return t, p, coef - q * se, coef + q * se


# ============================================================
# 5. 모형 추정
# ============================================================
models = {
    "M1": {"X": X_m1, "x_names": x_names_m1, "rain_b": ["rain"],
           "설명": "평균: rain 전체 / 분산: rain 전체"},
    "M2": {"X": X_m2, "x_names": x_names_m2, "rain_b": rain_period_names,
           "설명": "평균: rain×6시간대 / 분산: rain 전체"},
}
cluster_list = [("date", date_codes), ("week", week_codes)]

coef_rows, diag_rows, influence_tables = [], [], {}
fits = {}

for mname, spec in models.items():
    print("\n" + "=" * 70)
    print(f"2. 모형 {mname} 추정  ({spec['설명']})")
    print("=" * 70)
    t0 = time.time()
    X = spec["X"]
    fit = fit_location_scale(y, X, Z)
    fits[mname] = fit
    print(f"수렴 여부: {fit['converged']}  | 반복 수: {fit['n_iter']}"
          f"  | 로그우도 단조증가: {fit['ll_monotone']}  | 소요시간: {time.time() - t0:.1f}초")
    print(f"최대 |스코어| 평균모형: {fit['max_abs_score_beta']:.2e}"
          f"  / 분산모형: {fit['max_abs_score_alpha']:.2e}")

    idx_b = [spec["x_names"].index(nm) for nm in spec["rain_b"]]
    idx_a = [z_names.index("rain")]
    inf = inference(fit, X, Z, idx_b, idx_a, cluster_list)

    # 동분산 OLS 강우 계수(초기값) — M1은 07번 결과와 일치해야 함
    if mname == "M1":
        b_ols = fit["beta_ols"][idx_b[0]]
        print(f"[검증] 동분산 OLS 강우 계수: {b_ols:.6f}  (07번 결과 {REF_OLS_RAIN_COEF})")

    terms = [("평균모형", nm, fit["beta"][i]) for nm, i in zip(spec["rain_b"], idx_b)]
    terms += [("분산모형", "rain", fit["alpha"][idx_a[0]])]

    for j, (part, term, coef) in enumerate(terms):
        row = {"모형": mname, "모형설명": spec["설명"], "구분": part, "변수": term, "계수": coef}

        se_m = np.sqrt(inf["cov_model"][j, j])
        _, p_m, _, _ = t_summary(coef, se_m, inf["date"]["G"] - 1)
        row.update({"SE_모형기반": se_m, "p_모형기반": p_m})

        for label, kor in [("date", "날짜군집"), ("week", "주군집")]:
            G = inf[label]["G"]
            se = np.sqrt(inf[label]["cov"][j, j])
            t, p, lo, hi = t_summary(coef, se, G - 1)
            row.update({f"SE_{kor}": se, f"t_{kor}": t, f"p_{kor}": p,
                        f"CI하한_{kor}": lo, f"CI상한_{kor}": hi, f"군집수_{kor}": G})

        if part == "분산모형":
            lo, hi = row["CI하한_날짜군집"], row["CI상한_날짜군집"]
            row.update({
                "분산변화율(%)": (np.exp(coef) - 1) * 100,
                "분산변화율_CI하한(%)": (np.exp(lo) - 1) * 100,
                "분산변화율_CI상한(%)": (np.exp(hi) - 1) * 100,
                "SD변화율(%)": (np.exp(coef / 2) - 1) * 100,
                "SD변화율_CI하한(%)": (np.exp(lo / 2) - 1) * 100,
                "SD변화율_CI상한(%)": (np.exp(hi / 2) - 1) * 100,
            })
        coef_rows.append(row)

    # 출력
    print("\n[강우 관련 계수]  (주 분석: 날짜 군집 강건 SE, t분포 df = 날짜 수 − 1)")
    for row in coef_rows[-len(terms):]:
        print(f"  {row['구분']} {row['변수']:<14s} 계수 {row['계수']:+.6f}"
              f" | SE 모형기반 {row['SE_모형기반']:.6f}"
              f" | SE 날짜군집 {row['SE_날짜군집']:.6f} (p={row['p_날짜군집']:.4g})"
              f" | SE 주군집 {row['SE_주군집']:.6f} (p={row['p_주군집']:.4g})")
        if row["구분"] == "분산모형":
            print(f"    → 조건부 분산 변화율 {row['분산변화율(%)']:+.2f}%"
                  f"  [95% CI {row['분산변화율_CI하한(%)']:+.2f}, {row['분산변화율_CI상한(%)']:+.2f}]")
            print(f"    → 조건부 SD   변화율 {row['SD변화율(%)']:+.2f}%"
                  f"  [95% CI {row['SD변화율_CI하한(%)']:+.2f}, {row['SD변화율_CI상한(%)']:+.2f}]")

    # ---------------- 모형 진단 ----------------
    e, eta = fit["e"], fit["eta"]
    r = e * np.exp(-eta / 2)          # 표준화 잔차 = e / σ̂
    is_rain = rain == 1
    k_b, k_a = X.shape[1], Z.shape[1]
    diag = {
        "모형": mname, "관측수": N, "강우관측수": n_rain,
        "평균모형_모수": k_b, "분산모형_모수": k_a,
        "수렴": fit["converged"], "반복수": fit["n_iter"],
        "로그우도": fit["loglik"], "AIC": -2 * fit["loglik"] + 2 * (k_b + k_a),
        "최대|스코어|_평균": fit["max_abs_score_beta"],
        "최대|스코어|_분산": fit["max_abs_score_alpha"],
        "표준화잔차²평균_전체": np.mean(r ** 2),
        "표준화잔차²평균_강우": np.mean(r[is_rain] ** 2),
        "표준화잔차²평균_비강우": np.mean(r[~is_rain] ** 2),
        "표준화잔차_왜도": stats.skew(r),
        "표준화잔차_첨도(정규=3)": stats.kurtosis(r, fisher=False),
        "|r|>3_비율(%)": np.mean(np.abs(r) > 3) * 100,
        "|r|>4_비율(%)": np.mean(np.abs(r) > 4) * 100,
        "|r|>3_비율_강우(%)": np.mean(np.abs(r[is_rain]) > 3) * 100,
        "|r|>3_비율_비강우(%)": np.mean(np.abs(r[~is_rain]) > 3) * 100,
        "정규분포_|r|>3_기대비율(%)": 2 * stats.norm.sf(3) * 100,
        "σ̂_최소": np.exp(eta.min() / 2), "σ̂_중앙값": np.exp(np.median(eta) / 2),
        "σ̂_최대": np.exp(eta.max() / 2),
    }
    diag_rows.append(diag)
    print("\n[진단]")
    for k in ["표준화잔차²평균_전체", "표준화잔차²평균_강우", "표준화잔차²평균_비강우",
              "표준화잔차_왜도", "표준화잔차_첨도(정규=3)",
              "|r|>3_비율(%)", "|r|>3_비율_강우(%)", "|r|>3_비율_비강우(%)",
              "정규분포_|r|>3_기대비율(%)", "|r|>4_비율(%)"]:
        print(f"  {k:<28s}: {diag[k]:.4f}")

    # 표준화 잔차 극단값 상위 10개
    top = np.argsort(-np.abs(r))[:10]
    print("\n  [표준화 잔차 절댓값 상위 10개]")
    print(pd.DataFrame({
        "일자": df["date"].dt.strftime("%Y-%m-%d").to_numpy()[top],
        "링크": df["링크아이디"].to_numpy()[top],
        "시간": df["시작시간대"].to_numpy()[top],
        "강우": rain[top].astype(int),
        "속도": y[top],
        "잔차": e[top].round(3),
        "표준화잔차": r[top].round(2),
    }).to_string(index=False))

    # ---------------- 날짜별 영향도 (분산모형 rain 계수) ----------------
    # ψ_g : 해당 날짜를 제외할 때 계수 변화의 1차 근사(부호 반대). 정확한 재추정 결과가 아님.
    psi_g_a = inf["date"]["psi_g"][:, -1]
    date_index = pd.factorize(df["date"])[1]
    rain_by_date = pd.Series(rain).groupby(date_codes).sum().to_numpy()
    infl = pd.DataFrame({
        "모형": mname,
        "일자": pd.to_datetime(date_index).strftime("%Y-%m-%d"),
        "강우관측수": rain_by_date.astype(int),
        "영향도_psi": psi_g_a,
        "제외시_근사계수": fit["alpha"][idx_a[0]] - psi_g_a,
    })
    infl["|영향도|"] = infl["영향도_psi"].abs()
    infl = infl.sort_values("|영향도|", ascending=False).reset_index(drop=True)
    influence_tables[mname] = infl
    print("\n  [분산모형 rain 계수에 대한 날짜별 영향도 상위 10개 (1차 근사)]")
    print(infl.head(10).drop(columns="모형").to_string(index=False,
                                                     float_format=lambda v: f"{v:+.4f}"))
    n_rain_days = int((rain_by_date > 0).sum())
    share_top5 = infl.loc[:4, "영향도_psi"].sum() / fit["alpha"][idx_a[0]] \
        if fit["alpha"][idx_a[0]] != 0 else np.nan
    print(f"  강우 관측이 있는 날짜 수: {n_rain_days}")
    print(f"  영향도 상위 5개 날짜 ψ 합 / 계수: {share_top5:.3f}  (1에 가까울수록 소수 날짜 의존)")

# ============================================================
# 6. 결과 저장
# ============================================================
coef_df = pd.DataFrame(coef_rows)
diag_df = pd.DataFrame(diag_rows)
infl_df = pd.concat(influence_tables.values(), ignore_index=True)

coef_df.to_csv(result_folder / "이분산회귀_전체강우_계수.csv", index=False, encoding="utf-8-sig")
diag_df.to_csv(result_folder / "이분산회귀_전체강우_진단.csv", index=False, encoding="utf-8-sig")
infl_df.to_csv(result_folder / "이분산회귀_분산강우계수_날짜영향도.csv", index=False, encoding="utf-8-sig")

# M2 관측별 적합값·잔차 (다음 단계 및 잔차 기반 보조분석에 활용)
f2 = fits["M2"]
obs = df[["일자", "링크아이디", "시작시간대", "period", "rain", "speed"]].copy()
obs["mu_hat"] = y - f2["e"]
obs["sigma_hat"] = np.exp(f2["eta"] / 2)
obs["resid"] = f2["e"]
obs["std_resid"] = f2["e"] / obs["sigma_hat"]
obs.to_csv(result_folder / "이분산회귀_M2_관측별_잔차.csv", index=False, encoding="utf-8-sig")

# ============================================================
# 7. 요약 출력
# ============================================================
print("\n" + "=" * 70)
print("3. 분산모형 rain 계수 요약 (M1 vs M2)")
print("=" * 70)
summary = coef_df[coef_df["구분"] == "분산모형"][[
    "모형", "계수", "SE_모형기반", "SE_날짜군집", "p_날짜군집",
    "CI하한_날짜군집", "CI상한_날짜군집", "SE_주군집", "p_주군집",
    "SD변화율(%)", "SD변화율_CI하한(%)", "SD변화율_CI상한(%)"
]]
print(summary.to_string(index=False, float_format=lambda v: f"{v:.4f}"))
print(f"\nSE 비율(날짜군집 / 모형기반): "
      + ", ".join(f"{m}={a / b:.2f}" for m, a, b in
                  zip(summary["모형"], summary["SE_날짜군집"], summary["SE_모형기반"])))

print("\n저장 파일:")
for f in ["이분산회귀_전체강우_계수.csv", "이분산회귀_전체강우_진단.csv",
          "이분산회귀_분산강우계수_날짜영향도.csv", "이분산회귀_M2_관측별_잔차.csv"]:
    print(f"  {result_folder / f}")
print(f"\n전체 소요시간: {time.time() - t_start:.1f}초")
