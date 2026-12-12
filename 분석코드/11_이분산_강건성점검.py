# -*- coding: utf-8 -*-
"""
11_이분산_강건성점검.py

[목적]
  10번 이분산 회귀분석(M2)에서 얻은 분산모형 강우 계수(a = 0.123, 조건부 SD +6.4%)가
  (A) 특정 날짜 몇 개에 의해 좌우되는지
  (B) 평균모형을 더 세밀하게 설정해도 유지되는지
  를 확인한다. 결과가 유의하도록 방법을 고르기 위한 분석이 아니라, 결과의 튼튼함을 점검하는 분석이다.

[분석 내용]
  A. 날짜 하나씩 제외하고 재추정 (Leave-one-date-out, 188회)
     - M2 모형을 날짜 하나씩 빼고 정확히 다시 추정한다. (10번의 '1차 근사 영향도'를 실제 재추정으로 확인)
     - 잭나이프 SE = sqrt( (G−1)/G × Σ(θ_(g) − θ̄)² ) 를 계산하여 날짜 군집 SE와 비교
     - 계수를 가장 크게 낮추는 날짜 1~3개를 '동시에' 제외한 재추정도 보고 (민감도 확인용)
  B. 평균모형 M3 : 평균모형 강우 = rain × 링크(10) × 시간대(6) = 60개 / 분산모형 강우 = rain 1개
     - 같은 시간대 안에서도 링크마다 비 효과가 다를 수 있으므로, 이를 평균모형에 반영했을 때
       분산 계수가 얼마나 줄어드는지 확인한다.
     - 주의: 평균모형 모수가 늘어나면 ML 분산 추정치가 약간 작아지는 경향(하향 편향)이 있다.
             강우 관측 3,890건 대비 강우 평균 모수 60개 → 대략 a 기준 −0.015 내외 수준의 영향 가능.

[입력]  전처리데이터/테헤란로_평일_분석자료.csv
[출력]  분석결과/이분산강건성_날짜제외_재추정.csv
        분석결과/이분산강건성_요약.csv
"""

from pathlib import Path
import time

import numpy as np
import pandas as pd
from scipy import stats
from scipy.linalg import cho_factor, cho_solve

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

REF_M2_VAR_COEF = 0.123436   # 10번 M2 분산모형 rain 계수 (일치 여부 검증용)
TOP_K_DROP = 3               # 계수를 가장 크게 낮추는 날짜를 1~3개 동시 제외
MAX_OUTER_ITER, MAX_INNER_ITER = 500, 100
TOL_LL, TOL_PARAM = 1e-10, 1e-7

t_start = time.time()

# ============================================================
# 1. 자료 불러오기 (10번과 동일한 처리)
# ============================================================
df = pd.read_csv(
    data_folder / "테헤란로_평일_분석자료.csv",
    encoding="utf-8-sig",
    dtype={"링크아이디": str}
)
df = df[df["통행속도"].notna() & df["서초강우구분"].isin(["강우", "비강우"])].copy()

df["date"] = pd.to_datetime(df["일자"])
df["speed"] = df["통행속도"].astype(float)
df["rain"] = (df["서초강우구분"] == "강우").astype(int)
df["시작시간대"] = df["시작시간대"].astype(int)
df["link_hour"] = df["링크아이디"] + "_" + df["시작시간대"].astype(str)
df["year_month"] = df["date"].dt.strftime("%Y-%m")
df["weekday"] = df["date"].dt.dayofweek
df["period"] = pd.cut(df["시작시간대"], bins=[0, 7, 10, 16, 19, 21, 24],
                      labels=periods, right=False)
df = df.sort_values(["date", "링크아이디", "시작시간대"]).reset_index(drop=True)

N = len(df)
print(f"분석 관측수: {N:,} | 강우 관측수: {int(df['rain'].sum()):,} | 날짜 수: {df['date'].nunique()}")


# ============================================================
# 2. 설계행렬
# ============================================================
def make_dummies(series, prefix, drop_first):
    """범주형 변수를 0/1 더미 행렬로 변환한다."""
    cat = pd.Categorical(series)
    mat = np.zeros((len(series), len(cat.categories)))
    mat[np.arange(len(series)), cat.codes] = 1.0
    names = [f"{prefix}[{c}]" for c in cat.categories]
    return (mat[:, 1:], names[1:]) if drop_first else (mat, names)


D_lh, n_lh = make_dummies(df["link_hour"], "link_hour", False)
D_ym, n_ym = make_dummies(df["year_month"], "year_month", True)
D_wd, n_wd = make_dummies(df["weekday"], "weekday", True)
FE = np.hstack([D_lh, D_ym, D_wd])
del D_lh, D_ym, D_wd

y = df["speed"].to_numpy(dtype=float)
rain = df["rain"].to_numpy(dtype=float)

# M2 평균모형 강우: rain × 6개 시간대
rain_p = np.column_stack([rain * (df["period"] == p).to_numpy(dtype=float) for p in periods])

# M3 평균모형 강우: rain × 링크 × 6개 시간대 (60개)
links = sorted(df["링크아이디"].unique())
rain_lp_cols, rain_lp_names = [], []
for lk in links:
    is_lk = (df["링크아이디"] == lk).to_numpy(dtype=float)
    for j, p in enumerate(periods):
        rain_lp_cols.append(rain_p[:, j] * is_lk)
        rain_lp_names.append(f"rain×{lk}×{p}")
rain_lp = np.column_stack(rain_lp_cols)

Z = np.hstack([rain[:, None], FE])          # 분산모형 (공통)
X_m2 = np.hstack([rain_p, FE])
X_m3 = np.hstack([rain_lp, FE])

for name, mat in [("M2 평균모형", X_m2), ("M3 평균모형", X_m3), ("분산모형", Z)]:
    rk = np.linalg.matrix_rank(mat)
    print(f"{name}: 열 {mat.shape[1]}개, rank {rk}" + ("" if rk == mat.shape[1] else "  ※ rank 부족"))

# M3: 링크×시간대별 강우 관측수 (적을수록 추정 불안정)
n_rain_lp = rain_lp.sum(axis=0)
print(f"M3 링크×시간대 강우 관측수: 최소 {n_rain_lp.min():.0f}, 최대 {n_rain_lp.max():.0f}")

date_codes, date_index = pd.factorize(df["date"])
G_all = len(date_index)


# ============================================================
# 3. 추정 함수 (10번과 같은 방법, 초기값 지정 기능 추가)
# ============================================================
def loglik(e2, eta):
    return -0.5 * np.sum(np.log(2 * np.pi) + eta + e2 * np.exp(-eta))


def fit_location_scale(y, X, Z, alpha_init=None):
    """평균(WLS)과 로그분산(Fisher scoring)을 번갈아 최대화하는 ML 추정."""
    ZtZ_c = cho_factor(Z.T @ Z)
    if alpha_init is None:
        beta = np.linalg.solve(X.T @ X, X.T @ y)
        e = y - X @ beta
        alpha = cho_solve(ZtZ_c, Z.T @ np.full(len(y), np.log(np.mean(e ** 2))))
    else:
        alpha = alpha_init.copy()   # 전체 자료 추정값에서 출발 → 반복 수 단축
        beta = np.zeros(X.shape[1])
    eta = Z @ alpha
    ll_old, converged = -np.inf, False

    for it in range(1, MAX_OUTER_ITER + 1):
        beta_prev, alpha_prev = beta.copy(), alpha.copy()
        w = np.exp(-eta)
        Xw = X * w[:, None]
        beta = np.linalg.solve(Xw.T @ X, Xw.T @ y)
        del Xw
        e = y - X @ beta
        e2 = e ** 2

        ll_in = loglik(e2, eta)
        for _ in range(MAX_INNER_ITER):
            delta = cho_solve(ZtZ_c, Z.T @ (e2 * np.exp(-eta) - 1.0))
            step = 1.0
            while True:
                a_try = alpha + step * delta
                eta_try = Z @ a_try
                ll_try = loglik(e2, eta_try)
                if ll_try >= ll_in - 1e-12 or step < 1e-8:
                    break
                step *= 0.5
            alpha, eta, ll_in = a_try, eta_try, ll_try
            if np.max(np.abs(step * delta)) < 1e-10:
                break

        d_ll = abs(ll_in - ll_old) / (abs(ll_in) + 1.0)
        d_par = max(np.max(np.abs(beta - beta_prev)), np.max(np.abs(alpha - alpha_prev)))
        ll_old = ll_in
        if it > 1 and d_ll < TOL_LL and d_par < TOL_PARAM:
            converged = True
            break
    return {"beta": beta, "alpha": alpha, "e": e, "eta": eta,
            "loglik": ll_in, "n_iter": it, "converged": converged}


def var_coef_cluster_se(fit, X, Z, codes):
    """분산모형 rain 계수(Z의 0번째 열)의 날짜 군집 강건 SE."""
    e, eta = fit["e"], fit["eta"]
    r2 = e ** 2 * np.exp(-eta)
    n, k_total = len(e), X.shape[1] + Z.shape[1]
    Ainv_a = np.linalg.inv(0.5 * (Z.T @ Z))
    psi = (0.5 * Z * (r2 - 1.0)[:, None]) @ Ainv_a[:, 0]
    G = codes.max() + 1
    psi_g = np.bincount(codes, weights=psi, minlength=G)
    c = G / (G - 1) * (n - 1) / (n - k_total)
    return np.sqrt(c * np.sum(psi_g ** 2)), G


def summarize(coef, se, G):
    t = coef / se
    p = 2 * stats.t.sf(abs(t), G - 1)
    q = stats.t.ppf(0.975, G - 1)
    lo, hi = coef - q * se, coef + q * se
    return {"계수": coef, "SE_날짜군집": se, "p_날짜군집": p, "CI하한": lo, "CI상한": hi,
            "SD변화율(%)": (np.exp(coef / 2) - 1) * 100,
            "SD변화율_CI하한(%)": (np.exp(lo / 2) - 1) * 100,
            "SD변화율_CI상한(%)": (np.exp(hi / 2) - 1) * 100}


summary_rows = []

# ============================================================
# 4. 기준 모형 M2 (10번 결과 재현 확인)
# ============================================================
print("\n" + "=" * 70)
print("A-0. 기준 모형 M2 재추정")
print("=" * 70)
fit_m2 = fit_location_scale(y, X_m2, Z)
a_full = fit_m2["alpha"][0]
se_full, G = var_coef_cluster_se(fit_m2, X_m2, Z, date_codes)
print(f"수렴: {fit_m2['converged']} | 분산 rain 계수: {a_full:.6f} (10번 결과 {REF_M2_VAR_COEF})"
      f" | 날짜군집 SE: {se_full:.6f}")
summary_rows.append({"분석": "M2 기준 (전체 자료)", "제외날짜": "", "관측수": N,
                     **summarize(a_full, se_full, G)})

# ============================================================
# 5. A. 날짜 하나씩 제외하고 재추정 (188회)
# ============================================================
print("\n" + "=" * 70)
print(f"A-1. 날짜 하나씩 제외 재추정 ({G_all}회)")
print("=" * 70)
t0 = time.time()
rain_by_date = np.bincount(date_codes, weights=rain, minlength=G_all)
loo_rows = []
for g in range(G_all):
    keep = date_codes != g
    Xk, Zk, yk = X_m2[keep], Z[keep], y[keep]
    fit_k = fit_location_scale(yk, Xk, Zk, alpha_init=fit_m2["alpha"])
    codes_k = pd.factorize(date_codes[keep])[0]
    se_k, G_k = var_coef_cluster_se(fit_k, Xk, Zk, codes_k)
    s = summarize(fit_k["alpha"][0], se_k, G_k)
    loo_rows.append({
        "제외날짜": pd.Timestamp(date_index[g]).strftime("%Y-%m-%d"),
        "제외날짜_강우관측수": int(rain_by_date[g]),
        "수렴": fit_k["converged"],
        "계수": s["계수"], "계수변화": s["계수"] - a_full,
        "SE_날짜군집": se_k, "p_날짜군집": s["p_날짜군집"],
        "SD변화율(%)": s["SD변화율(%)"],
    })
    if (g + 1) % 20 == 0:
        print(f"  {g + 1}/{G_all} 완료 ({time.time() - t0:.0f}초)")

loo = pd.DataFrame(loo_rows).sort_values("계수변화").reset_index(drop=True)
loo.to_csv(result_folder / "이분산강건성_날짜제외_재추정.csv", index=False, encoding="utf-8-sig")

theta = loo["계수"].to_numpy()
se_jack = np.sqrt((G_all - 1) / G_all * np.sum((theta - theta.mean()) ** 2))
print(f"\n수렴 실패 횟수: {(~loo['수렴']).sum()}")
print(f"날짜 1개 제외 시 계수 범위: {theta.min():.4f} ~ {theta.max():.4f}  (전체 {a_full:.4f})")
print(f"p < 0.05 유지 비율: {(loo['p_날짜군집'] < 0.05).mean() * 100:.1f}%  ({(loo['p_날짜군집'] < 0.05).sum()}/{G_all})")
print(f"잭나이프 SE: {se_jack:.4f}  vs  날짜군집 SE: {se_full:.4f}")
print("\n[계수를 가장 크게 낮추는 날짜 10개]")
print(loo.head(10).to_string(index=False, float_format=lambda v: f"{v:.4f}"))
print("\n[계수를 가장 크게 높이는 날짜 5개]")
print(loo.tail(5).iloc[::-1].to_string(index=False, float_format=lambda v: f"{v:.4f}"))

summary_rows.append({"분석": "잭나이프 SE (참고)", "제외날짜": "", "관측수": N,
                     "계수": a_full, "SE_날짜군집": se_jack})

# ============================================================
# 6. A-2. 계수를 가장 크게 낮추는 날짜 1~3개 동시 제외
# ============================================================
print("\n" + "=" * 70)
print(f"A-2. 영향이 큰 날짜 1~{TOP_K_DROP}개 동시 제외 (민감도 확인용)")
print("=" * 70)
date_str = pd.to_datetime(date_index).strftime("%Y-%m-%d")
for k in range(1, TOP_K_DROP + 1):
    drop_dates = loo["제외날짜"].iloc[:k].tolist()
    drop_codes = [int(np.where(date_str == d)[0][0]) for d in drop_dates]
    keep = ~np.isin(date_codes, drop_codes)
    Xk, Zk, yk = X_m2[keep], Z[keep], y[keep]
    fit_k = fit_location_scale(yk, Xk, Zk, alpha_init=fit_m2["alpha"])
    codes_k = pd.factorize(date_codes[keep])[0]
    se_k, G_k = var_coef_cluster_se(fit_k, Xk, Zk, codes_k)
    s = summarize(fit_k["alpha"][0], se_k, G_k)
    summary_rows.append({"분석": f"M2 영향 상위 {k}일 제외", "제외날짜": ", ".join(drop_dates),
                         "관측수": int(keep.sum()), **s})
    print(f"  {k}일 제외 {drop_dates}: 계수 {s['계수']:.4f} | SE {se_k:.4f} | p {s['p_날짜군집']:.4f}"
          f" | SD 변화율 {s['SD변화율(%)']:+.2f}% [{s['SD변화율_CI하한(%)']:+.2f}, {s['SD변화율_CI상한(%)']:+.2f}]")

# ============================================================
# 7. B. 평균모형 M3 (rain × 링크 × 시간대)
# ============================================================
print("\n" + "=" * 70)
print("B. 평균모형 M3 (rain × 링크 × 6개 시간대, 60개)")
print("=" * 70)
t0 = time.time()
fit_m3 = fit_location_scale(y, X_m3, Z)
se_m3, G = var_coef_cluster_se(fit_m3, X_m3, Z, date_codes)
s3 = summarize(fit_m3["alpha"][0], se_m3, G)
print(f"수렴: {fit_m3['converged']} | 반복 {fit_m3['n_iter']} | {time.time() - t0:.1f}초")
print(f"분산 rain 계수: {s3['계수']:.4f} | SE {se_m3:.4f} | p {s3['p_날짜군집']:.4f}"
      f" | SD 변화율 {s3['SD변화율(%)']:+.2f}% [{s3['SD변화율_CI하한(%)']:+.2f}, {s3['SD변화율_CI상한(%)']:+.2f}]")
print(f"(비교) M2 계수 {a_full:.4f} → M3 계수 {s3['계수']:.4f}  (변화 {s3['계수'] - a_full:+.4f})")
summary_rows.append({"분석": "M3 (평균: rain×링크×시간대)", "제외날짜": "", "관측수": N, **s3})

# ============================================================
# 8. 저장
# ============================================================
summary = pd.DataFrame(summary_rows)
summary.to_csv(result_folder / "이분산강건성_요약.csv", index=False, encoding="utf-8-sig")
print("\n" + "=" * 70)
print("요약")
print("=" * 70)
print(summary.drop(columns=["제외날짜"]).to_string(index=False, float_format=lambda v: f"{v:.4f}"))
print(f"\n저장: {result_folder / '이분산강건성_날짜제외_재추정.csv'}")
print(f"저장: {result_folder / '이분산강건성_요약.csv'}")
print(f"전체 소요시간: {time.time() - t_start:.0f}초")
