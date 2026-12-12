# -*- coding: utf-8 -*-
"""
12_시간대별_이분산_회귀분석.py

[목적]
  비 올 때 흔들림(날짜 간 통행속도 변동성)이 커지는 정도가 시간대마다 다른지 확인한다.
  특히 기초통계에서 흔들림 증가가 크게 보였던 19~21시(혼잡 해소)를 확인한다.
  (19~21시는 기초통계를 보고 고른 시간대이므로 탐색적 분석임)

[모형]
  분산모형(흔들림) : log(σ²) = rain×6개 시간대 + 링크×시간대 + 연도×월 + 요일
  평균모형(속도)   :
    - M3 (주 모형) : rain × 링크 × 6개 시간대(60개) + 고정효과
                     → 11번에서 M2로는 링크별 비 효과를 충분히 맞추지 못한 것이 확인되어 기준으로 사용
    - M2 (비교)    : rain × 6개 시간대 + 고정효과

[검정]
  - 시간대별 계수: 날짜 군집 강건 SE, t분포(df = 날짜 수 − 1), Holm 다중검정 보정(6개)
  - 6개 시간대 계수가 모두 같은지: Wald 검정 → F = W/5, F(5, 날짜 수 − 1)
  - 날짜 하나씩 제외 재추정(M3, 188회): 특정 날짜 의존 여부, 잭나이프 SE

[주의]
  M3는 평균모형 모수가 많아 흔들림이 약간 작게 추정되는 경향(하향 편향)이 있다.
  시간대별 근사 크기 ≈ −(링크 수 10) / (해당 시간대 강우 관측수)  → 참고값으로 함께 출력
  (예: 혼잡 해소 강우 관측 290건 → 약 −0.035)

[입력]  전처리데이터/테헤란로_평일_분석자료.csv
[출력]  분석결과/시간대별_이분산회귀_계수.csv
        분석결과/시간대별_이분산회귀_동일성검정.csv
        분석결과/시간대별_이분산회귀_날짜제외_재추정.csv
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

RUN_LOO = True               # 날짜 하나씩 제외 재추정 실행 여부 (약 5~10분)
MAX_OUTER_ITER, MAX_INNER_ITER = 500, 100
TOL_LL, TOL_PARAM = 1e-10, 1e-7

t_start = time.time()

# ============================================================
# 1. 자료 불러오기 (10·11번과 동일)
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

# 시간대별 강우 관측수와 강우 날짜 수 (독립적인 날짜 수가 실제 정보량에 가까움)
info = df[df["rain"] == 1].groupby("period", observed=False).agg(
    강우관측수=("rain", "size"), 강우날짜수=("date", "nunique")).reindex(periods)
print("\n[시간대별 강우 관측수 / 강우가 있었던 날짜 수]")
print(info.to_string())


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


D_lh, _ = make_dummies(df["link_hour"], "link_hour", False)
D_ym, _ = make_dummies(df["year_month"], "year_month", True)
D_wd, _ = make_dummies(df["weekday"], "weekday", True)
FE = np.hstack([D_lh, D_ym, D_wd])
del D_lh, D_ym, D_wd

y = df["speed"].to_numpy(dtype=float)
rain = df["rain"].to_numpy(dtype=float)
rain_p = np.column_stack([rain * (df["period"] == p).to_numpy(dtype=float) for p in periods])

links = sorted(df["링크아이디"].unique())
rain_lp = np.column_stack([
    rain_p[:, j] * (df["링크아이디"] == lk).to_numpy(dtype=float)
    for lk in links for j in range(len(periods))
])

# 분산모형: 처음 6개 열이 시간대별 강우 계수
Z = np.hstack([rain_p, FE])
X_m3 = np.hstack([rain_lp, FE])
X_m2 = np.hstack([rain_p, FE])
IDX_VAR = list(range(len(periods)))

for name, mat in [("M3 평균모형", X_m3), ("M2 평균모형", X_m2), ("분산모형", Z)]:
    rk = np.linalg.matrix_rank(mat)
    print(f"{name}: 열 {mat.shape[1]}개, rank {rk}" + ("" if rk == mat.shape[1] else "  ※ rank 부족"))

date_codes, date_index = pd.factorize(df["date"])
G_all = len(date_index)


# ============================================================
# 3. 추정 함수 (10·11번과 같은 방법)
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
        alpha = alpha_init.copy()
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

    score_a = 0.5 * Z.T @ (e2 * np.exp(-eta) - 1.0)
    return {"beta": beta, "alpha": alpha, "e": e, "eta": eta, "loglik": ll_in,
            "n_iter": it, "converged": converged,
            "max_abs_score_alpha": float(np.max(np.abs(score_a)))}


def var_cov(fit, X, Z, idx, codes):
    """분산모형 계수(idx)의 모형기반 공분산과 날짜 군집 강건 공분산."""
    e, eta = fit["e"], fit["eta"]
    r2 = e ** 2 * np.exp(-eta)
    n, k_total = len(e), X.shape[1] + Z.shape[1]
    Ainv_a = np.linalg.inv(0.5 * (Z.T @ Z))
    psi = (0.5 * Z * (r2 - 1.0)[:, None]) @ Ainv_a[:, idx]
    G = codes.max() + 1
    psi_g = np.zeros((G, len(idx)))
    np.add.at(psi_g, codes, psi)
    c = G / (G - 1) * (n - 1) / (n - k_total)
    return Ainv_a[np.ix_(idx, idx)], c * psi_g.T @ psi_g, G


def holm(pvals):
    """Holm 다중검정 보정 p-value."""
    p = np.asarray(pvals)
    order = np.argsort(p)
    m = len(p)
    adj = np.empty(m)
    running = 0.0
    for rank, i in enumerate(order):
        running = max(running, (m - rank) * p[i])
        adj[i] = min(running, 1.0)
    return adj


def equality_wald(coef, cov, G):
    """6개 시간대 계수가 모두 같은지 Wald 검정 (인접 차이 5개 = 0)."""
    q = len(coef) - 1
    R = np.zeros((q, len(coef)))
    for i in range(q):
        R[i, i], R[i, i + 1] = 1.0, -1.0
    d = R @ coef
    W = float(d @ np.linalg.solve(R @ cov @ R.T, d))
    F = W / q
    return W, F, q, G - 1, stats.f.sf(F, q, G - 1)


# ============================================================
# 4. 모형 추정 (M3 주 모형, M2 비교)
# ============================================================
coef_rows, test_rows, fits = [], [], {}
n_rain_p = rain_p.sum(axis=0)
bias_m3 = -len(links) / n_rain_p          # M3 하향 편향 근사 (참고값)

for mname, X, desc in [("M3", X_m3, "평균: rain×링크×시간대 (주 모형)"),
                       ("M2", X_m2, "평균: rain×시간대 (비교)")]:
    print("\n" + "=" * 70)
    print(f"모형 {mname}  ({desc})  /  분산: rain×6개 시간대")
    print("=" * 70)
    t0 = time.time()
    fit = fit_location_scale(y, X, Z)
    fits[mname] = fit
    print(f"수렴: {fit['converged']} | 반복 {fit['n_iter']} | 최대|스코어|(분산) {fit['max_abs_score_alpha']:.1e}"
          f" | {time.time() - t0:.1f}초")

    coef = fit["alpha"][IDX_VAR]
    cov_m, cov_c, G = var_cov(fit, X, Z, IDX_VAR, date_codes)
    se_m, se_c = np.sqrt(np.diag(cov_m)), np.sqrt(np.diag(cov_c))
    t = coef / se_c
    p = 2 * stats.t.sf(np.abs(t), G - 1)
    p_holm = holm(p)
    qt = stats.t.ppf(0.975, G - 1)
    lo, hi = coef - qt * se_c, coef + qt * se_c

    for j, per in enumerate(periods):
        coef_rows.append({
            "모형": mname, "시간대": per,
            "강우관측수": int(n_rain_p[j]), "강우날짜수": int(info.loc[per, "강우날짜수"]),
            "계수": coef[j], "SE_모형기반": se_m[j], "SE_날짜군집": se_c[j],
            "t": t[j], "p": p[j], "p_Holm": p_holm[j], "CI하한": lo[j], "CI상한": hi[j],
            "SD변화율(%)": (np.exp(coef[j] / 2) - 1) * 100,
            "SD변화율_CI하한(%)": (np.exp(lo[j] / 2) - 1) * 100,
            "SD변화율_CI상한(%)": (np.exp(hi[j] / 2) - 1) * 100,
            "M3_하향편향_근사": bias_m3[j] if mname == "M3" else np.nan,
        })

    W, F, q, df2, p_eq = equality_wald(coef, cov_c, G)
    test_rows.append({"모형": mname, "검정": "6개 시간대 분산 계수 동일성",
                      "Wald": W, "F": F, "df1": q, "df2": df2, "p": p_eq})

    out = pd.DataFrame(coef_rows[-len(periods):])
    cols = ["시간대", "강우관측수", "강우날짜수", "계수", "SE_날짜군집", "p", "p_Holm",
            "SD변화율(%)", "SD변화율_CI하한(%)", "SD변화율_CI상한(%)"]
    if mname == "M3":
        cols.append("M3_하향편향_근사")
    print(out[cols].to_string(index=False, float_format=lambda v: f"{v:.4f}"))
    print(f"\n[동일성 Wald 검정] F({q}, {df2}) = {F:.4f}, p = {p_eq:.4f}")

# ============================================================
# 5. 날짜 하나씩 제외 재추정 (M3)
# ============================================================
if RUN_LOO:
    print("\n" + "=" * 70)
    print(f"M3 날짜 하나씩 제외 재추정 ({G_all}회)")
    print("=" * 70)
    t0 = time.time()
    base = fits["M3"]["alpha"][IDX_VAR]
    rain_by_date = np.bincount(date_codes, weights=rain, minlength=G_all)
    loo_rows = []
    for g in range(G_all):
        keep = date_codes != g
        Xk, Zk, yk = X_m3[keep], Z[keep], y[keep]
        fit_k = fit_location_scale(yk, Xk, Zk, alpha_init=fits["M3"]["alpha"])
        codes_k = pd.factorize(date_codes[keep])[0]
        _, cov_k, G_k = var_cov(fit_k, Xk, Zk, IDX_VAR, codes_k)
        ck = fit_k["alpha"][IDX_VAR]
        pk = 2 * stats.t.sf(np.abs(ck / np.sqrt(np.diag(cov_k))), G_k - 1)
        row = {"제외날짜": pd.Timestamp(date_index[g]).strftime("%Y-%m-%d"),
               "제외날짜_강우관측수": int(rain_by_date[g]), "수렴": fit_k["converged"]}
        for j, per in enumerate(periods):
            row[f"계수_{per}"] = ck[j]
            row[f"p_{per}"] = pk[j]
        loo_rows.append(row)
        if (g + 1) % 20 == 0:
            print(f"  {g + 1}/{G_all} 완료 ({time.time() - t0:.0f}초)")

    loo = pd.DataFrame(loo_rows)
    loo.to_csv(result_folder / "시간대별_이분산회귀_날짜제외_재추정.csv",
               index=False, encoding="utf-8-sig")
    print(f"\n수렴 실패 횟수: {(~loo['수렴']).sum()}")

    m3_rows = [r for r in coef_rows if r["모형"] == "M3"]
    loo_summary = []
    for j, per in enumerate(periods):
        th = loo[f"계수_{per}"].to_numpy()
        se_jack = np.sqrt((G_all - 1) / G_all * np.sum((th - th.mean()) ** 2))
        p_full = m3_rows[j]["p"]
        worst = loo.loc[np.argmin(th), "제외날짜"] if base[j] > 0 else loo.loc[np.argmax(th), "제외날짜"]
        loo_summary.append({
            "시간대": per, "전체계수": base[j], "제외시_최소": th.min(), "제외시_최대": th.max(),
            "잭나이프SE": se_jack, "SE_날짜군집": m3_rows[j]["SE_날짜군집"],
            "전체_p": p_full,
            "p<0.05_비율(%)": (loo[f"p_{per}"] < 0.05).mean() * 100,
            "0쪽으로_가장_크게_바꾸는_날짜": worst,
        })
        m3_rows[j]["잭나이프SE"] = se_jack
    loo_summary = pd.DataFrame(loo_summary)
    print(loo_summary.to_string(index=False, float_format=lambda v: f"{v:.4f}"))

# ============================================================
# 6. 저장
# ============================================================
pd.DataFrame(coef_rows).to_csv(result_folder / "시간대별_이분산회귀_계수.csv",
                               index=False, encoding="utf-8-sig")
pd.DataFrame(test_rows).to_csv(result_folder / "시간대별_이분산회귀_동일성검정.csv",
                               index=False, encoding="utf-8-sig")
print("\n저장:")
for f in ["시간대별_이분산회귀_계수.csv", "시간대별_이분산회귀_동일성검정.csv"] + \
         (["시간대별_이분산회귀_날짜제외_재추정.csv"] if RUN_LOO else []):
    print(f"  {result_folder / f}")
print(f"전체 소요시간: {time.time() - t_start:.0f}초")
