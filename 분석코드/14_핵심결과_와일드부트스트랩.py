# -*- coding: utf-8 -*-
"""
14_핵심결과_와일드부트스트랩.py

[목적]
  13번에서 비 온 날이 적을 때 기존 날짜 군집 검정이 결과를 과장(오기각)할 수 있음을 확인했다.
  발표에 쓸 핵심 p값을 와일드 군집 부트스트랩으로 다시 확인한다.

[1부] 평균속도 (07·08번, OLS)
  - 07번 전체 rain 계수 = 0 인지
  - 08번 시간대별 rain 계수 6개 각각 = 0 인지 (Holm 보정)
  - 08번 6개 시간대 계수가 모두 같은지 (Wald, 제약 5개)
  방법: 와일드 군집 부트스트랩 (WCR, Rademacher, 귀무가설 부과) — 13번과 동일

[2부] 흔들림 (12번 M3 이분산 모형: 평균 rain×링크×시간대 / 분산 rain×6개 시간대)
  - 시간대별 분산 계수 6개 각각 = 0 인지 (Holm 보정), 특히 혼잡 해소(19~21시)
  - 6개 시간대 분산 계수가 모두 같은지
  방법: 와일드 스코어 부트스트랩 (Kline & Santos, 2012)
    1) 귀무가설을 부과한 모형(해당 분산 계수를 뺀 모형)을 추정한다.
    2) 검정할 계수 방향의 '스코어'(로그우도 기울기)를 관측별로 구해 날짜별로 합한다.
       (다른 분산 모수 방향 성분은 제거한 유효 스코어 사용)
    3) 스코어 검정통계량 T = S' (Σ_g S_g S_g')^(-1) S
    4) 날짜별 스코어에 +1/−1을 무작위로 곱해 T*를 B회 계산 → p = (1 + T* ≥ T 횟수)/(B + 1)
    모형을 반복 추정하지 않아 빠르다.

[입력]  전처리데이터/테헤란로_평일_분석자료.csv
[출력]  분석결과/핵심결과_와일드부트스트랩.csv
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

B_BOOT = 9999
SEED = 42
MAX_OUTER_ITER, MAX_INNER_ITER = 500, 100
TOL_LL, TOL_PARAM = 1e-10, 1e-7

t_start = time.time()
rng = np.random.default_rng(SEED)

# ============================================================
# 1. 자료 불러오기 (10~13번과 동일)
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
def make_dummies(series, drop_first):
    """범주형 변수를 0/1 더미 행렬로 변환한다."""
    cat = pd.Categorical(series)
    mat = np.zeros((len(series), len(cat.categories)))
    mat[np.arange(len(series)), cat.codes] = 1.0
    return mat[:, 1:] if drop_first else mat


FE = np.hstack([make_dummies(df["link_hour"], False),
                make_dummies(df["year_month"], True),
                make_dummies(df["weekday"], True)])
y = df["speed"].to_numpy(dtype=float)
rain = df["rain"].to_numpy(dtype=float)
rain_p = np.column_stack([rain * (df["period"] == p).to_numpy(dtype=float) for p in periods])
links = sorted(df["링크아이디"].unique())
rain_lp = np.column_stack([
    rain_p[:, j] * (df["링크아이디"] == lk).to_numpy(dtype=float)
    for lk in links for j in range(len(periods))
])

X07 = np.hstack([rain[:, None], FE])     # 07번 모형
X08 = np.hstack([rain_p, FE])            # 08번 모형
X_m3 = np.hstack([rain_lp, FE])          # 12번 평균모형(M3)
Z12 = np.hstack([rain_p, FE])            # 12번 분산모형

date_codes = pd.factorize(df["date"])[0]
G = date_codes.max() + 1
date_starts = np.r_[0, np.flatnonzero(np.diff(date_codes)) + 1]


def date_sum(mat):
    """관측별 값을 날짜별로 합산한다 (자료가 날짜순 정렬되어 있음)."""
    return np.add.reduceat(mat, date_starts, axis=0)


def holm(pvals):
    """Holm 다중검정 보정 p-value."""
    p = np.asarray(pvals)
    order = np.argsort(p)
    adj, running = np.empty(len(p)), 0.0
    for rank, i in enumerate(order):
        running = max(running, (len(p) - rank) * p[i])
        adj[i] = min(running, 1.0)
    return adj


def diff_matrix(q):
    """인접 계수 차이 제약행렬 (q−1 × q)."""
    R = np.zeros((q - 1, q))
    for i in range(q - 1):
        R[i, i], R[i, i + 1] = 1.0, -1.0
    return R


# ============================================================
# 3. [1부] OLS 와일드 군집 부트스트랩 함수 (13번과 동일한 방법)
# ============================================================
def ols_cluster(y, X, XtX_inv, idx):
    """OLS 계수와 관심 계수(idx)의 날짜 군집 강건 공분산."""
    b = XtX_inv @ (X.T @ y)
    e = y - X @ b
    n, k = X.shape
    psi_g = date_sum((X * e[:, None]) @ XtX_inv[:, idx])
    c = G / (G - 1) * (n - 1) / (n - k)
    return b[idx], c * psi_g.T @ psi_g


def per_date_xtx_a(X, A):
    """날짜별 (X_g' X_g) A (G × K × q)."""
    ends = np.r_[date_starts[1:], len(X)]
    return np.stack([X[s:e].T @ (X[s:e] @ A) for s, e in zip(date_starts, ends)])


def wild_cluster_test(X, XtX_inv, H, idx, e_r, R, W_obs, B, chunk=500):
    """와일드 군집 부트스트랩(WCR) p-value. (13번 설명 참고)"""
    n, k = X.shape
    c_adj = G / (G - 1) * (n - 1) / (n - k)
    A = XtX_inv[:, idx]
    M = date_sum(X * e_r[:, None])
    m = M @ A
    count, done = 0, 0
    while done < B:
        b = min(chunk, B - done)
        v = rng.choice([-1.0, 1.0], size=(b, G))
        u = (v @ M) @ XtX_inv
        psi = -np.einsum("bk,gkq->bgq", u, H) + v[:, :, None] * m[None, :, :]
        V = c_adj * np.einsum("bgq,bgr->bqr", psi, psi)
        d = u[:, idx] @ R.T
        RVR = np.einsum("ij,bjk,lk->bil", R, V, R)
        W = np.einsum("bi,bi->b", d, np.linalg.solve(RVR, d[:, :, None])[:, :, 0])
        count += int(np.sum(W >= W_obs))
        done += b
    return (1 + count) / (B + 1)


def restricted_resid(X_r):
    """제약모형(귀무가설 부과) OLS 잔차."""
    return y - X_r @ np.linalg.solve(X_r.T @ X_r, X_r.T @ y)


rows = []

# ============================================================
# 4. [1부] 평균속도
# ============================================================
print("\n" + "=" * 70)
print("[1부] 평균속도 (OLS, 날짜 군집)")
print("=" * 70)

# (1) 07번 전체 rain 계수
t0 = time.time()
XtX_inv07 = np.linalg.inv(X07.T @ X07)
b, V = ols_cluster(y, X07, XtX_inv07, [0])
t_val = b[0] / np.sqrt(V[0, 0])
p_old = 2 * stats.t.sf(abs(t_val), G - 1)
H07 = per_date_xtx_a(X07, XtX_inv07[:, [0]])
p_w = wild_cluster_test(X07, XtX_inv07, H07, [0], restricted_resid(FE),
                        np.eye(1), t_val ** 2, B_BOOT)
rows.append({"구분": "평균속도", "출처": "07번", "검정": "전체 rain = 0",
             "추정값": b[0], "p_기존": p_old, "p_와일드": p_w})
print(f"07번 전체 rain: 계수 {b[0]:.6f} | p_기존 {p_old:.3g} | p_와일드 {p_w:.4f}  ({time.time() - t0:.0f}초)")

# (2) 08번 시간대별 rain 계수
XtX_inv08 = np.linalg.inv(X08.T @ X08)
idx6 = list(range(len(periods)))
b6, V6 = ols_cluster(y, X08, XtX_inv08, idx6)
H08 = per_date_xtx_a(X08, XtX_inv08[:, idx6])
part = []
for j, per in enumerate(periods):
    t_val = b6[j] / np.sqrt(V6[j, j])
    p_old = 2 * stats.t.sf(abs(t_val), G - 1)
    X_r = np.delete(X08, j, axis=1)                  # 해당 시간대 rain 계수 = 0 부과
    p_w = wild_cluster_test(X08, XtX_inv08, H08[:, :, [j]], [j], restricted_resid(X_r),
                            np.eye(1), t_val ** 2, B_BOOT)
    part.append({"구분": "평균속도", "출처": "08번", "검정": f"{per} rain = 0",
                 "추정값": b6[j], "p_기존": p_old, "p_와일드": p_w})
for col in ["p_기존", "p_와일드"]:
    for r, ph in zip(part, holm([r[col] for r in part])):
        r[f"{col}_Holm"] = ph
rows += part

# (3) 08번 시간대 동일성 (제약모형 = 07번 모형)
R5 = diff_matrix(len(periods))
d = R5 @ b6
W = float(d @ np.linalg.solve(R5 @ V6 @ R5.T, d))
p_old = stats.f.sf(W / 5, 5, G - 1)
p_w = wild_cluster_test(X08, XtX_inv08, H08, idx6, restricted_resid(X07), R5, W, B_BOOT)
rows.append({"구분": "평균속도", "출처": "08번", "검정": "6개 시간대 계수 동일",
             "추정값": np.nan, "p_기존": p_old, "p_와일드": p_w})

print(pd.DataFrame(rows)[["출처", "검정", "추정값", "p_기존", "p_와일드"] +
                         [c for c in ["p_기존_Holm", "p_와일드_Holm"] if c in pd.DataFrame(rows)]]
      .to_string(index=False, float_format=lambda v: f"{v:.4g}"))


# ============================================================
# 5. [2부] 이분산 모형 추정 함수 (10~12번과 동일)
# ============================================================
def loglik(e2, eta):
    return -0.5 * np.sum(np.log(2 * np.pi) + eta + e2 * np.exp(-eta))


def fit_location_scale(y, X, Z):
    """평균(WLS)과 로그분산(Fisher scoring)을 번갈아 최대화하는 ML 추정."""
    ZtZ_c = cho_factor(Z.T @ Z)
    beta = np.linalg.solve(X.T @ X, X.T @ y)
    e = y - X @ beta
    alpha = cho_solve(ZtZ_c, Z.T @ np.full(len(y), np.log(np.mean(e ** 2))))
    eta = Z @ alpha
    ll_old, converged = loglik(e ** 2, eta), False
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
        if d_ll < TOL_LL and d_par < TOL_PARAM:
            converged = True
            break
    return {"alpha": alpha, "e": e, "eta": eta, "converged": converged, "n_iter": it}


def wild_score_test(fit_r, Z_r, Z_t, B):
    """
    와일드 스코어 부트스트랩 (분산모형 계수 검정).
    fit_r : 귀무가설 부과 모형 추정 결과
    Z_r   : 제약모형의 분산모형 설계행렬
    Z_t   : 검정할 분산 변수 (n × q)
    """
    r2 = fit_r["e"] ** 2 * np.exp(-fit_r["eta"])
    # 다른 분산 모수 방향 성분 제거 (분산 모수의 정보행렬 ∝ Z'Z 이므로 비가중 회귀 잔차)
    Z_t_res = Z_t - Z_r @ cho_solve(cho_factor(Z_r.T @ Z_r), Z_r.T @ Z_t)
    S_g = date_sum(0.5 * Z_t_res * (r2 - 1.0)[:, None])        # 날짜별 유효 스코어 (G × q)
    S = S_g.sum(axis=0)
    Omega_inv = np.linalg.inv(S_g.T @ S_g)
    T_obs = float(S @ Omega_inv @ S)
    q = Z_t.shape[1]
    count, done = 0, 0
    while done < B:
        b = min(1000, B - done)
        v = rng.choice([-1.0, 1.0], size=(b, G))
        S_star = v @ S_g                                       # (b × q)
        T_star = np.einsum("bi,ij,bj->b", S_star, Omega_inv, S_star)
        count += int(np.sum(T_star >= T_obs))
        done += b
    p_chi2 = stats.chi2.sf(T_obs, q)                           # 점근 분포 기준 (참고)
    return T_obs, p_chi2, (1 + count) / (B + 1)


# ============================================================
# 6. [2부] 흔들림 (12번 M3 모형)
# ============================================================
print("\n" + "=" * 70)
print("[2부] 흔들림 (12번 M3: 평균 rain×링크×시간대 / 분산 rain×6개 시간대)")
print("=" * 70)

# (0) 전체 모형: 12번 기존 p값(날짜 군집 Wald) 재현
t0 = time.time()
fit_full = fit_location_scale(y, X_m3, Z12)
e, eta = fit_full["e"], fit_full["eta"]
r2 = e ** 2 * np.exp(-eta)
n, k_total = N, X_m3.shape[1] + Z12.shape[1]
Ainv_a = np.linalg.inv(0.5 * (Z12.T @ Z12))
psi_g = date_sum((0.5 * Z12 * (r2 - 1.0)[:, None]) @ Ainv_a[:, idx6])
V_var = G / (G - 1) * (n - 1) / (n - k_total) * psi_g.T @ psi_g
a6 = fit_full["alpha"][idx6]
print(f"전체 모형 수렴: {fit_full['converged']} ({time.time() - t0:.1f}초)")

part = []
for j, per in enumerate(periods):
    t0 = time.time()
    t_val = a6[j] / np.sqrt(V_var[j, j])
    p_old = 2 * stats.t.sf(abs(t_val), G - 1)
    Z_r = np.delete(Z12, j, axis=1)                  # 해당 시간대 분산 계수 = 0 부과
    fit_r = fit_location_scale(y, X_m3, Z_r)
    T, p_chi2, p_w = wild_score_test(fit_r, Z_r, Z12[:, [j]], B_BOOT)
    part.append({"구분": "흔들림(분산)", "출처": "12번 M3", "검정": f"{per} 분산 rain = 0",
                 "추정값": a6[j], "SD변화율(%)": (np.exp(a6[j] / 2) - 1) * 100,
                 "p_기존": p_old, "스코어통계량": T, "p_스코어_점근": p_chi2, "p_와일드": p_w,
                 "제약모형_수렴": fit_r["converged"]})
    print(f"  {per} 완료 (수렴 {fit_r['converged']}, {time.time() - t0:.1f}초)")
for col in ["p_기존", "p_와일드"]:
    for r, ph in zip(part, holm([r[col] for r in part])):
        r[f"{col}_Holm"] = ph
rows += part

# (2) 6개 시간대 분산 계수 동일성
#     제약모형 분산: rain 1개 + 고정효과 / 검정 변수: rain×시간대 중 5개 (rain과 함께 6개 시간대를 표현)
d = R5 @ a6
W = float(d @ np.linalg.solve(R5 @ V_var @ R5.T, d))
p_old = stats.f.sf(W / 5, 5, G - 1)
Z_r = np.hstack([rain[:, None], FE])
fit_r = fit_location_scale(y, X_m3, Z_r)
T, p_chi2, p_w = wild_score_test(fit_r, Z_r, rain_p[:, 1:], B_BOOT)
rows.append({"구분": "흔들림(분산)", "출처": "12번 M3", "검정": "6개 시간대 분산 계수 동일",
             "추정값": np.nan, "p_기존": p_old, "스코어통계량": T, "p_스코어_점근": p_chi2,
             "p_와일드": p_w, "제약모형_수렴": fit_r["converged"]})

res2 = pd.DataFrame([r for r in rows if r["구분"] == "흔들림(분산)"])
print(res2[["검정", "추정값", "SD변화율(%)", "p_기존", "p_기존_Holm", "p_스코어_점근",
            "p_와일드", "p_와일드_Holm"]].to_string(index=False, float_format=lambda v: f"{v:.4g}"))

# ============================================================
# 7. 저장
# ============================================================
out = pd.DataFrame(rows)
out.to_csv(result_folder / "핵심결과_와일드부트스트랩.csv", index=False, encoding="utf-8-sig")
print(f"\n저장: {result_folder / '핵심결과_와일드부트스트랩.csv'}")
print(f"부트스트랩 반복: {B_BOOT}회 (p값 최소 단위 {1 / (B_BOOT + 1):.4f})")
print(f"전체 소요시간: {time.time() - t_start:.0f}초")
