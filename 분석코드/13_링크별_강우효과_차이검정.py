# -*- coding: utf-8 -*-
"""
13_링크별_강우효과_차이검정.py

[목적]
  비 올 때 평균 통행속도가 느려지는 정도가 링크(구간)마다 다른지 통계적으로 검정한다.
  11번에서 평균모형에 링크별 비 효과를 넣자(M3) 흔들림 효과가 크게 줄어든 것은
  '링크마다 비 효과가 다르다'는 간접 증거였다. 이번에는 이를 직접 검정한다.

[모형]  (07·08번과 같은 방법: OLS + 날짜 군집 강건 SE, t/F분포 df = 날짜 수 − 1)
  A. speed ~ rain×링크(10개) + 링크×시간대 + 연도×월 + 요일
     - 링크별 비 효과 10개 추정 (Holm 보정)
     - 10개 링크 비 효과가 모두 같은지 Wald 검정 (제약 9개)
  B. speed ~ rain×링크×6개 시간대(60개) + 고정효과
     - 시간대별로 10개 링크 비 효과가 같은지 Wald 검정 (시간대당 제약 9개, 6개 검정 → Holm 보정)
     - 혼잡 해소(19~21시) 링크별 비 효과 (탐색적)

[Wald 검정]
  W = (Rb)'(R V R')^(-1)(Rb),  F = W / q
  V: 날짜 군집 강건 공분산 (statsmodels cluster 기본 보정 G/(G−1)×(N−1)/(N−K)과 동일)
  - p_기존 : F(q, G−1) 분포 사용. 비 온 날이 적어(시간대별 22~38일) 차이가 없어도 '다르다'고
             잘못 판단하는 비율이 5%보다 크게 나타남(가상자료 시뮬레이션에서 확인) → 참고용
  - p_와일드 (주 결과) : 와일드 군집 부트스트랩(WCR, Rademacher 가중치, 귀무가설 부과)
      1) '링크 간 비 효과가 같다'는 제약 모형을 추정하여 잔차 e_r를 구한다.
      2) 날짜마다 +1 또는 −1을 무작위로 정해 잔차에 곱한 가상 자료 y* = 적합값 + e_r × v_날짜 를 만든다.
         (같은 날짜의 관측은 같은 부호 → 날짜 내 상관 유지)
      3) y*로 원래 모형을 다시 추정해 Wald 통계량 W*를 계산한다. (B회 반복)
      4) p = (1 + W* ≥ W 인 횟수) / (B + 1)
  ※ 제약 54개 결합 검정은 기존 방식의 오류가 매우 커서(시뮬레이션 오기각률 약 97%) 제외함

[입력]  전처리데이터/테헤란로_평일_분석자료.csv
[출력]  분석결과/링크별_강우효과_계수.csv
        분석결과/링크별_강우효과_차이검정.csv
"""

from pathlib import Path
import time

import numpy as np
import pandas as pd
from scipy import stats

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
REF_OLS_RAIN_COEF = -0.618875   # 07번 결과 (검증용)
B_BOOT = 9999                   # 와일드 군집 부트스트랩 반복 수
SEED = 42

t_start = time.time()

# ============================================================
# 1. 자료 불러오기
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

# 링크 이름 (시점→종점)
links = sorted(df["링크아이디"].unique())
link_name = (df.drop_duplicates("링크아이디").set_index("링크아이디")
             .apply(lambda r: f"{r['시점명']}→{r['종점명']}", axis=1).to_dict())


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
is_link = {lk: (df["링크아이디"] == lk).to_numpy(dtype=float) for lk in links}
is_per = {p: (df["period"] == p).to_numpy(dtype=float) for p in periods}

# 07번 재현용: rain 1개
X0 = np.hstack([rain[:, None], FE])

# 모형 A: rain × 링크
rain_l = np.column_stack([rain * is_link[lk] for lk in links])
XA = np.hstack([rain_l, FE])

# 모형 B: rain × 링크 × 시간대 (열 순서: 링크 바깥, 시간대 안쪽)
lp_keys = [(lk, p) for lk in links for p in periods]
rain_lp = np.column_stack([rain * is_link[lk] * is_per[p] for lk, p in lp_keys])
XB = np.hstack([rain_lp, FE])

for name, mat in [("07번 재현", X0), ("모형 A", XA), ("모형 B", XB)]:
    rk = np.linalg.matrix_rank(mat)
    print(f"{name}: 열 {mat.shape[1]}개, rank {rk}" + ("" if rk == mat.shape[1] else "  ※ rank 부족"))

date_codes = pd.factorize(df["date"])[0]
G = date_codes.max() + 1


# ============================================================
# 3. OLS + 날짜 군집 강건 공분산
# ============================================================
def ols_cluster(y, X, idx, codes):
    """OLS 계수와 관심 계수(idx)의 날짜 군집 강건 공분산."""
    XtX_inv = np.linalg.inv(X.T @ X)
    b = XtX_inv @ (X.T @ y)
    e = y - X @ b
    n, k = X.shape
    psi = (X * e[:, None]) @ XtX_inv[:, idx]       # 관심 계수의 관측별 영향함수
    G = codes.max() + 1
    psi_g = np.zeros((G, len(idx)))
    np.add.at(psi_g, codes, psi)
    c = G / (G - 1) * (n - 1) / (n - k)
    return b[idx], c * psi_g.T @ psi_g


def holm(pvals):
    """Holm 다중검정 보정 p-value."""
    p = np.asarray(pvals)
    order = np.argsort(p)
    adj, running = np.empty(len(p)), 0.0
    for rank, i in enumerate(order):
        running = max(running, (len(p) - rank) * p[i])
        adj[i] = min(running, 1.0)
    return adj


def equality_test(coef, cov, G):
    """계수들이 모두 같은지 Wald 검정 (인접 차이 = 0)."""
    q = len(coef) - 1
    R = np.zeros((q, len(coef)))
    for i in range(q):
        R[i, i], R[i, i + 1] = 1.0, -1.0
    d = R @ coef
    W = float(d @ np.linalg.solve(R @ cov @ R.T, d))
    F = W / q
    return W, F, q, G - 1, stats.f.sf(F, q, G - 1)


def coef_table(coef, cov, G, labels):
    se = np.sqrt(np.diag(cov))
    t = coef / se
    p = 2 * stats.t.sf(np.abs(t), G - 1)
    qt = stats.t.ppf(0.975, G - 1)
    return pd.DataFrame({**labels, "계수": coef, "SE_날짜군집": se, "t": t, "p": p,
                         "p_Holm": holm(p), "CI하한": coef - qt * se, "CI상한": coef + qt * se})


# 날짜별 합계 계산용 (자료가 날짜순 정렬되어 있으므로 reduceat 사용)
date_starts = np.r_[0, np.flatnonzero(np.diff(date_codes)) + 1]


def date_sum(mat):
    """관측별 행렬을 날짜별로 합산한다 (G × 열)."""
    return np.add.reduceat(mat, date_starts, axis=0)


def per_date_xtx_a(X, A):
    """날짜별 (X_g' X_g) A 를 미리 계산한다 (G × K × q). 부트스트랩 고속 계산용."""
    ends = np.r_[date_starts[1:], len(X)]
    return np.stack([X[s:e].T @ (X[s:e] @ A) for s, e in zip(date_starts, ends)])


def wild_cluster_test(X, XtX_inv, H, idx, e_r, R, W_obs, B, rng, chunk=500):
    """
    와일드 군집 부트스트랩(WCR) p-value.
    y* = (제약모형 적합값) + e_r × v_g  (v_g = ±1, 날짜 단위)
    제약모형 적합값은 원래 모형 X의 열공간에 포함되므로, 원래 모형으로 재추정한 계수는
      b* = c + (X'X)^(-1) X'(e_r × v)   (c: 제약을 만족하는 계수)
    이고 R c = 0 이므로 R b* = R (X'X)^(-1) X'(e_r × v) 만 계산하면 된다.
    잔차 e* = X(c − b*) + e_r × v 이므로 날짜별 영향함수 합도 미리 계산한 값으로 바로 구할 수 있다.
    """
    n, k = X.shape
    G = len(date_starts)
    c_adj = G / (G - 1) * (n - 1) / (n - k)
    A = XtX_inv[:, idx]
    M = date_sum(X * e_r[:, None])          # 날짜별 Σ x_i e_r,i   (G × K)
    m = M @ A                               # (G × q)
    count = 0
    done = 0
    while done < B:
        b = min(chunk, B - done)
        v = rng.choice([-1.0, 1.0], size=(b, G))
        u = (v @ M) @ XtX_inv               # b* − c   (b × K)
        psi = -np.einsum("bk,gkq->bgq", u, H) + v[:, :, None] * m[None, :, :]
        V = c_adj * np.einsum("bgq,bgr->bqr", psi, psi)
        d = u[:, idx] @ R.T                 # R b*   (b × r)
        RVR = np.einsum("ij,bjk,lk->bil", R, V, R)
        W = np.einsum("bi,bi->b", d, np.linalg.solve(RVR, d[:, :, None])[:, :, 0])
        count += int(np.sum(W >= W_obs))
        done += b
    return (1 + count) / (B + 1)


def diff_matrix(q):
    """인접 계수 차이 제약행렬 (q−1 × q)."""
    R = np.zeros((q - 1, q))
    for i in range(q - 1):
        R[i, i], R[i, i + 1] = 1.0, -1.0
    return R


rng = np.random.default_rng(SEED)
coef_tables, test_rows = [], []

# ============================================================
# 4. 07번 결과 재현 확인
# ============================================================
b0, _ = ols_cluster(y, X0, [0], date_codes)
print(f"\n[검증] 전체 rain 계수: {b0[0]:.6f}  (07번 결과 {REF_OLS_RAIN_COEF})")

# ============================================================
# 5. 모형 A: 링크별 비 효과 (전체 시간대)
# ============================================================
print("\n" + "=" * 70)
print("모형 A. 링크별 비 효과 (전체 시간대)")
print("=" * 70)
idxA = list(range(len(links)))
bA, VA = ols_cluster(y, XA, idxA, date_codes)
tabA = coef_table(bA, VA, G, {
    "모형": "A", "시간대": "전체", "링크아이디": links,
    "구간": [link_name[lk] for lk in links],
    "강우관측수": rain_l.sum(axis=0).astype(int)})
coef_tables.append(tabA)
print(tabA.drop(columns=["모형", "시간대"]).to_string(index=False, float_format=lambda v: f"{v:.4f}"))

W, F, q, d2, p = equality_test(bA, VA, G)
# 제약모형: 10개 링크 비 효과가 같다 = rain 1개 모형(X0)
e_r = y - X0 @ np.linalg.solve(X0.T @ X0, X0.T @ y)
XtX_inv_A = np.linalg.inv(XA.T @ XA)
H_A = per_date_xtx_a(XA, XtX_inv_A[:, idxA])
t0 = time.time()
p_w = wild_cluster_test(XA, XtX_inv_A, H_A, idxA, e_r, diff_matrix(len(links)), W, B_BOOT, rng)
test_rows.append({"모형": "A", "검정": "10개 링크 비 효과 동일 (전체 시간대)",
                  "Wald": W, "F": F, "df1": q, "df2": d2, "p_기존": p, "p_와일드": p_w})
print(f"\n[링크 간 동일성] F({q}, {d2}) = {F:.4f} | p_기존 = {p:.4g} | p_와일드 = {p_w:.4f}"
      f"  (부트스트랩 {B_BOOT}회, {time.time() - t0:.0f}초)")

# ============================================================
# 6. 모형 B: 시간대별 링크 비 효과
# ============================================================
print("\n" + "=" * 70)
print("모형 B. 시간대별 링크 비 효과 (rain × 링크 × 시간대)")
print("=" * 70)
idxB = list(range(len(lp_keys)))
bB, VB = ols_cluster(y, XB, idxB, date_codes)

XtX_inv_B = np.linalg.inv(XB.T @ XB)
H_B_all = per_date_xtx_a(XB, XtX_inv_B[:, idxB])
per_tests = []
for p_name in periods:
    sel = [i for i, (lk, pp) in enumerate(lp_keys) if pp == p_name]
    b_s, V_s = bB[sel], VB[np.ix_(sel, sel)]
    tab = coef_table(b_s, V_s, G, {
        "모형": "B", "시간대": p_name, "링크아이디": links,
        "구간": [link_name[lk] for lk in links],
        "강우관측수": rain_lp[:, sel].sum(axis=0).astype(int)})
    coef_tables.append(tab)
    W, F, q, d2, p = equality_test(b_s, V_s, G)

    # 제약모형: 이 시간대의 10개 링크 열을 하나(rain×시간대)로 합침
    other = [i for i in idxB if i not in sel]
    Xr = np.hstack([rain_lp[:, other], rain_lp[:, sel].sum(axis=1, keepdims=True), FE])
    e_r = y - Xr @ np.linalg.solve(Xr.T @ Xr, Xr.T @ y)
    t0 = time.time()
    p_w = wild_cluster_test(XB, XtX_inv_B, H_B_all[:, :, sel], sel, e_r,
                            diff_matrix(len(sel)), W, B_BOOT, rng)
    per_tests.append({"모형": "B", "검정": f"{p_name}: 10개 링크 비 효과 동일",
                      "Wald": W, "F": F, "df1": q, "df2": d2, "p_기존": p, "p_와일드": p_w,
                      "링크효과_최소": b_s.min(), "링크효과_최대": b_s.max()})
    print(f"  {p_name} 완료 ({time.time() - t0:.0f}초)")

for col in ["p_기존", "p_와일드"]:
    for r, ph in zip(per_tests, holm([r[col] for r in per_tests])):
        r[f"{col}_Holm"] = ph
test_rows += per_tests
print(pd.DataFrame(per_tests)[["검정", "F", "p_기존", "p_기존_Holm", "p_와일드", "p_와일드_Holm",
                               "링크효과_최소", "링크효과_최대"]]
      .to_string(index=False, float_format=lambda v: f"{v:.4f}"))

# 혼잡 해소 링크별 (탐색적)
tab_ev = [t for t in coef_tables if t["시간대"].iloc[0] == "혼잡 해소"][0]
print("\n[혼잡 해소(19~21시) 링크별 비 효과 — 탐색적]")
print(tab_ev.drop(columns=["모형", "시간대"]).sort_values("계수")
      .to_string(index=False, float_format=lambda v: f"{v:.4f}"))

# ============================================================
# 7. 저장
# ============================================================
pd.concat(coef_tables, ignore_index=True).to_csv(
    result_folder / "링크별_강우효과_계수.csv", index=False, encoding="utf-8-sig")
pd.DataFrame(test_rows).to_csv(
    result_folder / "링크별_강우효과_차이검정.csv", index=False, encoding="utf-8-sig")
print(f"\n저장: {result_folder / '링크별_강우효과_계수.csv'}")
print(f"저장: {result_folder / '링크별_강우효과_차이검정.csv'}")
print(f"전체 소요시간: {time.time() - t_start:.0f}초")
