# -*- coding: utf-8 -*-
"""
17_연도별_강우효과_안정성.py

[목적]  (16번 결과 후속)
  16번에서 2024~25년 자료로 추정한 시간대별 비 효과를 2026년 예측에 쓰자,
  혼잡 해소·오후 첨두에서는 오히려 예측이 나빠졌다.
  그 이유가
    (가) 해마다 비 효과가 실제로 달랐기 때문인지
    (나) 강우일이 적어 추정값 자체가 불안정했기 때문인지
  를 가르기 위해, 시간대별 비 효과를 '연도마다 따로' 추정하고 비교한다.

[분석 구성]
  1. 시간대 × 연도별 강우 관측수·강우일 수
     → 한 해 한 시간대의 강우일이 몇 일인지 먼저 확인 (적으면 추정이 흔들림)
  2. 모형 Y (주 분석): speed ~ rain×6개 시간대×3개 연도(18개) + 고정효과
     - 고정효과: 링크×시간 + 연도×월 + 요일 (07·08번과 동일)
     - 시간대마다 "3개 연도의 비 효과가 같다" Wald 검정 (F(2, 날짜수−1))
       + 와일드 군집 부트스트랩 p (제약모형: 그 시간대의 3개 연도 열을 하나로 합침)
       + Holm 보정 (6개 시간대)
     - 전체 검정: 6개 시간대 모두 연도 간 같은가 (제약 12개)
  3. 2026년 vs 2024~25년 비교 (탐색적 — 16번 결과를 보고 정한 비교이므로)
     speed ~ rain×6개 시간대 + rain×6개 시간대×(2026년) + 고정효과
     → 상호작용 계수 = 2026년 비 효과 − 2024~25년 비 효과
  4. 연도별 비강우 평균속도와 % 비 효과
     → 해마다 평소 속도 수준이 다르면 km/h 비 효과도 달라 보일 수 있음

[해석 기준]
  - 연도별 신뢰구간이 넓고 서로 겹치며 동일성 검정이 유의하지 않으면:
      "해마다 다르다"는 근거는 없음. 다만 '같다'는 증명도 아님 → 추정 불안정(나) 쪽 해석
  - 동일성 검정이 와일드 기준으로도 유의하면: 해마다 실제로 달랐을 가능성(가)
  - 한 해 강우일이 10일 미만인 칸은 신뢰구간 자체를 신뢰하기 어렵다.

[주의]
  - 결과는 연관성이며 원인을 입증하지 않는다.
  - 3번 비교는 16번 결과를 본 뒤 정한 것이므로 '확인'이 아닌 '탐색'으로 보고한다.

[입력]  전처리데이터/테헤란로_평일_분석자료.csv
[출력]  분석결과/연도별_강우관측수.csv
        분석결과/연도별_강우효과_계수.csv
        분석결과/연도별_강우효과_검정.csv
        분석결과/연도별_2026대비_비교.csv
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
# 08번 시간대별 비 효과 (14번 출력값, 검증용)
REF_PERIOD_COEF = [-0.1609, -0.7557, -0.7637, -1.030, -1.672, -0.1229]
B_BOOT = 9999                   # 와일드 군집 부트스트랩 반복 수
SEED = 42
FEW_DAYS = 10                   # 이보다 강우일이 적은 칸은 경고

t_start = time.time()


def fmt(v):
    return f"{v:.4f}"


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
df["speed"] = df["통행속도"].astype(float)
df["rain"] = (df["서초강우구분"] == "강우").astype(int)
df["시작시간대"] = df["시작시간대"].astype(int)
df["link_hour"] = df["링크아이디"] + "_" + df["시작시간대"].astype(str)
df["year_month"] = df["date"].dt.strftime("%Y-%m")
df["weekday"] = df["date"].dt.dayofweek
df["period"] = pd.cut(df["시작시간대"], bins=[0, 7, 10, 16, 19, 21, 24],
                      labels=periods, right=False)
df = df.sort_values(["date", "링크아이디", "시작시간대"]).reset_index(drop=True)

years = sorted(df["year"].unique())
N = len(df)
print(f"분석 관측수: {N:,} | 강우 관측수: {int(df['rain'].sum()):,} | "
      f"날짜 수: {df['date'].nunique()} | 연도: {years}")


# ============================================================
# 2. 공통 함수 (13·15번과 동일)
# ============================================================
def make_dummies(series, drop_first):
    """범주형 변수를 0/1 더미 행렬로 변환한다."""
    cat = pd.Categorical(series)
    mat = np.zeros((len(series), len(cat.categories)))
    mat[np.arange(len(series)), cat.codes] = 1.0
    return mat[:, 1:] if drop_first else mat


def ols_cluster(y, X, idx, codes):
    """OLS 계수와 관심 계수(idx)의 날짜 군집 강건 공분산."""
    XtX_inv = np.linalg.inv(X.T @ X)
    b = XtX_inv @ (X.T @ y)
    e = y - X @ b
    n, k = X.shape
    psi = (X * e[:, None]) @ XtX_inv[:, idx]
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


def diff_matrix(q):
    """인접 계수 차이 제약행렬 (q−1 × q): 'q개 계수가 모두 같다'."""
    R = np.zeros((q - 1, q))
    for i in range(q - 1):
        R[i, i], R[i, i + 1] = 1.0, -1.0
    return R


def wald(coef, cov, R):
    d = R @ coef
    return float(d @ np.linalg.solve(R @ cov @ R.T, d))


date_codes = pd.factorize(df["date"])[0]
G = date_codes.max() + 1
date_starts = np.r_[0, np.flatnonzero(np.diff(date_codes)) + 1]


def date_sum(mat):
    """관측별 행렬을 날짜별로 합산한다 (G × 열)."""
    return np.add.reduceat(mat, date_starts, axis=0)


def per_date_xtx_a(X, A):
    """날짜별 (X_g' X_g) A 를 미리 계산한다 (G × K × q)."""
    ends = np.r_[date_starts[1:], len(X)]
    return np.stack([X[s:e].T @ (X[s:e] @ A) for s, e in zip(date_starts, ends)])


def wild_cluster_test(X, XtX_inv, H, idx, e_r, R, W_obs, B, rng, chunk=500):
    """와일드 군집 부트스트랩(WCR, Rademacher, 날짜 단위) p-value. 13·15번과 동일."""
    n, k = X.shape
    Gd = len(date_starts)
    c_adj = Gd / (Gd - 1) * (n - 1) / (n - k)
    A = XtX_inv[:, idx]
    M = date_sum(X * e_r[:, None])
    m = M @ A
    count, done = 0, 0
    while done < B:
        b = min(chunk, B - done)
        v = rng.choice([-1.0, 1.0], size=(b, Gd))
        u = (v @ M) @ XtX_inv
        psi = -np.einsum("bk,gkq->bgq", u, H) + v[:, :, None] * m[None, :, :]
        V = c_adj * np.einsum("bgq,bgr->bqr", psi, psi)
        d = u[:, idx] @ R.T
        RVR = np.einsum("ij,bjk,lk->bil", R, V, R)
        W = np.einsum("bi,bi->b", d, np.linalg.solve(RVR, d[:, :, None])[:, :, 0])
        count += int(np.sum(W >= W_obs))
        done += b
    return (1 + count) / (B + 1)


def resid(y, Xr):
    """제약모형 잔차."""
    return y - Xr @ np.linalg.solve(Xr.T @ Xr, Xr.T @ y)


FE = np.hstack([make_dummies(df["link_hour"], False),
                make_dummies(df["year_month"], True),
                make_dummies(df["weekday"], True)])
y = df["speed"].to_numpy(dtype=float)
rain = df["rain"].to_numpy(dtype=float)
is_per = {p: (df["period"] == p).to_numpy(dtype=float) for p in periods}
is_yr = {yr: (df["year"] == yr).to_numpy(dtype=float) for yr in years}
R6 = np.column_stack([rain * is_per[p] for p in periods])
qt = stats.t.ppf(0.975, G - 1)
rng = np.random.default_rng(SEED)

# 08번 재현 확인
b08, _ = ols_cluster(y, np.hstack([R6, FE]), list(range(6)), date_codes)
print("\n[검증] 08번 시간대별 비 효과 재현:")
for p, b, ref in zip(periods, b08, REF_PERIOD_COEF):
    print(f"  {p:<6}: {b:+.4f}  (08번 결과 {ref:+.4f})")

# ============================================================
# 3. 시간대 × 연도별 강우 관측수·강우일 수
# ============================================================
print("\n" + "=" * 70)
print("1. 시간대 × 연도별 강우 관측수 / 강우일 수")
print("=" * 70)
rain_df = df[df["rain"] == 1]
cnt_obs = (rain_df.groupby(["period", "year"], observed=True).size()
           .unstack(fill_value=0).reindex(index=periods, columns=years, fill_value=0))
cnt_day = (rain_df.groupby(["period", "year"], observed=True)["date"].nunique()
           .unstack(fill_value=0).reindex(index=periods, columns=years, fill_value=0))
count_tab = pd.concat({"강우관측수": cnt_obs, "강우일수": cnt_day}, axis=1)
print(count_tab.to_string())
few = [(p, yr, int(cnt_day.loc[p, yr])) for p in periods for yr in years
       if cnt_day.loc[p, yr] < FEW_DAYS]
if few:
    print(f"\n  ※ 강우일이 {FEW_DAYS}일 미만인 칸 ({len(few)}개): "
          + ", ".join(f"{p} {yr}년 {d}일" for p, yr, d in few))
    print("    → 이 칸의 연도별 추정값·신뢰구간은 크게 흔들릴 수 있습니다.")

# ============================================================
# 4. 모형 Y: 시간대 × 연도별 비 효과
# ============================================================
print("\n" + "=" * 70)
print("2. 모형 Y: rain × 6개 시간대 × 3개 연도 (+ 고정효과)")
print("=" * 70)
keys = [(p, yr) for p in periods for yr in years]
RY = np.column_stack([rain * is_per[p] * is_yr[yr] for p, yr in keys])
empty = [k for k, s in zip(keys, RY.sum(axis=0)) if s == 0]
if empty:
    raise ValueError(f"강우 관측이 없는 시간대×연도 칸이 있습니다: {empty}")

XY = np.hstack([RY, FE])
idxY = list(range(len(keys)))
bY, VY = ols_cluster(y, XY, idxY, date_codes)
seY = np.sqrt(np.diag(VY))
tY = bY / seY
pY = 2 * stats.t.sf(np.abs(tY), G - 1)

# 연도별 비강우 평균속도 (% 환산용)
base_py = (df[df["rain"] == 0].groupby(["period", "year"], observed=True)["speed"].mean())

coef_tab = pd.DataFrame({
    "시간대": [p for p, _ in keys],
    "연도": [yr for _, yr in keys],
    "강우관측수": RY.sum(axis=0).astype(int),
    "강우일수": [int(cnt_day.loc[p, yr]) for p, yr in keys],
    "계수_kmh": bY, "SE_날짜군집": seY, "p": pY,
    "CI하한": bY - qt * seY, "CI상한": bY + qt * seY,
    "비강우_평균속도": [base_py[(p, yr)] for p, yr in keys],
})
coef_tab["비효과_pct"] = coef_tab["계수_kmh"] / coef_tab["비강우_평균속도"] * 100
coef_tab["08번_전체기간"] = [b08[periods.index(p)] for p, _ in keys]

print("\n[시간대 × 연도별 비 효과 (km/h)]")
print(coef_tab[["시간대", "연도", "강우일수", "계수_kmh", "CI하한", "CI상한", "p",
                "비강우_평균속도", "비효과_pct", "08번_전체기간"]]
      .to_string(index=False, float_format=fmt))

# 보기 쉬운 형태 (시간대 × 연도)
wide = coef_tab.pivot(index="시간대", columns="연도", values="계수_kmh").reindex(periods)
wide["08번_전체기간"] = b08
print("\n[요약표: 연도별 비 효과 km/h]")
print(wide.to_string(float_format=fmt))

# --- 시간대별 동일성 검정: 3개 연도 비 효과가 같은가 ---
print("\n[시간대별 검정] 3개 연도의 비 효과가 같은가")
XtX_inv_Y = np.linalg.inv(XY.T @ XY)
H_Y = per_date_xtx_a(XY, XtX_inv_Y[:, idxY])
Rq = diff_matrix(len(years))
test_rows = []
for i, p in enumerate(periods):
    t0 = time.time()
    sel = [j for j, (pp, _) in enumerate(keys) if pp == p]
    W = wald(bY[sel], VY[np.ix_(sel, sel)], Rq)
    q = Rq.shape[0]
    F = W / q
    p_c = stats.f.sf(F, q, G - 1)
    # 제약모형: 이 시간대의 3개 연도 열을 하나로 합침
    other = [j for j in idxY if j not in sel]
    Xr = np.hstack([RY[:, other], RY[:, sel].sum(axis=1, keepdims=True), FE])
    p_w = wild_cluster_test(XY, XtX_inv_Y, H_Y[:, :, sel], sel, resid(y, Xr),
                            Rq, W, B_BOOT, rng)
    test_rows.append({"검정": f"{p}: 3개 연도 비 효과 동일", "시간대": p,
                      "F": F, "df1": q, "df2": G - 1, "p_기존": p_c, "p_와일드": p_w,
                      "연도효과_최소": bY[sel].min(), "연도효과_최대": bY[sel].max(),
                      "최소강우일수": int(min(cnt_day.loc[p, yr] for yr in years))})
    print(f"  {p} 완료 ({time.time() - t0:.0f}초)")
for col in ["p_기존", "p_와일드"]:
    for r, ph in zip(test_rows, holm([r[col] for r in test_rows])):
        r[f"{col}_Holm"] = ph

# --- 전체 검정: 6개 시간대 모두 연도 간 같은가 ---
t0 = time.time()
R_all = np.zeros((len(periods) * Rq.shape[0], len(keys)))
for i in range(len(periods)):
    R_all[i * Rq.shape[0]:(i + 1) * Rq.shape[0], i * len(years):(i + 1) * len(years)] = Rq
W_all = wald(bY, VY, R_all)
q_all = R_all.shape[0]
F_all = W_all / q_all
p_all_c = stats.f.sf(F_all, q_all, G - 1)
p_all_w = wild_cluster_test(XY, XtX_inv_Y, H_Y, idxY, resid(y, np.hstack([R6, FE])),
                            R_all, W_all, B_BOOT, rng)
test_rows.append({"검정": "6개 시간대 전체: 연도 간 비 효과 동일", "시간대": "전체",
                  "F": F_all, "df1": q_all, "df2": G - 1,
                  "p_기존": p_all_c, "p_와일드": p_all_w})
print(f"  전체 검정 완료 ({time.time() - t0:.0f}초)")

test_tab = pd.DataFrame(test_rows)
print(test_tab[["검정", "F", "p_기존", "p_기존_Holm", "p_와일드", "p_와일드_Holm",
                "연도효과_최소", "연도효과_최대", "최소강우일수"]]
      .to_string(index=False, float_format=fmt))
print("  ※ p가 크면 '해마다 다르다'는 근거가 없다는 뜻이지, '같다'는 증명은 아님")

# ============================================================
# 5. 2026년 vs 2024~25년 (탐색적)
# ============================================================
print("\n" + "=" * 70)
print("3. 2026년 vs 2024~25년 비 효과 차이 (탐색적: 16번 결과를 본 뒤 정한 비교)")
print("=" * 70)
TEST_YEAR = 2026
if TEST_YEAR not in years:
    raise ValueError(f"{TEST_YEAR}년 자료가 없습니다.")
is_test = is_yr[TEST_YEAR]
RD = np.column_stack([rain * is_per[p] * is_test for p in periods])
XZ = np.hstack([R6, RD, FE])
idxZ = list(range(12))
bZ, VZ = ols_cluster(y, XZ, idxZ, date_codes)
XtX_inv_Z = np.linalg.inv(XZ.T @ XZ)

cmp_rows = []
for i, p in enumerate(periods):
    j = 6 + i
    d, se_d = bZ[j], np.sqrt(VZ[j, j])
    t_d = d / se_d
    p_c = 2 * stats.t.sf(abs(t_d), G - 1)
    Xr = np.delete(XZ, j, axis=1)
    H = per_date_xtx_a(XZ, XtX_inv_Z[:, [j]])
    p_w = wild_cluster_test(XZ, XtX_inv_Z, H, [j], resid(y, Xr),
                            np.array([[1.0]]), t_d ** 2, B_BOOT, rng)
    # 2026년 비 효과 = 기준(2024~25) + 차이, 그 SE
    c = np.zeros(12)
    c[i], c[j] = 1.0, 1.0
    b26, se26 = c @ bZ, np.sqrt(c @ VZ @ c)
    cmp_rows.append({
        "시간대": p,
        "비효과_2024_25": bZ[i], "SE_2024_25": np.sqrt(VZ[i, i]),
        "비효과_2026": b26, "SE_2026": se26,
        "차이_2026-2024_25": d, "SE_차이": se_d,
        "차이_CI하한": d - qt * se_d, "차이_CI상한": d + qt * se_d,
        "p_기존": p_c, "p_와일드": p_w,
        "강우일수_2026": int(cnt_day.loc[p, TEST_YEAR]),
        "강우일수_2024_25": int(sum(cnt_day.loc[p, yr] for yr in years if yr != TEST_YEAR)),
    })
for col in ["p_기존", "p_와일드"]:
    for r, ph in zip(cmp_rows, holm([r[col] for r in cmp_rows])):
        r[f"{col}_Holm"] = ph
cmp_tab = pd.DataFrame(cmp_rows)
print(cmp_tab[["시간대", "강우일수_2024_25", "강우일수_2026", "비효과_2024_25", "비효과_2026",
               "차이_2026-2024_25", "차이_CI하한", "차이_CI상한", "p_와일드", "p_와일드_Holm"]]
      .to_string(index=False, float_format=fmt))
print("  ※ 차이 > 0 : 2026년의 감소 폭이 2024~25년보다 작음 (비 효과가 0에 가까움)")
print("  ※ 16번은 월 고정효과를 썼고 여기는 연도×월 고정효과이므로 계수가 조금 다를 수 있음")

# ============================================================
# 6. 저장
# ============================================================
count_tab.columns = [f"{a}_{b}" for a, b in count_tab.columns]
count_tab.reset_index().to_csv(result_folder / "연도별_강우관측수.csv",
                               index=False, encoding="utf-8-sig")
coef_tab.to_csv(result_folder / "연도별_강우효과_계수.csv", index=False, encoding="utf-8-sig")
test_tab.to_csv(result_folder / "연도별_강우효과_검정.csv", index=False, encoding="utf-8-sig")
cmp_tab.to_csv(result_folder / "연도별_2026대비_비교.csv", index=False, encoding="utf-8-sig")
print(f"\n저장 폴더: {result_folder}")
print(f"부트스트랩 반복: {B_BOOT}회 | 전체 소요시간: {time.time() - t_start:.0f}초")
