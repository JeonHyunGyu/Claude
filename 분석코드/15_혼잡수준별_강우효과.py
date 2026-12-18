# -*- coding: utf-8 -*-
"""
15_혼잡수준별_강우효과.py

[목적]  (기말발표 질의 보완: "평균속도 감소에서 어떤 의미를 찾을 수 있는가?")
  '비가 오면 느려진다'는 당연한 사실에서 한 걸음 나아가,
  1부. 비 효과의 크기를 실무 단위(%, 통행시간 초, 평소 날짜 간 SD 대비)로 바꾼다.
  2부. 평소 혼잡한(느린) 링크·시간일수록 비가 올 때 더 크게 느려지는지 확인한다.

[1부] 시간대별 비 효과의 실무적 크기
  - 시간대별 비 효과 β_p: 08번과 같은 모형을 다시 추정 (OLS + 날짜 군집 SE)
  - % 변화 = β_p / 그 시간대의 비강우 평균속도 × 100
  - 통행시간 증가(초): 방향별 5개 링크 연장을 더해
        비강우 통행시간 = Σ 거리_l / 비강우속도_l,p
        강우 통행시간   = Σ 거리_l / (비강우속도_l,p + β_p)
    ※ 1시간 평균속도로 계산한 근사값 (신호 대기 등 실제 통행시간과 다를 수 있음)
  - 평소 날짜 간 SD 대비: |β_p| / (비강우 날짜 간 SD의 링크·시간 평균)
    → 비 효과가 평소 날마다 생기는 차이보다 큰지 작은지 비교

[2부] 혼잡 수준과 비 효과의 관계
  혼잡 수준 지표 = 링크·시간(240개)별 '비강우' 평균속도 (기준속도)
    ※ 비 온 날을 섞으면 비에 크게 느려진 곳의 평균속도가 낮아져 관계가 저절로 생기므로
      반드시 비강우 관측만으로 계산한다.
  가설: 기준속도가 낮을수록(평소 혼잡할수록) 비 효과가 더 큰 음수
        → 상호작용 계수 γ > 0  (그래프에서 오른쪽 위로 올라가는 모양)

  (1) 기술통계: 13번 모형 B의 링크×시간대 비 효과 60개 vs 링크×시간대 비강우 평균속도
      - Spearman 순위상관 (전체 60개 / 시간대별 10개씩) — 탐색적, 점이 독립이 아님
      - 산점도 저장 (km/h 기준, % 기준)
  (2) 상호작용 회귀 (주 분석: C1, km/h)
      C0 : speed ~ rain + rain×기준속도 + 고정효과
           (시간대 차이까지 섞인 관계)
      C1 : speed ~ rain×6개 시간대 + rain×기준속도 + 고정효과   ← 주 분석
           (시간대별 비 효과를 따로 두므로 γ는 '같은 시간대 안에서' 링크·시간 간 관계)
      C0_log, C1_log : 종속변수 log(speed) → % 기준 관계
      C1_loyo, C1_log_loyo (강건성): 기준속도를 '다른 연도'의 비강우 자료로만 계산
           (같은 자료로 기준속도와 비 효과를 함께 계산할 때 생길 수 있는 편향 차단)
      고정효과: 링크×시간 + 연도×월 + 요일 (07번과 동일)
      기준속도는 평균을 빼고 10km/h 단위로 나눔 → γ: 기준속도가 10km/h 높을 때 비 효과 변화
      추론: 날짜 군집 강건 SE (t분포 df = 날짜 수 − 1)
            + 와일드 군집 부트스트랩 p (13·14번과 같은 방식, γ = 0 귀무가설 부과)

[주의]
  - 기준속도는 혼잡의 대리지표일 뿐이며 교통량·밀도를 측정한 것이 아니다.
  - 결과는 강우와 속도의 '연관성'이며, 용량 감소 등 원인을 입증하지 않는다.
  - 주 분석(C1, km/h)을 미리 정했으며, 나머지는 보조·강건성 분석이다.

[입력]  전처리데이터/테헤란로_평일_분석자료.csv
        전처리데이터/테헤란로_링크추출.csv      (링크 거리·방향, 1부 통행시간용)
        분석결과/링크별_강우효과_계수.csv         (13번 결과, 2부 기술통계용)
[출력]  분석결과/혼잡수준_시간대별_실무크기.csv
        분석결과/혼잡수준_시간대별_통행시간.csv
        분석결과/혼잡수준_링크시간대_60개.csv
        분석결과/혼잡수준_상호작용회귀.csv
        그래프/혼잡수준별_강우효과_산점도.png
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
graph_folder = folder / "그래프"
result_folder.mkdir(exist_ok=True)
graph_folder.mkdir(exist_ok=True)

periods = ["심야·새벽", "오전 첨두", "주간 비첨두", "오후 첨두", "혼잡 해소", "야간 비첨두"]
# 08번 시간대별 비 효과 (14번 출력값, 검증용)
REF_PERIOD_COEF = [-0.1609, -0.7557, -0.7637, -1.030, -1.672, -0.1229]
B_BOOT = 9999                   # 와일드 군집 부트스트랩 반복 수
SEED = 42
SCALE = 10.0                    # 기준속도 단위 (10km/h)

t_start = time.time()


def fmt(v):
    return f"{v:.4f}"


# ============================================================
# 1. 자료 불러오기 (07·13번과 동일한 처리)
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

N = len(df)
print(f"분석 관측수: {N:,} | 강우 관측수: {int(df['rain'].sum()):,} | 날짜 수: {df['date'].nunique()}")
if (df["speed"] <= 0).any():
    raise ValueError("0 이하 속도가 있어 log 변환을 할 수 없습니다.")

links = sorted(df["링크아이디"].unique())
link_name = (df.drop_duplicates("링크아이디").set_index("링크아이디")
             .apply(lambda r: f"{r['시점명']}→{r['종점명']}", axis=1).to_dict())

nonrain = df[df["rain"] == 0]


# ============================================================
# 2. 공통 함수 (13번과 동일)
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
    """와일드 군집 부트스트랩(WCR, Rademacher, 날짜 단위) p-value. 13번과 동일."""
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


FE = np.hstack([make_dummies(df["link_hour"], False),
                make_dummies(df["year_month"], True),
                make_dummies(df["weekday"], True)])
y_kmh = df["speed"].to_numpy(dtype=float)
y_log = np.log(y_kmh)
rain = df["rain"].to_numpy(dtype=float)
is_per = {p: (df["period"] == p).to_numpy(dtype=float) for p in periods}
R6 = np.column_stack([rain * is_per[p] for p in periods])
qt = stats.t.ppf(0.975, G - 1)
rng = np.random.default_rng(SEED)

# ============================================================
# 3. [1부] 시간대별 비 효과의 실무적 크기
# ============================================================
print("\n" + "=" * 70)
print("[1부] 시간대별 비 효과의 실무적 크기")
print("=" * 70)

X08 = np.hstack([R6, FE])
b08, V08 = ols_cluster(y_kmh, X08, list(range(6)), date_codes)
se08 = np.sqrt(np.diag(V08))
print("[검증] 08번 시간대별 비 효과 재현:")
for p, b, ref in zip(periods, b08, REF_PERIOD_COEF):
    print(f"  {p:<6}: {b:+.4f}  (08번 결과 {ref:+.4f})")

# 시간대별 비강우 평균속도, 날짜 간 SD (링크·시간별 SD의 평균, ddof=1)
base_p = nonrain.groupby("period", observed=True)["speed"].mean().reindex(periods)
sd_lh = nonrain.groupby(["period", "link_hour"], observed=True)["speed"].std(ddof=1)
sd_p = sd_lh.groupby(level="period", observed=True).mean().reindex(periods)

size_tab = pd.DataFrame({
    "시간대": periods,
    "강우관측수": R6.sum(axis=0).astype(int),
    "비효과_kmh": b08,
    "CI하한_kmh": b08 - qt * se08,
    "CI상한_kmh": b08 + qt * se08,
    "비강우_평균속도": base_p.to_numpy(),
    "비효과_pct": b08 / base_p.to_numpy() * 100,
    "CI하한_pct": (b08 - qt * se08) / base_p.to_numpy() * 100,
    "CI상한_pct": (b08 + qt * se08) / base_p.to_numpy() * 100,
    "비강우_날짜간SD": sd_p.to_numpy(),
})
size_tab["비효과/평소SD"] = size_tab["비효과_kmh"].abs() / size_tab["비강우_날짜간SD"]
print("\n[시간대별 비 효과: km/h, %, 평소 날짜 간 SD 대비]")
print(size_tab.to_string(index=False, float_format=fmt))
print("  ※ 비효과/평소SD < 1 이면 비 효과가 평소 날마다 생기는 차이보다 작다는 뜻")

# 통행시간 (방향별 5개 링크 합산)
tt_tab = None
link_file = data_folder / "테헤란로_링크추출.csv"
if link_file.exists():
    lk_info = (pd.read_csv(link_file, encoding="utf-8-sig", dtype={"링크아이디": str})
               .drop_duplicates("링크아이디").set_index("링크아이디"))
    if {"거리", "방향"}.issubset(lk_info.columns):
        lk_info = lk_info.loc[[lk for lk in links if lk in lk_info.index], ["거리", "방향"]]
        lk_info["거리"] = pd.to_numeric(lk_info["거리"], errors="coerce")
        base_lp = nonrain.groupby(["링크아이디", "period"], observed=True)["speed"].mean()
        print("\n[링크 거리 확인] 방향별 합계 (단위: 원본 '거리' 변수, m로 가정)")
        print(lk_info.groupby("방향")["거리"].agg(["count", "sum"]).to_string())
        if not lk_info.groupby("방향")["거리"].sum().between(1000, 5000).all():
            print("  ※ 방향별 연장이 1~5km 범위를 벗어납니다. 거리 단위를 확인하세요.")
        rows = []
        for dname, grp in lk_info.groupby("방향"):
            for p, b in zip(periods, b08):
                v0 = np.array([base_lp[(lk, p)] for lk in grp.index])
                d = grp["거리"].to_numpy(dtype=float)
                tt0 = np.sum(d * 3.6 / v0)               # m ÷ (km/h) × 3.6 = 초
                tt1 = np.sum(d * 3.6 / (v0 + b))
                rows.append({"방향": dname, "시간대": p, "연장_m": d.sum(),
                             "비강우_통행시간_초": tt0, "강우_통행시간_초": tt1,
                             "증가_초": tt1 - tt0, "증가_pct": (tt1 - tt0) / tt0 * 100})
        tt_tab = pd.DataFrame(rows)
        print("\n[방향별 구간 전체 통행시간 (1시간 평균속도 기준 근사)]")
        print(tt_tab.to_string(index=False, float_format=lambda v: f"{v:.1f}"))
    else:
        print("\n※ 링크추출 자료에 '거리' 또는 '방향' 열이 없어 통행시간 계산을 건너뜁니다.")
else:
    print(f"\n※ {link_file.name} 이 없어 통행시간 계산을 건너뜁니다.")

# ============================================================
# 4. [2부-1] 링크×시간대 비 효과 60개 vs 비강우 평균속도 (기술통계)
# ============================================================
print("\n" + "=" * 70)
print("[2부-1] 링크×시간대 비 효과(13번 모형 B) vs 평소 속도 — 탐색적")
print("=" * 70)

pts = None
coef_file = result_folder / "링크별_강우효과_계수.csv"
if coef_file.exists():
    cb = pd.read_csv(coef_file, encoding="utf-8-sig", dtype={"링크아이디": str})
    cb = cb[cb["모형"] == "B"].copy()
    base_lp = (nonrain.groupby(["링크아이디", "period"], observed=True)["speed"].mean()
               .rename("비강우_평균속도").reset_index().rename(columns={"period": "시간대"}))
    base_lp["시간대"] = base_lp["시간대"].astype(str)
    pts = cb.merge(base_lp, on=["링크아이디", "시간대"], how="left")
    if pts["비강우_평균속도"].isna().any():
        raise ValueError("비강우 평균속도를 붙이지 못한 링크×시간대가 있습니다.")
    pts["비효과_pct"] = pts["계수"] / pts["비강우_평균속도"] * 100
    print(f"점 개수: {len(pts)}")

    rows = []
    for label, sub in [("전체 60개", pts)] + [(p, pts[pts["시간대"] == p]) for p in periods]:
        r1, p1 = stats.spearmanr(sub["비강우_평균속도"], sub["계수"])
        r2, p2 = stats.spearmanr(sub["비강우_평균속도"], sub["비효과_pct"])
        rows.append({"묶음": label, "점개수": len(sub),
                     "Spearman_kmh": r1, "p_kmh(참고)": p1,
                     "Spearman_pct": r2, "p_pct(참고)": p2})
    rho_tab = pd.DataFrame(rows)
    print(rho_tab.to_string(index=False, float_format=fmt))
    print("  ※ 양수 = 평소 빠를수록 비 효과가 0에 가까움 (= 평소 느릴수록 더 크게 감소)")
    print("  ※ 같은 날짜를 공유해 점들이 독립이 아니므로 p값은 참고용. 추론은 [2부-2] 사용")
    rho_tab.to_csv(result_folder / "혼잡수준_순위상관.csv", index=False, encoding="utf-8-sig")
else:
    print(f"※ {coef_file.name} 이 없어 기술통계를 건너뜁니다. (13번을 먼저 실행)")

# ============================================================
# 5. [2부-2] 상호작용 회귀
# ============================================================
print("\n" + "=" * 70)
print("[2부-2] 상호작용 회귀: 비 효과가 평소 속도(기준속도)에 따라 달라지는가")
print("=" * 70)

# 기준속도: 링크·시간별 비강우 평균 (전체 연도)
base_lh = nonrain.groupby("link_hour")["speed"].mean()
center = base_lh.mean()
base_all = (df["link_hour"].map(base_lh) - center) / SCALE

# 강건성: 다른 연도의 비강우 자료로만 계산한 기준속도
yr_lh = nonrain.groupby(["year", "link_hour"])["speed"].agg(["sum", "count"])
tot_lh = yr_lh.groupby(level="link_hour").sum()
key = pd.MultiIndex.from_arrays([df["year"], df["link_hour"]])
own = yr_lh.reindex(key).fillna(0).to_numpy()
tot = tot_lh.reindex(df["link_hour"]).to_numpy()
other_cnt = tot[:, 1] - own[:, 1]
if (other_cnt <= 0).any():
    raise ValueError("다른 연도 비강우 자료가 없는 링크·시간이 있습니다.")
base_loyo = ((tot[:, 0] - own[:, 0]) / other_cnt - center) / SCALE

print(f"기준속도(링크·시간 비강우 평균) 범위: {base_lh.min():.1f} ~ {base_lh.max():.1f} km/h, "
      f"평균 {center:.2f} km/h (240개)")
print(f"전체 기준속도 vs 다른연도 기준속도 상관: "
      f"{np.corrcoef(base_all, base_loyo)[0, 1]:.4f}")

specs = [
    # 이름, 종속변수, 비 열 구성, 기준속도, 설명
    ("C0", "kmh", "rain1", "all", "rain + rain×기준속도 (시간대 섞임)"),
    ("C1", "kmh", "rain6", "all", "rain×6시간대 + rain×기준속도  ← 주 분석"),
    ("C0_log", "log", "rain1", "all", "log속도: rain + rain×기준속도"),
    ("C1_log", "log", "rain6", "all", "log속도: rain×6시간대 + rain×기준속도"),
    ("C1_loyo", "kmh", "rain6", "loyo", "C1, 기준속도=다른 연도 자료 (강건성)"),
    ("C1_log_loyo", "log", "rain6", "loyo", "C1_log, 기준속도=다른 연도 자료 (강건성)"),
]

reg_rows = []
for name, dep, rcols, bkind, desc in specs:
    t0 = time.time()
    yv = y_kmh if dep == "kmh" else y_log
    bc = (base_all if bkind == "all" else pd.Series(base_loyo)).to_numpy(dtype=float)
    Rmat = rain[:, None] if rcols == "rain1" else R6
    inter = (rain * bc)[:, None]
    X = np.hstack([Rmat, inter, FE])
    k_int = Rmat.shape[1]
    idx = list(range(k_int + 1))
    b, V = ols_cluster(yv, X, idx, date_codes)
    se = np.sqrt(np.diag(V))
    g, g_se = b[k_int], se[k_int]
    t_g = g / g_se
    p_g = 2 * stats.t.sf(abs(t_g), G - 1)

    # 와일드 부트스트랩: 제약모형 = 상호작용항 제외
    Xr = np.hstack([Rmat, FE])
    e_r = yv - Xr @ np.linalg.solve(Xr.T @ Xr, Xr.T @ yv)
    XtX_inv = np.linalg.inv(X.T @ X)
    H = per_date_xtx_a(X, XtX_inv[:, [k_int]])
    p_w = wild_cluster_test(X, XtX_inv, H, [k_int], e_r, np.array([[1.0]]),
                            t_g ** 2, B_BOOT, rng)

    unit = "km/h" if dep == "kmh" else "log(≈%/100)"
    row = {"모형": name, "설명": desc, "종속변수": unit,
           "gamma": g, "SE_날짜군집": g_se, "t": t_g, "p_기존": p_g, "p_와일드": p_w,
           "CI하한": g - qt * g_se, "CI상한": g + qt * g_se}
    # 기준속도 평균인 곳의 비 효과
    if rcols == "rain1":
        row["비효과_기준속도평균"] = b[0]
    else:
        for p, bp in zip(periods, b[:6]):
            row[f"비효과_{p}"] = bp
    reg_rows.append(row)

    scale_txt = (f"{g:+.4f} km/h" if dep == "kmh"
                 else f"{g * 100:+.2f}%p (근사, log 계수 {g:+.5f})")
    print(f"\n[{name}] {desc}")
    print(f"  γ (기준속도 {SCALE:.0f}km/h 높을 때 비 효과 변화): {scale_txt}")
    print(f"  SE {g_se:.5f} | 95% CI [{g - qt * g_se:+.4f}, {g + qt * g_se:+.4f}] | "
          f"p_기존 {p_g:.4g} | p_와일드 {p_w:.4f}  ({time.time() - t0:.0f}초)")

reg_tab = pd.DataFrame(reg_rows)

print("\n[요약] γ > 0 : 평소 빠른 곳일수록 비 효과가 0에 가까움 (= 평소 느린 곳일수록 더 크게 감소)")
print("       γ < 0 : 평소 빠른 곳일수록 더 크게 감소")
print(reg_tab[["모형", "종속변수", "gamma", "CI하한", "CI상한", "p_기존", "p_와일드"]]
      .to_string(index=False, float_format=lambda v: f"{v:.5f}"))
print("  ※ 주 분석은 C1(km/h). log 모형 γ는 기준속도 10km/h당 비 효과(%) 변화의 근사값")

# ============================================================
# 6. 그래프 (산점도: km/h, %)
# ============================================================
if pts is not None:
    try:
        import matplotlib
        matplotlib.use("Agg")
        import matplotlib.pyplot as plt
        plt.rcParams["font.family"] = "Malgun Gothic"
        plt.rcParams["axes.unicode_minus"] = False

        colors = ["#9E9E9E", "#6C8EC9", "#3F6FB5", "#1F4E99", "#014195", "#BDBDBD"]
        fig, axes = plt.subplots(1, 2, figsize=(12, 4.8))
        for ax, col, ylab in [(axes[0], "계수", "비 효과 (km/h)"),
                              (axes[1], "비효과_pct", "비 효과 (%)")]:
            for p, c in zip(periods, colors):
                sub = pts[pts["시간대"] == p]
                ax.scatter(sub["비강우_평균속도"], sub[col], s=36, color=c,
                           alpha=0.85, label=p, edgecolors="none")
            ax.axhline(0, color="#777777", lw=0.8)
            ax.set_xlabel("평소(비강우) 평균속도 (km/h)")
            ax.set_ylabel(ylab)
            ax.grid(color="#E0E0E0", lw=0.6)
            for s in ["top", "right"]:
                ax.spines[s].set_visible(False)
        handles, labels = axes[0].get_legend_handles_labels()
        fig.legend(handles, labels, loc="lower center", ncol=6, frameon=False,
                   fontsize=10, bbox_to_anchor=(0.5, 0.045))
        fig.suptitle("링크×시간대별 평소 속도와 강우 시 평균속도 차이 (점 1개 = 링크×시간대, 60개)",
                     fontsize=12)
        fig.text(0.01, 0.01, "주: 비 효과는 13번 모형 B (고정효과 회귀), 탐색적 결과. "
                 "자료: 서울시 TOPIS, 기상청 AWS (2024~2026년 6~8월 평일)",
                 fontsize=8, color="#595959")
        fig.tight_layout(rect=[0, 0.11, 1, 0.95])
        out_png = graph_folder / "혼잡수준별_강우효과_산점도.png"
        fig.savefig(out_png, dpi=200)
        plt.close(fig)
        print(f"\n그래프 저장: {out_png}")
    except Exception as ex:   # 글꼴·환경 문제로 그래프만 실패해도 분석 결과는 저장
        print(f"\n※ 그래프 저장 실패: {ex}")

# ============================================================
# 7. 저장
# ============================================================
size_tab.to_csv(result_folder / "혼잡수준_시간대별_실무크기.csv", index=False, encoding="utf-8-sig")
if tt_tab is not None:
    tt_tab.to_csv(result_folder / "혼잡수준_시간대별_통행시간.csv", index=False, encoding="utf-8-sig")
if pts is not None:
    pts.to_csv(result_folder / "혼잡수준_링크시간대_60개.csv", index=False, encoding="utf-8-sig")
reg_tab.to_csv(result_folder / "혼잡수준_상호작용회귀.csv", index=False, encoding="utf-8-sig")
print(f"\n저장 폴더: {result_folder}")
print(f"전체 소요시간: {time.time() - t_start:.0f}초")
