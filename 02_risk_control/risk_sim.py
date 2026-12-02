"""Risk-control studies on the Jade Dragon model.

A. RTP monitoring limits: how fast an off-target game is detected, and the false-alarm cost of checking often.
B. Player-level anomaly detection: normal-approximation threshold vs. simulated (empirical) threshold.
C. Single-round payout cap: RTP cost and hit frequency of each cap.
D. Pool ("水位/庫存") control: switching between RTP modes by pool level vs. fixed RTP.

Input: 10M simulated rounds from slot-math (common/jd_rounds_10M.npz, seed 20261202).
Rounds are resampled (bootstrap) from that set; every random step uses a fixed seed.
Usage: python risk_sim.py
"""
import json
import sys
from pathlib import Path

import numpy as np

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "common"))
from plotstyle import BLUE, GREEN, GREY, ORANGE, RED, plt  # noqa: E402

RTP_TH = 0.9665061649343877
SIGMA_TH = 3.7115          # exact σ from slot-math (branching-process calculation)
FIG = HERE / "figures"
FIG.mkdir(exist_ok=True)

d = np.load(HERE.parent / "common" / "jd_rounds_10M.npz")
W = (d["base"].astype(np.float64) + d["fs"].astype(np.float64))
N_POOL = W.size
res = {"source": {"rounds": int(N_POOL), "mean": float(W.mean()), "sd": float(W.std(ddof=1)),
                  "max": float(W.max()), "seed": 20261202}}


def boot_sums(rng, shape, block):
    """Sum of `block` resampled rounds, for an array of the given shape."""
    out = np.zeros(shape)
    flat = out.reshape(-1)
    step = max(1, 4_000_000 // block)
    for i in range(0, flat.size, step):
        m = min(step, flat.size - i)
        idx = rng.integers(0, N_POOL, size=(m, block))
        flat[i:i + m] = W[idx].sum(axis=1)
    return out


# ============================================================ A. monitoring limits
rngA = np.random.default_rng(101)
z_alarm = 3.29
ns = np.array([1e4, 1e5, 1e6, 1e7])
res["A_limits"] = [{"n": int(n), "halfwidth_pct": float(100 * z_alarm * SIGMA_TH / np.sqrt(n))} for n in ns]

# detection of an RTP shift Δ: n ≈ (z·σ/Δ)²
res["A_detect_n"] = {f"{dlt:.1%}": int((z_alarm * SIGMA_TH / dlt) ** 2) for dlt in (0.005, 0.01, 0.02, 0.05)}

# sequential checking: P(false alarm) when checking every 10k rounds up to 2M rounds
n_paths, block, n_blocks = 300, 10_000, 200
sums = boot_sums(rngA, (n_paths, n_blocks), block)
cum = sums.cumsum(axis=1)
n_at = block * np.arange(1, n_blocks + 1)
z_path = (cum / n_at - RTP_TH) / (SIGMA_TH / np.sqrt(n_at))
fa = {}
for thr in (1.96, 3.29, 4.0):
    fa[str(thr)] = float((np.abs(z_path) > thr).any(axis=1).mean())
res["A_false_alarm_sequential"] = fa

# a +2% faulty release: same rounds scaled so RTP is 2 points higher
bias = (RTP_TH + 0.02) / RTP_TH
z_bad = (cum * bias / n_at - RTP_TH) / (SIGMA_TH / np.sqrt(n_at))
first = np.argmax(z_bad > 4.0, axis=1)
hit = (z_bad > 4.0).any(axis=1)
res["A_bad_release"] = {"delta": 0.02, "threshold": 4.0, "detected_share_by_2M": float(hit.mean()),
                        "median_rounds_to_detect": int(np.median(n_at[first[hit]]))}

fig, ax = plt.subplots(figsize=(8, 4.5))
nn = np.logspace(4, np.log10(2e6), 200)
for thr, ls in ((3.29, "--"), (4.0, "-")):
    hw = thr * SIGMA_TH / np.sqrt(nn)
    ax.plot(nn, 100 * (RTP_TH + hw), color=GREY, ls=ls, lw=1, label=f"警戒線 ±{thr}·σ/√n")
    ax.plot(nn, 100 * (RTP_TH - hw), color=GREY, ls=ls, lw=1)
for p in range(6):
    ax.plot(n_at, 100 * cum[p] / n_at, color=BLUE, lw=0.8, alpha=0.6, label="正常版本" if p == 0 else None)
    ax.plot(n_at, 100 * cum[p] * bias / n_at, color=RED, lw=0.8, alpha=0.6, label="RTP +2% 的錯誤版本" if p == 0 else None)
ax.axhline(100 * RTP_TH, color="k", lw=0.8)
ax.set_xscale("log")
ax.set_ylim(88, 106)
ax.set_xlabel("累積局數")
ax.set_ylabel("累積 RTP (%)")
ax.set_title("線上 RTP 監控漏斗：容許範圍隨 1/√n 收窄")
ax.legend(fontsize=8, loc="upper right")
fig.tight_layout()
fig.savefig(FIG / "A_funnel.png")
plt.close(fig)

# ============================================================ B. player-level anomaly detection
rngB = np.random.default_rng(202)
n_players, rounds = 10_000, 1_000
p_sums = boot_sums(rngB, (n_players,), rounds)
p_rtp = p_sums / rounds
z_norm = (p_rtp - RTP_TH) / (SIGMA_TH / np.sqrt(rounds))
thr_norm = 3.29                         # one-sided 0.05% under a normal approximation
emp_thr_rtp = float(np.quantile(p_rtp, 1 - 0.0005))
fp_norm = int((z_norm > thr_norm).sum())
fp_emp = int((p_rtp > emp_thr_rtp).sum())
res["B_players"] = {
    "players": n_players, "rounds_each": rounds,
    "rtp_percentiles": {q: float(np.quantile(p_rtp, q / 100)) for q in (1, 5, 25, 50, 75, 95, 99)},
    "share_below_100pct": float((p_rtp < 1).mean()),
    "normal_threshold_rtp": float(RTP_TH + thr_norm * SIGMA_TH / np.sqrt(rounds)),
    "normal_expected_fp": n_players * 0.0005,
    "normal_actual_fp": fp_norm,
    "empirical_threshold_rtp": emp_thr_rtp,
}
# exploiters: abuse a hypothetical bug that raises their RTP to 150% / 200%
ex = {}
for ex_rtp in (1.5, 2.0):
    s = boot_sums(rngB, (2_000,), rounds) * ex_rtp / RTP_TH / rounds
    ex[f"{ex_rtp:.0%}"] = {"detect_normal": float(((s - RTP_TH) / (SIGMA_TH / np.sqrt(rounds)) > thr_norm).mean()),
                           "detect_empirical": float((s > emp_thr_rtp).mean())}
res["B_exploiters"] = ex
# longer window helps: 10k rounds
p10 = boot_sums(rngB, (4_000,), 10_000) / 10_000
emp10 = float(np.quantile(p10, 1 - 0.0005))
s15 = boot_sums(rngB, (2_000,), 10_000) * 1.5 / RTP_TH / 10_000
res["B_window_10k"] = {"empirical_threshold_rtp": emp10, "detect_150pct": float((s15 > emp10).mean())}

fig, ax = plt.subplots(figsize=(8, 4.2))
bins = np.linspace(0, 6, 241)
ax.hist(p_rtp, bins=bins, color=BLUE, alpha=0.8, label="正常玩家（各 1,000 局）")
ax.axvline(res["B_players"]["normal_threshold_rtp"], color=ORANGE, ls="--", label=f"常態近似門檻（誤報 {fp_norm} 人）")
ax.axvline(emp_thr_rtp, color=RED, ls="-", label=f"模擬分位數門檻（誤報 {fp_emp} 人）")
ax.set_yscale("log")
ax.set_xlabel("玩家個人 RTP")
ax.set_ylabel("人數（對數）")
ax.set_title("玩家個人 RTP 嚴重右偏：用常態近似設門檻會大量誤報")
ax.legend(fontsize=8)
fig.tight_layout()
fig.savefig(FIG / "B_player_rtp.png")
plt.close(fig)

# ============================================================ C. payout cap
caps = [50, 100, 150, 200, 300]
res["C_caps"] = [{"cap_x_bet": c, "rtp_loss_pct": float(100 * np.maximum(W - c, 0).mean()),
                  "rtp_after": float(np.minimum(W, c).mean()),
                  "hit_one_in": float(1 / max((W > c).mean(), 1e-12))} for c in caps]
res["C_max_observed"] = float(W.max())

# ============================================================ D. pool (water level) control
rngD = np.random.default_rng(404)
rake = 0.03                       # 抽水：每注 3% 直接計入平台收益
modes = {"低": 0.90, "標準": 1 - rake, "高": 1.03}
k = {m: v / RTP_TH for m, v in modes.items()}   # scale wins to reach each mode's RTP
upper, lower = 300.0, -300.0      # 水位門檻（押注單位）
rooms, rounds_D, chk = 1_000, 100_000, 1_000
n_chk = rounds_D // chk


def run_pool(control: bool):
    pool = np.zeros(rooms)                     # 庫存：押注×(1−抽水) − 派彩
    paid = np.zeros(rooms)
    min_pool = np.zeros(rooms)
    mode_count = {m: 0 for m in modes}
    path = np.zeros((8, n_chk))
    for t in range(n_chk):
        if control:
            mode = np.where(pool > upper, "高", np.where(pool < lower, "低", "標準"))
            mult = np.select([mode == "高", mode == "低"], [k["高"], k["低"]], k["標準"])
            for m in modes:
                mode_count[m] += int((mode == m).sum())
        else:
            mult = np.full(rooms, 1.0)         # 固定 RTP 96.65%
        win = boot_sums(rngD, (rooms,), chk) * mult
        pool += chk * (1 - rake) - win
        paid += win
        min_pool = np.minimum(min_pool, pool)
        path[:, t] = pool[:8]
    platform = rake * rounds_D + pool          # 平台總收益 = 抽水 + 庫存變化
    return {
        "realized_rtp_mean": float(paid.mean() / rounds_D),
        "realized_rtp_p5_p95": [float(np.quantile(paid / rounds_D, q)) for q in (0.05, 0.95)],
        "platform_profit_mean": float(platform.mean()),
        "platform_profit_sd": float(platform.std()),
        "platform_profit_p1": float(np.quantile(platform, 0.01)),
        "p_platform_loss": float((platform < 0).mean()),
        "pool_min_p1": float(np.quantile(min_pool, 0.01)),
        "mode_share": {m: v / (rooms * n_chk) for m, v in mode_count.items()} if control else None,
    }, path, platform


fixed, path_f, plat_f = run_pool(False)
ctrl, path_c, plat_c = run_pool(True)
res["D_pool"] = {"rake": rake, "modes": modes, "upper": upper, "lower": lower, "rooms": rooms,
                 "rounds_per_room": rounds_D, "check_every": chk, "fixed": fixed, "control": ctrl}

fig, axs = plt.subplots(1, 2, figsize=(11, 4.2))
x = chk * np.arange(1, n_chk + 1)
for i in range(5):
    axs[0].plot(x, path_f[i], color=GREY, lw=0.8, alpha=0.8, label="固定 RTP" if i == 0 else None)
    axs[0].plot(x, path_c[i], color=BLUE, lw=0.9, label="水位調控" if i == 0 else None)
axs[0].axhline(upper, color=GREEN, ls="--", lw=1, label="上限：切高 RTP")
axs[0].axhline(lower, color=RED, ls="--", lw=1, label="下限：切低 RTP")
axs[0].set_xlabel("局數")
axs[0].set_ylabel("庫存（押注單位）")
axs[0].set_title("庫存路徑（5 個房間）")
axs[0].legend(fontsize=8)
bins = np.linspace(min(plat_f.min(), plat_c.min()), max(plat_f.max(), plat_c.max()), 80)
axs[1].hist(plat_f, bins=bins, color=GREY, alpha=0.6, label="固定 RTP 96.65%")
axs[1].hist(plat_c, bins=bins, color=BLUE, alpha=0.7, label="水位調控（抽水 3%）")
axs[1].set_xlabel("每房間 10 萬局的平台收益（押注單位）")
axs[1].set_ylabel("房間數")
axs[1].set_title("平台收益分布")
axs[1].legend(fontsize=8)
fig.tight_layout()
fig.savefig(FIG / "D_pool.png")
plt.close(fig)

(HERE / "results.json").write_text(json.dumps(res, ensure_ascii=False, indent=2), encoding="utf-8")
print(json.dumps(res, ensure_ascii=False, indent=1))
