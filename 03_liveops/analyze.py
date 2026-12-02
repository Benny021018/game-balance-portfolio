"""Investigate 30 days of live-ops data using only the CSV and the game spec.

Spec values (from slot-math theory / 10M-round spec simulation):
  RTP 96.6506%, σ per round 3.7115, trigger p = 0.0182798, free-game value per trigger 16.3427 (total bets),
  base-game RTP 66.7765%, σ_base and σ_fs-per-trigger estimated from the spec simulation.
Steps: 1 overall check -> 2 drill-down by server/bet -> 3 component split -> 4 change point -> 5 impact.
Usage: python analyze.py
"""
import json
import sys
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "common"))
from plotstyle import BLUE, GREY, ORANGE, RED, plt  # noqa: E402

FIG = HERE / "figures"
FIG.mkdir(exist_ok=True)

# ----------------------------------------------------------- spec
RTP = 0.9665061649343877
SIG = 3.7115
P_TRIG = 0.018279797125950972
FS_VALUE = 16.34270921018232
BASE_RTP = 0.6178915523644868 + 0.049873203719357564
_c = np.load(HERE.parent / "common" / "jd_rounds_10M.npz")
SIG_BASE = float(_c["base"].astype(np.float64).std())
_fs = _c["fs"][_c["fs_spins"] > 0].astype(np.float64)
SIG_FS_TRIG = float(_fs.std())
del _c, _fs

df = pd.read_csv(HERE / "data" / "daily_stats.csv", parse_dates=["date"])
out = {"spec": {"rtp": RTP, "sigma": SIG, "p_trigger": P_TRIG, "fs_value": FS_VALUE, "base_rtp": BASE_RTP,
                "sigma_base": SIG_BASE, "sigma_fs_per_trigger": SIG_FS_TRIG}}


def seg_stats(g: pd.DataFrame) -> dict:
    """RTP and component z-scores for a segment (bet-weighted where it matters)."""
    bet = g.bet_amount.sum()
    rtp = g.win_amount.sum() / bet
    # SE of bet-weighted RTP: each round's win (in bets) has σ; weight = its bet
    se = SIG * np.sqrt((g.rounds * g.total_bet ** 2).sum()) / bet
    base = g.base_win.sum() / bet
    se_base = SIG_BASE * np.sqrt((g.rounds * g.total_bet ** 2).sum()) / bet
    n, trig = g.rounds.sum(), g.fs_triggers.sum()
    p = trig / n
    fs_per_trig = (g.fs_win / g.total_bet).sum() / trig if trig else np.nan
    return {
        "rounds": int(n), "rtp": rtp, "z_rtp": (rtp - RTP) / se,
        "base_rtp": base, "z_base": (base - BASE_RTP) / se_base,
        "p_trigger": p, "z_trigger": (p - P_TRIG) / np.sqrt(P_TRIG * (1 - P_TRIG) / n),
        "fs_per_trigger": fs_per_trig, "z_fs_value": (fs_per_trig - FS_VALUE) / (SIG_FS_TRIG / np.sqrt(trig)),
        "fs_spins_per_trigger": g.fs_spins.sum() / trig,
        "hit_rate": g.hit_rounds.sum() / n,
    }


def r4(d):
    return {k: (round(float(v), 5) if isinstance(v, (float, np.floating)) else v) for k, v in d.items()}


# ----------------------------------------------------------- 1. overall
out["1_overall"] = r4(seg_stats(df))
daily = df.groupby("date").apply(lambda g: pd.Series(seg_stats(g)), include_groups=False)

fig, ax = plt.subplots(figsize=(9, 4))
lim = 4 * (daily.rtp - RTP) / daily.z_rtp
ax.fill_between(daily.index, 100 * (RTP - lim), 100 * (RTP + lim), color=GREY, alpha=0.2, label="±4 標準誤")
ax.plot(daily.index, 100 * daily.rtp, "o-", color=BLUE, ms=3, label="每日 RTP（全服、押注加權）")
ax.axhline(100 * RTP, color="k", lw=0.8, label="理論 96.65%")
ax.set_ylabel("RTP (%)")
ax.set_title("步驟 1：全服每日 RTP")
ax.legend(fontsize=8)
fig.autofmt_xdate()
fig.tight_layout()
fig.savefig(FIG / "1_overall_daily.png")
plt.close(fig)
out["1_daily_out_of_band"] = int((daily.z_rtp.abs() > 4).sum())

# ----------------------------------------------------------- 2. drill-down
by_server = {s: r4(seg_stats(g)) for s, g in df.groupby("server")}
by_bet = {int(b): r4(seg_stats(g)) for b, g in df.groupby("total_bet")}
out["2_by_server"] = by_server
out["2_by_bet"] = by_bet
grid = pd.Series({k: seg_stats(g)["z_rtp"] for k, g in df.groupby(["server", "total_bet"])}).unstack()
out["2_grid_z"] = {s: {int(b): round(float(v), 2) for b, v in row.items()} for s, row in grid.iterrows()}

fig, ax = plt.subplots(figsize=(5.5, 4))
im = ax.imshow(grid.values, cmap="RdBu_r", vmin=-15, vmax=15)
ax.set_xticks(range(grid.shape[1]), [str(c) for c in grid.columns])
ax.set_yticks(range(grid.shape[0]), grid.index)
for i in range(grid.shape[0]):
    for j in range(grid.shape[1]):
        ax.text(j, i, f"{grid.values[i, j]:+.1f}", ha="center", va="center", fontsize=9)
ax.set_xlabel("總押注檔位")
ax.set_ylabel("伺服器")
ax.set_title("步驟 2：RTP 的 z 值（30 天）")
fig.colorbar(im, ax=ax, shrink=0.8)
fig.tight_layout()
fig.savefig(FIG / "2_grid_z.png")
plt.close(fig)

# ----------------------------------------------------------- 3. component split for suspicious segments
segs = {
    "伺服器 C": df[df.server == "C"],
    "伺服器 A/B/D": df[df.server != "C"],
    "押注 20": df[df.total_bet == 20],
    "押注 40/100/200": df[df.total_bet != 20],
}
out["3_components"] = {k: r4(seg_stats(g)) for k, g in segs.items()}

# ----------------------------------------------------------- 4. change point (daily series per segment)
def change_point(g: pd.DataFrame, metric: str):
    d = g.groupby("date").apply(lambda x: pd.Series(seg_stats(x)), include_groups=False)
    vals = d[metric].values
    best, best_k = 0.0, None
    for k in range(3, len(vals) - 2):     # split: [0,k) vs [k,end)
        a, b = vals[:k], vals[k:]
        s = np.sqrt(a.var(ddof=1) / a.size + b.var(ddof=1) / b.size)
        t = abs(a.mean() - b.mean()) / s
        if t > best:
            best, best_k = t, k
    return d, d.index[best_k], best, vals[:best_k].mean(), vals[best_k:].mean()


dC, cpC, tC, beforeC, afterC = change_point(df[df.server == "C"], "p_trigger")
d20, cp20, t20, before20, after20 = change_point(df[df.total_bet == 20], "fs_per_trigger")
out["4_change_points"] = {
    "server_C_trigger_rate": {"start": str(cpC.date()), "t": round(tC, 1), "before": round(beforeC, 5),
                              "after": round(afterC, 5)},
    "bet20_fs_value": {"start": str(cp20.date()), "t": round(t20, 1), "before": round(before20, 3),
                       "after": round(after20, 3)},
}

fig, axs = plt.subplots(1, 2, figsize=(11, 3.8))
axs[0].plot(dC.index, 100 * dC.p_trigger, "o-", color=RED, ms=3, label="伺服器 C")
axs[0].axhline(100 * P_TRIG, color="k", lw=0.8, label="理論 1.828%")
axs[0].axvline(cpC, color=ORANGE, ls="--", label=f"變化點 {cpC:%m/%d}")
axs[0].set_title("伺服器 C：每日免費遊戲觸發率")
axs[0].set_ylabel("觸發率 (%)")
axs[0].legend(fontsize=8)
axs[1].plot(d20.index, d20.fs_per_trigger, "o-", color=BLUE, ms=3, label="押注 20")
axs[1].axhline(FS_VALUE, color="k", lw=0.8, label="理論 16.34 倍")
axs[1].axvline(cp20, color=ORANGE, ls="--", label=f"變化點 {cp20:%m/%d}")
axs[1].set_title("押注 20：每次觸發的免費遊戲平均獎金")
axs[1].set_ylabel("倍押注")
axs[1].legend(fontsize=8)
for a in axs:
    a.tick_params(axis="x", rotation=30)
fig.tight_layout()
fig.savefig(FIG / "4_change_points.png")
plt.close(fig)

# ----------------------------------------------------------- 5. impact & after-fix expectation
c_after = df[(df.server == "C") & (df.date >= cpC)]
b_after = df[(df.total_bet == 20) & (df.date >= cp20)]
both = df[(df.server == "C") & (df.date >= cpC) & (df.total_bet == 20)]


def excess(g):
    return float(g.win_amount.sum() - RTP * g.bet_amount.sum())


out["5_impact"] = {
    "server_C_after": {"rounds": int(c_after.rounds.sum()), "rtp": round(c_after.win_amount.sum() / c_after.bet_amount.sum(), 5),
                       "excess_payout": round(excess(c_after), 0)},
    "bet20_after": {"rounds": int(b_after.rounds.sum()), "rtp": round(b_after.win_amount.sum() / b_after.bet_amount.sum(), 5),
                    "excess_payout": round(excess(b_after), 0)},
    "overlap_C_bet20": {"rounds": int(both.rounds.sum())},
    "total_bet_amount": float(df.bet_amount.sum()),
}
# hypothesis check: if the two causes are right, each partition must match its own predicted RTP
RTP_WRONG, FS_WRONG = 1.1134581012303533, 0.44199120682898596   # theory of the suspected wrong strip
FS_OK = 0.2987414088505433
C, B20 = df.server == "C", df.total_bet == 20
parts = {
    "C、押注 40/100/200、10/19 起（錯輪帶）": (C & ~B20 & (df.date >= cpC), RTP_WRONG),
    "A/B/D、押注 20、10/10 起（倍數 ×1）": (~C & B20 & (df.date >= cp20), RTP - FS_OK / 2),
    "C、押注 20、10/10–10/18（倍數 ×1）": (C & B20 & (df.date >= cp20) & (df.date < cpC), RTP - FS_OK / 2),
    "C、押注 20、10/19 起（兩者同時）": (C & B20 & (df.date >= cpC), RTP_WRONG - FS_WRONG / 2),
}
hyp = {}
for name, (mask, pred) in parts.items():
    g = df[mask]
    bet = g.bet_amount.sum()
    rtp = g.win_amount.sum() / bet
    se = SIG * np.sqrt((g.rounds * g.total_bet ** 2).sum()) / bet   # σ of the normal game, approximate
    hyp[name] = {"rounds": int(g.rounds.sum()), "observed": round(float(rtp), 5), "predicted": round(float(pred), 5),
                 "z_vs_prediction": round(float((rtp - pred) / se), 2),
                 "excess_vs_spec": round(float(g.win_amount.sum() - RTP * bet), 0)}
out["5_hypothesis_check"] = hyp

clean = df[~(((df.server == "C") & (df.date >= cpC)) | ((df.total_bet == 20) & (df.date >= cp20)))]
out["5_clean_rest"] = r4(seg_stats(clean))

# ----------------------------------------------------------- 6. a spike that is NOT a bug
cells = df.copy()
cells["rtp"] = cells.win_amount / cells.bet_amount
cells["z"] = (cells.rtp - RTP) / (SIG / np.sqrt(cells.rounds))
normal_cells = cells[~(((cells.server == "C") & (cells.date >= cpC)) | ((cells.total_bet == 20) & (cells.date >= cp20)))]
top = normal_cells.sort_values("rtp", ascending=False).iloc[0]
max_share = top.max_round_win_x * top.total_bet / top.win_amount
expected_max_abs_z = float(np.sqrt(2 * np.log(len(normal_cells))))
out["6_spike"] = {"date": str(top.date.date()), "server": top.server, "total_bet": int(top.total_bet),
                  "rounds": int(top.rounds), "rtp": round(float(top.rtp), 4), "z": round(float(top.z), 2),
                  "max_round_win_x": float(top.max_round_win_x), "share_of_day_win_from_one_round": round(float(max_share), 3),
                  "cells_checked": int(len(normal_cells)), "expected_max_z_rough": round(expected_max_abs_z, 2)}

(HERE / "results.json").write_text(json.dumps(out, ensure_ascii=False, indent=2, default=str), encoding="utf-8")
print(json.dumps(out, ensure_ascii=False, indent=1, default=str))
