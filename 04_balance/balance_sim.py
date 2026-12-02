"""Combat balance, matchmaking and bot logic for a small wuxia PvP mode (synthetic design).

A. Combat: 3 classes, ATB turn order, damage = ATK²/(ATK+DEF) × U(0.9,1.1) × crit.
   Measure the win-rate matrix and time-to-kill, then auto-tune ATK multipliers until every
   matchup is within 50% ± 2%.
B. Rating: Elo with a fixed K vs. a K that starts high for new players; how fast ratings converge.
C. Matchmaking: queue with a rating window that widens with waiting time; peak vs. off-peak;
   random matching as baseline; bots that fill the queue after a wait limit.
Usage: python balance_sim.py   (≈1 min; results.json + figures/)
"""
import json
import sys
from pathlib import Path

import numpy as np

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parent / "common"))
from plotstyle import BLUE, GREEN, GREY, ORANGE, RED, plt  # noqa: E402

FIG = HERE / "figures"
FIG.mkdir(exist_ok=True)
out = {}

# ====================================================================== A. combat
CLASSES = {
    #        HP    ATK  DEF  SPD  crit  critx  def_ignore  skill_every  skill_mult
    "劍客": (1200, 100, 60,  90, 0.10, 1.5,   0.0,        3,           1.8),
    "術士": (850,  135, 35, 100, 0.10, 1.5,   0.4,        0,           1.0),
    "刺客": (900,  115, 40, 130, 0.30, 2.0,   0.0,        0,           1.0),
}
NAMES = list(CLASSES)


def duel(a, b, atk_mult, n, rng, max_actions=60):
    """Simulate n duels of class a vs class b. Returns (a_win_rate, mean total actions)."""
    A, B = CLASSES[a], CLASSES[b]
    hp = np.array([[A[0]] * n, [B[0]] * n], dtype=float)
    atk = np.array([A[1] * atk_mult[a], B[1] * atk_mult[b]])
    dfn = np.array([A[2], B[2]], dtype=float)
    spd = np.array([A[3], B[3]], dtype=float)
    crit = np.array([A[4], B[4]])
    critx = np.array([A[5], B[5]])
    ign = np.array([A[6], B[6]])
    sk_every = np.array([A[7], B[7]])
    sk_mult = np.array([A[8], B[8]])
    gauge = rng.uniform(0, 1000, size=(2, n))       # random start so the faster side is not always first
    acts = np.zeros((2, n), dtype=int)
    alive = np.ones(n, dtype=bool)
    winner = np.full(n, -1)
    total_actions = np.zeros(n, dtype=int)
    for _ in range(max_actions * 4):
        if not alive.any():
            break
        # time until each side reaches 1000; whoever reaches first acts
        t = (1000 - gauge) / spd[:, None]
        actor = np.argmin(t, axis=0)
        dt = t[actor, np.arange(n)]
        gauge += spd[:, None] * dt
        idx = np.flatnonzero(alive)
        act = actor[idx]
        tgt = 1 - act
        gauge[act, idx] = 0
        acts[act, idx] += 1
        total_actions[idx] += 1
        d_eff = dfn[tgt] * (1 - ign[act])
        dmg = atk[act] ** 2 / (atk[act] + d_eff) * rng.uniform(0.9, 1.1, idx.size)
        dmg *= np.where(rng.random(idx.size) < crit[act], critx[act], 1.0)
        skill = (sk_every[act] > 0) & (acts[act, idx] % np.maximum(sk_every[act], 1) == 0)
        dmg *= np.where(skill, sk_mult[act], 1.0)
        hp[tgt, idx] -= dmg
        dead = hp[tgt, idx] <= 0
        winner[idx[dead]] = act[dead]
        alive[idx[dead]] = False
        over = total_actions >= max_actions
        alive &= ~over
    win_a = (winner == 0).mean() + 0.5 * (winner == -1).mean()   # timeouts count as half
    return float(win_a), float(total_actions.mean()), float((winner == -1).mean())


def matrix(atk_mult, n, seed):
    rng = np.random.default_rng(seed)
    M = np.full((3, 3), 0.5)
    T = np.zeros((3, 3))
    for i, a in enumerate(NAMES):
        for j, b in enumerate(NAMES):
            if j <= i:
                continue
            w, t, _ = duel(a, b, atk_mult, n, rng)
            M[i, j], M[j, i] = w, 1 - w
            T[i, j] = T[j, i] = t
    return M, T


# --- before tuning
M0, T0 = matrix({k: 1.0 for k in NAMES}, 40_000, 1)

# --- sensitivity: 劍客 vs 術士 as the mage's ATK multiplier changes (breakpoints)
rng_s = np.random.default_rng(2)
grid_m = np.round(np.arange(1.00, 1.301, 0.005), 3)
sens = []
for m in grid_m:
    w, t, _ = duel("劍客", "術士", {"劍客": 1.0, "術士": m, "刺客": 1.0}, 20_000, np.random.default_rng(2))
    sens.append(w)
# hits needed for the mage to kill the warrior with an average non-crit hit
hits = [int(np.ceil(1200 / ((135 * m) ** 2 / (135 * m + 60 * 0.6)))) for m in grid_m]


def score(m_mage, m_ass, n=8_000, seed=3):
    M = matrix({"劍客": 1.0, "術士": m_mage, "刺客": m_ass}, n, seed)[0]   # same seed = common random numbers
    avg = (M.sum(axis=1) - 0.5) / 2
    off = np.abs(M - 0.5)[~np.eye(3, dtype=bool)].max()
    return float(np.abs(avg - 0.5).max() + max(0.0, off - 0.10)), M


# --- two-stage grid search (coarse, then fine around the best point)
cands = [(score(a, b)[0], a, b) for a in np.arange(1.0, 1.81, 0.1) for b in np.arange(0.6, 1.01, 0.05)]
_, a0, b0 = min(cands)
cands = [(score(a, b)[0], a, b) for a in np.arange(a0 - 0.06, a0 + 0.061, 0.01) for b in np.arange(b0 - 0.05, b0 + 0.051, 0.01)]
best_score, a1, b1 = min(cands)
mult = {"劍客": 1.0, "術士": round(float(a1), 3), "刺客": round(float(b1), 3)}
M1, T1 = matrix(mult, 200_000, 999)              # fresh seed, more duels, for the final check
se = np.sqrt(0.25 / 200_000)
avg1 = (M1.sum(axis=1) - 0.5) / 2
out["A_combat"] = {
    "classes": {k: dict(zip(["HP", "ATK", "DEF", "SPD", "crit", "critx", "def_ignore", "skill_every", "skill_mult"], v))
                for k, v in CLASSES.items()},
    "order": NAMES,
    "before": {"winrate": M0.round(4).tolist(), "actions": T0.round(2).tolist(),
               "avg_winrate": ((M0.sum(axis=1) - 0.5) / 2).round(4).tolist()},
    "atk_multipliers": mult,
    "after": {"winrate": M1.round(4).tolist(), "actions": T1.round(2).tolist(), "avg_winrate": avg1.round(4).tolist(),
              "se_per_matchup": se},
    "sensitivity": {"mage_mult": grid_m.tolist(), "warrior_win": [round(x, 4) for x in sens], "hits_to_kill": hits},
}

fig, ax = plt.subplots(figsize=(8, 3.8))
ax.plot(grid_m, np.array(sens) * 100, color=BLUE, lw=1.5, label="劍客對術士的勝率")
ax2 = ax.twinx()
ax2.step(grid_m, hits, where="post", color=ORANGE, lw=1, label="術士平均擊殺劍客所需次數")
ax2.set_ylabel("擊殺所需次數", color=ORANGE)
ax2.spines["right"].set_visible(True)
ax2.grid(False)
ax.set_xlabel("術士 ATK 係數")
ax.set_ylabel("劍客勝率 (%)")
ax.set_title("敏感度：術士 ATK 只加 20%，劍客勝率從 87% 掉到 10% 以下")
h1, l1 = ax.get_legend_handles_labels()
h2, l2 = ax2.get_legend_handles_labels()
ax.legend(h1 + h2, l1 + l2, fontsize=8, loc="upper right")
fig.tight_layout()
fig.savefig(FIG / "A_breakpoints.png")
plt.close(fig)

fig, axs = plt.subplots(1, 2, figsize=(9.5, 3.8))
for ax, Mx, ttl in ((axs[0], M0, "調整前"), (axs[1], M1, "調整後（ATK 係數自動校正）")):
    im = ax.imshow(Mx, cmap="RdBu_r", vmin=0.2, vmax=0.8)
    ax.set_xticks(range(3), NAMES)
    ax.set_yticks(range(3), NAMES)
    for i in range(3):
        for j in range(3):
            ax.text(j, i, "—" if i == j else f"{Mx[i, j]:.1%}", ha="center", va="center", fontsize=10)
    ax.set_xlabel("對手")
    ax.set_ylabel("自己")
    ax.set_title(ttl)
    ax.grid(False)
fig.suptitle("職業對戰勝率矩陣（列 = 自己的勝率）")
fig.tight_layout()
fig.savefig(FIG / "A_winrate.png")
plt.close(fig)

# ====================================================================== B/C. rating & matchmaking
rng = np.random.default_rng(7)
N_PLAYERS = 5_000
true_skill = rng.normal(1500, 300, N_PLAYERS)


def p_win(ra, rb):
    return 1 / (1 + 10 ** ((rb - ra) / 400))


def k_factor(games, schedule):
    if schedule == "fixed32":
        return np.full(games.shape, 32.0)
    return np.where(games < 10, 64.0, np.where(games < 30, 40.0, 24.0))   # "provisional" schedule


def rating_convergence(schedule, n_rounds=150, seed=11):
    """Everyone starts at 1500; each round pairs players with the closest rating (MMR matching)."""
    r = np.random.default_rng(seed)
    rating = np.full(N_PLAYERS, 1500.0)
    games = np.zeros(N_PLAYERS)
    err = []
    for _ in range(n_rounds):
        order = np.argsort(rating + r.normal(0, 20, N_PLAYERS))  # small noise so ties break randomly
        a, b = order[0::2], order[1::2]
        pa = p_win(true_skill[a], true_skill[b])
        wa = (r.random(a.size) < pa).astype(float)
        ea = p_win(rating[a], rating[b])
        ka, kb = k_factor(games[a], schedule), k_factor(games[b], schedule)
        rating[a] += ka * (wa - ea)
        rating[b] += kb * ((1 - wa) - (1 - ea))
        games[a] += 1
        games[b] += 1
        err.append(float(np.mean(np.abs(rating - true_skill))))
    return err, rating


err_fixed, _ = rating_convergence("fixed32")
err_prov, rating_now = rating_convergence("provisional")
out["B_rating"] = {
    "mae_after_games": {g: {"K=32": round(err_fixed[g - 1], 1), "K 64→40→24": round(err_prov[g - 1], 1)}
                        for g in (5, 10, 20, 50, 100, 150)},
    "mae_start": float(np.mean(np.abs(1500 - true_skill))),
}

fig, ax = plt.subplots(figsize=(7, 3.8))
g = np.arange(1, len(err_fixed) + 1)
ax.plot(g, err_fixed, color=GREY, label="固定 K = 32")
ax.plot(g, err_prov, color=BLUE, label="新手 K 較大（64 → 40 → 24）")
ax.set_xlabel("已玩場數")
ax.set_ylabel("|積分 − 真實實力| 平均")
ax.set_title("積分收斂速度")
ax.legend()
fig.tight_layout()
fig.savefig(FIG / "B_rating.png")
plt.close(fig)


def queue_sim(arrival_per_s, seconds, mode, bot_after=None, seed=5):
    """mode: 'mmr' (window widens with wait) or 'random' (match anyone)."""
    r = np.random.default_rng(seed)
    rating = rating_now                                 # ratings after convergence
    q_ids, q_t = [], []
    waits, fair, gap, bots = [], [], [], 0
    in_queue = np.zeros(N_PLAYERS, dtype=bool)
    for t in range(seconds):
        for _ in range(r.poisson(arrival_per_s)):
            pid = int(r.integers(N_PLAYERS))
            if not in_queue[pid]:
                in_queue[pid] = True
                q_ids.append(pid)
                q_t.append(t)
        if len(q_ids) >= 1:
            ids = np.array(q_ids)
            ts = np.array(q_t)
            order = np.argsort(rating[ids])
            used = np.zeros(ids.size, dtype=bool)
            for a_pos in range(order.size - 1):
                i, j = order[a_pos], order[a_pos + 1]
                if used[i] or used[j]:
                    continue
                w = max(t - ts[i], t - ts[j])
                window = np.inf if mode == "random" else min(50 + 10 * w, 400)
                if abs(rating[ids[i]] - rating[ids[j]]) <= window:
                    used[i] = used[j] = True
                    for k in (i, j):
                        waits.append(t - ts[k])
                    pw = p_win(true_skill[ids[i]], true_skill[ids[j]])
                    fair.append(abs(pw - 0.5) <= 0.1)
                    gap.append(abs(true_skill[ids[i]] - true_skill[ids[j]]))
            if mode == "random":                            # random pairing instead of neighbours
                free = np.flatnonzero(~used)
                r.shuffle(free)
                for a_, b_ in zip(free[0::2], free[1::2]):
                    used[a_] = used[b_] = True
                    waits += [t - ts[a_], t - ts[b_]]
                    pw = p_win(true_skill[ids[a_]], true_skill[ids[b_]])
                    fair.append(abs(pw - 0.5) <= 0.1)
                    gap.append(abs(true_skill[ids[a_]] - true_skill[ids[b_]]))
            if bot_after is not None:
                for k in np.flatnonzero(~used):
                    if t - ts[k] >= bot_after:                 # bot with the player's rating
                        used[k] = True
                        bots += 1
                        waits.append(t - ts[k])
                        pw = p_win(true_skill[ids[k]], rating[ids[k]])
                        fair.append(abs(pw - 0.5) <= 0.1)
            for k in np.flatnonzero(used):
                in_queue[ids[k]] = False
            q_ids = [int(x) for x in ids[~used]]
            q_t = [int(x) for x in ts[~used]]
    w = np.array(waits)
    return {
        "matches_total": len(fair), "bot_matches": bots,
        "wait_mean_s": round(float(w.mean()), 1), "wait_p90_s": round(float(np.quantile(w, 0.9)), 1),
        "fair_share": round(float(np.mean(fair)), 3), "true_skill_gap_mean": round(float(np.mean(gap)), 1),
        "still_waiting": len(q_ids),
    }


out["C_matchmaking"] = {
    "高峰 3 人/秒、隨機配對": queue_sim(3.0, 3600, "random"),
    "高峰 3 人/秒、積分配對": queue_sim(3.0, 3600, "mmr"),
    "離峰 0.05 人/秒、積分配對": queue_sim(0.05, 3600 * 4, "mmr"),
    "離峰 0.05 人/秒、積分配對 + 15 秒補機器人": queue_sim(0.05, 3600 * 4, "mmr", bot_after=15),
}
out["C_rules"] = {"window": "min(50 + 10 × 等待秒數, 400)", "fair": "|真實勝率 − 50%| ≤ 10%"}

# ---- bot difficulty for new players: target win rate
target = [0.5, 0.6, 0.7]
offset = {f"{p:.0%}": round(float(-400 * np.log10(1 / p - 1)), 1) for p in target}
out["D_bot_offset"] = {"meaning": "機器人積分 = 玩家積分 − offset，讓玩家期望勝率 = 目標", "offset": offset}

(HERE / "results.json").write_text(json.dumps(out, ensure_ascii=False, indent=2), encoding="utf-8")
print(json.dumps(out, ensure_ascii=False, indent=1))
