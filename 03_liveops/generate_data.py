"""Generate 30 days of synthetic live-ops data for Jade Dragon, with two hidden incidents.

The analyst script (analyze.py) does NOT read this file's settings; it only sees data/daily_stats.csv
and the spec values (theoretical RTP, σ, trigger rate, free-game value).

Hidden incidents (the "answer key", also written to data/answer_key.json):
  1. Server C, from 2026-10-19: deployed a wrong reel-3 strip (one L2 replaced by S).
  2. Total bet 20 (all servers), from 2026-10-10: free-game multiplier configured as x1 instead of x2.
Usage: python generate_data.py   (needs ../common/jd_rounds_10M.npz and slot-math on PYTHONPATH)
"""
import json
import sys
from datetime import date, timedelta
from pathlib import Path

import numpy as np
import pandas as pd

HERE = Path(__file__).resolve().parent
sys.path.insert(0, str(HERE.parents[1] / "slot-math"))
from slotmath.model import load  # noqa: E402
from slotmath.sim import Sim  # noqa: E402

rng = np.random.default_rng(31)
cache = np.load(HERE.parent / "common" / "jd_rounds_10M.npz")
OK = {"base": cache["base"].astype(np.float64), "fs": cache["fs"].astype(np.float64),
      "fs_spins": cache["fs_spins"].astype(np.int64)}

wrong = Sim(load(HERE / "data" / "game_wrong_strip.yaml")).run(1_000_000, seed=77)
BAD = {"base": wrong["base"], "fs": wrong["fs"], "fs_spins": wrong["fs_spins"]}

days = [date(2026, 10, 1) + timedelta(days=i) for i in range(30)]
servers = {"A": 0.35, "B": 0.30, "C": 0.15, "D": 0.20}
bets = {20: 0.45, 40: 0.30, 100: 0.18, 200: 0.07}
daily_rounds = 400_000
INC1_SERVER, INC1_DAY = "C", date(2026, 10, 19)
INC2_BET, INC2_DAY = 20, date(2026, 10, 10)

rows = []
bad_ptr = 0
for d in days:
    # weekend traffic is higher
    vol = daily_rounds * (1.25 if d.weekday() >= 5 else 1.0)
    for sv, ws in servers.items():
        for bet, wb in bets.items():
            n = int(rng.poisson(vol * ws * wb))
            if sv == INC1_SERVER and d >= INC1_DAY:
                src = BAD
                idx = np.arange(bad_ptr, bad_ptr + n)
                bad_ptr += n
            else:
                src = OK
                idx = rng.integers(0, OK["base"].size, size=n)
            base = src["base"][idx]
            fs = src["fs"][idx].copy()
            if bet == INC2_BET and d >= INC2_DAY:
                fs = fs / 2.0                     # x1 instead of x2
            win = base + fs
            trig = src["fs_spins"][idx] > 0
            rows.append({
                "date": d.isoformat(), "server": sv, "total_bet": bet, "rounds": n,
                "bet_amount": n * bet,
                "win_amount": round(float(win.sum() * bet), 2),
                "base_win": round(float(base.sum() * bet), 2),
                "fs_win": round(float(fs.sum() * bet), 2),
                "fs_triggers": int(trig.sum()),
                "fs_spins": int(src["fs_spins"][idx].sum()),
                "hit_rounds": int((win > 0).sum()),
                "max_round_win_x": round(float(win.max()), 1),
            })

df = pd.DataFrame(rows)
df.to_csv(HERE / "data" / "daily_stats.csv", index=False)
key = {
    "incident_1": {"what": "wrong reel-3 strip (one L2 -> S)", "server": INC1_SERVER, "from": INC1_DAY.isoformat(),
                   "theory_rtp": 1.1134581012303533, "theory_p_trigger": 0.024762452647068032},
    "incident_2": {"what": "free-game multiplier x1 instead of x2", "total_bet": INC2_BET, "from": INC2_DAY.isoformat()},
    "bad_rounds_used": bad_ptr,
}
(HERE / "data" / "answer_key.json").write_text(json.dumps(key, indent=2), encoding="utf-8")
print(df.shape, "rounds", df.rounds.sum(), "bad rounds", bad_ptr)
print("overall RTP", df.win_amount.sum() / df.bet_amount.sum())
