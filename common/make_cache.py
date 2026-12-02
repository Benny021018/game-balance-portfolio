"""Simulate 10M Jade Dragon rounds with slot-math and cache them for projects 02 and 03.

Usage (slot-math cloned next to this repo):
    python common/make_cache.py ../slot-math
Output: common/jd_rounds_10M.npz (~25 s; not committed because of its size)
"""
import sys
from pathlib import Path

import numpy as np

slot_math = Path(sys.argv[1] if len(sys.argv) > 1 else "../slot-math").resolve()
sys.path.insert(0, str(slot_math))
from slotmath.model import load  # noqa: E402
from slotmath.sim import Sim  # noqa: E402

out = Sim(load(slot_math / "config" / "game_v1.yaml")).run(10_000_000, seed=20261202)
np.savez_compressed(Path(__file__).resolve().parent / "jd_rounds_10M.npz",
                    base=out["base"].astype(np.float32), fs=out["fs"].astype(np.float32),
                    fs_spins=out["fs_spins"].astype(np.int16))
w = out["base"] + out["fs"]
print(f"RTP {w.mean():.5f}  sd {w.std():.4f}  max {w.max():.1f}")
