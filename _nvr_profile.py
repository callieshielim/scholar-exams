import os
import sys

import numpy as np
from PIL import Image

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, r"C:\Scholar Exams")
import london

path = r"C:\Users\angel\AppData\Local\Temp\opencode\sets23\s2_nvr\image1.png"
img = Image.open(path)
arr = np.array(img.convert("L"))
print("size", img.size, "mode", img.mode, "min", arr.min(), "max", arr.max())
ink_rows = (arr < 250).any(axis=1)
blocks = london._runs_1d(ink_rows)
print("row_blocks@250", blocks)
for thresh in (240, 230, 200, 180, 128):
    b = london._runs_1d((arr < thresh).any(axis=1))
    print(f"row_blocks@{thresh}", len(b), b[:6], "..." if len(b) > 6 else "")

# bottom 80 rows: column ink
h = arr.shape[0]
for y0 in (h - 80, h - 60, h - 40, h - 30):
    band = arr[y0:, :]
    cols = london._merge_runs(london._runs_1d((band < 250).any(axis=0)), gap=3)
    print(f"bottom from {y0}: {len(cols)} col blocks", cols[:12])

# look for a vertical divider: tall thin ink column
ink = arr < 250
col_ink_frac = ink.mean(axis=0)
# tall columns
tall = np.where(col_ink_frac > 0.4)[0]
print("tall ink cols count", len(tall), "first/last", tall[:10], tall[-10:] if len(tall) else None)
# find thin tall runs
runs = london._runs_1d(col_ink_frac > 0.35)
thin_tall = [r for r in runs if r[1] - r[0] < 8]
print("thin tall runs", thin_tall)

# try split
try:
    stem, opts = london.split_nvr_image(img)
    print("split OK", stem.size, [o.size for o in opts])
except Exception as e:
    print("split FAIL", type(e).__name__, e)
