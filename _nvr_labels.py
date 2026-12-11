import os
import sys

import numpy as np
from PIL import Image

sys.stdout.reconfigure(encoding="utf-8")
sys.path.insert(0, r"C:\Scholar Exams")
import london


def letter_blocks(arr, y0, y1, min_w=5):
    band = arr[y0 : y1 + 1, :]
    blocks = london._merge_runs(london._runs_1d((band < 250).any(axis=0)), gap=3)
    return [b for b in blocks if b[1] - b[0] >= min_w]


def scan(path, label):
    img = Image.open(path)
    arr = np.array(img.convert("L"))
    h, w = arr.shape
    ink_rows = (arr < 250).any(axis=1)
    row_blocks = london._runs_1d(ink_rows)
    content_y1 = row_blocks[-1][1] if row_blocks else h - 1
    print(f"\n{label} {img.size} row_blocks={row_blocks}")
    last = row_blocks[-1]
    print("  last band blocks", letter_blocks(arr, last[0], last[1]))
    found = None
    for band_h in range(10, min(90, h // 2) + 1):
        y0 = max(0, content_y1 - band_h + 1)
        blocks = letter_blocks(arr, y0, content_y1)
        if len(blocks) == 5 and found is None:
            found = (band_h, y0, blocks)
            print(f"  FIRST 5 @ band_h={band_h} y0={y0} blocks={blocks}")
    if not found:
        print("  NO 5-letter band")


base2 = r"C:\Users\angel\AppData\Local\Temp\opencode\sets23\s2_nvr"
base3 = r"C:\Users\angel\AppData\Local\Temp\opencode\sets23\s3_nvr"
s1 = r"C:\Users\angel\AppData\Local\Temp\opencode\s1_nvr_media"
if not os.path.isdir(s1):
    s1 = None

for i in [1, 2, 5, 8, 13, 20]:
    scan(os.path.join(base2, f"image{i}.png"), f"s2 q{i}")
for i in [1, 5, 13]:
    scan(os.path.join(base3, f"image{i}.png"), f"s3 q{i}")
