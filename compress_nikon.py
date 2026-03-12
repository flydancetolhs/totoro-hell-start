# -*- coding: utf-8 -*-
"""
Nikon 照片批次壓縮工具
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
原始：196 張 DSC_9xxx.JPG（每張 9-13MB）
壓縮：縮小至 1600px，品質 80%（每張約 200-500KB）
輸出：nikon_compressed/ 子資料夾
━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━
"""

from pathlib import Path
from PIL import Image
import time

SRC_DIR  = Path(r"D:\1150221-葉東澔搶奪-公危案-20260221T121437Z-3-001\1150221-葉東澔搶奪-公危案\nikon相片")
DST_DIR  = Path(r"D:\1150221-葉東澔搶奪-公危案-20260221T121437Z-3-001\1150221-葉東澔搶奪-公危案\nikon_compressed")
MAX_SIZE = 1600   # px（長邊等比例縮小）
QUALITY  = 80     # JPEG 品質

DST_DIR.mkdir(parents=True, exist_ok=True)

photos = sorted(SRC_DIR.glob("*.JPG")) + sorted(SRC_DIR.glob("*.jpg"))
total  = len(photos)
print(f"\n壓縮 {total} 張 Nikon 照片 → {DST_DIR}\n{'='*50}")

for idx, p in enumerate(photos, 1):
    dst = DST_DIR / p.name
    if dst.exists():
        print(f"  [{idx:03d}/{total}] {p.name} [已跳過]")
        continue

    t0  = time.time()
    src_kb = p.stat().st_size // 1024
    img = Image.open(p).convert("RGB")
    w, h = img.size
    # 等比例縮小（只在超過 MAX_SIZE 時縮）
    if max(w, h) > MAX_SIZE:
        ratio = MAX_SIZE / max(w, h)
        img = img.resize((int(w*ratio), int(h*ratio)), Image.LANCZOS)
    img.save(dst, format="JPEG", quality=QUALITY, optimize=True)
    dst_kb  = dst.stat().st_size // 1024
    elapsed = time.time() - t0
    print(f"  [{idx:03d}/{total}] {p.name}  {src_kb}KB → {dst_kb}KB  ({elapsed:.1f}s)")

print(f"\n✅ 壓縮完成。輸出至：{DST_DIR}")
print(f"   共 {total} 張，可接著執行 photo_analyzer_nikon.py")
