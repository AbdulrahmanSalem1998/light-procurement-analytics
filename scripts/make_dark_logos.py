"""Build the reversed (for dark banners) logo variants from assets/logos/<sector>.png.

The wordmark is dark ink on the normal logo; on a dark banner it is recoloured to the
sector's light colour. Run once: python scripts/make_dark_logos.py
"""
from pathlib import Path

import numpy as np
from PIL import Image

LOGOS = Path(__file__).resolve().parent.parent / "assets" / "logos"
# sector logo -> colour for the dark wordmark on a dark banner
LIGHT = {"corporate": "FFFFFF", "ec": "FFFFFF", "industrial": "F0DEB8",
         "realestate": "B4E1ED", "supporting": "EEEEEE"}


def hex2rgb(h):
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


for name, light in LIGHT.items():
    im = Image.open(LOGOS / f"{name}.png").convert("RGBA")
    a = np.asarray(im).copy()
    h, w = a.shape[:2]
    icon_end = int(w * 0.37)                       # the symbol sits in the left ~37%
    dark = a[:, :, :3].max(axis=2) < 82            # dark ink (accents are brighter)
    text = np.zeros((h, w), bool)
    text[:, icon_end:] = dark[:, icon_end:]
    a[text, :3] = hex2rgb(light)
    if name == "supporting":                       # dark-red symbol is invisible on near-black
        icon = np.zeros((h, w), bool)
        icon[:, :icon_end] = a[:, :icon_end, 3] > 0
        a[icon, :3] = hex2rgb(light)
    Image.fromarray(a, "RGBA").save(LOGOS / f"{name}_dark.png")
    print("wrote", f"{name}_dark.png")
