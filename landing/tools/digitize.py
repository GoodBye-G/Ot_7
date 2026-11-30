"""Оцифровка фото для лендинга.

Исходные фото на сайт НЕ попадают. Из них получаются только сетки «плотности чернил»
(0..74 на ячейку, символы chr(48+v)), которые сайт рисует точками-полутоном:
  * face    — портрет для частиц на первом экране (тёмные точки на светлом фоне);
  * gallery — пять полутоновых кадров для раздела «Путь кабана».
Номерной знак автомобиля вырезается до обработки.

Запуск: python3 landing/tools/digitize.py <папка_с_фото>
Результат: landing/src/data.json (потом python3 landing/tools/build.py)
"""
import json
import sys
from pathlib import Path

import numpy as np
from PIL import Image, ImageFilter, ImageOps

SRC = Path(sys.argv[1])
OUT = Path(__file__).resolve().parent.parent / "src" / "data.json"

FILES = {
    "city": "64e2385c-image.png",
    "forest": "3446b984-image.png",
    "field": "126918e6-image.png",
    "odesa": "fbb1b0e8-image.png",
    "niva": "13cf20bf-image.png",
}


def load(key):
    return Image.open(SRC / FILES[key]).convert("RGB")


def enc(arr):
    """arr 0..1 -> строка символов chr(48..122)."""
    return "".join(chr(48 + int(round(v * 74))) for v in np.clip(arr, 0, 1).flatten())


def face_grid(cols=92):
    im = load("forest").crop((250, 360, 830, 1060))
    a = np.asarray(im).astype(np.float32)
    r, g = a[..., 0], a[..., 1]
    lum = 0.299 * r + 0.587 * g + 0.114 * a[..., 2]
    yy, xx = np.mgrid[0:lum.shape[0], 0:lum.shape[1]]
    skin = ((r - g) > 6) & (lum > 60)
    shirt = (lum < 60) & (yy > 430)
    blur = lambda m, k=9, s=3: np.asarray(Image.fromarray((m * 255).astype(np.uint8)).filter(ImageFilter.MedianFilter(k)).filter(ImageFilter.GaussianBlur(s))) / 255.0
    head = np.clip((1.12 - (((xx - 295) / 150) ** 2 + ((yy - 275) / 235) ** 2)) / 0.12, 0, 1)
    skin_m = blur(skin) * head
    lo, hi = np.percentile(lum[skin], [2, 99])
    light = np.clip((lum - lo) / (hi - lo), 0, 1)
    ink = (0.12 + 0.88 * (1 - light) ** 1.1) * skin_m          # тени лица — крупные точки
    ink = np.maximum(ink, blur(shirt) * np.clip(0.7 - (yy - 430) / 900, 0.35, 0.7))                    # футболка — плотный силуэт
    img = Image.fromarray((ink * 255).astype(np.uint8))
    rows = round(cols * im.height / im.width)
    g2 = np.asarray(img.resize((cols, rows), Image.LANCZOS)) / 255.0
    return {"w": cols, "h": rows, "d": enc(g2)}


def halftone(im, cols=54):
    g = ImageOps.autocontrast(ImageOps.grayscale(im), cutoff=1.5)
    rows = round(cols * im.height / im.width)
    v = np.asarray(g.resize((cols, rows), Image.LANCZOS)) / 255.0
    return {"w": cols, "h": rows, "d": enc((1 - v) ** 1.2)}


def gallery():
    # все кадры 3:4
    return {
        "forest": halftone(load("forest").crop((0, 300, 1080, 1740))),
        "odesa": halftone(load("odesa").crop((0, 140, 366, 628))),
        "city": halftone(load("city").crop((30, 60, 453, 624))),
        "field": halftone(load("field").crop((0, 150, 397, 679))),
        "niva": halftone(load("niva").crop((200, 780, 785, 1560))),  # ниже номерного знака
    }


OUT.parent.mkdir(exist_ok=True)
OUT.write_text(json.dumps({"face": face_grid(), "gallery": gallery()}, ensure_ascii=False), encoding="utf-8")
print("ok", OUT, OUT.stat().st_size, "bytes")
