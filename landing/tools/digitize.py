"""Оцифровка фото для лендинга.

Исходные фото на сайт НЕ попадают: из них получаются
  * face  — сетка яркостей (полутон) для частиц героя;
  * ascii — ASCII-картинки для карточек «Маршрут».
Номерной знак автомобиля вырезается до обработки.

Запуск: python3 landing/tools/digitize.py <папка_с_фото>
Результат: данные вписываются в landing/index.html между маркерами DATA
"""
import json
import sys
from pathlib import Path

import numpy as np
from PIL import Image, ImageFilter, ImageOps

SRC = Path(sys.argv[1])
OUT = Path(__file__).resolve().parent.parent / "index.html"

FILES = {
    "city": "64e2385c-image.png",
    "forest": "3446b984-image.png",
    "field": "126918e6-image.png",
    "odesa": "fbb1b0e8-image.png",
    "niva": "13cf20bf-image.png",
}


def load(key):
    return Image.open(SRC / FILES[key]).convert("RGB")


# ---------- полутоновое лицо ----------
def face_grid(cols=96):
    im = load("forest").crop((250, 360, 830, 1060))
    a = np.asarray(im).astype(np.float32)
    r, g, b = a[..., 0], a[..., 1], a[..., 2]
    lum = 0.299 * r + 0.587 * g + 0.114 * b
    skin = ((r - g) > 6) & (lum > 60)
    yy0 = np.mgrid[0:lum.shape[0], 0:lum.shape[1]][0]
    shirt = (lum < 60) & (yy0 > 430)  # только плечи, без тёмных просветов листвы
    mask = Image.fromarray((skin * 255).astype(np.uint8)).filter(ImageFilter.MedianFilter(9))
    mask = np.asarray(mask.filter(ImageFilter.GaussianBlur(3))) / 255.0
    val = np.zeros_like(lum)
    # кожа: контраст по яркости, тени (глаза, губы) остаются тёмными
    lo, hi = np.percentile(lum[skin], [3, 99])
    sk = np.clip((lum - lo) / (hi - lo), 0, 1) ** 0.85
    # эллипс вокруг головы и шеи: отсекает светлую листву фона
    yy, xx = np.mgrid[0:lum.shape[0], 0:lum.shape[1]]
    ell = ((xx - 295) / 150) ** 2 + ((yy - 275) / 235) ** 2
    head = np.clip((1.12 - ell) / 0.12, 0, 1)
    val = sk * mask * head
    # футболка: слабый «силуэт», чтобы читались плечи
    sh = np.asarray(Image.fromarray((shirt * 255).astype(np.uint8)).filter(ImageFilter.MedianFilter(9))) / 255.0
    val = np.maximum(val, sh * 0.16)
    img = Image.fromarray((val * 255).astype(np.uint8))
    rows = round(cols * im.height / im.width)
    img = img.resize((cols, rows), Image.LANCZOS)
    g = np.asarray(img)
    return {"w": cols, "h": rows, "d": "".join(chr(48 + int(v) * 74 // 255) for v in g.flatten())}


# ---------- ASCII ----------
RAMP = " .`:-=+*cox#%@"


def to_ascii(im, cols):
    im = ImageOps.autocontrast(ImageOps.grayscale(im), cutoff=2)
    rows = round(cols * im.height / im.width * 0.5)
    g = np.asarray(im.resize((cols, rows), Image.LANCZOS)).astype(np.float32) / 255
    return "\n".join("".join(RAMP[int(v * (len(RAMP) - 1))] for v in row) for row in g)


def ascii_cards(cols=56):
    out = {}
    # все кадры 3:4, чтобы карточки были одной высоты
    out["city"] = to_ascii(load("city").crop((30, 60, 453, 624)), cols)
    out["forest"] = to_ascii(load("forest").crop((0, 300, 1080, 1740)), cols)
    out["field"] = to_ascii(load("field").crop((0, 150, 397, 679)), cols)
    out["odesa"] = to_ascii(load("odesa").crop((0, 140, 366, 628)), cols)
    niva = load("niva").crop((200, 780, 785, 1560))  # ниже номерного знака
    out["niva"] = to_ascii(niva, cols)
    return out


data = {"face": face_grid(), "ascii": ascii_cards()}
import re
blob = "window.SITE_DATA=" + json.dumps(data, ensure_ascii=False) + ";"
html = OUT.read_text(encoding="utf-8")
html = re.sub(r"/\*DATA\*/.*?/\*END\*/", lambda m: "/*DATA*/" + blob + "/*END*/", html, flags=re.S)
OUT.write_text(html, encoding="utf-8")
print("ok", OUT, len(blob), "bytes of data")
