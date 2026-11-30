"""Сборка одного самодостаточного landing/index.html.

Библиотеки (GSAP, ScrollTrigger, Lenis, three.js, Vanta), данные и свадебное фото вшиваются прямо в файл,
поэтому сайт работает в любом просмотрщике и без доступа к CDN.

Запуск: python3 landing/tools/build.py <путь_к_node_modules>
  нужные пакеты: npm i gsap@3.12.5 lenis@1.1.13 three@0.134.0 vanta@0.5.24
"""
import sys
from pathlib import Path

NM = Path(sys.argv[1])
ROOT = Path(__file__).resolve().parent.parent
LIBS = [
    "gsap/dist/gsap.min.js",
    "gsap/dist/ScrollTrigger.min.js",
    "lenis/dist/lenis.min.js",
    "three/build/three.min.js",
    "vanta/dist/vanta.clouds.min.js",
    "vanta/dist/vanta.birds.min.js",
]

page = (ROOT / "src" / "page.html").read_text(encoding="utf-8")
data = (ROOT / "src" / "data.json").read_text(encoding="utf-8")
libs = "\n".join(
    "<script>/* " + p.split("/")[0] + " */\n" + (NM / p).read_text(encoding="utf-8").replace("</script", "<\\/script") + "\n</script>"
    for p in LIBS
)
assert "<!--LIBS-->" in page and "/*DATA*/" in page
import base64
photo = "data:image/jpeg;base64," + base64.b64encode((ROOT / "src" / "wedding.jpg").read_bytes()).decode()
out = page.replace("<!--LIBS-->", libs).replace("/*DATA*/", "window.SITE_DATA=" + data + ";").replace("/*WEDDING*/", photo)
(ROOT / "index.html").write_text(out, encoding="utf-8")
print("ok", ROOT / "index.html", len(out.encode()), "bytes")
