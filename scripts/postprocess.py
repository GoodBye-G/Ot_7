"""Дописує в .pptx (після pptxgenjs): колонтитул-placeholder, переходи з автоматичною
зміною, анімацію об'єктів, мову uk-UA, параметри показу; збирає .pptx і .ppsx.

python3 postprocess.py raw.pptx out_base   ->  out_base.pptx, out_base.ppsx
"""
import re
import sys
import zipfile
from pathlib import Path

SRC, OUT_BASE = sys.argv[1], sys.argv[2]
FOOTER = "Стоянов Ілля Олегович, група З-21"
EMU = 914400

# час показу слайда, мс (анімації + час на читання)
ADV = {1: 8000, 2: 10000, 3: 11000, 4: 15000, 5: 13000, 6: 13000, 7: 13000, 8: 15000, 9: 13000, 10: 13000}
DUR = 500  # тривалість одного ефекту, мс
# групи, які з'являються «Вицвітанням»; решта — «Виліт» зліва
FADE_KEYS = ("Chart", "Table", "Subtitle", "Users", "DefBox", "DefText", "Shield", "KeyBanner", "KeyIcon", "KeyText")

files = {}
with zipfile.ZipFile(SRC) as z:
    order = z.namelist()
    for n in order:
        files[n] = z.read(n)


def get(n):
    return files[n].decode("utf-8")


def put(n, s):
    files[n] = s.encode("utf-8")


def next_id(xml):
    return max(int(i) for i in re.findall(r'<p:cNvPr id="(\d+)"', xml)) + 1


def emu(v):
    return str(int(round(v * EMU)))


# ---------------------------------------------------------------- майстер
m = "ppt/slideMasters/slideMaster1.xml"
x = get(m)
x = x.replace('<p:ph type="sldNum" sz="quarter" idx="4294967295"/>', '<p:ph type="sldNum" sz="quarter" idx="4"/>')
ftr_master = (
    f'<p:sp><p:nvSpPr><p:cNvPr id="{next_id(x)}" name="Footer Placeholder 3"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
    '<p:nvPr><p:ph type="ftr" sz="quarter" idx="3"/></p:nvPr></p:nvSpPr>'
    f'<p:spPr><a:xfrm><a:off x="{emu(0.6)}" y="{emu(6.85)}"/><a:ext cx="{emu(9.0)}" cy="{emu(0.4)}"/></a:xfrm>'
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>'
    '<p:txBody><a:bodyPr vert="horz" lIns="0" tIns="0" rIns="0" bIns="0" rtlCol="0" anchor="ctr"/>'
    '<a:lstStyle><a:lvl1pPr algn="l"><a:defRPr sz="1600"><a:solidFill><a:srgbClr val="DCE4F2"/></a:solidFill>'
    '<a:latin typeface="Arial"/><a:ea typeface="Arial"/><a:cs typeface="Arial"/></a:defRPr></a:lvl1pPr></a:lstStyle>'
    f'<a:p><a:r><a:rPr lang="uk-UA"/><a:t>{FOOTER}</a:t></a:r><a:endParaRPr lang="uk-UA"/></a:p></p:txBody></p:sp>'
)
x = x.replace("</p:spTree>", ftr_master + "</p:spTree>", 1)
x, n = re.subn(r"<p:hf [^>]*/>", '<p:hf hdr="0" dt="0"/>', x)
assert n == 1
put(m, x)


def ftr_sp(xml, name):
    return (
        f'<p:sp><p:nvSpPr><p:cNvPr id="{next_id(xml)}" name="{name}"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>'
        '<p:nvPr><p:ph type="ftr" sz="quarter" idx="11"/></p:nvPr></p:nvSpPr><p:spPr/>'
        '<p:txBody><a:bodyPr/><a:lstStyle/>'
        f'<a:p><a:r><a:rPr lang="uk-UA" dirty="0"/><a:t>{FOOTER}</a:t></a:r><a:endParaRPr lang="uk-UA" dirty="0"/></a:p></p:txBody></p:sp>'
    )


# ---------------------------------------------------------------- макети
for n in sorted(k for k in files if re.match(r"ppt/slideLayouts/slideLayout\d+\.xml$", k)):
    x = get(n)
    x = x.replace('<p:ph type="sldNum" sz="quarter" idx="4294967295"/>', '<p:ph type="sldNum" sz="quarter" idx="12"/>')
    x = x.replace("</p:spTree>", ftr_sp(x, "Footer Placeholder 11") + "</p:spTree>", 1)
    put(n, x)


# ---------------------------------------------------------------- анімація
def obj_kind(xml, pos):
    """Тип об'єкта, якому належить <p:cNvPr> на позиції pos."""
    cands = {k: xml.rfind(t, 0, pos) for k, t in (("sp", "<p:sp>"), ("pic", "<p:pic>"), ("gf", "<p:graphicFrame>"))}
    kind = max(cands, key=cands.get)
    if kind == "gf":
        end = xml.find("</p:graphicFrame>", pos)
        frag = xml[pos:end]
        return "chart" if "drawingml/2006/chart" in frag else "table"
    return kind


def fly_left(ctn, spid, node):
    i = ctn
    return (
        f'<p:par><p:cTn id="{i}" presetID="2" presetClass="entr" presetSubtype="8" fill="hold" grpId="0" nodeType="{node}">'
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        f'<p:set><p:cBhvr><p:cTn id="{i+1}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
        f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
        '<p:to><p:strVal val="visible"/></p:to></p:set>'
        f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{i+2}" dur="{DUR}" fill="hold"/>'
        f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_x</p:attrName></p:attrNameLst></p:cBhvr>'
        '<p:tavLst><p:tav tm="0"><p:val><p:strVal val="0-#ppt_w/2"/></p:val></p:tav>'
        '<p:tav tm="100000"><p:val><p:strVal val="#ppt_x"/></p:val></p:tav></p:tavLst></p:anim>'
        f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{i+3}" dur="{DUR}" fill="hold"/>'
        f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>ppt_y</p:attrName></p:attrNameLst></p:cBhvr>'
        '<p:tavLst><p:tav tm="0"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav>'
        '<p:tav tm="100000"><p:val><p:strVal val="#ppt_y"/></p:val></p:tav></p:tavLst></p:anim>'
        "</p:childTnLst></p:cTn></p:par>"
    ), i + 4


def fade(ctn, spid, node):
    i = ctn
    return (
        f'<p:par><p:cTn id="{i}" presetID="10" presetClass="entr" presetSubtype="0" fill="hold" grpId="0" nodeType="{node}">'
        '<p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
        f'<p:set><p:cBhvr><p:cTn id="{i+1}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
        f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl><p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
        '<p:to><p:strVal val="visible"/></p:to></p:set>'
        f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{i+2}" dur="{DUR}"/>'
        f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl></p:cBhvr></p:animEffect>'
        "</p:childTnLst></p:cTn></p:par>"
    ), i + 3


def timing_xml(groups):
    """groups: [(group_no, [(spid, kind, name), ...]), ...] у порядку появи."""
    ctn = 4
    seq_parts = []
    bld = []
    t = 0
    for g, objs in groups:
        use_fade = any(any(k in nm for k in FADE_KEYS) for _, _, nm in objs)
        par_id = ctn
        ctn += 1
        effects = []
        for j, (spid, kind, nm) in enumerate(objs):
            node = "afterEffect" if j == 0 else "withEffect"
            xml_e, ctn = (fade if use_fade else fly_left)(ctn, spid, node)
            effects.append(xml_e)
            if kind == "sp":
                bld.append(f'<p:bldP spid="{spid}" grpId="0" animBg="1"/>')
            elif kind == "chart":
                bld.append(f'<p:bldGraphic spid="{spid}" grpId="0"><p:bldAsOne/></p:bldGraphic>')
        seq_parts.append(
            f'<p:par><p:cTn id="{par_id}" fill="hold"><p:stCondLst><p:cond delay="{t}"/></p:stCondLst>'
            f'<p:childTnLst>{"".join(effects)}</p:childTnLst></p:cTn></p:par>'
        )
        t += DUR
    xml = (
        '<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
        '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
        '<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>'
        '<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>'
        + "".join(seq_parts)
        + "</p:childTnLst></p:cTn></p:par>"
        "</p:childTnLst></p:cTn>"
        '<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
        '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst>'
        "</p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>"
        + (f'<p:bldLst>{"".join(bld)}</p:bldLst>' if bld else "")
        + "</p:timing>"
    )
    return xml, t


report = []
for n in sorted((k for k in files if re.match(r"ppt/slides/slide\d+\.xml$", k)), key=lambda k: int(re.findall(r"\d+", k)[0])):
    num = int(re.findall(r"slide(\d+)\.xml", n)[0])
    x = get(n)
    x = x.replace('<p:ph type="sldNum" sz="quarter" idx="4294967295"/>', '<p:ph type="sldNum" sz="quarter" idx="12"/>')
    x = x.replace("</p:spTree>", ftr_sp(x, "Footer Placeholder 11") + "</p:spTree>", 1)

    groups = {}
    for mt in re.finditer(r'<p:cNvPr id="(\d+)" name="A(\d+)_([^"]*)"', x):
        spid, g, nm = mt.group(1), int(mt.group(2)), mt.group(3)
        groups.setdefault(g, []).append((spid, obj_kind(x, mt.start()), nm))
    ordered = sorted(groups.items())
    timing, anim_ms = timing_xml(ordered)
    adv = ADV[num]
    assert adv >= anim_ms + 5000, (num, adv, anim_ms)
    trans = f'<p:transition spd="med" advTm="{adv}"><p:fade/></p:transition>'
    assert "<p:transition" not in x and "<p:timing" not in x
    x = x.replace("</p:clrMapOvr>", "</p:clrMapOvr>" + trans + timing, 1)
    put(n, x)
    report.append((num, adv, len(ordered), sum(len(v) for _, v in ordered)))

# ---------------------------------------------------------------- мова
for n in files:
    if n.endswith(".xml") or n.endswith(".rels"):
        s = get(n)
        s2 = s.replace('lang="en-US"', 'lang="uk-UA"').replace('<c:lang val="en-US"/>', '<c:lang val="uk-UA"/>')
        if s2 != s:
            put(n, s2)

# ---------------------------------------------------------------- параметри показу
pp = "ppt/presProps.xml"
x = get(pp)
show = '<p:showPr useTimings="1"><p:present/><p:sldAll/></p:showPr>'
if x.rstrip().endswith("/>") and "<p:presentationPr" in x and "</p:presentationPr>" not in x:
    x = re.sub(r"<p:presentationPr([^>]*)/>", r"<p:presentationPr\1>" + show + "</p:presentationPr>", x)
else:
    x = x.replace("</p:presentationPr>", show + "</p:presentationPr>")
assert "useTimings" in x
put(pp, x)


# ---------------------------------------------------------------- запис
def write(path, ct_override=None):
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name in order:
            data = files[name]
            if name == "[Content_Types].xml" and ct_override:
                s = data.decode("utf-8")
                old = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
                assert old in s
                data = s.replace(old, ct_override).encode("utf-8")
            z.writestr(name, data)


write(OUT_BASE + ".pptx")
write(OUT_BASE + ".ppsx", "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml")
for r in report:
    print("slide %2d  advTm=%5d ms  groups=%d  objects=%d" % r)
