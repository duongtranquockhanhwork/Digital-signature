"""Add PowerPoint entrance animations and slide transitions to the deck built by deck.js.

pptxgenjs cannot write animations, so this script injects <p:transition> and <p:timing>
into every slide. Shapes are animated when their name (objectName in deck.js) looks like
  a<group>_<n>_<effect>     effect = float | fade | zoom | wipe
Groups play in order, automatically after the slide appears (no clicks needed), with a
short stagger inside each group.

Usage: python3 animate.py <deck.pptx>
"""
import re
import shutil
import sys
import tempfile
import zipfile

GROUP_GAP_MS = 320      # pause between groups
ITEM_GAP_MS = 70        # stagger inside a group
DUR = {"float": 550, "fade": 500, "zoom": 450, "wipe": 450}
PRESET = {"float": (42, 0), "fade": (10, 0), "zoom": (53, 16), "wipe": (22, 8)}


class Ids:
    def __init__(self):
        self.n = 4

    def next(self):
        self.n += 1
        return self.n


def target(spid):
    return f'<p:tgtEl><p:spTgt spid="{spid}"/></p:tgtEl>'


def anim(attr, frm, to, dur, ids, spid):
    return (f'<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="{ids.next()}" dur="{dur}" fill="hold"/>'
            f'{target(spid)}<p:attrNameLst><p:attrName>{attr}</p:attrName></p:attrNameLst></p:cBhvr>'
            f'<p:tavLst><p:tav tm="0"><p:val><p:strVal val="{frm}"/></p:val></p:tav>'
            f'<p:tav tm="100000"><p:val><p:strVal val="{to}"/></p:val></p:tav></p:tavLst></p:anim>')


def effect(spid, kind, delay, first, ids):
    preset, sub = PRESET[kind]
    dur = DUR[kind]
    node = "afterEffect" if first else "withEffect"
    body = (f'<p:set><p:cBhvr><p:cTn id="{ids.next()}" dur="1" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst></p:cTn>'
            f'{target(spid)}<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr>'
            f'<p:to><p:strVal val="visible"/></p:to></p:set>')
    if kind == "wipe":
        body += (f'<p:animEffect transition="in" filter="wipe(left)"><p:cBhvr><p:cTn id="{ids.next()}" dur="{dur}"/>'
                 f'{target(spid)}</p:cBhvr></p:animEffect>')
    else:
        body += (f'<p:animEffect transition="in" filter="fade"><p:cBhvr><p:cTn id="{ids.next()}" dur="{dur}"/>'
                 f'{target(spid)}</p:cBhvr></p:animEffect>')
    if kind == "float":
        body += anim("ppt_x", "#ppt_x", "#ppt_x", dur, ids, spid)
        body += anim("ppt_y", "#ppt_y+0.06", "#ppt_y", dur, ids, spid)
    elif kind == "zoom":
        body += anim("ppt_w", "#ppt_w*0.6", "#ppt_w", dur, ids, spid)
        body += anim("ppt_h", "#ppt_h*0.6", "#ppt_h", dur, ids, spid)
    return (f'<p:par><p:cTn id="{ids.next()}" presetID="{preset}" presetClass="entr" presetSubtype="{sub}" fill="hold" '
            f'grpId="0" nodeType="{node}"><p:stCondLst><p:cond delay="{delay}"/></p:stCondLst>'
            f'<p:childTnLst>{body}</p:childTnLst></p:cTn></p:par>')


def timing(shapes):
    ids = Ids()
    effects, groups = [], sorted({g for g, *_ in shapes})
    for gi, g in enumerate(groups):
        members = [s for s in shapes if s[0] == g]
        for k, (_, spid, kind, _is_sp) in enumerate(members):
            delay = gi * GROUP_GAP_MS + k * ITEM_GAP_MS
            effects.append(effect(spid, kind, delay, first=(gi == 0 and k == 0), ids=ids))
    builds = "".join(f'<p:bldP spid="{spid}" grpId="0" animBg="1"/>' for _, spid, _, is_sp in shapes if is_sp)
    return ('<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>'
            '<p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"><p:childTnLst>'
            '<p:par><p:cTn id="3" fill="hold"><p:stCondLst><p:cond delay="indefinite"/>'
            '<p:cond evt="onBegin" delay="0"><p:tn val="2"/></p:cond></p:stCondLst><p:childTnLst>'
            '<p:par><p:cTn id="4" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst>'
            + "".join(effects) +
            '</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>'
            '</p:childTnLst></p:cTn><p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst>'
            '<p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>'
            '</p:childTnLst></p:cTn></p:par></p:tnLst>'
            + (f'<p:bldLst>{builds}</p:bldLst>' if builds else '') + '</p:timing>')


SHAPE_RE = re.compile(r'<p:(sp|pic|graphicFrame)>.*?<p:cNvPr id="(\d+)" name="a(\d+)_\d+_(\w+)"', re.S)


def process(xml, slide_no, section_starts):
    shapes = []
    # find each shape element start, then its cNvPr
    for m in re.finditer(r'<p:(sp|pic|graphicFrame)>', xml):
        tag = m.group(1)
        c = re.search(r'<p:cNvPr id="(\d+)" name="a(\d+)_\d+_(\w+)"', xml[m.end():m.end() + 600])
        if c:
            shapes.append((int(c.group(2)), c.group(1), c.group(3), tag == "sp"))
    shapes.sort(key=lambda s: s[0])                      # stable: document order inside a group
    trans = '<p:transition spd="slow"><p:push dir="u"/></p:transition>' if slide_no in section_starts \
        else '<p:transition spd="med"><p:fade/></p:transition>'
    xml = re.sub(r'<p:transition.*?</p:transition>|<p:timing>.*?</p:timing>', '', xml, flags=re.S)
    anchor = '</p:clrMapOvr>' if '</p:clrMapOvr>' in xml else '</p:cSld>'
    return xml.replace(anchor, anchor + trans + (timing(shapes) if shapes else ''), 1), len(shapes)


def main(path, section_starts=(1, 5, 8)):
    tmp = tempfile.mktemp(suffix=".pptx")
    with zipfile.ZipFile(path) as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            m = re.match(r'ppt/slides/slide(\d+)\.xml$', item.filename)
            if m:
                xml, n = process(data.decode("utf-8"), int(m.group(1)), section_starts)
                print(f"slide {m.group(1)}: {n} animated shapes")
                data = xml.encode("utf-8")
            zout.writestr(item, data)
    shutil.move(tmp, path)


if __name__ == "__main__":
    main(sys.argv[1])
