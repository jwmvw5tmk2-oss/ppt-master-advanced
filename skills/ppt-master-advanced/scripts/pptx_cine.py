#!/usr/bin/env python3
"""PPT Master - cinematic director (camera moves, 3D tilt, parallax, model keyframes).

Turns a finished deck into something that plays like a film. For every "shot"
it inserts one or more keyframe slides in front of the real slide: copies of
it in a start state (camera pulled back, plane tilted in 3D, layers shifted
for parallax, 3D models turned away, some objects absent). Each keyframe
advances by itself and the real slide arrives with a Morph transition, so the
audience sees one continuous move:

    previous slide --(enter transition)--> keyframe(s) --(Morph)--> real slide

The real slide is not changed apart from its transition, so its own
animations (for example a 3D turntable on a model) play after the move.

Usage:
    python3 pptx_cine.py apply deck.pptx cinema.json -o out.pptx
    python3 pptx_cine.py presets

cinema.json:
    {"defaults": {"enter": "fade", "enter_duration": 0.6, "morph": 1.4},
     "shots": [
       {"slide": 1, "preset": "push-in"},
       {"slide": 3, "enter": "fly_through",
        "start": {"camera": {"zoom": 0.8, "pan": [0, 40]},
                  "tilt": [0, 35, 0],
                  "items": {"title": {"move": [260, 0]},
                            "photo": {"move": [-180, 0], "scale": 0.9, "tilt": [0, 320, 0]}},
                  "hide": ["summary"],
                  "models": {"!!gem": {"rot": [10, -150, 0], "scale": 0.4, "move": [-300, 120]}}},
        "morph": 1.8},
       {"slide": 5, "keys": [{"preset": "rise", "hold": 0, "morph": 1.0},
                             {"preset": "pull-back"}]}
     ]}

Slide numbers are the 1-based numbers of the input deck. Distances are in
pixels of a 1280-wide slide (scaled to the real slide width). Angles are
degrees: tilt = [x-axis, y-axis, z-axis] (DrawingML lat, lon, rev).

State keys:
    camera   {"zoom": z, "pan": [dx, dy]}   whole slide scaled about its centre
             (zoom < 1 starts small = push-in; zoom > 1 starts large = pull-back)
    tilt     [x, y, z]                       every top-level object as a 3D plane
    parallax [dx, dy]                        layers shifted by depth: back layers
                                             move little, front layers the full way
    items    {name: {"move", "scale", "tilt", "rot"}}   one top-level object
    hide     [names]                         absent at the start, fades in
    only     [names]                         keep just these objects (and the slide
                                             background); every other object is absent at
                                             the start and fades in. Gives a clean title
                                             card as the first frame of a cover.
    models   {name: {"rot", "scale", "move"}}   3D models (rot is absolute)
    preset   one of the names printed by `presets`; other keys override it
Names are Selection Pane names ("title", "!!sun"). A leading "!!" may be left out.

Notes:
  - The deck gets extra slides (one per keyframe). They advance by themselves
    in a slide show; in the editor they sit in front of their real slide.
  - Morph needs PowerPoint 2019 / Microsoft 365. Older versions show a fade.
  - 3D tilt uses DrawingML scene3d on groups and shapes; LibreOffice and the
    SVG preview ignore it. Check the motion in real PowerPoint.
  - Run after pptx_3d.py (models and bevels) so the keyframes copy them.
  - Objects that the real slide brings in with an entrance animation are left
    out of its keyframes automatically, so they do not show twice.

Dependencies: python-pptx, lxml
"""

from __future__ import annotations

import argparse
import copy
import json
import sys
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.parts.slide import SlidePart

sys.path.insert(0, str(Path(__file__).resolve().parent))
from pptx_transitions import create_transition_xml  # noqa: E402  (same folder)

A = "http://schemas.openxmlformats.org/drawingml/2006/main"
P = "http://schemas.openxmlformats.org/presentationml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
AM3D = "http://schemas.microsoft.com/office/drawing/2017/model3d"
NS = {"a": A, "p": P, "r": R, "mc": MC, "am3d": AM3D}
DEG = 60000

PRESETS = {
    "push-in": {"camera": {"zoom": 0.82}},
    "pull-back": {"camera": {"zoom": 1.18}},
    "rise": {"camera": {"zoom": 0.9, "pan": [0, 70]}, "tilt": [318, 0, 0]},
    "tilt-left": {"camera": {"zoom": 0.88}, "tilt": [0, 38, 0]},
    "tilt-right": {"camera": {"zoom": 0.88}, "tilt": [0, 322, 0]},
    "parallax-left": {"parallax": [-260, 0]},
    "parallax-right": {"parallax": [260, 0]},
    "orbit": {"camera": {"zoom": 0.9}, "models_all": {"turn": [0, -150, 0], "scale": 0.55}},
    "swing": {"tilt": [8, 24, 0], "parallax": [120, 0], "models_all": {"turn": [0, 90, 0]}},
}


def q(ns, tag):
    return f"{{{ns}}}{tag}"


def xp(el, expr):
    """lxml xpath with this module's prefixes (python-pptx elements override .xpath)."""
    return etree._Element.xpath(el, expr, namespaces=NS)


# --------------------------------------------------------------------------
# Slide duplication
# --------------------------------------------------------------------------

def duplicate_before(prs, slide):
    """Copy `slide` (shapes, pictures, models, background) and insert the copy before it."""
    src = slide.part
    pkg = prs.part.package
    new = SlidePart.load(pkg.next_partname("/ppt/slides/slide%d.xml"), src.content_type, pkg, src.blob)
    rid_map = {}
    for rid, rel in src.rels.items():
        if rel.reltype == RT.NOTES_SLIDE:
            continue
        if rel.is_external:
            rid_map[rid] = new.rels.get_or_add_ext_rel(rel.reltype, rel.target_ref)
        else:
            rid_map[rid] = new.rels.get_or_add(rel.reltype, rel.target_part)
    if any(k != v for k, v in rid_map.items()):
        for el in new._element.iter():
            for name, val in list(el.attrib.items()):
                if name.startswith(f"{{{R}}}") and val in rid_map:
                    el.set(name, "@@" + rid_map[val])
        for el in new._element.iter():
            for name, val in list(el.attrib.items()):
                if val.startswith("@@"):
                    el.set(name, val[2:])
    lst = prs.slides._sldIdLst
    ids = [int(s.get("id")) for s in lst]
    sld_id = etree.SubElement(lst, q(P, "sldId"))
    sld_id.set("id", str(max(ids + [255]) + 1))
    sld_id.set(q(R, "id"), prs.part.relate_to(new, RT.SLIDE))
    target = next(s for s in lst if s.get(q(R, "id")) == _rid_of(prs, slide))
    target.addprevious(sld_id)
    return new


def _rid_of(prs, slide):
    for rid, rel in prs.part.rels.items():
        if not rel.is_external and rel.target_part is slide.part:
            return rid
    raise SystemExit("slide is not part of the presentation")


# --------------------------------------------------------------------------
# Top-level objects of a slide
# --------------------------------------------------------------------------

class Item:
    """One top-level object; a 3D model has two frames (Choice and Fallback)."""

    def __init__(self, el):
        self.el = el
        self.is_model = el.tag == q(MC, "AlternateContent")
        if self.is_model:
            self.frames = xp(el, "./mc:Choice/*|./mc:Fallback/*")
        else:
            self.frames = [el]
        names = xp(self.frames[0], "./*[1]/p:cNvPr/@name") if self.frames else []
        self.name = names[0] if names else ""

    def matches(self, name):
        return self.name == name or self.name == "!!" + name or "!!" + self.name == name

    def xfrms(self):
        out = []
        for f in self.frames:
            out += xp(f, "./p:spPr/a:xfrm|./p:grpSpPr/a:xfrm|./p:xfrm")
        return out

    def box(self):
        x = self.xfrms()
        if not x:
            return None
        off, ext = x[0].find(q(A, "off")), x[0].find(q(A, "ext"))
        if off is None or ext is None:
            return None
        return int(off.get("x")), int(off.get("y")), int(ext.get("cx")), int(ext.get("cy"))

    def set_box(self, bx):
        x, y, cx, cy = (round(v) for v in bx)
        for xf in self.xfrms():
            off, ext = xf.find(q(A, "off")), xf.find(q(A, "ext"))
            off.set("x", str(x)); off.set("y", str(y))
            ext.set("cx", str(max(cx, 1))); ext.set("cy", str(max(cy, 1)))
        if self.is_model:  # keep the model's own frame in step
            for e in xp(self.el, ".//am3d:spPr/a:xfrm/a:ext"):
                e.set("cx", str(max(cx, 1))); e.set("cy", str(max(cy, 1)))
            for e in xp(self.el, ".//am3d:objViewport"):
                e.set("viewportSz", str(max(cx, cy, 1)))


def items_of(slide_el):
    tree = slide_el.find(f"{q(P, 'cSld')}/{q(P, 'spTree')}")
    skip = {q(P, "nvGrpSpPr"), q(P, "grpSpPr"), q(P, "extLst")}
    return [Item(ch) for ch in tree if ch.tag not in skip and isinstance(ch.tag, str)]


# --------------------------------------------------------------------------
# State operations
# --------------------------------------------------------------------------

def scale_fonts(el, k):
    for r in el.iter(q(A, "rPr"), q(A, "endParaRPr"), q(A, "defRPr")):
        if r.get("sz"):
            r.set("sz", str(max(100, round(int(r.get("sz")) * k))))


def scale_item(it, k, cx0, cy0):
    b = it.box()
    if b is None:
        return
    x, y, w, h = b
    it.set_box((cx0 + (x - cx0) * k, cy0 + (y - cy0) * k, w * k, h * k))
    scale_fonts(it.el, k)


def move_item(it, dx, dy):
    b = it.box()
    if b:
        it.set_box((b[0] + dx, b[1] + dy, b[2], b[3]))


def _scene(rot):
    lat, lon, rev = (round(v * DEG) % (360 * DEG) for v in rot)
    return etree.fromstring(
        f'<a:scene3d xmlns:a="{A}"><a:camera prst="perspectiveFront">'
        f'<a:rot lat="{lat}" lon="{lon}" rev="{rev}"/></a:camera>'
        '<a:lightRig rig="threePt" dir="t"/></a:scene3d>')


SP_BEFORE_SCENE = {"xfrm", "custGeom", "prstGeom", "noFill", "solidFill", "gradFill", "blipFill",
                   "pattFill", "grpFill", "ln", "effectLst", "effectDag"}


def tilt_item(it, rot):
    """3D plane rotation. A group tilts as one plane; a model is left to its own rot."""
    if it.is_model:
        return False
    el = it.el
    local = etree.QName(el).localname
    if local == "grpSp":
        if xp(el, ".//a:scene3d/a:camera/a:rot"):
            return False  # a child already has its own 3D rotation
        pr = el.find(q(P, "grpSpPr"))
    elif local in ("sp", "pic", "cxnSp"):
        pr = el.find(q(P, "spPr"))
    else:
        return False
    if pr is None:
        return False
    old = pr.find(q(A, "scene3d"))
    if old is not None:
        cam = old.find(q(A, "camera"))
        for r in cam.findall(q(A, "rot")):
            cam.remove(r)
        cam.append(_scene(rot).find(f"{q(A, 'camera')}/{q(A, 'rot')}"))
        return True
    last = None
    for ch in pr:
        if etree.QName(ch).localname in SP_BEFORE_SCENE:
            last = ch
    scene = _scene(rot)
    if last is not None:
        last.addnext(scene)
    else:
        pr.insert(0, scene)
    return True


def model_state(it, st, emu):
    cx0 = cy0 = None
    b = it.box()
    if "rot" in st or "turn" in st:
        for r in xp(it.el, ".//am3d:trans/am3d:rot"):
            if "rot" in st:
                vals = st["rot"]
            else:
                cur = [int(r.get(a)) / DEG for a in ("ax", "ay", "az")]
                vals = [c + t for c, t in zip(cur, st["turn"])]
            for a, v in zip(("ax", "ay", "az"), vals):
                v = ((v + 180) % 360) - 180
                r.set(a, str(round(v * DEG)))
    if b and st.get("scale"):
        k = float(st["scale"])
        cx0, cy0 = b[0] + b[2] / 2, b[1] + b[3] / 2
        it.set_box((cx0 - b[2] * k / 2, cy0 - b[3] * k / 2, b[2] * k, b[3] * k))
    if st.get("move"):
        move_item(it, st["move"][0] * emu, st["move"][1] * emu)


def expand(state):
    """Resolve a preset; explicit keys win."""
    out = {}
    if state.get("preset"):
        if state["preset"] not in PRESETS:
            raise SystemExit(f"unknown preset {state['preset']!r}; run: pptx_cine.py presets")
        out = copy.deepcopy(PRESETS[state["preset"]])
    for k, v in state.items():
        if k != "preset":
            out[k] = v
    return out


def apply_state(slide_el, state, slide_w, slide_h):
    """Put a slide copy into its start state. Returns a short log."""
    st = expand(state)
    emu = slide_w / 1280.0
    its = items_of(slide_el)
    log = []
    if st.get("only"):
        keep = st["only"]
        for it in [i for i in its if not any(i.matches(n) for n in keep)]:
            it.el.getparent().remove(it.el)
            its.remove(it)
        log.append(f"only {', '.join(keep)}")
    for name in st.get("hide", []):
        for it in [i for i in its if i.matches(name)]:
            it.el.getparent().remove(it.el)
            its.remove(it)
            log.append(f"hide {name}")
    cam = st.get("camera") or {}
    z = float(cam.get("zoom", 1.0))
    pan = cam.get("pan", [0, 0])
    if z != 1.0 or pan != [0, 0]:
        for it in its:
            if z != 1.0:
                scale_item(it, z, slide_w / 2, slide_h / 2)
            move_item(it, pan[0] * emu, pan[1] * emu)
        log.append(f"camera zoom {z} pan {pan}")
    if st.get("parallax"):
        dx, dy = st["parallax"]
        n = max(len(its) - 1, 1)
        for i, it in enumerate(its):  # z-order: first = back = moves least
            depth = 0.15 + 0.85 * i / n
            move_item(it, dx * depth * emu, dy * depth * emu)
        log.append(f"parallax {st['parallax']}")
    if st.get("tilt"):
        done = sum(tilt_item(it, st["tilt"]) for it in its)
        log.append(f"tilt {st['tilt']} on {done} object(s)")
    for name, ist in (st.get("items") or {}).items():
        hit = [i for i in its if i.matches(name)]
        if not hit:
            raise SystemExit(f"no top-level object named {name!r} on the slide "
                             f"(have: {', '.join(i.name for i in its)})")
        for it in hit:
            if ist.get("scale"):
                b = it.box()
                if b:
                    scale_item(it, float(ist["scale"]), b[0] + b[2] / 2, b[1] + b[3] / 2)
            if ist.get("move"):
                move_item(it, ist["move"][0] * emu, ist["move"][1] * emu)
            if ist.get("rot") is not None:
                for xf in it.xfrms():
                    xf.set("rot", str(round(float(ist["rot"]) * DEG) % (360 * DEG)))
            if ist.get("tilt"):
                tilt_item(it, ist["tilt"])
        log.append(f"item {name}")
    if st.get("models_all"):
        for it in its:
            if it.is_model:
                model_state(it, st["models_all"], emu)
    for name, mst in (st.get("models") or {}).items():
        hit = [i for i in its if i.is_model and i.matches(name)]
        if not hit:
            raise SystemExit(f"no 3D model named {name!r} on the slide")
        for it in hit:
            model_state(it, mst, emu)
        log.append(f"model {name}")
    return log


# --------------------------------------------------------------------------
# Transitions
# --------------------------------------------------------------------------

def set_transition(slide_el, effect, duration, advance_after=None, options=None):
    """Replace the slide's transition; keep an existing auto-advance when none is given."""
    old_adv = None
    for ch in list(slide_el):
        local = etree.QName(ch).localname
        is_tr = local == "transition" or (local == "AlternateContent"
                                          and xp(ch, ".//p:transition"))
        if is_tr:
            adv = xp(ch, "descendant-or-self::p:transition/@advTm")
            if adv:
                old_adv = int(adv[0]) / 1000.0
            slide_el.remove(ch)
    if advance_after is None:
        advance_after = old_adv
    xml = create_transition_xml(None if effect in (None, "none", "cut") else effect,
                                duration=duration, advance_after=advance_after,
                                effect_options=options)
    if not xml:
        return
    wrapper = etree.fromstring(f'<w xmlns:p="{P}" xmlns:a="{A}" xmlns:r="{R}">{xml}</w>')
    new = wrapper[0]
    anchor = None
    for ch in slide_el:
        if etree.QName(ch).localname in ("cSld", "clrMapOvr"):
            anchor = ch
    anchor.addnext(new)
    new.tail = None


P14 = "http://schemas.microsoft.com/office/powerpoint/2010/main"


def normalize_transition(slide_el) -> bool:
    """Write a bare <p:transition p14:dur=...> the way PowerPoint saves it.

    PowerPoint wraps the 2010 duration attribute in mc:AlternateContent
    (Choice Requires="p14", Fallback without it). A bare p14:dur is read by
    current PowerPoint but fails a strict schema check and may trip older
    readers, so the same content is moved into that wrapper.
    """
    for ch in list(slide_el):
        if etree.QName(ch).localname != "transition" or ch.get(q(P14, "dur")) is None:
            continue
        dur = int(ch.get(q(P14, "dur")))
        spd = "fast" if dur <= 500 else "med" if dur <= 750 else "slow"
        choice_tr = copy.deepcopy(ch)
        choice_tr.set("spd", spd)
        fb_tr = copy.deepcopy(ch)
        del fb_tr.attrib[q(P14, "dur")]
        fb_tr.set("spd", spd)
        for tr in (choice_tr, fb_tr):
            tr.tail = None
        ac = etree.Element(q(MC, "AlternateContent"), nsmap={"mc": MC})
        choice = etree.SubElement(ac, q(MC, "Choice"), nsmap={"p14": P14})
        choice.set("Requires", "p14")
        choice.append(choice_tr)
        etree.SubElement(ac, q(MC, "Fallback")).append(fb_tr)
        ch.addprevious(ac)
        slide_el.remove(ch)
        etree.cleanup_namespaces(ac, keep_ns_prefixes=["mc", "p14"])
        return True
    return False


def drop_entrances(slide_el, spids) -> int:
    """Remove from a keyframe the top-level objects that the real slide brings in by an
    entrance animation: they start hidden there, so Morph must not carry them."""
    n = 0
    for it in items_of(slide_el):
        ids = set(xp(it.frames[0], "./*[1]/p:cNvPr/@id")) if it.frames else set()
        if ids & spids:
            it.el.getparent().remove(it.el)
            n += 1
    return n


def strip_timing(slide_el):
    for ch in list(slide_el):
        if etree.QName(ch).localname == "timing":
            slide_el.remove(ch)


# --------------------------------------------------------------------------
# Director
# --------------------------------------------------------------------------

def direct(prs, spec):
    dflt = spec.get("defaults", {})
    slides = list(prs.slides)  # numbering of the input deck
    w, h = prs.slide_width, prs.slide_height
    made = 0
    for shot in spec.get("shots", []):
        no = int(shot["slide"])
        if not 1 <= no <= len(slides):
            raise SystemExit(f"shot slide {no} is out of range (1..{len(slides)})")
        slide = slides[no - 1]
        keys = shot.get("keys")
        if keys is None:
            start = shot.get("start") or ({"preset": shot["preset"]} if shot.get("preset") else None)
            if start is None:
                raise SystemExit(f"shot for slide {no} needs \"start\", \"preset\" or \"keys\"")
            keys = [start]
        enter = shot.get("enter", dflt.get("enter", "fade"))
        enter_dur = float(shot.get("enter_duration", dflt.get("enter_duration", 0.6)))
        morph = float(shot.get("morph", dflt.get("morph", 1.4)))
        entering = set(xp(slide.part._element,
                          "//p:timing//p:cTn[@presetClass='entr']//p:spTgt/@spid"))
        for i, key in enumerate(keys):
            part = duplicate_before(prs, slide)
            el = part._element
            strip_timing(el)
            state = {k: v for k, v in key.items() if k not in ("hold", "morph")}
            gone = drop_entrances(el, entering)
            log = apply_state(el, state, w, h)
            if gone:
                log.insert(0, f"left out {gone} object(s) that enter by animation")
            hold = float(key.get("hold", 0))
            if i == 0:
                opts = shot.get("enter_options")
                if enter == "morph":
                    opts = {"morph_by": "object"}
                set_transition(el, enter, enter_dur, advance_after=hold, options=opts)
            else:
                prev = float(keys[i - 1].get("morph", morph))
                set_transition(el, "morph", prev, advance_after=hold, options={"morph_by": "object"})
            made += 1
            print(f"slide {no} key {i + 1}: " + "; ".join(log))
        last = float(keys[-1].get("morph", morph))
        set_transition(slide.part._element, "morph", last, options={"morph_by": "object"})
    return made


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    a = sub.add_parser("apply", help="insert keyframe slides and Morph transitions")
    a.add_argument("pptx"); a.add_argument("spec"); a.add_argument("-o", "--output", required=True)
    sub.add_parser("presets", help="list the built-in start states")
    args = ap.parse_args(argv)
    if args.cmd == "presets":
        for name, st in PRESETS.items():
            print(f"{name:15} {json.dumps(st)}")
        return 0
    prs = Presentation(args.pptx)
    n = direct(prs, json.loads(Path(args.spec).read_text(encoding="utf-8")))
    fixed = sum(normalize_transition(sl.part._element) for sl in prs.slides)
    prs.save(args.output)
    if fixed:
        print(f"{fixed} transition(s) rewritten in PowerPoint's own p14 wrapper")
    print(f"{n} keyframe slide(s) added -> {args.output} ({len(prs.slides)} slides)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
