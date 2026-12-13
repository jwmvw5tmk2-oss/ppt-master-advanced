#!/usr/bin/env python3
"""PPT Master - 3D add-on (native Model3D .glb + 3D-look shapes)

Fills the gap the base skill leaves open: it could keep an existing 3D model
when editing a deck, but could not create one. This script can:

  1. add-model   Insert a .glb as a native PowerPoint 3D model (rotatable in
                 PowerPoint, with a PNG fallback for viewers without 3D).
  2. rotate      Change the rotation of a model already on a slide.
  3. shape3d     Give an existing shape a 3D look (bevel, extrusion,
                 perspective rotation, material).

Usage:
    python3 pptx_3d.py add-model deck.pptx --slide 2 --glb robot.glb \
        [--poster poster.png] [--x 1.0 --y 1.0 --w 5 --h 5] [--rot 20,40,0] \
        [--name "!!model"] [-o out.pptx]
    python3 pptx_3d.py rotate deck.pptx --slide 3 --name "!!model" --rot 20,200,0
    python3 pptx_3d.py shape3d deck.pptx --slide 1 --shape "Title 1" \
        --bevel circle --bevel-size 8 --extrude 20 --rotate 20,320,0 \
        --material plastic

    python3 pptx_3d.py apply deck.pptx model3d.json   # batch / pipeline stage; see
                                                      # references/3d-addon.md for the spec

Sizes are inches. Rotation is degrees about the x,y,z axes.

Morph recipe ("3D turn between slides"): add the same .glb to two consecutive
slides with the SAME --name starting with "!!" and different --rot values,
then give the second slide a morph transition (pptx_transitions.py).

Notes / limits (verified only by XML structure and a python-pptx round trip,
NOT in PowerPoint itself - open the result in real PowerPoint to confirm):
  - Without --poster a simple point-cloud poster is rendered with Pillow.
    PowerPoint re-renders the real 3D model itself; the poster is only the
    fallback picture.
  - Bounds are read from POSITION accessors; node transforms are ignored.
  - LibreOffice / the skill's SVG preview do not render 3D, only the poster.

Dependencies:
    python-pptx, lxml, Pillow
"""

from __future__ import annotations

import argparse
import io
import json
import math
import struct
import sys
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.opc.package import Part
from pptx.opc.packuri import PackURI

AM3D_NS = "http://schemas.microsoft.com/office/drawing/2017/model3d"
MODEL3D_REL = "http://schemas.microsoft.com/office/2017/06/relationships/model3d"
GLB_CT = "model/gltf.binary"  # PowerPoint's own spelling (with a dot)
MC_NS = "http://schemas.openxmlformats.org/markup-compatibility/2006"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

EMU = 914400
ONE = 1_000_000
EMU_PER_M = 36_000_000
FOV = 2_700_000
DEG = 60_000

AMBIENT = ([50000, 50000, 50000], 500000)
POINT_LIGHTS = [
    ([100000, 75000, 50000], 9765625, (21959998, 70920001, 16344003)),
    ([40000, 60000, 95000], 12250000, (-37964106, 51130435, 57631972)),
    ([86837, 72700, 100000], 3125000, (-37739122, 58056624, -34769649)),
]

BEVELS = {
    "circle", "relaxedInset", "cross", "coolSlant", "angle", "softRound",
    "convex", "slope", "divot", "riblet", "hardEdge", "artDeco",
}
MATERIALS = {
    "legacyMatte", "legacyPlastic", "legacyMetal", "legacyWireframe", "matte",
    "plastic", "metal", "warmMatte", "translucentPowder", "powder",
    "dkEdge", "softEdge", "clear", "flat", "softmetal",
}


# --------------------------------------------------------------------------
# GLB reading
# --------------------------------------------------------------------------

def read_glb(blob: bytes):
    """Return (json, bin_chunk) from a binary glTF."""
    if len(blob) < 20 or blob[:4] != b"glTF":
        raise ValueError("not a binary glTF (.glb) file")
    version, length = struct.unpack_from("<II", blob, 4)
    if version != 2:
        raise ValueError(f"unsupported glTF version {version}")
    off, js, binc = 12, None, b""
    while off + 8 <= min(length, len(blob)):
        clen, ctype = struct.unpack_from("<I4s", blob, off)
        data = blob[off + 8: off + 8 + clen]
        if ctype == b"JSON":
            js = json.loads(data.decode("utf-8"))
        elif ctype == b"BIN\x00":
            binc = data
        off += 8 + clen + (-clen % 4)
    if js is None:
        raise ValueError("glb has no JSON chunk")
    return js, binc


def _mat_mul(a, b):
    return [sum(a[r * 4 + k] * b[k * 4 + c] for k in range(4)) for r in range(4) for c in range(4)]


def _node_matrix(node: dict):
    """Column-major glTF local matrix as a row-major 4x4 list."""
    if "matrix" in node:
        m = node["matrix"]
        return [m[c * 4 + r] for r in range(4) for c in range(4)]
    tx, ty, tz = node.get("translation", [0, 0, 0])
    qx, qy, qz, qw = node.get("rotation", [0, 0, 0, 1])
    sx, sy, sz = node.get("scale", [1, 1, 1])
    r = [1 - 2 * (qy * qy + qz * qz), 2 * (qx * qy - qz * qw), 2 * (qx * qz + qy * qw),
         2 * (qx * qy + qz * qw), 1 - 2 * (qx * qx + qz * qz), 2 * (qy * qz - qx * qw),
         2 * (qx * qz - qy * qw), 2 * (qy * qz + qx * qw), 1 - 2 * (qx * qx + qy * qy)]
    return [r[0] * sx, r[1] * sy, r[2] * sz, tx,
            r[3] * sx, r[4] * sy, r[5] * sz, ty,
            r[6] * sx, r[7] * sy, r[8] * sz, tz,
            0, 0, 0, 1]


def _accessor_points(js, binc, idx, limit=60000):
    acc = js["accessors"][idx]
    if acc.get("componentType") != 5126 or acc.get("type") != "VEC3" or "bufferView" not in acc:
        return []  # sparse / quantised / Draco accessors are skipped
    bv = js["bufferViews"][acc["bufferView"]]
    if bv.get("buffer", 0) != 0:
        return []
    base = bv.get("byteOffset", 0) + acc.get("byteOffset", 0)
    stride = bv.get("byteStride") or 12
    step = max(1, acc["count"] // limit)
    out = []
    for i in range(0, acc["count"], step):
        o = base + i * stride
        if o + 12 > len(binc):
            break
        out.append(struct.unpack_from("<fff", binc, o))
    return out


def read_positions(js: dict, binc: bytes) -> list[tuple[float, float, float]]:
    """POSITION vertices of the default scene, in world space (node transforms applied)."""
    nodes = js.get("nodes", [])
    scenes = js.get("scenes", [])
    roots = (scenes[js.get("scene", 0)].get("nodes", []) if scenes else range(len(nodes)))
    ident = [1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1, 0, 0, 0, 0, 1]
    pts: list[tuple[float, float, float]] = []
    cache: dict[int, list] = {}

    def walk(i, parent, depth=0):
        if depth > 64 or i >= len(nodes):
            return
        node = nodes[i]
        m = _mat_mul(parent, _node_matrix(node))
        if "mesh" in node:
            for prim in js["meshes"][node["mesh"]].get("primitives", []):
                idx = prim.get("attributes", {}).get("POSITION")
                if idx is None:
                    continue
                if idx not in cache:
                    cache[idx] = _accessor_points(js, binc, idx)
                for x, y, z in cache[idx]:
                    pts.append((m[0] * x + m[1] * y + m[2] * z + m[3],
                                m[4] * x + m[5] * y + m[6] * z + m[7],
                                m[8] * x + m[9] * y + m[10] * z + m[11]))
        for c in node.get("children", []):
            walk(c, m, depth + 1)

    for r in roots:
        walk(r, ident)
    return pts


def bounds_of(js: dict, pts) -> tuple[list[float], list[float]]:
    """(size, center) of the world-space points."""
    if not pts:
        return [1.0, 1.0, 1.0], [0.0, 0.0, 0.0]
    lo = [min(p[i] for p in pts) for i in range(3)]
    hi = [max(p[i] for p in pts) for i in range(3)]
    return [max(h - l, 1e-9) for l, h in zip(lo, hi)], [(l + h) / 2 for l, h in zip(lo, hi)]


# --------------------------------------------------------------------------
# Poster (fallback picture)
# --------------------------------------------------------------------------

def render_poster(pts, rot_deg, px: int = 800) -> bytes:
    """Simple point-cloud render so the fallback picture is not blank."""
    from PIL import Image, ImageDraw

    img = Image.new("RGBA", (px, px), (0, 0, 0, 0))
    if not pts:
        d = ImageDraw.Draw(img)
        d.rectangle([px * .25, px * .25, px * .75, px * .75], outline=(120, 120, 120, 255), width=4)
        out = io.BytesIO(); img.save(out, "PNG"); return out.getvalue()
    if len(pts) > 60000:
        step = len(pts) // 60000 + 1
        pts = pts[::step]
    ax, ay, az = (math.radians(v) for v in rot_deg)
    cx_, sx_ = math.cos(ax), math.sin(ax)
    cy_, sy_ = math.cos(ay), math.sin(ay)
    cz_, sz_ = math.cos(az), math.sin(az)
    cen = [sum(p[i] for p in pts) / len(pts) for i in range(3)]
    proj = []
    for x, y, z in pts:
        x, y, z = x - cen[0], y - cen[1], z - cen[2]
        y, z = y * cx_ - z * sx_, y * sx_ + z * cx_
        x, z = x * cy_ + z * sy_, -x * sy_ + z * cy_
        x, y = x * cz_ - y * sz_, x * sz_ + y * cz_
        proj.append((x, y, z))
    ext = max(max(abs(p[0]), abs(p[1])) for p in proj) or 1.0
    zs = [p[2] for p in proj]
    zmin, zmax = min(zs), max(zs)
    span = (zmax - zmin) or 1.0
    scale = px * 0.46 / ext
    d = ImageDraw.Draw(img)
    for x, y, z in sorted(proj, key=lambda p: p[2]):
        t = (z - zmin) / span
        c = int(90 + 150 * t)
        sxp, syp = px / 2 + x * scale, px / 2 - y * scale
        d.ellipse([sxp - 1.5, syp - 1.5, sxp + 1.5, syp + 1.5], fill=(c, c, min(255, c + 25), 255))
    out = io.BytesIO(); img.save(out, "PNG"); return out.getvalue()


# --------------------------------------------------------------------------
# Model3D XML
# --------------------------------------------------------------------------

def _wrap(deg: float) -> float:
    """Wrap an angle to (-180, 180]."""
    d = (deg + 180.0) % 360.0 - 180.0
    return 180.0 if d == -180.0 else d


def _scrgb(rgb) -> str:
    return f'<a:scrgbClr r="{rgb[0]}" g="{rgb[1]}" b="{rgb[2]}"/>'


def _xml_attr(s: str) -> str:
    return (s.replace("&", "&amp;").replace("<", "&lt;")
             .replace(">", "&gt;").replace('"', "&quot;"))


def framing(size, center):
    mx = max(size) or 1.0
    radius = math.hypot(*[s / 2 for s in size]) / mx or 1.0
    cam_z = radius / math.sin(math.radians(FOV / DEG) / 2)
    if mx >= 1:
        mpu = (ONE, min(round(mx * ONE), 2_000_000_000))
    else:
        mpu = (min(max(round(ONE / mx), 1), 2_000_000_000), ONE)
    pre = [round(-c / mx * EMU_PER_M) for c in center]
    return mpu, pre, round(cam_z * EMU_PER_M)


def model3d_xml(shape_id, name, x, y, cx, cy, model_rid, poster_rid, size, center, rot_deg):
    mpu, pre, cam_z = framing(size, center)
    ax, ay, az = (round(_wrap(v) * DEG) for v in rot_deg)
    nm = _xml_attr(name)
    lights = "".join(
        f'<am3d:ptLight rad="0"><am3d:clr>{_scrgb(rgb)}</am3d:clr>'
        f'<am3d:intensity n="{inten}" d="{ONE}"/>'
        f'<am3d:pos x="{pos[0]}" y="{pos[1]}" z="{pos[2]}"/></am3d:ptLight>'
        for rgb, inten, pos in POINT_LIGHTS)
    model = (
        f'<am3d:model3d r:embed="{model_rid}">'
        f'<am3d:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></am3d:spPr>'
        f'<am3d:camera><am3d:pos x="0" y="0" z="{cam_z}"/>'
        f'<am3d:up dx="0" dy="{EMU_PER_M}" dz="0"/><am3d:lookAt x="0" y="0" z="0"/>'
        f'<am3d:perspective fov="{FOV}"/></am3d:camera>'
        f'<am3d:trans><am3d:meterPerModelUnit n="{mpu[0]}" d="{mpu[1]}"/>'
        f'<am3d:preTrans dx="{pre[0]}" dy="{pre[1]}" dz="{pre[2]}"/>'
        f'<am3d:scale><am3d:sx n="{ONE}" d="{ONE}"/><am3d:sy n="{ONE}" d="{ONE}"/>'
        f'<am3d:sz n="{ONE}" d="{ONE}"/></am3d:scale>'
        f'<am3d:rot ax="{ax}" ay="{ay}" az="{az}"/>'
        '<am3d:postTrans dx="0" dy="0" dz="0"/></am3d:trans>'
        f'<am3d:raster rName="Office3DRenderer" rVer="16.0.8326"><am3d:blip r:embed="{poster_rid}"/></am3d:raster>'
        f'<am3d:objViewport viewportSz="{max(cx, cy)}"/>'
        f'<am3d:ambientLight><am3d:clr>{_scrgb(AMBIENT[0])}</am3d:clr>'
        f'<am3d:illuminance n="{AMBIENT[1]}" d="{ONE}"/></am3d:ambientLight>'
        f'{lights}</am3d:model3d>')
    return (
        f'<mc:AlternateContent xmlns:mc="{MC_NS}" xmlns:a="{A_NS}" xmlns:p="{P_NS}" xmlns:r="{R_NS}">'
        f'<mc:Choice xmlns:am3d="{AM3D_NS}" Requires="am3d">'
        f'<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="{shape_id}" name="{nm}"/>'
        '<p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>'
        f'<p:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></p:xfrm>'
        f'<a:graphic><a:graphicData uri="{AM3D_NS}">{model}</a:graphicData></a:graphic></p:graphicFrame>'
        '</mc:Choice><mc:Fallback>'
        f'<p:pic><p:nvPicPr><p:cNvPr id="{shape_id}" name="{nm}"/>'
        '<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>'
        f'<p:blipFill><a:blip r:embed="{poster_rid}"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>'
        f'<p:spPr><a:xfrm><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic>'
        '</mc:Fallback></mc:AlternateContent>')


def _next_shape_id(slide) -> int:
    ids = [int(i) for i in slide._element.xpath("//p:cNvPr/@id")]
    return max(ids + [1]) + 1


def _next_model_partname(package) -> PackURI:
    used = {str(p.partname) for p in package.iter_parts()}
    n = 1
    while f"/ppt/media/model{n}.glb" in used:
        n += 1
    return PackURI(f"/ppt/media/model{n}.glb")


def _find_placeholder(slide, target):
    """Top-level shape/picture named `target`: (element, id, x, y, cx, cy) in EMU."""
    for shp in slide.shapes:
        if shp.name == target:
            return shp._element, shp.shape_id, shp.left, shp.top, shp.width, shp.height
    raise SystemExit(f"no shape named {target!r} on the slide to replace")


def add_model(prs, slide_no, glb_bytes, name, x_in, y_in, w_in, h_in, rot_deg, poster_png=None,
              replace=None):
    """Insert a model. With `replace`, swap that shape in place (same id, name, frame, z-order)."""
    slide = prs.slides[slide_no - 1]
    js, binc = read_glb(glb_bytes)
    pts = read_positions(js, binc)
    size, center = bounds_of(js, pts)
    poster = poster_png or render_poster(pts, rot_deg)

    part = next((p for p in prs.part.package.iter_parts()
                 if str(p.partname).endswith(".glb") and p.blob == glb_bytes), None)
    if part is None:
        part = Part(_next_model_partname(prs.part.package), GLB_CT,
                    package=prs.part.package, blob=glb_bytes)
    model_rid = slide.part.relate_to(part, MODEL3D_REL)
    _img_part, poster_rid = slide.part.get_or_add_image_part(io.BytesIO(poster))

    old = None
    if replace:
        old, sid, ox, oy, ow, oh = _find_placeholder(slide, replace)
        xml = model3d_xml(sid, replace, ox, oy, ow, oh, model_rid, poster_rid, size, center, rot_deg)
    else:
        xml = model3d_xml(_next_shape_id(slide), name,
                          round(x_in * EMU), round(y_in * EMU), round(w_in * EMU), round(h_in * EMU),
                          model_rid, poster_rid, size, center, rot_deg)
    new = etree.fromstring(xml)
    if old is not None:
        old.addprevious(new)
        old.getparent().remove(old)
    else:
        slide.shapes._spTree.append(new)
    return model_rid


def apply_spec(prs, spec: dict, base_dir: Path) -> int:
    """Apply a model3d.json spec. Returns the number of operations done.

    {"models":  [{"slide": 2, "replace": "Placeholder name", "glb": "m.glb",
                  "rot": [20,30,0], "poster": "p.png"}],
     "shapes3d": [{"slide": 1, "shape": "Title 1", "bevel": "circle",
                   "bevel_size": 8, "extrude": 20, "rotate": [20,320,0], "material": "plastic"}]}
    Paths are relative to the JSON file. A model may instead give "name","x","y","w","h" (inches).
    "rules" applies one 3D look to every matching shape; see apply_rules().
    """
    n = 0
    for m in spec.get("models", []):
        glb = (base_dir / m["glb"]).read_bytes()
        poster = (base_dir / m["poster"]).read_bytes() if m.get("poster") else None
        add_model(prs, int(m["slide"]), glb, m.get("name", m.get("replace", "3D Model")),
                  m.get("x", 1.0), m.get("y", 1.0), m.get("w", 5.0), m.get("h", 5.0),
                  tuple(m.get("rot", (0, 0, 0))), poster, replace=m.get("replace"))
        n += 1
    n += apply_rules(prs, spec.get("rules", []))
    for sh in spec.get("shapes3d", []):
        slide = prs.slides[int(sh["slide"]) - 1]
        shp = next((x for x in slide.shapes if x.name == sh["shape"]), None)
        if shp is None:
            raise SystemExit(f"no shape named {sh['shape']!r} on slide {sh['slide']}")
        shape3d(shp, sh.get("bevel"), sh.get("bevel_size", 6.0), sh.get("extrude", 0.0),
                tuple(sh["rotate"]) if sh.get("rotate") else None, sh.get("material", "plastic"))
        n += 1
    return n


def _iter_shapes(shapes):
    for shp in shapes:
        yield shp
        if shp.shape_type == 6:  # group
            yield from _iter_shapes(shp.shapes)


def _geom(shp):
    el = shp._element
    g = el.find(f".//{{{A_NS}}}prstGeom")
    if g is not None:
        return g.get("prst")
    if el.find(f".//{{{A_NS}}}custGeom") is not None:
        return "custom"
    return None


def _rule_match(shp, rule) -> bool:
    import fnmatch
    if rule.get("name") and not fnmatch.fnmatch(shp.name, rule["name"]):
        return False
    if shp.shape_type == 6 or getattr(shp._element, "spPr", None) is None:
        return False
    if rule.get("skip_group"):
        skip = rule["skip_group"] if isinstance(rule["skip_group"], list) else [rule["skip_group"]]
        for anc in shp._element.iterancestors(f"{{{P_NS}}}grpSp"):
            nm = anc.find(f"{{{P_NS}}}nvGrpSpPr/{{{P_NS}}}cNvPr")
            if nm is not None and any(fnmatch.fnmatch(nm.get("name", ""), k) for k in skip):
                return False
    is_pic = shp.shape_type == 13
    if rule.get("picture"):
        if not is_pic:
            return False
    else:
        if is_pic:
            return False
        if not rule.get("with_text") and shp.has_text_frame and shp.text_frame.text.strip():
            return False
        prst = rule.get("prst")
        if prst:
            if _geom(shp) not in ([prst] if isinstance(prst, str) else prst):
                return False
    if rule.get("aspect"):
        lo, hi = rule["aspect"]
        ratio = (shp.width or 0) / max(shp.height or 0, 1)
        if not lo <= ratio <= hi:
            return False
    longest = max(shp.width or 0, shp.height or 0) / 12700
    if rule.get("min_size") and longest < rule["min_size"]:
        return False
    if rule.get("max_size") and longest > rule["max_size"]:
        return False
    return True


def apply_rules(prs, rules) -> int:
    """Give one 3D look to every shape matching a rule, inside groups too.

    Rule keys: "slides" ("*" or a list of 1-based numbers), "group" (only inside
    the group with this name), "prst" (preset name or list; "custom" = freeform),
    "picture" (true = pictures only), "name" (glob on the shape name),
    "skip_group" (glob or list: leave shapes inside groups with these names alone, e.g. "brand" for the logo, which must stay flat), "with_text" (also shapes holding text), "min_size"/"max_size" (points, on the
    longer side), "aspect" ([low, high] width/height, e.g. [0.95, 1.05] = square), and the look: "bevel", "bevel_size", "bevel_rel" (cap the
    bevel at this share of the shorter side), "extrude", "rotate", "material".
    """
    n = 0
    for rule in rules:
        sel = rule.get("slides", "*")
        nums = range(1, len(prs.slides) + 1) if sel == "*" else [int(v) for v in sel]
        for no in nums:
            slide = prs.slides[no - 1]
            pool = _iter_shapes(slide.shapes)
            if rule.get("group"):
                grp = next((g for g in _iter_shapes(slide.shapes)
                            if g.shape_type == 6 and g.name == rule["group"]), None)
                pool = _iter_shapes(grp.shapes) if grp is not None else iter(())
            for shp in list(pool):
                if not _rule_match(shp, rule):
                    continue
                bev = float(rule.get("bevel_size", 6.0))
                if rule.get("bevel_rel"):
                    short = min(shp.width or 0, shp.height or 0) / 12700
                    bev = round(min(bev, short * float(rule["bevel_rel"])), 2)
                shape3d(shp, rule.get("bevel"), bev, float(rule.get("extrude", 0.0)),
                        tuple(rule["rotate"]) if rule.get("rotate") else None,
                        rule.get("material", "plastic"))
                n += 1
    return n


def _find_model(slide, name):
    ns = {"p": P_NS, "am3d": AM3D_NS}
    for gf in etree._Element.xpath(slide._element, "//p:graphicFrame", namespaces=ns):
        cn = etree._Element.xpath(gf, "./p:nvGraphicFramePr/p:cNvPr/@name", namespaces=ns)
        if cn and cn[0] == name and etree._Element.xpath(gf, ".//am3d:model3d", namespaces=ns):
            return gf
    return None


def set_rotation(prs, slide_no, name, rot_deg):
    slide = prs.slides[slide_no - 1]
    gf = _find_model(slide, name)
    if gf is None:
        raise SystemExit(f"no 3D model named {name!r} on slide {slide_no}")
    ns = {"am3d": AM3D_NS}
    rot = etree._Element.xpath(gf, ".//am3d:rot", namespaces=ns)
    if not rot:
        raise SystemExit("model has no am3d:rot element")
    ax, ay, az = (round(_wrap(v) * DEG) for v in rot_deg)
    rot[0].set("ax", str(ax)); rot[0].set("ay", str(ay)); rot[0].set("az", str(az))


# --------------------------------------------------------------------------
# 3D-look shapes
# --------------------------------------------------------------------------

def shape3d(shape, bevel=None, bevel_size_pt=6.0, extrude_pt=0.0, rotate_deg=None,
            material="plastic", camera="perspectiveFront"):
    """Add a:scene3d + a:sp3d to a shape's spPr (replaces existing ones)."""
    if bevel and bevel not in BEVELS:
        raise ValueError(f"bevel must be one of {sorted(BEVELS)}")
    if material not in MATERIALS:
        raise ValueError(f"material must be one of {sorted(MATERIALS)}")
    if extrude_pt < 0 or bevel_size_pt < 0:
        raise ValueError("extrude and bevel size must be >= 0")
    sppr = getattr(shape._element, "spPr", None)
    if sppr is None:
        raise ValueError(f"shape {shape.name!r} has no shape properties (group or frame?)")
    for tag in ("scene3d", "sp3d"):
        for el in sppr.findall(f"{{{A_NS}}}{tag}"):
            sppr.remove(el)
    rot = ""
    if rotate_deg:
        lat, lon, rev = (round(v * DEG) % (360 * DEG) for v in rotate_deg)
        rot = f'<a:rot lat="{lat}" lon="{lon}" rev="{rev}"/>'
    scene = (f'<a:scene3d xmlns:a="{A_NS}"><a:camera prst="{camera}">{rot}</a:camera>'
             '<a:lightRig rig="threePt" dir="t"/></a:scene3d>')
    bw = round(bevel_size_pt * 12700)
    sp = (f'<a:sp3d xmlns:a="{A_NS}" extrusionH="{round(extrude_pt * 12700)}" prstMaterial="{material}">'
          + (f'<a:bevelT w="{bw}" h="{bw}" prst="{bevel}"/>' if bevel else "")
          + '</a:sp3d>')
    ext = sppr.find(f"{{{A_NS}}}extLst")
    for xml in (scene, sp):
        el = etree.fromstring(xml)
        if ext is not None:
            ext.addprevious(el)
        else:
            sppr.append(el)


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def _triple(s: str) -> tuple[float, float, float]:
    parts = [float(v) for v in s.split(",")]
    if len(parts) != 3:
        raise argparse.ArgumentTypeError("expected three comma-separated numbers, e.g. 20,40,0")
    return tuple(parts)  # type: ignore[return-value]


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)

    a = sub.add_parser("add-model", help="insert a .glb as a native 3D model")
    a.add_argument("pptx"); a.add_argument("--slide", type=int, required=True)
    a.add_argument("--glb", required=True); a.add_argument("--poster")
    a.add_argument("--name", default="3D Model")
    a.add_argument("--x", type=float, default=1.0); a.add_argument("--y", type=float, default=1.0)
    a.add_argument("--w", type=float, default=5.0); a.add_argument("--h", type=float, default=5.0)
    a.add_argument("--rot", type=_triple, default=(0, 0, 0)); a.add_argument("-o", "--output")

    ap_ = sub.add_parser("apply", help="apply a model3d.json spec (pipeline stage, after export)")
    ap_.add_argument("pptx"); ap_.add_argument("spec"); ap_.add_argument("-o", "--output")

    r = sub.add_parser("rotate", help="change rotation of a model on a slide")
    r.add_argument("pptx"); r.add_argument("--slide", type=int, required=True)
    r.add_argument("--name", required=True); r.add_argument("--rot", type=_triple, required=True)
    r.add_argument("-o", "--output")

    s = sub.add_parser("shape3d", help="give a shape a 3D look")
    s.add_argument("pptx"); s.add_argument("--slide", type=int, required=True)
    s.add_argument("--shape", required=True, help="shape name")
    s.add_argument("--bevel", choices=sorted(BEVELS)); s.add_argument("--bevel-size", type=float, default=6.0)
    s.add_argument("--extrude", type=float, default=0.0, help="extrusion depth in points")
    s.add_argument("--rotate", type=_triple); s.add_argument("--material", default="plastic", choices=sorted(MATERIALS))
    s.add_argument("-o", "--output")

    args = ap.parse_args(argv)
    prs = Presentation(args.pptx)
    if args.cmd == "apply":
        spec_path = Path(args.spec)
        n = apply_spec(prs, json.loads(spec_path.read_text(encoding="utf-8")), spec_path.parent)
        prs.save(args.output or args.pptx)
        print(f"applied {n} operation(s) -> {args.output or args.pptx}")
        return 0
    if not 1 <= args.slide <= len(prs.slides):
        print(f"slide {args.slide} out of range (1..{len(prs.slides)})", file=sys.stderr)
        return 2
    out = args.output or args.pptx

    if args.cmd == "add-model":
        glb = Path(args.glb).read_bytes()
        poster = Path(args.poster).read_bytes() if args.poster else None
        add_model(prs, args.slide, glb, args.name, args.x, args.y, args.w, args.h, args.rot, poster)
    elif args.cmd == "rotate":
        set_rotation(prs, args.slide, args.name, args.rot)
    else:
        slide = prs.slides[args.slide - 1]
        shp = next((x for x in slide.shapes if x.name == args.shape), None)
        if shp is None:
            print(f"no shape named {args.shape!r} on slide {args.slide}", file=sys.stderr)
            return 2
        shape3d(shp, args.bevel, args.bevel_size, args.extrude, args.rotate, args.material)
    prs.save(out)
    print(f"saved {out}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
