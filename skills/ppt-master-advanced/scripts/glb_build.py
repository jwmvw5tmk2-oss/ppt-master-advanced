#!/usr/bin/env python3
"""PPT Master - 3D add-on: build simple .glb models without a 3D program.

Makes brand objects (a gem, a cube, a stepped tower, a slab) as glTF binary
files that `pptx_3d.py add-model` / `apply` can insert as native PowerPoint
3D models, and renders a shaded PNG poster (the fallback picture) with a
z-buffer, so previews and old PowerPoint versions show a clean image.

Usage:
    python3 glb_build.py model.json out.glb [--poster out.png] [--rot 15,35,0]
                         [--px 900] [--aspect 2.9:5.1]

model.json:
    {"parts": [
       {"shape": "gem",   "size": [1.0, 1.25], "color": "#C79B57", "metallic": 0.8, "roughness": 0.3},
       {"shape": "box",   "min": [-1,0,-1], "max": [1,4,1], "color": "#225553"},
       {"shape": "tower", "base": [2,2], "tiers": [4, 0.6, 0.4], "inset": 0.25, "color": "#ECE9E6"}
    ]}

Shapes (y is up, units are arbitrary; PowerPoint scales the model to its frame):
    box    "min", "max"                 axis-aligned box
    gem    "size": [radius, half_height] octahedron (diamond)
    tower  "base": [w, d], "tiers": [h1, h2, ...], "inset"   stacked boxes,
           each tier narrower by "inset" on every side (stepped tower house)
Each part has its own material: "color" (hex), "metallic", "roughness" (0..1).

--aspect pads the poster to the frame's width:height so it is not stretched
when the model frame on the slide is not square.

Dependencies: numpy, Pillow
"""

from __future__ import annotations

import argparse
import json
import math
import struct
import sys
from pathlib import Path

import numpy as np
from PIL import Image

# --------------------------------------------------------------------------
# Geometry
# --------------------------------------------------------------------------

def box(mn, mx):
    x0, y0, z0 = mn
    x1, y1, z1 = mx
    v = [(x0, y0, z0), (x1, y0, z0), (x1, y1, z0), (x0, y1, z0),
         (x0, y0, z1), (x1, y0, z1), (x1, y1, z1), (x0, y1, z1)]
    f = [(0, 2, 1), (0, 3, 2), (4, 5, 6), (4, 6, 7), (0, 1, 5), (0, 5, 4),
         (3, 7, 6), (3, 6, 2), (0, 4, 7), (0, 7, 3), (1, 2, 6), (1, 6, 5)]
    return [[v[a], v[b], v[c]] for a, b, c in f]


def gem(r=1.0, h=1.25):
    top, bot = (0, h, 0), (0, -h, 0)
    ring = [(r, 0, 0), (0, 0, r), (-r, 0, 0), (0, 0, -r)]
    tris = []
    for i in range(4):
        p, q = ring[i], ring[(i + 1) % 4]
        tris += [[top, q, p], [bot, p, q]]
    return tris


def tower(base=(2.0, 2.0), tiers=(4.0, 0.6, 0.4), inset=0.25):
    w, d = base
    tris, y = [], 0.0
    for k, h in enumerate(tiers):
        hw, hd = w / 2 - k * inset, d / 2 - k * inset
        if hw <= 0 or hd <= 0:
            break
        tris += box((-hw, y, -hd), (hw, y + h, hd))
        y += h
    return tris


def outward(tris):
    """Make every triangle face away from the model centre (convex parts)."""
    pts = np.array([p for t in tris for p in t], float)
    c = (pts.min(0) + pts.max(0)) / 2
    out = []
    for t in tris:
        a, b, cc = (np.array(p, float) for p in t)
        n = np.cross(b - a, cc - a)
        if np.dot(n, (a + b + cc) / 3 - c) < 0:
            t = [t[0], t[2], t[1]]
        out.append(t)
    return out


def part_tris(p):
    s = p["shape"]
    if s == "box":
        return box(p["min"], p["max"])
    if s == "gem":
        r, h = p.get("size", [1.0, 1.25])
        return gem(r, h)
    if s == "tower":
        return tower(tuple(p.get("base", (2, 2))), tuple(p.get("tiers", (4, 0.6, 0.4))),
                     float(p.get("inset", 0.25)))
    raise SystemExit(f"unknown shape {s!r} (box, gem, tower)")


# --------------------------------------------------------------------------
# glTF binary
# --------------------------------------------------------------------------

def _rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) / 255 for i in (0, 2, 4))


def write_glb(path, parts):
    """parts: list of (tris, hex_color, metallic, roughness)."""
    binb, views, accs, prims, mats = bytearray(), [], [], [], []
    for mi, (tris, col, met, rough) in enumerate(parts):
        P, N = [], []
        for t in tris:
            a, b, c = (np.array(p, float) for p in t)
            n = np.cross(b - a, c - a)
            n = n / (np.linalg.norm(n) or 1)
            for p in (a, b, c):
                P.append(p); N.append(n)
        P = np.array(P, np.float32); N = np.array(N, np.float32)
        for arr, is_pos in ((P, True), (N, False)):
            while len(binb) % 4:
                binb.append(0)
            views.append({"buffer": 0, "byteOffset": len(binb), "byteLength": arr.nbytes, "target": 34962})
            binb += arr.tobytes()
            acc = {"bufferView": len(views) - 1, "componentType": 5126, "count": len(arr), "type": "VEC3"}
            if is_pos:
                acc["min"] = P.min(0).tolist(); acc["max"] = P.max(0).tolist()
            accs.append(acc)
        prims.append({"attributes": {"POSITION": len(accs) - 2, "NORMAL": len(accs) - 1}, "material": mi})
        r, g, b = _rgb(col)
        mats.append({"name": f"m{mi}", "pbrMetallicRoughness": {
            "baseColorFactor": [r ** 2.2, g ** 2.2, b ** 2.2, 1.0],  # glTF colours are linear
            "metallicFactor": met, "roughnessFactor": rough}})
    while len(binb) % 4:
        binb.append(0)
    js = {"asset": {"version": "2.0", "generator": "ppt-master-advanced glb_build"},
          "scene": 0, "scenes": [{"nodes": [0]}], "nodes": [{"mesh": 0}],
          "meshes": [{"primitives": prims}], "materials": mats,
          "buffers": [{"byteLength": len(binb)}], "bufferViews": views, "accessors": accs}
    jb = json.dumps(js, separators=(",", ":")).encode()
    while len(jb) % 4:
        jb += b" "
    total = 12 + 8 + len(jb) + 8 + len(binb)
    with open(path, "wb") as f:
        f.write(struct.pack("<III", 0x46546C67, 2, total))
        f.write(struct.pack("<II", len(jb), 0x4E4F534A)); f.write(jb)
        f.write(struct.pack("<II", len(binb), 0x004E4942)); f.write(binb)


# --------------------------------------------------------------------------
# Poster (z-buffer, flat shading, 2x supersampled)
# --------------------------------------------------------------------------

def poster(path, parts, rot=(15, 35, 0), px=900, aspect=None):
    ax, ay = math.radians(rot[0]), math.radians(rot[1])
    Rx = np.array([[1, 0, 0], [0, math.cos(ax), -math.sin(ax)], [0, math.sin(ax), math.cos(ax)]])
    Ry = np.array([[math.cos(ay), 0, math.sin(ay)], [0, 1, 0], [-math.sin(ay), 0, math.cos(ay)]])
    R = Rx @ Ry
    allp = np.array([p for tris, *_ in parts for t in tris for p in t], float)
    c = (allp.min(0) + allp.max(0)) / 2
    L = np.array([0.45, 0.75, 0.5]); L /= np.linalg.norm(L)
    faces = []
    for tris, col, _m, _r in parts:
        base = np.array([int(col.lstrip("#")[i:i + 2], 16) for i in (0, 2, 4)], float)
        for t in tris:
            q = np.array([R @ (np.array(p) - c) for p in t])
            n = np.cross(q[1] - q[0], q[2] - q[0]); nn = np.linalg.norm(n)
            if nn == 0:
                continue
            n /= nn
            if n[2] <= 0:
                continue
            faces.append((q, np.minimum(255, base * (0.42 + 0.58 * max(0.0, float(np.dot(n, L)))))))
    pts = np.array([v[:2] for q, _ in faces for v in q])
    mn, mx = pts.min(0), pts.max(0)
    sc = 0.9 * px / max(mx - mn)
    off = (px - (mx - mn) * sc) / 2
    S = 2; P = px * S
    zb = np.full((P, P), -1e9); img = np.zeros((P, P, 4), np.uint8)
    ys, xs = np.mgrid[0:P, 0:P] + 0.5
    for q, col in faces:
        X = (off[0] + (q[:, 0] - mn[0]) * sc) * S
        Y = (px - (off[1] + (q[:, 1] - mn[1]) * sc)) * S
        Z = q[:, 2]
        x0, x1 = int(max(0, X.min())), int(min(P - 1, X.max())) + 1
        y0, y1 = int(max(0, Y.min())), int(min(P - 1, Y.max())) + 1
        if x1 <= x0 or y1 <= y0:
            continue
        xx, yy = xs[y0:y1, x0:x1], ys[y0:y1, x0:x1]
        den = (Y[1] - Y[2]) * (X[0] - X[2]) + (X[2] - X[1]) * (Y[0] - Y[2])
        if abs(den) < 1e-9:
            continue
        a = ((Y[1] - Y[2]) * (xx - X[2]) + (X[2] - X[1]) * (yy - Y[2])) / den
        b = ((Y[2] - Y[0]) * (xx - X[2]) + (X[0] - X[2]) * (yy - Y[2])) / den
        g = 1 - a - b
        z = a * Z[0] + b * Z[1] + g * Z[2]
        sub = zb[y0:y1, x0:x1]
        upd = (a >= -1e-6) & (b >= -1e-6) & (g >= -1e-6) & (z > sub)
        sub[upd] = z[upd]
        img[y0:y1, x0:x1][upd] = list(col.astype(np.uint8)) + [255]
    im = Image.fromarray(img, "RGBA").resize((px, px), Image.LANCZOS)
    if aspect:
        w, h = aspect
        bbox = im.getbbox() or (0, 0, px, px)
        im = im.crop(bbox)
        cw, ch = im.size
        if cw / ch < w / h:
            W, H = round(ch * w / h), ch
        else:
            W, H = cw, round(cw * h / w)
        canvas = Image.new("RGBA", (W, H), (0, 0, 0, 0))
        canvas.paste(im, ((W - cw) // 2, (H - ch) // 2))
        im = canvas
    im.save(path)


# --------------------------------------------------------------------------
# CLI
# --------------------------------------------------------------------------

def _triple(s):
    v = [float(x) for x in s.split(",")]
    if len(v) != 3:
        raise argparse.ArgumentTypeError("expected x,y,z")
    return tuple(v)


def _aspect(s):
    w, h = (float(x) for x in s.split(":"))
    return (w, h)


def main(argv=None) -> int:
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    ap.add_argument("spec"); ap.add_argument("out")
    ap.add_argument("--poster"); ap.add_argument("--rot", type=_triple, default=(15, 35, 0))
    ap.add_argument("--px", type=int, default=900); ap.add_argument("--aspect", type=_aspect)
    a = ap.parse_args(argv)
    spec = json.loads(Path(a.spec).read_text(encoding="utf-8"))
    parts = [(outward(part_tris(p)), p.get("color", "#888888"),
              float(p.get("metallic", 0.1)), float(p.get("roughness", 0.6))) for p in spec["parts"]]
    write_glb(a.out, parts)
    print(f"wrote {a.out} ({sum(len(t) for t, *_ in parts)} triangles, {len(parts)} materials)")
    if a.poster:
        poster(a.poster, parts, a.rot, a.px, a.aspect)
        print(f"wrote {a.poster}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
