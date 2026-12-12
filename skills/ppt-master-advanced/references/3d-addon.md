# 3D add-on (`scripts/pptx_3d.py`)

Adds what the base skill lacked: creating native PowerPoint 3D content.
The base skill already provides transitions (`pptx_transitions.py`) and
animations (`pptx_animation_presets.json`, incl. `emphasis_3d_turntable`).

## Commands

```
python scripts/pptx_3d.py add-model deck.pptx --slide 2 --glb model.glb \
    [--poster fallback.png] [--x 1 --y 1 --w 5 --h 5] [--rot 20,40,0] \
    [--name "!!model"] [-o out.pptx]
python scripts/pptx_3d.py rotate deck.pptx --slide 3 --name "!!model" --rot 20,200,0
python scripts/pptx_3d.py shape3d deck.pptx --slide 1 --shape "Title 1" \
    --bevel circle --bevel-size 8 --extrude 20 --rotate 20,320,0 --material plastic
```

Sizes in inches, rotation in degrees (x,y,z), extrusion/bevel in points.

## Recipes

- **3D turn between slides**: add the same `.glb` to two consecutive slides
  with the same name starting with `!!` and different `--rot`; give the second
  slide a `morph` transition.
- **Spinning model**: add the model, then use the `emphasis_3d_turntable` or
  `emphasis_spin` animation preset on it.
- **3D-look text/shape**: `shape3d` with a bevel and a small extrusion.

## Limits

- Structure was verified by round-tripping with python-pptx only; open the
  output in real PowerPoint to confirm the model renders and rotates.
- Without `--poster`, the fallback picture is a simple point-cloud render.
  PowerPoint renders the real model itself; LibreOffice and SVG previews show
  only the fallback.
- Bounds come from POSITION accessors with glTF node transforms applied;
  sparse, quantised or Draco-compressed meshes are skipped.
- `rotate` changes only the rotation; the fallback picture is not re-rendered.
- Model3D needs PowerPoint 2019 / Microsoft 365.

## Pipeline use (`apply` + `model3d.json`)

Run after the final PPTX export. Keep a placeholder shape or picture on the
slide where the model should sit (name it `!!key` for Morph pairs); `apply`
swaps it for the model in place, keeping its id, name, frame and z-order, so
animation targets and Morph names survive.

```json
{
  "models": [
    {"slide": 2, "replace": "!!hero", "glb": "hero.glb", "rot": [20, 30, 0]},
    {"slide": 3, "replace": "!!hero", "glb": "hero.glb", "rot": [20, 210, 0]}
  ],
  "shapes3d": [
    {"slide": 1, "shape": "Title 1", "bevel": "circle", "bevel_size": 8,
     "extrude": 20, "rotate": [20, 320, 0], "material": "plastic"}
  ]
}
```

```
python scripts/pptx_3d.py apply deck.pptx <project_path>/model3d.json [-o out.pptx]
```

### Rules: one 3D look on many shapes

`"rules"` in the same JSON gives every matching shape a look, inside groups
too, so a deck-wide motif (gold diamonds, pattern tiles, chart bars) gets
depth without naming each shape:

```json
{"rules": [
  {"slides": "*", "prst": "diamond", "bevel": "circle", "bevel_size": 6,
   "bevel_rel": 0.35, "material": "metal"},
  {"slides": [7], "group": "completion-chart", "prst": "rect",
   "extrude": 16, "rotate": [8, 345, 0], "material": "matte"},
  {"slides": "*", "picture": true, "name": "tile*", "bevel": "softRound",
   "bevel_size": 7, "bevel_rel": 0.06, "material": "matte"}
]}
```

Keys: `slides` (`"*"` or numbers), `group` (only inside that group name),
`prst` (preset or list; `"custom"` = freeform), `picture` (pictures only),
`name` (glob), `with_text` (include shapes holding text, off by default),
`min_size` / `max_size` (points, longer side), `aspect` (`[low, high]` width/height), and the look keys of
`shapes3d`. `bevel_rel` caps the bevel at that share of the shorter side, so
small and large shapes of one rule keep the same proportion. Rules run before
`shapes3d`.

## Building models (`scripts/glb_build.py`)

For brand objects no 3D program is needed. Describe parts in JSON
(`box`, `gem`, `tower` = stepped stack of boxes), each with its own colour,
metallic and roughness; the script writes the `.glb` and a shaded z-buffer
poster:

```
python scripts/glb_build.py tower.json tower.glb --poster tower.png \
    --rot 10,30,0 --aspect 2.9:5.1
```

Pass `--aspect` with the model frame's width:height when the frame is not
square, otherwise the poster is stretched in viewers that show the fallback.
Use the same `--rot` as the model's `rot` so the poster matches the first view.

## Checks after 3D

```
python scripts/pptx_mce_check.py deck.pptx --xsd <ISO-IEC29500 schema dir> --branch both
```

The Fallback branch (what PowerPoint without 3D reads) must have no errors.
`am3d:model3d` "no matching global element" on the Choice branch is expected:
the ISO schema does not know Microsoft's 3D namespace.

## Field notes

- Name each model `!!key` from the start; a Morph pair on the next slide then
  needs only the same name and a different `rot`.
- 3D bevels and models do not show in LibreOffice renders; judge layout from
  the render and depth in PowerPoint.
- Keep bevels small on text-bearing shapes (`with_text` off by default):
  a strong bevel on a text box tilts the text plane with it.

Paths in the JSON are relative to the JSON file. A model without `replace`
takes `name`, `x`, `y`, `w`, `h` (inches). Models on adjacent slides sharing a
`!!` name pass the existing Morph pair check (one object of the same type per
slide); give the second slide a Morph-by-object transition as usual.


For camera moves, 3D tilt and model keyframes between slides see
[`cinematic-3d.md`](./cinematic-3d.md).
