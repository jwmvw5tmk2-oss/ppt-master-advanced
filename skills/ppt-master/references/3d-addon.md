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

Paths in the JSON are relative to the JSON file. A model without `replace`
takes `name`, `x`, `y`, `w`, `h` (inches). Models on adjacent slides sharing a
`!!` name pass the existing Morph pair check (one object of the same type per
slide); give the second slide a Morph-by-object transition as usual.
