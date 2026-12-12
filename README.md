# ppt-master-3d

[PPT Master](https://github.com/hugohe3/ppt-master) (by Hugo He, MIT) plus a **native 3D add-on**:
insert `.glb` models as real PowerPoint 3D objects, rotate them, build a 3D turn between slides
with Morph, and give shapes a bevel/extrusion look.

Added files: `skills/ppt-master/scripts/pptx_3d.py`, `skills/ppt-master/references/3d-addon.md`,
and routing rows in `skills/ppt-master/workflows/`. Everything else is upstream, unmodified.

## Install (inside Claude Code)

```
/plugin marketplace add jwmvw5tmk2-oss/ppt-master-3d
/plugin install ppt-master-3d@ppt-master-3d
```

Then install the Python libraries once:

```
pip install -r <plugin folder>/skills/ppt-master/requirements.txt
```

Image/audio generation needs your own API keys: copy `.env.example` to `.env` and fill only what you use.

## Status

The 3D add-on was tested by XML structure and python-pptx round trips. It has **not** been verified
in real PowerPoint yet - please report what you see. Model3D needs PowerPoint 2019 / Microsoft 365.

License: MIT (see `LICENSE`). Upstream copyright: Hugo He.
