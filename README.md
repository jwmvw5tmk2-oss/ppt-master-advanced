# ppt-master-advanced

[PPT Master](https://github.com/hugohe3/ppt-master) (by Hugo He, MIT) plus a **native 3D add-on** and a **cinematic director**:
insert `.glb` models as real PowerPoint 3D objects, rotate them, build a 3D turn between slides
with Morph, and give shapes a bevel/extrusion look.

Added files (everything else is upstream, unmodified):

| File | What it does |
|---|---|
| `scripts/pptx_3d.py` | Insert `.glb` models, rotate them, 3D-look shapes; `apply` a `model3d.json` with models, named shapes and rules (one look on many shapes) |
| `scripts/glb_build.py` | Build simple brand models (gem, box, stepped tower) as `.glb` with a shaded poster, no 3D program needed |
| `scripts/pptx_rtl_fix.py` | Post-export fixes for Arabic and other RTL decks: Latin-only paragraphs LTR, `xml:space` cleanup, non-ASCII part names reported |
| `scripts/pptx_mce_check.py` | Schema check of both `mc:AlternateContent` branches (the Fallback is what PowerPoint without 3D reads) |
| `scripts/pptx_cine.py` | Cinematic director: keyframe slides with camera zoom, 3D tilt, parallax and model turns, joined by Morph, so the deck plays like a film |
| `references/3d-addon.md`, `references/cinematic-3d.md` | How to use all of the above |

Plus routing rows in `skills/ppt-master-advanced/workflows/`.

## Install (inside Claude Code)

```
/plugin marketplace add jwmvw5tmk2-oss/ppt-master-advanced
/plugin install ppt-master-advanced@ppt-master-advanced
```

Then install the Python libraries once:

```
pip install -r <plugin folder>/skills/ppt-master-advanced/requirements.txt
```

Image/audio generation needs your own API keys: copy `.env.example` to `.env` and fill only what you use.

## Status

The 3D add-on was tested by XML structure, schema checks of both branches and python-pptx round trips, on three 12-slide Arabic decks. It has **not** been verified
in real PowerPoint yet - please report what you see. Model3D needs PowerPoint 2019 / Microsoft 365.

License: MIT (see `LICENSE`). Upstream copyright: Hugo He.

## Changelog

- **6.11.0-3d.3**: `pptx_cine.py` (cinematic keyframes and Morph), `aspect` in 3D rules.
- **6.11.0-3d.2**: `glb_build.py`, `pptx_rtl_fix.py`, `pptx_mce_check.py`; `rules` in `model3d.json`.
- **6.11.0-3d.1**: first 3D add-on (`pptx_3d.py`).
