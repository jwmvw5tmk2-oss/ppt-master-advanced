# Cinematic 3D (`scripts/pptx_cine.py`)

Makes a finished deck play like a film: the camera pushes in, the page tilts
in 3D, layers slide at different speeds, 3D models turn into place. It is a
post-export step, like the 3D add-on, and uses only native PowerPoint
features (Morph, DrawingML 3D rotation, Model3D), so the deck stays editable.

## How it works

For each **shot** the script puts one or more **keyframe slides** in front of
the real slide. A keyframe is a copy of the slide in a start state. It
advances by itself (0 seconds) and the real slide arrives by Morph:

```
previous slide --(enter transition)--> keyframe(s) --(Morph)--> real slide --> its own animations
```

The real slide keeps its content and animations; only its transition becomes
Morph. Objects the real slide brings in by an entrance animation are left out
of the keyframes automatically.

## Order of work

1. Author pages and `animations.json` as usual (transitions between ordinary
   slides, entrance order, and for models `emphasis_3d_turntable` /
   `emphasis_3d_swing` / `entrance_3d_arrive` on the model's placeholder group).
2. Export with `svg_to_pptx.py`.
3. `pptx_3d.py apply deck.pptx model3d.json -o s1.pptx` (models replace their
   placeholders and keep id and name, so the animations stay bound).
4. `pptx_cine.py apply s1.pptx cinema.json -o s2.pptx`.
5. Right-to-left decks: `pptx_rtl_fix.py s2.pptx -o final.pptx`.
6. `pptx_mce_check.py final.pptx --xsd <schemas> --branch fallback` and the
   usual package validation.

Model placeholder in a page (decoration role keeps it out of the overlap
check; the poster is what previews show):

```xml
<g id="gem-model" data-pptx-role="decoration" data-pptx-bounds="96 125 288 288">
  <image href="../images/m_gem.png" x="96" y="125" width="288" height="288"/>
</g>
```

## `cinema.json`

```json
{"defaults": {"enter": "fade", "enter_duration": 0.7, "morph": 1.5},
 "shots": [
   {"slide": 1, "enter": "none",
    "start": {"preset": "orbit", "items": {"title": {"move": [220, 0]}}}, "morph": 2.0},
   {"slide": 3, "enter": "fly_through",
    "start": {"preset": "tilt-left",
              "models": {"gem-model": {"turn": [0, 170, 0], "scale": 0.5}}}},
   {"slide": 5, "keys": [{"preset": "rise", "morph": 1.1}, {"preset": "pull-back"}]},
   {"slide": 10, "start": {"camera": {"zoom": 1.16}}, "morph": 2.4}
 ]}
```

| Key | Meaning |
|---|---|
| `slide` | 1-based number in the input deck |
| `enter`, `enter_duration`, `enter_options` | Transition from the previous slide into the first keyframe; any of the 48 transition names, `none`, or `morph` |
| `start` / `preset` / `keys` | One start state, a named one, or several keyframes in order |
| `morph` | Seconds of the move into the real slide (per key: the move leaving that key) |
| `hold` (per key) | Seconds a keyframe stays before it advances (default 0) |

State keys: `camera {zoom, pan}`, `tilt [x, y, z]`, `parallax [dx, dy]`,
`items {name: {move, scale, tilt, rot}}`, `hide [names]`, `only [names]` (keep just these; a clean first frame for a cover),
`models {name: {rot | turn, scale, move}}`, `preset`. Distances are pixels of
a 1280-wide slide. `rot` is absolute, `turn` is added to the model's rotation
on the real slide.

Presets (`pptx_cine.py presets`): `push-in`, `pull-back`, `rise`,
`tilt-left`, `tilt-right`, `parallax-left`, `parallax-right`, `orbit`, `swing`.

## Shot grammar

| Page | Shot that fits | Why |
|---|---|---|
| Cover, closing | `orbit` with `enter: none` (cover) | The model turns into place while the camera closes in |
| Section divider | `fly_through` + `tilt-left` / `tilt-right` | A change of chapter reads as a change of space |
| Big numbers, statement | `keys: [rise, pull-back]` or a slow `pull-back` over a photo | Weight and scale |
| Photo page | `camera.zoom` 1.12 to 1.18, `morph` 2 s or more | Ken Burns move; make the photo a normal picture, not the slide background |
| Panels, comparisons | `items` with opposite `move` and `tilt` | Two sides swing shut like doors |
| Dense chart or table | No shot; an ordinary transition plus entrance order | Data should not move while it is read |

Use a shot on about half the slides. Between them, let ordinary slides use
the dynamic-content transitions (`pan`, `orbit`, `window`, `rotate`,
`fly_through`): they move the content and keep the background still, which
matches the camera feel.

## Limits

- Slides are added (one per keyframe). They pass by themselves in a slide
  show and sit in front of their real slide in the editor. Delete a keyframe
  and its slide falls back to a plain Morph.
- Morph and Model3D need PowerPoint 2019 / Microsoft 365. Older versions show
  a fade and the poster picture.
- 3D tilt is DrawingML `scene3d` on groups and shapes. A group whose child
  already has its own 3D rotation is not tilted.
- LibreOffice and the SVG preview show positions and sizes of the keyframes,
  not tilt, bevels or models. The motion itself can only be judged in
  PowerPoint.
- Text sizes are scaled with the camera so text does not reflow in a keyframe.
- Every plain `<p:transition p14:dur>` in the deck is rewritten into
  PowerPoint's own `mc:AlternateContent` form on save.
