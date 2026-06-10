# Marketing Assets

This folder is the canonical marketing kit for **AI Survival Score** — a deck, a narrated video, and the individual slide images, all generated from a single Python source of truth.

## Contents

| File | Format | Use |
| --- | --- | --- |
| [`deck.pptx`](deck.pptx) | PowerPoint (16:9) | Editable deck for live presentations |
| [`deck.pdf`](deck.pdf) | PDF | Shareable, print-ready deck |
| [`video.mp4`](video.mp4) | H.264 / AAC @ 1080p, ~104s | Narrated marketing video |
| [`slides/`](slides/) | 1920×1080 PNG | Individual slide images for social posts |
| [`demo.gif`](demo.gif) | Looping GIF | Live product walkthrough (used in the root README) |
| [`build.py`](build.py) | Python | Generates the deck, slides, and video |
| [`make_demo_gif.py`](make_demo_gif.py) | Python | Records the live app and builds `demo.gif` |

## Regenerating everything

```bash
python3 marketing/build.py
```

The script produces, in order:

1. 10 slide PNGs in `slides/` (1920×1080, on-brand dark theme).
2. `deck.pdf` (image-based multipage PDF).
3. `deck.pptx` (editable PowerPoint with native text + shapes).
4. Per-slide narration via macOS `say` → WAV (regenerated under `audio/`).
5. Per-slide MP4 segments stitched into the final `video.mp4` via `ffmpeg`.

## Regenerating the demo GIF

```bash
python3 marketing/make_demo_gif.py
```

This drives the real `index.html` in a headless Chromium (Playwright), walks the full product flow — hero → sample profile → parallel agents → animated results — while recording video, then transcodes it into the optimized, looping [`demo.gif`](demo.gif) embedded in the root README.

## Requirements

- macOS (uses `say` for TTS and `afconvert` for audio conversion)
- `ffmpeg` ≥ 6
- Python 3.9+
- `python-pptx`, `Pillow`
- `playwright` (+ `python -m playwright install chromium`) — only for `make_demo_gif.py`

## Editing the script / slide content

All slide content (titles, bullets, metrics, narration) is declared as a list of `Slide` dataclasses at the top of [`build.py`](build.py). Update those and re-run the script to regenerate the deck, slide images, and video together — they stay in sync by construction.

## Notes

- The visual identity matches the live app: `#09090b` background, emerald accent (`#10B981`), Helvetica for type, Menlo for mono/data.
- Narration uses the default system voice. Pass `-v <voice>` to `say` (e.g. `Samantha`, `Alex`) inside `generate_narration()` to switch voices.
- Intermediate `.aiff` / `.wav` files under `audio/` and `_part_*.mp4` files are temporary and can be safely deleted after `video.mp4` is built — `build.py` recreates them on every run.
