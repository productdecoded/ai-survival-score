#!/usr/bin/env python3
"""Record the live AI Survival Score app and produce a looping explainer GIF.

Drives the real index.html in a headless Chromium (via Playwright), walks the
full product flow - hero, sample profile load, parallel agent run, and the
animated results - while recording video, then transcodes the capture into an
optimized, looping GIF for the README.

Usage:
    python3 marketing/make_demo_gif.py

Requires: playwright (+ chromium), ffmpeg.
"""
import os
import subprocess
import tempfile
import time
from pathlib import Path

from playwright.sync_api import sync_playwright

ROOT = Path(__file__).resolve().parent.parent
INDEX = ROOT / "index.html"
OUT_GIF = ROOT / "marketing" / "demo.gif"

VIEWPORT = {"width": 1280, "height": 860}


def smooth_scroll_to(page, y, steps=24, pause=0.04):
    """Glide the viewport to an absolute Y so the recording reads as motion."""
    current = page.evaluate("window.scrollY")
    delta = (y - current) / steps
    for i in range(steps):
        page.evaluate(f"window.scrollTo(0, {current + delta * (i + 1)})")
        time.sleep(pause)


def record():
    tmp_dir = Path(tempfile.mkdtemp(prefix="ass_demo_"))
    with sync_playwright() as p:
        browser = p.chromium.launch(args=["--force-color-profile=srgb"])
        context = browser.new_context(
            viewport=VIEWPORT,
            device_scale_factor=2,
            record_video_dir=str(tmp_dir),
            record_video_size=VIEWPORT,
        )
        page = context.new_page()
        page.goto(INDEX.as_uri(), wait_until="networkidle")
        page.wait_for_timeout(400)

        # 1. Hero / input screen
        page.wait_for_timeout(1600)

        # 2. Load the sample profile (text fills the analyzer)
        page.evaluate("loadSampleProfile()")
        page.wait_for_timeout(1500)

        # 3. Kick off the parallel-agent analysis
        page.evaluate("startAnalysis()")

        # 4. Wait for the agent run + results reveal
        page.wait_for_selector("#results-section:not(.hidden)", timeout=20000)
        page.wait_for_timeout(2200)  # score ring + typewriter verdict settle

        # 5. Glide through the feature-rich results
        section_top = page.evaluate(
            "document.getElementById('results-section').offsetTop"
        )
        smooth_scroll_to(page, section_top - 20)
        page.wait_for_timeout(1400)

        total = page.evaluate("document.body.scrollHeight - window.innerHeight")
        for frac in (0.30, 0.52, 0.74, 1.0):
            smooth_scroll_to(page, int(total * frac))
            page.wait_for_timeout(1300)

        page.wait_for_timeout(800)
        smooth_scroll_to(page, 0, steps=30, pause=0.03)
        page.wait_for_timeout(900)

        context.close()
        browser.close()

    videos = list(tmp_dir.glob("*.webm"))
    if not videos:
        raise SystemExit("No video captured")
    return videos[0]


def to_gif(webm: Path):
    palette = webm.with_suffix(".png")
    fps, width, speed, colors = 10, 720, 1.5, 128
    vf = f"setpts=PTS/{speed},fps={fps},scale={width}:-1:flags=lanczos"
    subprocess.run(
        ["ffmpeg", "-y", "-loglevel", "error", "-i", str(webm),
         "-vf", f"{vf},palettegen=max_colors={colors}:stats_mode=diff", str(palette)],
        check=True,
    )
    subprocess.run(
        ["ffmpeg", "-y", "-loglevel", "error", "-i", str(webm), "-i", str(palette),
         "-lavfi", f"{vf}[x];[x][1:v]paletteuse=dither=bayer:bayer_scale=4",
         "-loop", "0", str(OUT_GIF)],
        check=True,
    )
    palette.unlink(missing_ok=True)


if __name__ == "__main__":
    print("Recording live app...")
    webm = record()
    print(f"Captured {webm} ({webm.stat().st_size/1e6:.1f} MB)")
    print("Building GIF...")
    to_gif(webm)
    size = OUT_GIF.stat().st_size / 1e6
    print(f"Wrote {OUT_GIF} ({size:.1f} MB)")
