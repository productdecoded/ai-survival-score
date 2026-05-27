"""
Marketing asset generator for AI Survival Score.

Produces, from a single source of truth:
  - marketing/deck.pptx        (PowerPoint deck)
  - marketing/deck.pdf         (PDF deck, image-based for portability)
  - marketing/slides/*.png     (1920x1080 slide images)
  - marketing/audio/*.aiff/.wav (per-slide narration via macOS `say`)
  - marketing/video.mp4        (final stitched marketing video)

Visual identity matches the live app: dark `#09090b` background, emerald
accent (#10B981), JetBrains-style mono for data, Helvetica for type.
"""

from __future__ import annotations

import json
import os
import shlex
import subprocess
import sys
from dataclasses import dataclass, field
from pathlib import Path
from typing import Iterable

from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.shapes import MSO_SHAPE
from pptx.util import Inches, Pt

ROOT = Path(__file__).resolve().parent
SLIDES_DIR = ROOT / "slides"
AUDIO_DIR = ROOT / "audio"
DECK_PPTX = ROOT / "deck.pptx"
DECK_PDF = ROOT / "deck.pdf"
VIDEO_MP4 = ROOT / "video.mp4"

WIDTH, HEIGHT = 1920, 1080

BG = (9, 9, 11)
PANEL = (18, 18, 20)
BORDER = (39, 39, 42)
TEXT = (244, 244, 245)
MUTED = (161, 161, 170)
SUBTLE = (113, 113, 122)
EMERALD = (16, 185, 129)
AMBER = (245, 158, 11)
RED = (239, 68, 68)

FONT_DISPLAY = "/System/Library/Fonts/HelveticaNeue.ttc"
FONT_SANS = "/System/Library/Fonts/Helvetica.ttc"
FONT_MONO = "/System/Library/Fonts/Menlo.ttc"


@dataclass
class Slide:
    kind: str
    title: str
    subtitle: str = ""
    bullets: list[str] = field(default_factory=list)
    data: list[tuple[str, str]] = field(default_factory=list)
    footer: str = ""
    eyebrow: str = ""
    narration: str = ""


SLIDES: list[Slide] = [
    Slide(
        kind="title",
        eyebrow="B2B TECH / SAAS EDITION",
        title="AI SURVIVAL SCORE",
        subtitle="Profile Displacement Risk Analyzer",
        footer="Built with Antigravity 2.0  +  Gemini 3.5 Flash",
        narration=(
            "AI Survival Score. The agentic AI career analyzer, "
            "built with Antigravity 2.0 and Gemini 3.5 Flash."
        ),
    ),
    Slide(
        kind="bullets",
        eyebrow="THE PROBLEM",
        title="THE QUIET DISPLACEMENT",
        bullets=[
            "Most professionals underestimate how fast AI is automating their workflows.",
            "Repetitive technical tasks are the first to fall.",
            "The gap between AI-proof and AI-vulnerable careers widens monthly.",
        ],
        narration=(
            "Most professionals dramatically underestimate how rapidly AI "
            "systems are automating repetitive technical work. The gap "
            "between AI-proof and AI-vulnerable careers is widening month "
            "over month."
        ),
    ),
    Slide(
        kind="bullets",
        eyebrow="THE SOLUTION",
        title="A 30-SECOND RISK SCAN",
        bullets=[
            "Drop in a LinkedIn PDF or paste your profile.",
            "Get an instant displacement risk score.",
            "Receive AI-proof career recommendations.",
            "Walk away with a 6-month survival roadmap.",
        ],
        narration=(
            "Just drop in a LinkedIn PDF. In under thirty seconds you get "
            "a displacement risk score, AI-proof career recommendations, "
            "and a six-month survival roadmap."
        ),
    ),
    Slide(
        kind="bullets",
        eyebrow="THE STACK",
        title="ANTIGRAVITY 2.0  +  GEMINI 3.5 FLASH",
        bullets=[
            "Antigravity 2.0  —  Agentic build runtime.",
            "Gemini 3.5 Flash  —  Fast, multimodal reasoning.",
            "HTML5 + Tailwind + vanilla JS (no backend).",
            "PDF.js for local-first profile parsing.",
        ],
        narration=(
            "Built on Antigravity 2.0's agentic build runtime and "
            "Gemini 3.5 Flash's fast multimodal reasoning, served entirely "
            "client side with PDF dot JS for local first parsing."
        ),
    ),
    Slide(
        kind="bullets",
        eyebrow="THE ARCHITECTURE",
        title="THREE AGENTS. ONE LOOP.",
        bullets=[
            "Agent 1  —  Profile DNA Extractor.",
            "Agent 2  —  Risk Modeling Engine.",
            "Agent 3  —  Upskilling Recommendation System.",
            "Concurrent execution. Shared state. Single render.",
        ],
        narration=(
            "Three autonomous agents work in parallel. A profile DNA "
            "extractor, a risk modeling engine, and an upskilling "
            "recommendation system, all running concurrently against "
            "shared state."
        ),
    ),
    Slide(
        kind="metrics",
        eyebrow="THE NUMBERS",
        title="WHY PARALLEL AGENTS WIN",
        data=[
            ("BUILD RUNTIME", "~18 s"),
            ("AGENTS IN PARALLEL", "3"),
            ("TOKENS PROCESSED", "~48 k"),
            ("AGENT THROUGHPUT", "~1,540 tok / s"),
            ("DEV LOOP COMPRESSION", "~12 ×"),
        ],
        narration=(
            "Eighteen seconds end to end build runtime. Three agents in "
            "parallel. Forty eight thousand tokens processed at fifteen "
            "forty tokens per second. A twelve x compression of the "
            "development loop."
        ),
    ),
    Slide(
        kind="bullets",
        eyebrow="THE SHIFT",
        title="FROM TYPING CODE → ORCHESTRATING AGENTS",
        bullets=[
            "The prompt → wait → fix → re-prompt cycle is dead.",
            "Agents own UI, logic, parsing, and styling concurrently.",
            "The developer becomes the conductor, not the typist.",
        ],
        narration=(
            "The old loop of prompt, wait, fix, re-prompt is dead. Agents "
            "own UI, logic, parsing, and styling concurrently. The "
            "developer becomes the conductor, not the typist."
        ),
    ),
    Slide(
        kind="bullets",
        eyebrow="EVERY SCAN PRODUCES",
        title="WHAT YOU WALK AWAY WITH",
        bullets=[
            "Weighted displacement score with confidence bands.",
            "Multi-dimensional automation breakdown.",
            "AI-proof career moves ranked by impact.",
            "LinkedIn headline rewrite, optimized for hiring AI.",
            "6-month roadmap with learning resources.",
        ],
        narration=(
            "Every scan produces a weighted displacement score, a multi "
            "dimensional automation breakdown, ranked AI proof career "
            "moves, an optimized LinkedIn headline, and a six month "
            "roadmap."
        ),
    ),
    Slide(
        kind="bullets",
        eyebrow="PRIVACY",
        title="100% LOCAL.  ZERO LEAKS.",
        bullets=[
            "All parsing and analysis runs in your browser.",
            "No backend. No database. No telemetry.",
            "Optional live API mode — your key, your machine.",
        ],
        narration=(
            "Everything runs in your browser. No backend, no database, no "
            "telemetry. Optional live API mode uses your own key on your "
            "own machine."
        ),
    ),
    Slide(
        kind="cta",
        eyebrow="LIVE NOW",
        title="TRY IT.",
        subtitle="productdecoded.github.io/ai-survival-score",
        footer="github.com/productdecoded/ai-survival-score",
        narration=(
            "Try the live demo and read the source at github dot com "
            "slash product decoded slash AI survival score."
        ),
    ),
]


def font(path: str, size: int) -> ImageFont.FreeTypeFont:
    try:
        return ImageFont.truetype(path, size)
    except Exception:
        return ImageFont.load_default()


def wrap_text(draw: ImageDraw.ImageDraw, text: str, fnt: ImageFont.FreeTypeFont, max_w: int) -> list[str]:
    words = text.split()
    lines: list[str] = []
    cur: list[str] = []
    for w in words:
        test = " ".join(cur + [w])
        if draw.textlength(test, font=fnt) <= max_w:
            cur.append(w)
        else:
            if cur:
                lines.append(" ".join(cur))
            cur = [w]
    if cur:
        lines.append(" ".join(cur))
    return lines


def grid_background(img: Image.Image) -> None:
    draw = ImageDraw.Draw(img)
    step = 60
    color = (24, 24, 27)
    for x in range(0, WIDTH, step):
        draw.line([(x, 0), (x, HEIGHT)], fill=color, width=1)
    for y in range(0, HEIGHT, step):
        draw.line([(0, y), (WIDTH, y)], fill=color, width=1)


def header_strip(img: Image.Image, idx: int, total: int) -> None:
    draw = ImageDraw.Draw(img)
    draw.rectangle([(0, 0), (WIDTH, 70)], fill=(15, 15, 17))
    draw.line([(0, 70), (WIDTH, 70)], fill=BORDER, width=1)
    fnt = font(FONT_MONO, 20)
    draw.ellipse([(40, 30), (54, 44)], fill=EMERALD)
    draw.text((68, 26), "ANTIGRAVITY 2.0 // AGENTIC BUILD SYSTEM ACTIVE", font=fnt, fill=EMERALD)
    right = f"MODEL: Gemini 3.5 Flash   ·   AGENTS: 3   ·   DEV LOOP: 12×"
    w = draw.textlength(right, font=fnt)
    draw.text((WIDTH - 40 - w, 26), right, font=fnt, fill=MUTED)
    fnt_count = font(FONT_MONO, 18)
    counter = f"{idx:02d} / {total:02d}"
    cw = draw.textlength(counter, font=fnt_count)
    draw.rectangle([(WIDTH - 40 - cw - 24, HEIGHT - 60), (WIDTH - 40, HEIGHT - 30)], outline=BORDER, width=1)
    draw.text((WIDTH - 40 - cw - 12, HEIGHT - 56), counter, font=fnt_count, fill=SUBTLE)
    draw.text((40, HEIGHT - 56), "AI SURVIVAL SCORE  /  MARKETING DECK", font=fnt_count, fill=SUBTLE)


def draw_eyebrow(draw: ImageDraw.ImageDraw, text: str, x: int, y: int) -> None:
    if not text:
        return
    fnt = font(FONT_MONO, 22)
    pad_x, pad_y = 16, 8
    w = draw.textlength(text, font=fnt)
    draw.rectangle([(x, y), (x + w + pad_x * 2, y + 22 + pad_y * 2)], outline=BORDER, width=1)
    draw.ellipse([(x + 12, y + 17), (x + 22, y + 27)], fill=RED)
    draw.text((x + 32, y + pad_y), text, font=fnt, fill=MUTED)


def render_title_slide(slide: Slide, idx: int, total: int) -> Image.Image:
    img = Image.new("RGB", (WIDTH, HEIGHT), BG)
    grid_background(img)
    header_strip(img, idx, total)
    draw = ImageDraw.Draw(img)

    margin_x = 120
    cy = 280
    draw_eyebrow(draw, slide.eyebrow, margin_x, cy)
    cy += 90

    fnt_title = font(FONT_DISPLAY, 168)
    draw.text((margin_x, cy), slide.title, font=fnt_title, fill=TEXT)
    cy += 200

    fnt_sub = font(FONT_SANS, 56)
    draw.text((margin_x, cy), slide.subtitle, font=fnt_sub, fill=MUTED)
    cy += 80

    draw.line([(margin_x, cy + 60), (margin_x + 240, cy + 60)], fill=EMERALD, width=4)

    fnt_foot = font(FONT_MONO, 30)
    draw.text((margin_x, HEIGHT - 180), slide.footer, font=fnt_foot, fill=EMERALD)
    return img


def render_bullets_slide(slide: Slide, idx: int, total: int) -> Image.Image:
    img = Image.new("RGB", (WIDTH, HEIGHT), BG)
    grid_background(img)
    header_strip(img, idx, total)
    draw = ImageDraw.Draw(img)

    margin_x = 120
    cy = 170
    draw_eyebrow(draw, slide.eyebrow, margin_x, cy)
    cy += 90

    fnt_title = font(FONT_DISPLAY, 96)
    title_lines = wrap_text(draw, slide.title, fnt_title, WIDTH - margin_x * 2)
    for line in title_lines:
        draw.text((margin_x, cy), line, font=fnt_title, fill=TEXT)
        cy += 110
    cy += 30

    draw.line([(margin_x, cy), (margin_x + 120, cy)], fill=EMERALD, width=4)
    cy += 60

    fnt_b = font(FONT_SANS, 44)
    for b in slide.bullets:
        lines = wrap_text(draw, b, fnt_b, WIDTH - margin_x * 2 - 60)
        bullet_y = cy + 18
        draw.ellipse([(margin_x, bullet_y), (margin_x + 14, bullet_y + 14)], fill=EMERALD)
        for j, line in enumerate(lines):
            draw.text((margin_x + 44, cy + j * 60), line, font=fnt_b, fill=TEXT)
        cy += 60 * len(lines) + 30
    return img


def render_metrics_slide(slide: Slide, idx: int, total: int) -> Image.Image:
    img = Image.new("RGB", (WIDTH, HEIGHT), BG)
    grid_background(img)
    header_strip(img, idx, total)
    draw = ImageDraw.Draw(img)

    margin_x = 120
    cy = 170
    draw_eyebrow(draw, slide.eyebrow, margin_x, cy)
    cy += 90

    fnt_title = font(FONT_DISPLAY, 96)
    draw.text((margin_x, cy), slide.title, font=fnt_title, fill=TEXT)
    cy += 130

    draw.line([(margin_x, cy), (margin_x + 120, cy)], fill=EMERALD, width=4)
    cy += 60

    panel_x = margin_x
    panel_w = WIDTH - margin_x * 2
    row_h = 88
    panel_h = row_h * len(slide.data) + 40
    draw.rectangle([(panel_x, cy), (panel_x + panel_w, cy + panel_h)], fill=PANEL, outline=BORDER, width=1)

    fnt_label = font(FONT_MONO, 28)
    fnt_value = font(FONT_DISPLAY, 56)
    for i, (label, value) in enumerate(slide.data):
        row_y = cy + 20 + i * row_h
        draw.text((panel_x + 40, row_y + 26), label, font=fnt_label, fill=MUTED)
        vw = draw.textlength(value, font=fnt_value)
        draw.text((panel_x + panel_w - 40 - vw, row_y + 8), value, font=fnt_value, fill=EMERALD)
        if i < len(slide.data) - 1:
            draw.line(
                [(panel_x + 40, row_y + row_h), (panel_x + panel_w - 40, row_y + row_h)],
                fill=BORDER,
                width=1,
            )
    return img


def render_cta_slide(slide: Slide, idx: int, total: int) -> Image.Image:
    img = Image.new("RGB", (WIDTH, HEIGHT), BG)
    grid_background(img)
    header_strip(img, idx, total)
    draw = ImageDraw.Draw(img)

    margin_x = 120
    cy = 280
    draw_eyebrow(draw, slide.eyebrow, margin_x, cy)
    cy += 90

    fnt_title = font(FONT_DISPLAY, 220)
    draw.text((margin_x, cy), slide.title, font=fnt_title, fill=TEXT)
    cy += 260

    fnt_sub = font(FONT_MONO, 46)
    draw.text((margin_x, cy), slide.subtitle, font=fnt_sub, fill=EMERALD)
    cy += 80

    fnt_foot = font(FONT_MONO, 30)
    draw.text((margin_x, HEIGHT - 180), slide.footer, font=fnt_foot, fill=MUTED)
    return img


RENDERERS = {
    "title": render_title_slide,
    "bullets": render_bullets_slide,
    "metrics": render_metrics_slide,
    "cta": render_cta_slide,
}


def render_all_slides() -> list[Path]:
    SLIDES_DIR.mkdir(parents=True, exist_ok=True)
    out: list[Path] = []
    total = len(SLIDES)
    for i, s in enumerate(SLIDES, start=1):
        renderer = RENDERERS[s.kind]
        img = renderer(s, i, total)
        p = SLIDES_DIR / f"slide_{i:02d}.png"
        img.save(p, "PNG", optimize=True)
        out.append(p)
        print(f"  rendered {p.name}")
    return out


def build_pdf(slide_paths: list[Path]) -> Path:
    imgs = [Image.open(p).convert("RGB") for p in slide_paths]
    imgs[0].save(DECK_PDF, save_all=True, append_images=imgs[1:], resolution=150)
    print(f"  wrote {DECK_PDF.name}")
    return DECK_PDF


def build_pptx() -> Path:
    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    def add_solid_bg(slide, rgb):
        bg = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, 0, 0, prs.slide_width, prs.slide_height)
        bg.line.fill.background()
        bg.fill.solid()
        bg.fill.fore_color.rgb = RGBColor(*rgb)
        bg.shadow.inherit = False

    def add_text(slide, text, *, x, y, w, h, size, bold=False, color=TEXT, mono=False, align_right=False):
        tb = slide.shapes.add_textbox(x, y, w, h)
        tf = tb.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = 0
        tf.margin_top = tf.margin_bottom = 0
        p = tf.paragraphs[0]
        if align_right:
            from pptx.enum.text import PP_ALIGN

            p.alignment = PP_ALIGN.RIGHT
        run = p.add_run()
        run.text = text
        f = run.font
        f.size = Pt(size)
        f.bold = bold
        f.name = "Menlo" if mono else "Helvetica Neue"
        f.color.rgb = RGBColor(*color)
        return tb

    for s in SLIDES:
        slide = prs.slides.add_slide(blank)
        add_solid_bg(slide, BG)

        accent = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.83), Inches(2.05), Inches(0.83), Inches(0.04))
        accent.line.fill.background()
        accent.fill.solid()
        accent.fill.fore_color.rgb = RGBColor(*EMERALD)

        if s.eyebrow:
            add_text(slide, s.eyebrow, x=Inches(0.83), y=Inches(0.55), w=Inches(8), h=Inches(0.4),
                     size=14, mono=True, color=MUTED)

        if s.kind == "title":
            add_text(slide, s.title, x=Inches(0.83), y=Inches(2.2), w=Inches(12), h=Inches(2),
                     size=80, bold=True, color=TEXT)
            add_text(slide, s.subtitle, x=Inches(0.83), y=Inches(4.0), w=Inches(12), h=Inches(1),
                     size=32, color=MUTED)
            add_text(slide, s.footer, x=Inches(0.83), y=Inches(6.4), w=Inches(12), h=Inches(0.6),
                     size=18, mono=True, color=EMERALD)

        elif s.kind == "bullets":
            add_text(slide, s.title, x=Inches(0.83), y=Inches(1.05), w=Inches(12), h=Inches(1.2),
                     size=44, bold=True, color=TEXT)
            tb = slide.shapes.add_textbox(Inches(0.83), Inches(2.6), Inches(11.7), Inches(4.5))
            tf = tb.text_frame
            tf.word_wrap = True
            for i, b in enumerate(s.bullets):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.space_after = Pt(14)
                run = p.add_run()
                run.text = "•  " + b
                f = run.font
                f.size = Pt(22)
                f.name = "Helvetica Neue"
                f.color.rgb = RGBColor(*TEXT)

        elif s.kind == "metrics":
            add_text(slide, s.title, x=Inches(0.83), y=Inches(1.05), w=Inches(12), h=Inches(1.2),
                     size=44, bold=True, color=TEXT)
            panel = slide.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(0.83), Inches(2.6),
                                           Inches(11.7), Inches(4.4))
            panel.line.color.rgb = RGBColor(*BORDER)
            panel.line.width = Pt(0.75)
            panel.fill.solid()
            panel.fill.fore_color.rgb = RGBColor(*PANEL)
            row_h = 4.4 / len(s.data)
            for i, (lbl, val) in enumerate(s.data):
                row_top = 2.6 + i * row_h
                add_text(slide, lbl, x=Inches(1.15), y=Inches(row_top + 0.2), w=Inches(7), h=Inches(0.6),
                         size=16, mono=True, color=MUTED)
                add_text(slide, val, x=Inches(7.0), y=Inches(row_top + 0.05), w=Inches(5.3), h=Inches(0.8),
                         size=28, bold=True, color=EMERALD, align_right=True)

        elif s.kind == "cta":
            add_text(slide, s.title, x=Inches(0.83), y=Inches(2.2), w=Inches(12), h=Inches(2.5),
                     size=120, bold=True, color=TEXT)
            add_text(slide, s.subtitle, x=Inches(0.83), y=Inches(4.6), w=Inches(12), h=Inches(0.8),
                     size=24, mono=True, color=EMERALD)
            add_text(slide, s.footer, x=Inches(0.83), y=Inches(6.4), w=Inches(12), h=Inches(0.6),
                     size=18, mono=True, color=MUTED)

    prs.save(DECK_PPTX)
    print(f"  wrote {DECK_PPTX.name}")
    return DECK_PPTX


def run(cmd: list[str], check: bool = True) -> subprocess.CompletedProcess[bytes]:
    return subprocess.run(cmd, check=check, capture_output=True)


def generate_narration() -> list[Path]:
    AUDIO_DIR.mkdir(parents=True, exist_ok=True)
    wavs: list[Path] = []
    for i, s in enumerate(SLIDES, start=1):
        aiff = AUDIO_DIR / f"slide_{i:02d}.aiff"
        wav = AUDIO_DIR / f"slide_{i:02d}.wav"
        run(["say", "-r", "175", "-o", str(aiff), s.narration])
        run(["afconvert", "-f", "WAVE", "-d", "LEI16@44100", str(aiff), str(wav)])
        wavs.append(wav)
        print(f"  narrated {wav.name}")
    return wavs


def audio_duration(path: Path) -> float:
    out = subprocess.check_output([
        "ffprobe", "-v", "error", "-show_entries", "format=duration",
        "-of", "default=noprint_wrappers=1:nokey=1", str(path)
    ])
    return float(out.decode().strip())


def build_video(slide_paths: list[Path], wav_paths: list[Path]) -> Path:
    assert len(slide_paths) == len(wav_paths)
    parts: list[Path] = []
    for i, (img, wav) in enumerate(zip(slide_paths, wav_paths), start=1):
        dur = audio_duration(wav) + 0.6
        out = AUDIO_DIR.parent / f"_part_{i:02d}.mp4"
        fade_out_start = max(dur - 0.4, 0.0)
        vf = f"fade=t=in:st=0:d=0.4,fade=t=out:st={fade_out_start:.2f}:d=0.4,format=yuv420p"
        af = f"adelay=200|200,apad=pad_dur=0.4,afade=t=in:st=0:d=0.25,afade=t=out:st={fade_out_start:.2f}:d=0.4"
        cmd = [
            "ffmpeg", "-y", "-loglevel", "error",
            "-loop", "1", "-t", f"{dur:.2f}", "-i", str(img),
            "-i", str(wav),
            "-vf", vf,
            "-af", af,
            "-r", "30",
            "-c:v", "libx264", "-tune", "stillimage", "-preset", "medium", "-crf", "20",
            "-c:a", "aac", "-b:a", "192k",
            "-shortest",
            "-pix_fmt", "yuv420p",
            str(out),
        ]
        run(cmd)
        parts.append(out)
        print(f"  built {out.name} ({dur:.1f}s)")

    concat_file = AUDIO_DIR.parent / "_concat.txt"
    concat_file.write_text("\n".join(f"file '{p.as_posix()}'" for p in parts) + "\n")
    run([
        "ffmpeg", "-y", "-loglevel", "error",
        "-f", "concat", "-safe", "0", "-i", str(concat_file),
        "-c:v", "libx264", "-preset", "medium", "-crf", "20",
        "-c:a", "aac", "-b:a", "192k",
        "-pix_fmt", "yuv420p", "-r", "30",
        str(VIDEO_MP4),
    ])
    for p in parts:
        p.unlink(missing_ok=True)
    concat_file.unlink(missing_ok=True)
    print(f"  wrote {VIDEO_MP4.name}")
    return VIDEO_MP4


def main() -> int:
    print("[1/5] Rendering slide images...")
    slides = render_all_slides()
    print("[2/5] Building PDF deck...")
    build_pdf(slides)
    print("[3/5] Building PPTX deck...")
    build_pptx()
    print("[4/5] Generating narration audio...")
    wavs = generate_narration()
    print("[5/5] Composing marketing video...")
    build_video(slides, wavs)

    print("\nArtifacts:")
    for p in [DECK_PPTX, DECK_PDF, VIDEO_MP4]:
        size_kb = p.stat().st_size / 1024
        print(f"  {p.relative_to(ROOT.parent)}  ({size_kb:,.0f} KB)")
    return 0


if __name__ == "__main__":
    sys.exit(main())
