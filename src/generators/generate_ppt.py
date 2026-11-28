"""
Generates the 10-slide Light-Mode PowerPoint deck (DMA_Pipeline_Presentation.pptx)
from src/assets/benchmark_results.json, with a clean cover/introduction on Slide 1,
zero lost project data, and natural spoken presenter notes on every slide.
"""
import json
import os
from PIL import Image
from pptx import Presentation
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.util import Inches, Pt

GEN_DIR = os.path.dirname(os.path.abspath(__file__))
SRC_DIR = os.path.dirname(GEN_DIR)
ROOT = os.path.dirname(SRC_DIR)
ASSETS = os.path.join(SRC_DIR, "assets")
JAIN_LOGO = os.path.join(ASSETS, "jain_logo.jpg")
BENCH_IMG = os.path.join(ASSETS, "benchmark_results.png")
ARCH_IMG = os.path.join(ASSETS, "architecture.png")
DATA_JSON = os.path.join(ASSETS, "benchmark_results.json")
OUT_PPT = os.path.join(ROOT, "DMA_Pipeline_Presentation.pptx")

with open(DATA_JSON, "r", encoding="utf-8") as f:
    DATA = json.load(f)

SPECS, PROTO, BENCH = DATA["specs"], DATA["live_prototype"], DATA["benchmarks"]
b512, b1024 = BENCH[5], BENCH[-1]

BG = RGBColor(0xF8, 0xFA, 0xFC)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
NAVY = RGBColor(0x0F, 0x2C, 0x59)
BORDER = RGBColor(0xCB, 0xD5, 0xE1)
TRAD = RGBColor(0xDC, 0x26, 0x26)
AMBER = RGBColor(0xD9, 0x77, 0x06)
MODERN = RGBColor(0x05, 0x96, 0x69)
ACCENT = RGBColor(0x25, 0x63, 0xEB)
CYAN = RGBColor(0x08, 0x91, 0xB2)
PURPLE = RGBColor(0x7C, 0x3A, 0xED)
TEXT = RGBColor(0x0F, 0x17, 0x2A)
MUTED = RGBColor(0x47, 0x55, 0x69)
SOFT_RED = RGBColor(0xFE, 0xF2, 0xF2)
SOFT_GRN = RGBColor(0xEC, 0xFD, 0xF5)
SOFT_BLU = RGBColor(0xEF, 0xF6, 0xFF)
SOFT_AMB = RGBColor(0xFF, 0xFB, 0xEB)

TOTAL_SLIDES = 10
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)
BLANK = prs.slide_layouts[6]


def new_slide(notes=""):
    """Create a widescreen 16:9 slide with light background and presenter notes."""
    s = prs.slides.add_slide(BLANK)
    s.background.fill.solid()
    s.background.fill.fore_color.rgb = BG
    if notes:
        s.notes_slide.notes_text_frame.text = notes
    return s


def rect(slide, l, t, w, h, fill=WHITE, line=None, line_w=1.2, shape_type=1):
    """Draw a sharp or rounded rectangle (shape_type=5 for rounded)."""
    shape = slide.shapes.add_shape(shape_type, Inches(l), Inches(t), Inches(w), Inches(h))
    shape.fill.solid()
    shape.fill.fore_color.rgb = fill
    if line:
        shape.line.color.rgb = line
        shape.line.width = Pt(line_w)
    else:
        shape.line.fill.background()
    return shape


def txt(slide, text, l, t, w, h, size=14, bold=False, color=TEXT,
        align=PP_ALIGN.LEFT, italic=False, font_name="Calibri", anchor=MSO_ANCHOR.TOP):
    """Add a positioned text box in inches."""
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.vertical_anchor = anchor
    tf.margin_left = tf.margin_right = Pt(3)
    tf.margin_top = tf.margin_bottom = Pt(2)
    p = tf.paragraphs[0]
    p.alignment = align
    r = p.add_run()
    r.text = text
    r.font.name, r.font.size, r.font.bold, r.font.italic, r.font.color.rgb = (
        font_name, Pt(size), bold, italic, color
    )
    return tb


def rich_points(slide, items, l, t, w, h, size=12, space_after=7, lead_color=NAVY):
    """Add neatly spaced paragraphs with a bold lead phrase and plain body text."""
    tb = slide.shapes.add_textbox(Inches(l), Inches(t), Inches(w), Inches(h))
    tf = tb.text_frame
    tf.word_wrap = True
    tf.margin_left = tf.margin_right = Pt(3)
    tf.margin_top = tf.margin_bottom = Pt(2)
    for idx, (lead, body) in enumerate(items):
        p = tf.paragraphs[0] if idx == 0 else tf.add_paragraph()
        p.space_after = Pt(space_after)
        p.alignment = PP_ALIGN.LEFT
        if lead:
            r1 = p.add_run()
            r1.text = lead + " "
            r1.font.name, r1.font.size, r1.font.bold, r1.font.color.rgb = (
                "Calibri", Pt(size), True, lead_color
            )
        r2 = p.add_run()
        r2.text = body
        r2.font.name, r2.font.size, r2.font.bold, r2.font.color.rgb = (
            "Calibri", Pt(size), False, TEXT
        )
    return tb


def badge(slide, label, l, t, w, h, fill, text_col=WHITE, size=10.5, border_col=None):
    """Draw a compact pill badge with centered bold label."""
    rect(slide, l, t, w, h, fill=fill, line=border_col, line_w=1.0, shape_type=5)
    txt(slide, label, l + 0.04, t, w - 0.08, h, size=size, bold=True, color=text_col,
        align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


def add_footer(slide, page_num):
    """Add the standard bottom project footer bar."""
    rect(slide, 0, 7.14, 13.333, 0.36, WHITE)
    rect(slide, 0, 7.13, 13.333, 0.015, BORDER)
    txt(slide, "COA Mini Project  |  GPU-Accelerated DMA Pipeline  |  Jain (Deemed-To-Be) University",
        0.45, 7.16, 9.2, 0.3, size=10, color=MUTED, anchor=MSO_ANCHOR.MIDDLE)
    txt(slide, f"Slide {page_num} of {TOTAL_SLIDES}", 10.6, 7.16, 2.28, 0.3,
        size=10, bold=True, color=ACCENT, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)


def add_header_footer(slide, page_num, title, subtitle="", accent=NAVY, section_tag=""):
    """Draw the unified top slide header bar, optional section pill, and footer."""
    rect(slide, 0, 0, 13.333, 1.30, WHITE)
    rect(slide, 0, 1.30, 13.333, 0.04, accent)
    title_w = 10.1 if section_tag else 12.4
    txt(slide, title, 0.45, 0.14, title_w, 0.58, size=23, bold=True, color=NAVY)
    if subtitle:
        txt(slide, subtitle, 0.45, 0.76, title_w, 0.42, size=12.5, color=MUTED, italic=True)
    if section_tag:
        badge(slide, section_tag, 10.72, 0.32, 2.16, 0.38, accent, WHITE, size=10)
    add_footer(slide, page_num)


def add_picture_fit(slide, img_path, box_l, box_t, box_w, box_h):
    """Insert an image centered inside the target box while keeping exact aspect ratio."""
    with Image.open(img_path) as im:
        iw, ih = im.size
    ratio = iw / ih
    if ratio > box_w / box_h:
        w, h = box_w, box_w / ratio
    else:
        h, w = box_h, box_h * ratio
    slide.shapes.add_picture(
        img_path, Inches(box_l + (box_w - w) / 2), Inches(box_t + (box_h - h) / 2), Inches(w), Inches(h)
    )


# ==============================================================================
# Slide 1: Cover & Project Introduction ONLY (Clean Title Slide, No Data Spoilers)
# ==============================================================================
s = new_slide(
    "Good morning everyone. Today our team, Aniket Kumar, Yug Saxena, and Samarth Raghunandan, "
    "guided by Prof. Geetha Rani K, is presenting our Computer Organization and Architecture mini project: "
    "GPU-Accelerated DMA Pipeline for Game Asset and AI Model Loading. "
    "First, here is our simple goal: we wanted to understand why modern games and AI models still freeze the CPU during loading even when DMA is active, "
    "and how sending compressed chunks straight to GPU memory fixes that issue."
)
rect(s, 0, 0, 13.333, 0.09, NAVY)
rect(s, 0.65, 0.28, 12.033, 1.04, WHITE, line=BORDER, line_w=1.2)
if os.path.exists(JAIN_LOGO):
    add_picture_fit(s, JAIN_LOGO, 4.30, 0.34, 4.733, 0.90)
badge(s, "COA MINI PROJECT", 0.90, 0.59, 2.55, 0.42, SOFT_BLU, ACCENT, size=10.5, border_col=ACCENT)
badge(s, "B.TECH CSE (GENERAL - 'E')", 9.88, 0.59, 2.55, 0.42, SOFT_BLU, NAVY, size=10, border_col=BORDER)

# Main Hero Introduction Card
rect(s, 0.65, 1.50, 12.033, 3.24, WHITE, line=BORDER, line_w=1.4)
rect(s, 0.65, 1.50, 0.10, 3.24, NAVY)
txt(s, "GPU-Accelerated DMA Pipeline", 0.95, 1.66, 11.43, 0.72, size=38, bold=True, color=NAVY, align=PP_ALIGN.CENTER)
txt(s, "for Game Asset and AI Model Loading", 0.95, 2.38, 11.43, 0.48, size=22, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)
rect(s, 2.20, 2.98, 8.933, 0.02, BORDER)
rect(s, 1.05, 3.16, 11.233, 1.36, SOFT_BLU, line=ACCENT, line_w=1.0, shape_type=5)
txt(s, "PROJECT INTRODUCTION", 1.25, 3.26, 10.83, 0.28, size=10.5, bold=True, color=ACCENT, align=PP_ALIGN.CENTER)
txt(s,
    "Even with DMA active, old loading still sends zipped files through System RAM and the CPU first.\n"
    "This project compares that old CPU path against DirectStorage GPU DMA using real math and tests.",
    1.25, 3.60, 10.83, 0.80, size=13, color=TEXT, align=PP_ALIGN.CENTER)

# Clean Submission Team & Guide Row
rect(s, 0.65, 4.94, 6.95, 1.96, WHITE, line=BORDER, line_w=1.2)
txt(s, "SUBMITTED BY (TEAM MEMBERS)", 0.90, 5.10, 6.45, 0.30, size=11, bold=True, color=ACCENT)
txt(s,
    "1. Aniket Kumar   (25BTRBT004)\n"
    "2. Yug Saxena   (25BTRPW106)\n"
    "3. Samarth Raghunandan   (25BTRPW080)",
    0.90, 5.48, 6.45, 1.24, size=13.5, bold=True, color=TEXT)

rect(s, 7.82, 4.94, 4.863, 1.96, SOFT_BLU, line=ACCENT, line_w=1.2)
txt(s, "GUIDED BY", 8.08, 5.10, 4.34, 0.30, size=11, bold=True, color=ACCENT)
txt(s, "Prof. Geetha Rani K", 8.08, 5.48, 4.34, 0.42, size=16.5, bold=True, color=NAVY)
txt(s, "Assistant Professor, Faculty of Engineering & Technology\nJain (Deemed-To-Be) University, Bengaluru",
    8.08, 5.96, 4.34, 0.72, size=11.5, color=MUTED)
add_footer(s, 1)


# ==============================================================================
# Slide 2: Why Loading Stalls Today & Simple Factory Analogy
# ==============================================================================
s = new_slide(
    "To make the problem easy to picture: imagine a fast delivery truck bringing locked zip boxes from the SSD. "
    "In the old setup, the manager, which is the CPU, still has to open every single box by hand in System RAM before passing textures to the GPU. "
    "Because one CPU core unpacks around 420 MB per second while an NVMe SSD brings 7,000 MB per second, the whole system waits in line. "
    "DirectStorage drops sealed boxes directly onto the GPU factory floor so thousands of cores unpack them all at once."
)
add_header_footer(s, 2, "Simple Analogy: Why Fast SSDs Still Give Loading Screens",
                  "One slow manager opening boxes vs thousands of GPU cores unpacking together", TRAD, "01 / IDEA")

rect(s, 0.45, 1.50, 6.05, 4.10, SOFT_RED, line=TRAD, line_w=1.4)
badge(s, "OLD WAY: CPU UNPACKS ALONE", 0.68, 1.66, 2.75, 0.38, TRAD, WHITE, size=10.5)
txt(s, "Fast SSD delivery, stuck on 1 CPU desk", 3.52, 1.66, 2.76, 0.38, size=10.5, color=TRAD, italic=True, anchor=MSO_ANCHOR.MIDDLE)
for idx, (step_n, step_t, step_d) in enumerate([
    ("STEP 1", "Fast SSD Truck (7,000 MB/s)", "Brings compressed zip boxes off NVMe storage quickly."),
    ("STEP 2", "Dumps Boxes in Lobby (System RAM)", "DMA drops compressed files into DDR4/DDR5 RAM."),
    ("STEP 3", "CPU Opens Boxes by Hand (420 MB/s)", "1-4 CPU cores hit 90-100% load unzipping every file."),
    ("STEP 4", "Carry Open Parts to GPU", "PCIe copies huge unpacked textures to GPU VRAM."),
]):
    y = 2.16 + idx * 0.69
    rect(s, 0.68, y, 5.59, 0.62, WHITE, line=BORDER, line_w=0.9)
    badge(s, step_n, 0.78, y + 0.13, 0.90, 0.36, SOFT_RED, TRAD, size=9.5, border_col=TRAD)
    txt(s, step_t, 1.78, y + 0.04, 4.35, 0.28, size=11.5, bold=True, color=NAVY)
    txt(s, step_d, 1.78, y + 0.32, 4.35, 0.27, size=10.5, color=MUTED)
txt(s, "Result: Long loading screens, frame stutters, and slow AI startup.",
    0.68, 5.02, 5.59, 0.44, size=12, bold=True, color=TRAD, anchor=MSO_ANCHOR.MIDDLE)

rect(s, 6.83, 1.50, 6.05, 4.10, SOFT_GRN, line=MODERN, line_w=1.4)
badge(s, "DIRECTSTORAGE: GPU TEAMWORK", 7.06, 1.66, 3.05, 0.38, MODERN, WHITE, size=10.5)
txt(s, "Boxes go straight to the GPU floor", 10.20, 1.66, 2.48, 0.38, size=10.5, color=MODERN, italic=True, anchor=MSO_ANCHOR.MIDDLE)
for idx, (step_n, step_t, step_d) in enumerate([
    ("STEP 1", "Fast SSD Truck (7,000 MB/s)", "Reads compressed 64 KB blocks asynchronously."),
    ("STEP 2", "Skip System RAM Staging", "DMA writes zipped blocks directly into GPU memory."),
    ("STEP 3", "Thousands of GPU Cores Unpack (10 GB/s)", "GPU compute shaders decode all 64 KB tiles in parallel."),
    ("STEP 4", "CPU Stays Free (~5% Load)", "CPU just writes tiny queue orders and runs game/AI logic."),
]):
    y = 2.16 + idx * 0.69
    rect(s, 7.06, y, 5.59, 0.62, WHITE, line=BORDER, line_w=0.9)
    badge(s, step_n, 7.16, y + 0.13, 0.90, 0.36, SOFT_GRN, MODERN, size=9.5, border_col=MODERN)
    txt(s, step_t, 8.16, y + 0.04, 4.35, 0.28, size=11.5, bold=True, color=NAVY)
    txt(s, step_d, 8.16, y + 0.32, 4.35, 0.27, size=10.5, color=MUTED)
txt(s, "Result: Near-instant scene loading and 97% less CPU waiting.",
    7.06, 5.02, 5.59, 0.44, size=12, bold=True, color=MODERN, anchor=MSO_ANCHOR.MIDDLE)

for i, (tag, desc, col) in enumerate([
    ("100+ GB Games", "Files stay packed 3x-6x on disk; open-world games stutter when CPU unpacks mid-frame.", ACCENT),
    ("140 GB AI Weights", "LLaMA-70B style models take minutes to start when forced through CPU decompression.", PURPLE),
    ("NVMe Gap", "SSDs jumped from 550 MB/s (SATA) to 7,000+ MB/s (Gen4), leaving CPU cores behind.", AMBER),
]):
    xl = 0.45 + i * 4.21
    rect(s, xl, 5.76, 4.01, 1.18, WHITE, line=BORDER)
    rect(s, xl, 5.76, 4.01, 0.06, col)
    txt(s, tag, xl + 0.16, 5.88, 3.69, 0.32, size=12.5, bold=True, color=col)
    txt(s, desc, xl + 0.16, 6.22, 3.69, 0.64, size=11, color=TEXT)


# ==============================================================================
# Slide 3: COA Basics - DMA Handshake, 4 RAM Passes (2.61x) & Hardware Shift
# ==============================================================================
s = new_slide(
    "Here is how this ties into our COA syllabus. Regular DMA uses BREQ and BGNT signals to copy bytes without CPU loops, "
    "using a 64-byte descriptor with Source LBA, Destination Address, and Byte Count. "
    "The problem is that traditional loading still touches System RAM four separate times per asset, totaling 2.61 times the file size. "
    "At the bottom you see the hardware shift: NVMe queue depth grows from 1-2 blocking reads to 128+ async commands aimed directly at GPU PCIe BAR1."
)
add_header_footer(s, 3, "COA Concepts: DMA Arbitration, 4 RAM Passes and Hardware Shift",
                  "Why regular DMA touches Host RAM four times (2.61x traffic) vs direct-to-GPU BAR1", ACCENT, "02 / COA CONCEPTS")

rect(s, 0.45, 1.48, 5.85, 4.40, WHITE, line=ACCENT, line_w=1.4)
txt(s, "How the DMA Controller Works", 0.68, 1.58, 5.39, 0.36, size=15.5, bold=True, color=NAVY)
for idx, (num, title, body) in enumerate([
    ("01", "Skip Programmed I/O Loops", "PIO forces the CPU to copy every word; DMA moves raw blocks cleanly."),
    ("02", "CPU Writes 64-Byte Job Ticket", "Sets Source LBA on SSD, Destination Address, and Byte Count."),
    ("03", "Bus Signals (BREQ / BGNT)", "DMA requests PCIe bus (BREQ), gets grant (BGNT), sends 64 KB blocks."),
    ("04", "Why CPU Still Gets Stuck", "Regular DMA drops zipped files in RAM; CPU must wake up to unzip."),
]):
    py = 2.02 + idx * 0.94
    rect(s, 0.68, py, 5.39, 0.86, BG, line=BORDER, line_w=0.9)
    badge(s, num, 0.80, py + 0.21, 0.54, 0.44, ACCENT, WHITE, size=11)
    txt(s, title, 1.46, py + 0.06, 4.48, 0.28, size=12, bold=True, color=NAVY)
    txt(s, body, 1.46, py + 0.36, 4.48, 0.46, size=10.5, color=MUTED)

rect(s, 6.52, 1.48, 6.36, 4.40, SOFT_RED, line=TRAD, line_w=1.4)
txt(s, "4 System RAM Hits per File (2.61x Traffic)", 6.75, 1.58, 5.90, 0.36, size=15.5, bold=True, color=TRAD)
for i, (pass_n, rw, desc, weight) in enumerate([
    ("Pass 1", "WRITE", "NVMe DMA writes compressed bytes into Host RAM", "0.30x"),
    ("Pass 2", "READ", "CPU reads compressed bytes into L1/L2/L3 cache", "0.30x"),
    ("Pass 3", "WRITE", "CPU writes full 1.0x unpacked bytes back to RAM", "1.00x"),
    ("Pass 4", "READ", "PCIe DMA reads unpacked bytes out to GPU VRAM", "1.00x"),
]):
    py = 2.02 + i * 0.78
    rect(s, 6.75, py, 5.90, 0.70, WHITE, line=BORDER, line_w=0.9)
    badge(s, pass_n, 6.86, py + 0.16, 0.84, 0.38, SOFT_RED, TRAD, size=9.5, border_col=TRAD)
    badge(s, rw, 7.78, py + 0.16, 0.76, 0.38, WHITE, NAVY, size=9.5, border_col=BORDER)
    txt(s, desc, 8.64, py + 0.04, 3.08, 0.62, size=11, color=TEXT, anchor=MSO_ANCHOR.MIDDLE)
    badge(s, weight, 11.82, py + 0.16, 0.72, 0.38, NAVY, WHITE, size=10)

rect(s, 6.75, 5.18, 5.90, 0.58, SOFT_GRN, line=MODERN, line_w=1.3)
txt(s, "Math: 0.30 + 0.30 + 1.00 + 1.00 = 2.61x Host RAM  |  DirectStorage = 0 Staging Passes",
    6.88, 5.20, 5.64, 0.54, size=11, bold=True, color=MODERN, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

# Bottom Hardware Comparison Strip (Preserves all Hardware Comparison table specs cleanly)
for i, (hdr, old_v, new_v, col) in enumerate([
    ("DMA TARGET ADDRESS", "Old: Host RAM (DDR4/DDR5)", "New: GPU VRAM (PCIe BAR1)", CYAN),
    ("NVMe QUEUE DEPTH", "Old: 1 to 2 (Blocking)", "New: 128+ (Async Ring)", ACCENT),
    ("UNPACKING ENGINE", "Old: 1 to 4 CPU Cores", "New: GPU Compute Shaders", MODERN),
    ("HOST CPU OVERHEAD", "Old: 90% to 100% Spike", "New: ~5% (Setup Only)", NAVY),
]):
    xl = 0.45 + i * 3.145
    rect(s, xl, 5.98, 2.99, 1.02, WHITE, line=col, line_w=1.2)
    txt(s, hdr, xl + 0.12, 6.04, 2.75, 0.26, size=9.5, bold=True, color=col)
    txt(s, old_v, xl + 0.12, 6.32, 2.75, 0.28, size=10.5, color=TRAD)
    txt(s, new_v, xl + 0.12, 6.62, 2.75, 0.30, size=10.5, bold=True, color=MODERN)


# ==============================================================================
# Slide 4: Architecture Diagram & Captured Live 64-Byte DMA Trace
# ==============================================================================
s = new_slide(
    "This slide shows both paths drawn side by side, plus the real DMA descriptors captured when we run src/simulation.py. "
    "Look at the top path in the diagram: compressed blocks hit System RAM, pause for CPU decompression, and travel over PCIe again. "
    "Look at the captured descriptors right below the diagram: the old target is RAM:0x10000000, while DirectStorage targets GPU_BAR1:0x80000000 directly."
)
add_header_footer(s, 4, "Pipeline Architecture and Live Captured DMA Descriptors",
                  "Side-by-side data flow diagram paired with real 64-byte descriptors from src/simulation.py", CYAN, "03 / ARCHITECTURE")

rect(s, 0.45, 1.44, 12.43, 4.06, WHITE, line=BORDER, line_w=1.2)
add_picture_fit(s, ARCH_IMG, 0.55, 1.48, 12.23, 3.98)

rect(s, 0.45, 5.60, 12.43, 1.42, SOFT_BLU, line=ACCENT, line_w=1.3)
badge(s, "LIVE TRACE", 0.65, 5.70, 1.38, 0.32, NAVY, WHITE, size=9.5)
txt(s, "Captured 64-Byte DMA Descriptors from src/simulation.py (Block #0, 64 KB Tile)",
    2.14, 5.70, 10.5, 0.32, size=12, bold=True, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
st, sm = PROTO["sample_trad_descriptor"], PROTO["sample_mod_descriptor"]
rect(s, 0.65, 6.08, 12.03, 0.40, SOFT_RED, line=TRAD, line_w=0.9)
txt(s, f"Traditional   | src={st['src_lba']} -> dst={st['dst_addr']} | len={st['length_bytes']} B | {st['bus_path']}",
    0.80, 6.08, 11.73, 0.40, size=11, bold=True, color=TRAD, font_name="Consolas", anchor=MSO_ANCHOR.MIDDLE)
rect(s, 0.65, 6.54, 12.03, 0.40, SOFT_GRN, line=MODERN, line_w=0.9)
txt(s, f"DirectStorage | src={sm['src_lba']} -> dst={sm['dst_addr']} | len={sm['length_bytes']} B | {sm['bus_path']}",
    0.80, 6.54, 11.73, 0.40, size=11, bold=True, color=MODERN, font_name="Consolas", anchor=MSO_ANCHOR.MIDDLE)


# ==============================================================================
# Slide 5: Math Model, Why 64 KB Blocks Matter & 512 MiB Proof
# ==============================================================================
raw512_mb = (512 * 1024 * 1024) / 1e6
comp512_mb = raw512_mb / SPECS["compression_ratio"]
s = new_slide(
    f"Our timing model needs only simple division: Time equals Data Size divided by Speed. "
    f"On the left you see our hardware specs, why files must be split into independent 64 KB GDeflate blocks so GPU threads decode in parallel, "
    f"and both simple formulas. On the right, plugging in a 512 MiB file shows the CPU spends {b512['trad_1c']['decomp_ms']:,.1f} ms unpacking, which is 97 percent of the total time, "
    f"whereas DirectStorage finishes in {b512['modern_gpu']['total_ms']:.1f} ms, {b512['modern_gpu']['speedup_vs_1c']:.1f} times faster."
)
add_header_footer(s, 5, "Simple Math Formulas, 64 KB Blocks and 512 MiB Calculator Proof",
                  "Left: Model equations and why 64 KB tiles matter  |  Right: Exact step-by-step 512 MiB check", PURPLE, "04 / MATH & PROOF")

# Left Column: Specs + Why 64 KB + Equations
rect(s, 0.45, 1.46, 5.55, 1.12, WHITE, line=BORDER, line_w=1.1)
txt(s, "Hardware Specs Modeled", 0.64, 1.54, 5.17, 0.28, size=12.5, bold=True, color=NAVY)
txt(s,
    f"NVMe Gen4 SSD: {SPECS['nvme_gbps']} GB/s   |   PCIe 4.0 x16: {int(SPECS['pcie_gbps'])} GB/s\n"
    f"CPU Unpack: {int(SPECS['cpu_1c_mbps'])} MB/s (1C) / {int(SPECS['cpu_4c_mbps'])} MB/s (4C)\n"
    f"GPU Decode: {SPECS['gpu_gbps']} GB/s   |   Compression: {SPECS['compression_ratio']}x   |   Setup: {SPECS['dma_meta_ms']} ms",
    0.64, 1.84, 5.17, 0.68, size=10.5, color=TEXT)

rect(s, 0.45, 2.70, 5.55, 1.84, SOFT_GRN, line=MODERN, line_w=1.3)
txt(s, "Why Split Into 64 KB GDeflate Blocks?", 0.64, 2.80, 5.17, 0.30, size=13, bold=True, color=MODERN)
rich_points(s, [
    ("Standard .zip problem:", "Each byte relies on prior bytes, forcing 1 serial CPU thread."),
    ("64 KB block solution:", "Resetting every 64 KB makes blocks independent so GPU shader cores decode together."),
], 0.64, 3.16, 5.17, 1.28, size=11.5, space_after=7, lead_color=MODERN)

rect(s, 0.45, 4.66, 5.55, 2.34, WHITE, line=ACCENT, line_w=1.3)
txt(s, "Equations (Time = Size / Speed)", 0.64, 4.76, 5.17, 0.30, size=13, bold=True, color=NAVY)
txt(s,
    "Raw  = Size_MB * 1024 * 1024\n"
    "Comp = Raw / 3.3\n\n"
    "T_trad   = Comp/7G + Raw/CPU + Raw/32G\n"
    "T_direct = Comp/7G + Raw/10G + 0.5 ms",
    0.64, 5.16, 5.17, 1.72, size=11.5, bold=True, color=TEXT, font_name="Consolas")

# Right Column: 512 MiB Worked Example
rect(s, 6.22, 1.46, 6.66, 0.44, NAVY)
txt(s, f"Worked Proof: 512 MiB ({raw512_mb:.2f} MB -> {comp512_mb:.2f} MB on Disk)",
    6.35, 1.48, 6.40, 0.40, size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)

rect(s, 6.22, 2.02, 6.66, 2.42, SOFT_RED, line=TRAD, line_w=1.4)
txt(s, f"Traditional CPU (1-Core @ {int(SPECS['cpu_1c_mbps'])} MB/s)", 6.42, 2.12, 4.30, 0.32, size=13, bold=True, color=TRAD)
txt(s,
    f"1. SSD->RAM  = {comp512_mb:.2f}/7.0 = {b512['trad_1c']['dma_ms']:6.1f} ms\n"
    f"2. CPU Unpack= {raw512_mb:.2f}/420 = {b512['trad_1c']['decomp_ms']:6.1f} ms\n"
    f"3. RAM->GPU  = {raw512_mb:.2f}/32  = {b512['trad_1c']['pcie_ms']:6.1f} ms\n"
    f"4-Core CPU (@1.6 GB/s) = {b512['trad_4c']['total_ms']:.1f} ms",
    6.42, 2.52, 4.36, 1.78, size=11, color=TEXT, font_name="Consolas")
rect(s, 10.82, 2.18, 1.88, 2.10, WHITE, line=TRAD, line_w=1.4)
txt(s, "TOTAL (1-CORE)", 10.88, 2.40, 1.76, 0.30, size=10, bold=True, color=TRAD, align=PP_ALIGN.CENTER)
txt(s, f"{b512['trad_1c']['total_ms']:,.1f} ms", 10.86, 2.86, 1.80, 0.56, size=18, bold=True, color=TRAD, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
txt(s, "97% CPU Wait", 10.88, 3.62, 1.76, 0.40, size=10.5, bold=True, color=MUTED, align=PP_ALIGN.CENTER)

rect(s, 6.22, 4.58, 6.66, 2.42, SOFT_GRN, line=MODERN, line_w=1.4)
txt(s, f"DirectStorage GPU (Shaders @ {int(SPECS['gpu_gbps'])} GB/s)", 6.42, 4.68, 4.30, 0.32, size=13, bold=True, color=MODERN)
txt(s,
    f"1. SSD->GPU  = {comp512_mb:.2f}/7.0 = {b512['modern_gpu']['dma_ms']:6.1f} ms\n"
    f"2. GPU Decode= {raw512_mb:.2f}/10  = {b512['modern_gpu']['decomp_ms']:6.1f} ms\n"
    f"3. Queue Sync              = {b512['modern_gpu']['meta_ms']:6.1f} ms\n"
    f"Hits near-max NVMe Gen4 SSD bandwidth!",
    6.42, 5.08, 4.36, 1.78, size=11, color=TEXT, font_name="Consolas")
rect(s, 10.82, 4.74, 1.88, 2.10, WHITE, line=MODERN, line_w=1.4)
txt(s, "TOTAL (GPU)", 10.88, 4.94, 1.76, 0.30, size=10, bold=True, color=MODERN, align=PP_ALIGN.CENTER)
txt(s, f"{b512['modern_gpu']['total_ms']:.1f} ms", 10.86, 5.38, 1.80, 0.54, size=19, bold=True, color=MODERN, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
txt(s, f"{b512['modern_gpu']['speedup_vs_1c']:.1f}x vs 1-Core\n{b512['modern_gpu']['speedup_vs_4c']:.1f}x vs 4-Core",
    10.88, 6.08, 1.76, 0.58, size=10, bold=True, color=MODERN, align=PP_ALIGN.CENTER)


# ==============================================================================
# Slide 6: Working Prototypes (Python + Live Browser Simulator)
# ==============================================================================
s = new_slide(
    "This project runs as real working software offline. First, src/simulation.py creates an 8 MB asset split into 128 blocks of 64 KB, "
    "compresses them with real zlib to 2.72x smaller, cuts RAM traffic from 21.88 MB down to 8.0 KB, and proves bit-exact output with SHA-256. "
    "Second, DMA_Pipeline_Website.html works inside any browser to show live animations, slider tuning, and a live Chrome or Edge byte test."
)
add_header_footer(s, 6, "Working Prototypes: Python Simulator and Offline Website",
                  "Real zlib block compression, SHA-256 checksum parity, and live browser controls", MODERN, "05 / PROTOTYPES")

rect(s, 0.45, 1.50, 6.08, 5.44, WHITE, line=MODERN, line_w=1.4)
badge(s, "BACKEND / PYTHON", 0.68, 1.66, 2.00, 0.36, MODERN, WHITE, size=10)
txt(s, "src/simulation.py", 2.80, 1.66, 3.50, 0.36, size=15, bold=True, color=NAVY, font_name="Consolas", anchor=MSO_ANCHOR.MIDDLE)
for idx, (k, v, c) in enumerate([
    ("Test Workload", f"{PROTO['asset_size_mb']} MB asset split into {PROTO['total_blocks']} blocks ({PROTO['block_size_kb']} KB each)", TEXT),
    ("Real zlib Ratio", f"Shrinks to {PROTO['compressed_bytes']/1024:.1f} KB ({PROTO['actual_compression_ratio']}x compression)", ACCENT),
    ("Host RAM Traffic", f"{PROTO['dram_trad_mb']} MB (Old Way)  vs  {PROTO['dram_mod_kb']} KB (DirectStorage)", MODERN),
    ("SHA-256 Verify", "PASSED (100% bit-exact byte match confirmed)", MODERN),
]):
    ry = 2.18 + idx * 0.86
    rect(s, 0.68, ry, 5.62, 0.74, BG, line=BORDER, line_w=0.9)
    txt(s, k, 0.84, ry + 0.06, 5.30, 0.26, size=11, bold=True, color=MUTED)
    txt(s, v, 0.84, ry + 0.34, 5.30, 0.34, size=12, bold=True, color=c)
rect(s, 0.68, 5.66, 5.62, 1.08, SOFT_GRN, line=MODERN, line_w=1.0)
txt(s, f"Verified SHA-256 Digest:\n{PROTO['original_sha256']}",
    0.84, 5.74, 5.30, 0.92, size=10.5, bold=True, color=MODERN, font_name="Consolas", anchor=MSO_ANCHOR.MIDDLE)

rect(s, 6.80, 1.50, 6.08, 5.44, WHITE, line=ACCENT, line_w=1.4)
badge(s, "INTERACTIVE DEMO", 7.03, 1.66, 2.05, 0.36, ACCENT, WHITE, size=10)
txt(s, "DMA_Pipeline_Website.html", 9.18, 1.66, 3.55, 0.36, size=14, bold=True, color=NAVY, font_name="Consolas", anchor=MSO_ANCHOR.MIDDLE)
for idx, (k, v, c) in enumerate([
    ("Live Packet Flow", "Watch packets bypass System RAM while Old CPU drops to 18-35 FPS", TEXT),
    ("Interactive Sliders", "Test sizes (16 MB to 4 GB), SSD speed, CPU cores, and GPU rate", ACCENT),
    ("Browser Byte Check", "Runs live 8 MB Deflate + SHA-256 verification inside Chrome or Edge", CYAN),
    ("Offline Viva Mode", "Works without internet or Python, plus Light / Dark theme toggle", NAVY),
]):
    ry = 2.18 + idx * 0.86
    rect(s, 7.03, ry, 5.62, 0.74, BG, line=BORDER, line_w=0.9)
    txt(s, k, 7.19, ry + 0.06, 5.30, 0.26, size=11, bold=True, color=MUTED)
    txt(s, v, 7.19, ry + 0.34, 5.30, 0.36, size=11.5, bold=True, color=c)
rect(s, 7.03, 5.66, 5.62, 1.08, SOFT_BLU, line=ACCENT, line_w=1.0)
txt(s, "Tip for Viva: Double-click DMA_Pipeline_Website.html and click 'Live Byte Check' to prove bit-exact SHA-256 matching live!",
    7.19, 5.74, 5.30, 0.92, size=11.5, bold=True, color=ACCENT, anchor=MSO_ANCHOR.MIDDLE)


# ==============================================================================
# Slide 7: Benchmark Charts (16 MB to 1 GB)
# ==============================================================================
s = new_slide(
    f"Here are all four benchmark charts plotted from 16 MB to 1 GB. "
    f"Top-left shows load time shrinking dramatically at every size. Top-right zooms into 512 MB so the tall red CPU wait bar disappears. "
    f"Bottom-left shows speedup reaching {b1024['modern_gpu']['speedup_vs_1c']:.1f}x over 1-core and {b1024['modern_gpu']['speedup_vs_4c']:.1f}x over 4-core CPU. "
    f"Bottom-right proves CPU utilization and RAM staging drop to near zero."
)
add_header_footer(s, 7, "Benchmark Charts (16 MB to 1 GB Asset Sweep)",
                  "Load time, stage breakdown, GPU speedup, and CPU / Host RAM relief generated by src/simulation.py", MODERN, "06 / CHARTS")
rect(s, 0.35, 1.44, 12.633, 5.54, WHITE, line=BORDER, line_w=1.2)
add_picture_fit(s, BENCH_IMG, 0.45, 1.48, 12.433, 5.46)


# ==============================================================================
# Slide 8: Complete Benchmark Results Table (16 MB to 1 GB)
# ==============================================================================
s = new_slide(
    f"This table lists the exact numbers from benchmark_results.json across all seven asset sizes. "
    f"At 1 GB, load time drops from {b1024['trad_1c']['total_ms']:,.1f} ms on 1-core CPU down to {b1024['modern_gpu']['total_ms']:.1f} ms with DirectStorage, giving "
    f"{b1024['modern_gpu']['speedup_vs_1c']:.1f}x faster, while Host RAM traffic drops from {b1024['trad_1c']['dram_traffic_mb']/1024:.2f} GB to {b1024['modern_gpu']['dram_traffic_mb']:.2f} MB."
)
add_header_footer(s, 8, "Full Benchmark Results Table (16 MB to 1 GB)",
                  f"NVMe {SPECS['nvme_gbps']} GB/s  |  PCIe {int(SPECS['pcie_gbps'])} GB/s  |  "
                  f"CPU {int(SPECS['cpu_1c_mbps'])}/{int(SPECS['cpu_4c_mbps'])} MB/s  |  GPU {SPECS['gpu_gbps']} GB/s",
                  ACCENT, "07 / DATA TABLE")

cols = ["Asset Size", "1-Core CPU", "4-Core CPU", "DirectStorage", "vs 1-Core", "vs 4-Core", "Host RAM Traffic"]
cw = [1.95, 1.55, 1.55, 1.65, 1.45, 1.45, 2.83]
x = 0.45
rect(s, 0.45, 1.54, 12.43, 0.54, NAVY)
for w, cname in zip(cw, cols):
    txt(s, cname, x + 0.05, 1.58, w - 0.1, 0.46, size=12, bold=True, color=WHITE, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
    x += w

for ri, row_d in enumerate(BENCH):
    ry = 2.14 + ri * 0.59
    rect(s, 0.45, ry, 12.43, 0.54, WHITE if ri % 2 == 0 else BG, line=BORDER, line_w=0.7)
    t1, t4, mg = row_d["trad_1c"], row_d["trad_4c"], row_d["modern_gpu"]
    dram_t = f"{t1['dram_traffic_mb']:.0f} MB" if t1["dram_traffic_mb"] < 1024 else f"{t1['dram_traffic_mb']/1024:.2f} GB"
    lbl = f"{row_d['size_mb']} MB" if row_d["size_mb"] < 1024 else "1 GB (1024 MB)"
    vals = [
        (lbl, NAVY, True),
        (f"{t1['total_ms']:.1f} ms", TRAD, False),
        (f"{t4['total_ms']:.1f} ms", AMBER, False),
        (f"{mg['total_ms']:.1f} ms", MODERN, True),
        (f"{mg['speedup_vs_1c']:.1f}x", MODERN, True),
        (f"{mg['speedup_vs_4c']:.1f}x", ACCENT, True),
        (f"{dram_t} -> {mg['dram_traffic_mb']:.2f} MB", PURPLE, False),
    ]
    x = 0.45
    for w, (val, col, bld) in zip(cw, vals):
        txt(s, val, x + 0.05, ry + 0.04, w - 0.1, 0.46, size=12, bold=bld, color=col, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)
        x += w

rect(s, 0.45, 6.34, 12.43, 0.60, SOFT_GRN, line=MODERN, line_w=1.2)
txt(s, f"Key Observation at 1 GB: Load time drops {b1024['modern_gpu']['speedup_vs_1c']:.1f}x ({b1024['trad_1c']['total_ms']:,.1f} ms -> {b1024['modern_gpu']['total_ms']:.1f} ms) "
       f"while Host RAM traffic falls from {b1024['trad_1c']['dram_traffic_mb']/1024:.2f} GB to {b1024['modern_gpu']['dram_traffic_mb']:.2f} MB.",
    0.65, 6.36, 12.03, 0.56, size=12, bold=True, color=MODERN, align=PP_ALIGN.CENTER, anchor=MSO_ANCHOR.MIDDLE)


# ==============================================================================
# Slide 9: Real-World Deployments and Honest Limits
# ==============================================================================
s = new_slide(
    "In real products, DirectStorage and GPUDirect Storage are already in daily use. "
    "PC games like Forspoken and Ratchet and Clank stream scenes in 1 to 2 seconds, PS5 uses a 5.5 GB/s SSD with Kraken hardware, "
    "and AI servers load 140 GB models in 14 to 22 seconds instead of over five minutes. "
    "Our honest trade-offs: you need a Gen4 NVMe SSD, 64 KB repacking grows files slightly by 2 to 5 percent, and tiny files under 4 MB need bundling."
)
add_header_footer(s, 9, "Where DirectStorage Works Today and Its Real Limits",
                  "Practical PC game, console, and AI model deployments alongside hardware requirements", MODERN, "08 / APPLICATIONS")

rect(s, 0.45, 1.50, 6.08, 5.44, WHITE, line=ACCENT, line_w=1.4)
badge(s, "REAL DEPLOYMENTS", 0.68, 1.66, 2.15, 0.36, ACCENT, WHITE, size=10.5)
for idx, (tag, title, body) in enumerate([
    ("PC GAMES", "Forspoken & Ratchet & Clank",
     "Horizon Forbidden West and PC DirectStorage titles load scene textures in ~1-2 s with zero CPU hitching."),
    ("CONSOLES", "PlayStation 5 Kraken Chip",
     "Pairs a 5.5 GB/s custom NVMe SSD with a dedicated hardware Kraken block so levels stream smoothly."),
    ("AI SERVING", "LLaMA-70B Weights (140 GB)",
     "Cuts cold startup from ~333 s (420 MB/s CPU) to ~14-22 s (10 GB/s GPU DMA via GPUDirect)."),
]):
    py = 2.18 + idx * 1.54
    rect(s, 0.68, py, 5.62, 1.36, SOFT_BLU, line=BORDER, line_w=1.0)
    badge(s, tag, 0.84, py + 0.14, 1.25, 0.34, NAVY, WHITE, size=9.5)
    txt(s, title, 2.22, py + 0.14, 3.92, 0.34, size=13, bold=True, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, body, 0.84, py + 0.58, 5.30, 0.68, size=11.5, color=TEXT)

rect(s, 6.80, 1.50, 6.08, 5.44, WHITE, line=AMBER, line_w=1.4)
badge(s, "HONEST TRADE-OFFS", 7.03, 1.66, 2.15, 0.36, AMBER, WHITE, size=10.5)
for idx, (tag, title, body) in enumerate([
    ("HARDWARE", "Needs Gen4 NVMe + DX12 GPU",
     "Older SATA SSDs cap near 550 MB/s and bottleneck before Windows 11 DirectStorage / Linux GPUDirect helps."),
    ("FORMAT", "64 KB GDeflate Repack Cost",
     "Resetting compression dictionaries every 64 KB grows file sizes slightly by ~2-5% vs solid archives."),
    ("TINY FILES", "Less Benefit Under 4 MB",
     "Fixed ~0.5 ms queue setup outweighs small reads unless developers bundle tiny files into larger packs."),
]):
    py = 2.18 + idx * 1.54
    rect(s, 7.03, py, 5.62, 1.36, SOFT_AMB, line=BORDER, line_w=1.0)
    badge(s, tag, 7.19, py + 0.14, 1.25, 0.34, AMBER, WHITE, size=9.5)
    txt(s, title, 8.57, py + 0.14, 3.92, 0.34, size=13, bold=True, color=NAVY, anchor=MSO_ANCHOR.MIDDLE)
    txt(s, body, 7.19, py + 0.58, 5.30, 0.68, size=11.5, color=TEXT)


# ==============================================================================
# Slide 10: Viva Q&A Cheat Sheet and Final Conclusion
# ==============================================================================
s = new_slide(
    f"Finally, here are quick viva answers to the three questions panels ask most often: "
    f"normal DMA stops in RAM so the CPU must unpack, 64 KB blocks let GPU threads decode in parallel, and four RAM passes add up to 2.61x traffic. "
    f"To wrap up, DirectStorage reaches {b1024['modern_gpu']['speedup_vs_1c']:.1f}x faster 1 GB loading ({b1024['modern_gpu']['speedup_vs_4c']:.1f}x vs 4-core CPU), "
    f"cuts CPU load to ~5 percent, saves {b1024['trad_1c']['dram_traffic_mb']/1024:.2f} GB of RAM traffic, and passes SHA-256 verification cleanly. Thank you!"
)
add_header_footer(s, 10, "Viva Q&A Cheat Sheet and Final Conclusion",
                  "Quick oral answers for viva questions plus verified summary takeaways", NAVY, "09 / VIVA & END")

qa_list = [
    ("Q1", "Why doesn't normal DMA already stop CPU spikes?",
     "Normal DMA only moves compressed bytes from SSD to System RAM. The CPU still wakes up to unzip every block before GPU upload."),
    ("Q2", "Why break assets into 64 KB blocks instead of one zip file?",
     "One zip file relies on prior bytes, trapping decoding on 1 CPU thread. Independent 64 KB GDeflate blocks run in parallel across GPU shaders."),
    ("Q3", "How do you get 4 System RAM hits (2.61x traffic)?",
     "SSD writes comp (0.30x) + CPU reads comp (0.30x) + CPU writes raw (1.0x) + PCIe reads raw (1.0x) = 2.61x. DirectStorage writes straight to GPU BAR1."),
]
for i, (qbadge, q, a) in enumerate(qa_list):
    qy = 1.50 + i * 1.12
    rect(s, 0.45, qy, 12.43, 0.98, WHITE, line=BORDER, line_w=1.1)
    badge(s, qbadge, 0.62, qy + 0.25, 0.64, 0.48, NAVY, WHITE, size=12)
    txt(s, q, 1.40, qy + 0.08, 11.30, 0.34, size=13, bold=True, color=NAVY)
    txt(s, a, 1.40, qy + 0.44, 11.30, 0.46, size=12, color=TEXT)

rect(s, 0.45, 4.94, 12.43, 1.98, SOFT_GRN, line=MODERN, line_w=1.6)
badge(s, "FINAL CONCLUSION", 0.68, 5.08, 2.25, 0.36, MODERN, WHITE, size=10.5)
txt(s, "Thank You! Ready for Live Demo & Questions", 8.40, 5.08, 4.25, 0.36,
    size=12.5, bold=True, color=MODERN, align=PP_ALIGN.RIGHT, anchor=MSO_ANCHOR.MIDDLE)
rich_points(s, [
    (f"{b1024['modern_gpu']['speedup_vs_1c']:.1f}x Speedup:",
     f"1 GB loads in {b1024['modern_gpu']['total_ms']:.1f} ms vs {b1024['trad_1c']['total_ms']:,.1f} ms (1-Core) and {b1024['trad_4c']['total_ms']:.1f} ms (4-Core)."),
    ("RAM & CPU Savings:",
     f"Saves {b1024['trad_1c']['dram_traffic_mb']/1024:.2f} GB of host RAM traffic at 1 GB while keeping CPU load near ~5%."),
    ("Verified Code:",
     f"Both {PROTO['asset_size_mb']} MB Python and browser tests pass SHA-256 bit-exact reconstruction cleanly."),
], 0.68, 5.56, 12.00, 1.28, size=12.5, space_after=6, lead_color=MODERN)

prs.save(OUT_PPT)
print(f"[OK] Presentation saved -> {OUT_PPT} ({len(prs.slides)} slides)")
