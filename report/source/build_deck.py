"""Build the presentation (.pptx) and a PNG preview of every slide from one description."""

import os
import sys
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
from PIL import Image, ImageDraw, ImageFont
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_LEGEND_POSITION
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, PP_ALIGN
from pptx.util import Emu, Inches, Pt

ROOT = Path(sys.argv[1])  # image_project
OUT = Path(sys.argv[2])  # .pptx
PREVIEW = Path(sys.argv[3])  # folder for PNG previews
DIAGRAM = Path(sys.argv[4])
ASSETS = Path(__file__).parent
EXP = ROOT / "experiments"
FONTS = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts"

W, H = 13.333, 7.5
DARK, TEAL, CORAL, INK, MUTED, LIGHT, WHITE, GRAY = (
    "0F2A3A",
    "2A9D8F",
    "E4572E",
    "1B1F24",
    "5B6670",
    "EEF3F5",
    "FFFFFF",
    "B8C2C8",
)
HEAD, BODY = "Cambria", "Calibri"
FONT_FILES = {
    ("Cambria", False): "cambria.ttc",
    ("Cambria", True): "cambriab.ttf",
    ("Calibri", False): "calibri.ttf",
    ("Calibri", True): "calibrib.ttf",
}
SPEAKERS = {
    "SS": "Salah Saber",
    "FM": "Firas Mazen",
    "OH": "Omar Hany",
    "OE": "Omar Ehab",
    "AS": "Abdullah Salah",
}
SPEAKER_COLOR = {"SS": DARK, "FM": TEAL, "OH": "8A5A44", "OE": "3D5A80", "AS": CORAL}

slides = []


def slide(speaker, notes, dark=False):
    s = {"speaker": speaker, "notes": notes, "dark": dark, "items": []}
    slides.append(s)
    return s["items"]


def text(
    items,
    x,
    y,
    w,
    h,
    paragraphs,
    size=16,
    color=INK,
    bold=False,
    font=BODY,
    align="l",
    anchor="t",
    spacing=6,
):
    """paragraphs: list of str or (str, {size, color, bold, font, bullet})."""
    paras = []
    for p in paragraphs:
        if isinstance(p, str):
            p = (p, {})
        t, o = p
        paras.append(
            (
                t,
                {
                    "size": o.get("size", size),
                    "color": o.get("color", color),
                    "bold": o.get("bold", bold),
                    "font": o.get("font", font),
                    "bullet": o.get("bullet", False),
                },
            )
        )
    items.append(("text", x, y, w, h, paras, align, anchor, spacing))


def box(items, x, y, w, h, fill, round_=True, line=None):
    items.append(("box", x, y, w, h, fill, round_, line))


def picture(items, path, x, y, w, h):
    """Fit the picture inside the box, centred."""
    iw, ih = Image.open(path).size
    scale = min(w / iw, h / ih)
    pw, ph = iw * scale, ih * scale
    items.append(("image", Path(path), x + (w - pw) / 2, y + (h - ph) / 2, pw, ph))


def bars(items, x, y, w, h, categories, values, colors, title, fmt="0.00", maximum=None):
    items.append(("bar", x, y, w, h, categories, values, colors, title, fmt, maximum))


def lines(items, x, y, w, h, categories, series, colors, title):
    items.append(("line", x, y, w, h, categories, series, colors, title))


def title(items, t, dark=False):
    text(
        items,
        0.6,
        0.38,
        11.0,
        0.9,
        [t],
        size=34,
        bold=True,
        font=HEAD,
        color=WHITE if dark else DARK,
        anchor="m",
    )


def stat(items, x, y, w, number, label, color=CORAL, size=44):
    text(items, x, y, w, 0.8, [number], size=size, bold=True, font=HEAD, color=color)
    text(items, x, y + 0.82, w, 0.7, [label], size=14, color=MUTED)


# ======================================================================================
# Slides
# ======================================================================================

# 1 Title
s = slide(
    "SS",
    "SALAH (about 30 s). Good morning. We are team ... Our project is polyp "
    "segmentation in colonoscopy images. We built two baselines, three classical "
    "pipelines and two learned ones, and we will show how far classical image "
    "processing gets, why, and what we deploy. Each of us presents the part they "
    "owned.",
    dark=True,
)
text(
    s,
    0.7,
    1.3,
    7.2,
    2.2,
    ["Finding polyps in colonoscopy images"],
    size=44,
    bold=True,
    font=HEAD,
    color=WHITE,
    anchor="b",
)
text(
    s,
    0.7,
    3.6,
    7.0,
    1.0,
    ["Classical image-processing pipelines compared with learned " "models on Kvasir-SEG"],
    size=20,
    color="CFE3E8",
)
text(
    s,
    0.7,
    5.15,
    7.5,
    1.4,
    [
        "Salah Saber \u00b7 Firas Mazen Abdelwahab \u00b7 Omar Hany \u00b7 Omar Ehab \u00b7 "
        "Abdullah Salah",
        ("CSE281 Digital Image Processing \u2014 Course Project", {"color": GRAY, "size": 14}),
    ],
    size=15,
    color=WHITE,
    spacing=8,
)
picture(s, ASSETS / "polyp_outline.png", 8.5, 1.1, 4.2, 4.2)
text(
    s,
    8.5,
    5.45,
    4.2,
    0.4,
    ["Ground-truth polyp outline (orange)"],
    size=12,
    color=GRAY,
    align="c",
)

# 2 Problem
s = slide(
    "SS",
    "SALAH (about 45 s). The users are gastroenterologists. Input: one RGB "
    "frame of any size. Output: a binary mask of the same size, the object count, "
    "area and box, and a decision. Both errors cost something: a missed polyp is "
    "dangerous, a false region wastes attention. IoU penalises both, so it is our "
    "main metric; Dice, precision and recall show which error dominates.",
)
title(s, "The problem: mark the polyp for the physician")
picture(s, ASSETS / "polyp_raw.png", 0.6, 1.55, 2.9, 2.9)
text(s, 3.55, 2.7, 0.5, 0.6, ["\u2192"], size=32, color=MUTED, align="c")
picture(s, ASSETS / "polyp_mask.png", 4.1, 1.55, 2.9, 2.9)
text(
    s,
    0.6,
    4.55,
    6.4,
    0.9,
    [
        "Input: RGB frame, 8 bits, any size.  Output: 0/1 mask of "
        "the same size + count, area, box + decision."
    ],
    size=14,
    color=MUTED,
)
cards = [
    ("False negative", "A missed polyp can be overlooked by the physician", CORAL),
    ("False positive", "Normal tissue marked as polyp distracts the physician", TEAL),
    (
        "IoU = TP / (TP + FP + FN)",
        "Primary metric: penalises both errors. Also Dice, "
        "precision, recall and time per image",
        DARK,
    ),
]
for i, (head, body, color) in enumerate(cards):
    y = 1.55 + i * 1.62
    box(s, 7.6, y, 5.1, 1.4, LIGHT)
    box(s, 7.85, y + 0.38, 0.62, 0.62, color)
    text(s, 8.75, y + 0.18, 3.8, 0.45, [head], size=18, bold=True, color=INK)
    text(s, 8.75, y + 0.65, 3.8, 0.7, [body], size=14, color=MUTED)

# 3 Overview
s = slide(
    "SS",
    "SALAH (about 40 s). Seven methods, all with the same input and the same "
    "measurement at the end. Baselines: fixed threshold 127, and Otsu with an "
    "opening. A, B and C add one idea each. D and F are learned; we had permission "
    "from the instructors. Every parameter was chosen on the 700 development images; "
    "the 300 test images were used once at the end.",
)
title(s, "Seven methods, one protocol")
picture(s, DIAGRAM, 0.6, 1.35, 8.3, 5.6)
stat(
    s,
    9.4,
    1.6,
    3.4,
    "700 / 300",
    "development / test images, split once (seed 42)",
    color=DARK,
    size=36,
)
stat(
    s,
    9.4,
    3.3,
    3.4,
    "1 time",
    "the test set was evaluated, after every choice was " "frozen in configs/final.json",
    color=DARK,
    size=36,
)
stat(
    s,
    9.4,
    5.0,
    3.4,
    "100+",
    "logged runs: studies, ablations, noise, restoration",
    color=DARK,
    size=36,
)

# 4 Data analysis
s = slide(
    "FM",
    "FIRAS (about 50 s). Before choosing any method we measured the "
    "development images. About 16 % of every image is a black border, so we use a "
    "region of interest. The red channel separates polyp from tissue best. Noise is "
    "very low, but illumination is uneven in 72 % of the images. And the most "
    "important finding: polyp and tissue histograms overlap, so one threshold "
    "cannot be perfect. On resolution: the mask can be reproduced with IoU 0.90 at "
    "64 x 64, so 512 for classical and 256 for the models is enough.",
)
title(s, "What the images told us first")
facts = [
    ("16 %", "of each image is black border \u2192 region of interest"),
    ("Red", "channel separates polyp and tissue best"),
    ("\u03c3 \u2248 3", "gray levels of noise \u2192 denoising changes little"),
    ("72 %", "of images have uneven illumination"),
    ("0.90", "best IoU at 64\u00d764 \u2192 512\u00b2 for A\u2013C, 256\u00b2 for D, F"),
]
for i, (num, label) in enumerate(facts):
    col, row = i % 2, i // 2
    x, y = 0.6 + col * 3.45, 1.55 + row * 1.75
    box(s, x, y, 3.2, 1.5, LIGHT)
    text(s, x + 0.25, y + 0.12, 2.8, 0.6, [num], size=30, bold=True, font=HEAD, color=TEAL)
    text(s, x + 0.25, y + 0.75, 2.8, 0.7, [label], size=14, color=INK)
box(s, 7.6, 1.55, 5.15, 4.95, DARK)
text(s, 7.95, 1.8, 4.5, 0.5, ["The key finding"], size=16, bold=True, color="CFE3E8")
text(
    s,
    7.95,
    2.35,
    4.5,
    2.4,
    ["Polyp and tissue have overlapping gray levels, even in a " "typical image."],
    size=24,
    font=HEAD,
    color=WHITE,
)
text(
    s,
    7.95,
    4.1,
    4.5,
    1.5,
    [
        "One global threshold cannot separate them well. This "
        "limits A, B and C and is why we also tried D and F."
    ],
    size=15,
    color="CFE3E8",
)

# 5 Baselines and A
s = slide(
    "FM",
    "FIRAS (about 45 s). Pipeline A against the baselines on the test set. "
    "The fixed threshold and Otsu on the whole image both reach about 0.24. A uses "
    "the red channel, stretches the contrast and computes Otsu only inside the "
    "region of interest, and reaches 0.268. The ablation on the right shows that the "
    "region of interest is the biggest single gain in the classical pipelines: "
    "without it the threshold separates the black border from the image.",
)
title(s, "Pipeline A: Otsu inside the region of interest")
bars(
    s,
    0.6,
    1.5,
    6.4,
    4.4,
    ["Threshold 127", "Otsu + opening", "A: red + stretch + Otsu"],
    [0.238, 0.241, 0.268],
    [GRAY, GRAY, TEAL],
    "Test mean IoU (300 images)",
    maximum=0.35,
)
box(s, 7.6, 1.55, 5.15, 4.95, LIGHT)
text(s, 7.95, 1.8, 4.5, 0.5, ["Ablation on C (development set)"], size=16, bold=True)
stat(s, 7.95, 2.4, 2.2, "0.282", "with ROI", color=TEAL)
stat(s, 10.3, 2.4, 2.2, "0.238", "without ROI", color=CORAL)
text(
    s,
    7.95,
    4.3,
    4.5,
    2.0,
    [
        "Without the ROI, Otsu splits black border from image "
        "instead of polyp from tissue: the largest effect of any "
        "single component."
    ],
    size=15,
    color=INK,
)
text(
    s,
    0.6,
    6.1,
    6.4,
    0.6,
    ["Paired bootstrap: A \u2212 Otsu baseline = +0.027, " "95 % CI [0.019, 0.035]"],
    size=13,
    color=MUTED,
)

# 6 Enhancement
s = slide(
    "OH",
    "OMAR HANY (about 45 s). I compared ten enhancement methods on the "
    "development set; here are five with their histograms. Equalisation flattens the "
    "histogram and CLAHE increases local contrast, but they also amplify tissue "
    "texture, and the IoU drops to 0.27 and 0.26. The negative breaks Otsu. Contrast "
    "stretching is monotonic, so it helps the threshold without changing which "
    "pixels are brighter; we kept it. The kernel size study, 3, 5 and 7, changed "
    "nothing because the images are clean.",
)
title(s, "Enhancement: keep it monotonic")
picture(s, EXP / "figures" / "enhancement.png", 0.6, 1.4, 12.1, 4.05)
items = [
    ("stretch", "0.282", TEAL),
    ("none", "0.282", GRAY),
    ("gamma 0.6", "0.276", GRAY),
    ("hist. eq.", "0.270", GRAY),
    ("CLAHE", "0.264", GRAY),
    ("negative", "0.045", CORAL),
]
for i, (name, value, color) in enumerate(items):
    x = 0.6 + i * 2.05
    box(s, x, 5.7, 1.85, 1.15, LIGHT)
    text(s, x + 0.15, 5.75, 1.6, 0.55, [value], size=24, bold=True, font=HEAD, color=color)
    text(s, x + 0.15, 6.3, 1.6, 0.45, [name], size=14, color=INK)

# 7 Restoration
s = slide(
    "OE",
    "OMAR EHAB (about 45 s). For restoration I added four noise types at three "
    "levels with three seeds and measured the PSNR of 21 filters. The median is "
    "clearly best for salt-and-pepper noise: from 17.6 to 36.9 dB. For Gaussian, "
    "speckle and Poisson noise the mean, Gaussian and low-pass filters win, and the "
    "order-statistic filters like max, min and contraharmonic make things worse. For "
    "blur the Wiener filter helps at the medium and high level.",
)
title(s, "Restoration: the right filter depends on the noise")
picture(s, EXP / "figures" / "restoration.png", 0.6, 1.4, 7.9, 3.4)
bars(
    s,
    8.9,
    1.4,
    3.9,
    3.4,
    ["unprocessed", "mean 3\u00d73", "Butterworth 90", "median 3\u00d73"],
    [17.6, 26.1, 27.1, 36.9],
    [GRAY, GRAY, GRAY, TEAL],
    "Salt & pepper, PSNR (dB)",
    fmt="0.0",
    maximum=40,
)
cards = [
    ("Salt & pepper", "median: +19.2 dB", TEAL),
    ("Gaussian", "Butterworth D\u2080 = 90: 28.9 dB", DARK),
    ("Speckle / Poisson", "Gaussian 3\u00d73: 33.1 / 32.3 dB", DARK),
    ("Blur", "Wiener: 34.4 \u2192 35.6 dB", DARK),
]
for i, (head, body, color) in enumerate(cards):
    x = 0.6 + i * 3.08
    box(s, x, 5.15, 2.85, 1.65, LIGHT)
    text(s, x + 0.2, 5.3, 2.5, 0.5, [head], size=16, bold=True, color=color)
    text(s, x + 0.2, 5.85, 2.5, 0.85, [body], size=14, color=INK)

# 8 Frequency
s = slide(
    "OE",
    "OMAR EHAB (about 45 s). In the frequency domain, the ideal low-pass "
    "filter cuts sharply and produces ringing, which you see as ripples next to the "
    "edge in the profile. Butterworth of order 2 is smooth and does not ring. A "
    "smaller D0 removes more detail. The Gaussian low-pass is the same as a spatial "
    "Gaussian with sigma = N / (2 pi D0); the difference is 0.03 gray levels except "
    "at the borders, where the DFT is circular. In the pipeline, median and "
    "Butterworth smoothing give the same IoU, 0.2815 against 0.2814.",
)
title(s, "Frequency domain: Butterworth avoids ringing")
picture(s, EXP / "figures" / "frequency.png", 0.6, 1.35, 7.4, 5.55)
box(s, 8.4, 1.55, 4.35, 2.4, LIGHT)
text(s, 8.7, 1.75, 3.8, 0.5, ["Spatial vs. frequency"], size=16, bold=True)
stat(s, 8.7, 2.3, 1.9, "0.2815", "median 5\u00d75", color=TEAL, size=32)
stat(s, 10.75, 2.3, 1.9, "0.2814", "Butterworth", color=TEAL, size=32)
text(
    s,
    8.4,
    4.25,
    4.35,
    2.6,
    [
        ("Ideal filter: sharp cut \u2192 ringing at edges", {"bullet": True}),
        (
            "Gaussian H(u,v) = spatial Gaussian, \u03c3 = N / (2\u03c0D\u2080)",
            {"bullet": True},
        ),
        (
            "< 3 % of the energy lies beyond D\u2080 = 10: little noise to remove",
            {"bullet": True},
        ),
    ],
    size=15,
    spacing=8,
)

# 9 Segmentation and morphology
s = slide(
    "AS",
    "ABDULLAH (about 50 s). For segmentation I compared thresholds and six "
    "edge detectors. Otsu is best; adaptive thresholding fragments the tissue. All "
    "edge detectors fail, below 0.002, because folds give stronger edges than the "
    "polyp boundary, so the filled contour is never the polyp. Then morphology: "
    "closing then opening with a 9 x 9 ellipse, hole filling, removing objects "
    "below 500 pixels and keeping the largest one. Morphology adds 0.012 IoU.",
)
title(s, "Segmentation and morphology")
bars(
    s,
    0.6,
    1.5,
    6.3,
    4.6,
    [
        "Edges (Sobel, Canny, LoG \u2026)",
        "Adaptive threshold",
        "Global threshold",
        "Otsu (kept)",
    ],
    [0.002, 0.152, 0.243, 0.282],
    [CORAL, GRAY, GRAY, TEAL],
    "IoU of C by segmentation method (dev)",
    fmt="0.000",
    maximum=0.35,
)
box(s, 7.4, 1.55, 5.35, 5.3, LIGHT)
text(s, 7.7, 1.75, 4.8, 0.5, ["Morphological refinement (C)"], size=16, bold=True)
steps = [
    "Close, then open (9\u00d79 ellipse)",
    "Fill holes left by reflections",
    "Drop objects < 500 px",
    "Keep the largest object",
]
for i, step in enumerate(steps):
    y = 2.4 + i * 0.75
    box(s, 7.7, y, 0.5, 0.5, TEAL)
    text(
        s,
        7.7,
        y,
        0.5,
        0.5,
        [str(i + 1)],
        size=16,
        bold=True,
        color=WHITE,
        align="c",
        anchor="m",
    )
    text(s, 8.4, y + 0.03, 4.2, 0.5, [step], size=15, anchor="m")
stat(s, 7.7, 5.35, 2.3, "+0.012", "IoU from morphology", color=TEAL, size=28)
stat(s, 10.2, 5.35, 2.4, "close\u2192open", "beats open\u2192close", color=DARK, size=24)

# 10 Results
s = slide(
    "SS",
    "SALAH (about 50 s). The test results, 300 images, used once. The "
    "classical pipelines climb from 0.24 to 0.28; every step is significant in a "
    "paired bootstrap, but small. Logistic regression reaches 0.36 and doubles the "
    "precision. The U-Net reaches 0.756, with precision 0.88 and recall 0.84, so it "
    "is our final pipeline. It costs about 40 ms per image on a laptop CPU.",
)
title(s, "Test results: the U-Net is the final pipeline")
bars(
    s,
    0.6,
    1.4,
    7.6,
    5.4,
    ["Threshold 127", "Otsu + opening", "A", "B", "C", "D: logistic regression", "F: U-Net"],
    [0.238, 0.241, 0.268, 0.270, 0.280, 0.362, 0.756],
    [GRAY, GRAY, TEAL, TEAL, TEAL, DARK, CORAL],
    "Test mean IoU (300 images)",
    fmt="0.000",
    maximum=1.0,
)
stat(s, 8.8, 1.6, 4.0, "0.756", "mean IoU of F (95 % CI 0.730\u20130.782)", size=48)
stat(s, 8.8, 3.25, 1.9, "0.88", "precision", color=DARK, size=34)
stat(s, 10.85, 3.25, 1.9, "0.84", "recall", color=DARK, size=34)
stat(s, 8.8, 4.85, 1.9, "39 ms", "per image, CPU", color=DARK, size=34)
stat(s, 10.85, 4.85, 1.9, "93 %", "of images better than D", color=DARK, size=34)

# 11 Robustness
s = slide(
    "SS",
    "SALAH (about 45 s). I ran the final pipeline at three noise levels with "
    "three seeds on the validation images. F is fine up to sigma 25, but at 40 it "
    "falls to 0.32 because it was trained on clean images; C does not move because "
    "of its median filter. Adding a 5 x 5 median before the U-Net keeps F at 0.57. "
    "On the second dataset, CVC-ClinicDB from another hospital, F drops from 0.756 "
    "to 0.613 but keeps precision 0.88.",
)
title(s, "Robustness: noise and a second dataset")
lines(
    s,
    0.6,
    1.4,
    7.4,
    5.0,
    ["0", "10", "25", "40"],
    {
        "F: U-Net": [0.729, 0.699, 0.633, 0.323],
        "F + median 5\u00d75": [0.730, 0.718, 0.662, 0.573],
        "C": [0.282, 0.282, 0.282, 0.281],
    },
    [DARK, CORAL, GRAY],
    "Validation mean IoU vs. Gaussian noise \u03c3 (3 seeds)",
)
text(
    s,
    0.6,
    6.45,
    7.4,
    0.45,
    ["Std over seeds \u2264 0.011 for every point"],
    size=13,
    color=MUTED,
)
box(s, 8.5, 1.55, 4.25, 4.95, LIGHT)
text(s, 8.8, 1.75, 3.7, 0.5, ["CVC-ClinicDB (612 images)"], size=16, bold=True)
text(
    s,
    8.8,
    2.2,
    3.7,
    0.5,
    ["another hospital and camera, never trained on"],
    size=13,
    color=MUTED,
)
stat(s, 8.8, 2.85, 1.8, "0.756", "Kvasir test", color=DARK, size=34)
stat(s, 10.75, 2.85, 1.8, "0.613", "CVC", color=CORAL, size=34)
text(
    s,
    8.8,
    4.55,
    3.7,
    1.8,
    [
        "Precision stays 0.88: F mostly misses polyps rather than "
        "marking healthy tissue. Classical pipelines: 0.20."
    ],
    size=15,
)

# 12 Failure analysis
s = slide(
    "AS",
    "ABDULLAH (about 50 s). For every pipeline we took the 20 worst test "
    "images and sorted them by rules. Uneven illumination is the most common "
    "category for all of them; for A to C the threshold stage is responsible. For F, "
    "the worst image is interesting: the network finds the polyp, but the largest "
    "object is a false region in the inset picture, so keeping the largest object "
    "throws the polyp away. Keeping the most confident object fixes it: IoU 0 to "
    "0.80 on this image and 0.7285 to 0.7308 on validation. We report it but did not "
    "change the final pipeline, because the test set was already used.",
)
title(s, "Failure analysis: what goes wrong and one fix")
picture(s, EXP / "test" / "failures.png", 0.6, 1.35, 12.1, 2.75)
picture(s, EXP / "figures" / "object_choice.png", 0.6, 4.25, 8.6, 1.95)
text(
    s,
    0.6,
    6.25,
    8.6,
    0.6,
    [
        "F\u2019s worst test image: largest object (IoU 0) vs. most "
        "confident object (IoU 0.80)"
    ],
    size=13,
    color=MUTED,
)
box(s, 9.5, 4.25, 3.25, 2.6, LIGHT)
text(s, 9.75, 4.4, 2.8, 0.45, ["Fix (validation)"], size=16, bold=True)
text(
    s, 9.75, 4.9, 2.8, 0.7, ["0.7285 \u2192 0.7308"], size=24, bold=True, font=HEAD, color=TEAL
)
text(
    s,
    9.75,
    5.6,
    2.8,
    1.2,
    ["Not adopted: found after the single test run"],
    size=14,
    color=INK,
)

# 13 Deployment and demo
s = slide(
    "AS",
    "ABDULLAH (about 40 s). Deployment: one config file, one command that "
    "takes a raw image of any size and returns the mask, the measurement and the "
    "decision with the time of every stage, and a local demo page. Now the demo "
    "video. [Play the video: upload an image, show the overlay, the stages, the "
    "numbers, then the failure example.]",
)
title(s, "Deployment and demo")
box(s, 0.6, 1.55, 6.0, 1.45, DARK)
text(
    s,
    0.9,
    1.7,
    5.5,
    1.2,
    [
        ("python src/run_pipeline.py image.jpg", {"font": "Consolas", "color": WHITE}),
        (
            "raw image \u2192 mask + count, area, box + decision + " "time per stage",
            {"color": "CFE3E8", "size": 14},
        ),
    ],
    size=17,
    spacing=6,
)
box(s, 0.6, 3.25, 6.0, 1.45, DARK)
text(
    s,
    0.9,
    3.4,
    5.5,
    1.2,
    [
        ("python app/app.py", {"font": "Consolas", "color": WHITE}),
        (
            "local page: upload, overlay, every stage, metrics with a " "ground truth",
            {"color": "CFE3E8", "size": 14},
        ),
    ],
    size=17,
    spacing=6,
)
bars(
    s,
    0.6,
    4.95,
    6.0,
    1.95,
    ["U-Net", "mask refinement", "measurement"],
    [40.3, 3.6, 0.8],
    [CORAL, TEAL, TEAL],
    "F: time per stage (ms, laptop CPU)",
    fmt="0.0",
    maximum=48,
)
box(s, 7.1, 1.55, 5.65, 5.35, LIGHT)
box(s, 9.35, 3.45, 1.15, 1.15, CORAL)
s.append(("play", 9.72, 3.72, 0.55, 0.6))
text(s, 7.1, 4.85, 5.65, 0.6, ["Demo video"], size=20, bold=True, align="c")

# 14 Conclusion
s = slide(
    "SS",
    "SALAH (about 40 s). To conclude: the classical pipelines are limited by "
    "colour overlap, not by noise; the region of interest is their most important "
    "part. The U-Net reaches 0.756 and is deployed. It is a support tool, not a "
    "diagnosis: it still misses some polyps, especially on images from another "
    "hospital. Next steps: test both fixes on new data, add illumination correction "
    "for the classical pipelines, and train on more than one dataset. Thank you; "
    "we are happy to take questions.",
    dark=True,
)
text(
    s,
    0.7,
    0.5,
    11.5,
    0.9,
    ["What we learned"],
    size=36,
    bold=True,
    font=HEAD,
    color=WHITE,
    anchor="m",
)
points = [
    (
        "Classical: 0.28",
        "Limited by colour overlap of polyp and tissue, not by "
        "noise. The ROI matters most.",
    ),
    (
        "U-Net: 0.756",
        "Learned shape and texture; 0.613 on another hospital\u2019s "
        "images. Deployed as the final pipeline.",
    ),
    (
        "Support, not diagnosis",
        "It still misses polyps. Next: validate both fixes "
        "on new data, illumination correction, more datasets.",
    ),
]
for i, (head, body) in enumerate(points):
    x = 0.7 + i * 4.1
    box(s, x, 1.85, 3.75, 3.2, "17394C")
    text(s, x + 0.3, 2.1, 3.2, 1.0, [head], size=24, bold=True, font=HEAD, color=CORAL)
    text(s, x + 0.3, 3.15, 3.2, 2.2, [body], size=16, color=WHITE)
text(
    s,
    0.7,
    5.5,
    11.9,
    0.9,
    ["Thank you \u2014 questions?"],
    size=28,
    font=HEAD,
    color="CFE3E8",
    anchor="m",
)


# ======================================================================================
# Writers
# ======================================================================================


def rgb(hex_):
    return RGBColor.from_string(hex_)


def add_speaker_badge(sl, s):
    code = s["speaker"]
    shape = sl.shapes.add_shape(
        MSO_SHAPE.OVAL, Inches(W - 1.15), Inches(0.45), Inches(0.62), Inches(0.62)
    )
    shape.fill.solid()
    shape.fill.fore_color.rgb = rgb(SPEAKER_COLOR[code] if not s["dark"] else "17394C")
    shape.line.fill.background()
    shape.name = "Speaker badge"
    tf = shape.text_frame
    tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
    p = tf.paragraphs[0]
    p.alignment = PP_ALIGN.CENTER
    run = p.add_run()
    run.text = code
    run.font.size, run.font.bold, run.font.name = Pt(14), True, BODY
    run.font.color.rgb = rgb(WHITE)
    tf.vertical_anchor = MSO_ANCHOR.MIDDLE


def style_chart(chart, title_text, maximum, fmt):
    chart.has_title = True
    chart.chart_title.text_frame.text = title_text
    tp = chart.chart_title.text_frame.paragraphs[0]
    tp.runs[0].font.size, tp.runs[0].font.bold = Pt(14), True
    tp.runs[0].font.name = BODY
    tp.runs[0].font.color.rgb = rgb(INK)
    va, ca = chart.value_axis, chart.category_axis
    va.has_major_gridlines = True
    va.major_gridlines.format.line.color.rgb = rgb("DDE3E6")
    va.format.line.fill.background()
    if maximum:
        va.maximum_scale, va.minimum_scale = maximum, 0
    va.tick_labels.font.size = Pt(12)
    va.tick_labels.font.color.rgb = rgb(MUTED)
    va.tick_labels.number_format = fmt
    va.tick_labels.number_format_is_linked = False
    ca.tick_labels.font.size = Pt(12)
    ca.tick_labels.font.color.rgb = rgb(INK)
    ca.format.line.color.rgb = rgb(GRAY)


def write_pptx():
    prs = Presentation()
    prs.slide_width, prs.slide_height = Inches(W), Inches(H)
    blank = prs.slide_layouts[6]
    for number, s in enumerate(slides, 1):
        sl = prs.slides.add_slide(blank)
        if s["dark"]:
            sl.background.fill.solid()
            sl.background.fill.fore_color.rgb = rgb(DARK)
        for item in s["items"]:
            kind = item[0]
            if kind == "box":
                _, x, y, w, h, fill, round_, line = item
                shape = sl.shapes.add_shape(
                    MSO_SHAPE.ROUNDED_RECTANGLE if round_ else MSO_SHAPE.RECTANGLE,
                    Inches(x),
                    Inches(y),
                    Inches(w),
                    Inches(h),
                )
                if round_:
                    shape.adjustments[0] = min(0.12, 0.12 / max(min(w, h), 0.01) * 1.0)
                shape.fill.solid()
                shape.fill.fore_color.rgb = rgb(fill)
                shape.line.fill.background()
                shape.shadow.inherit = False
            elif kind == "image":
                _, path, x, y, w, h = item
                pic = sl.shapes.add_picture(
                    str(path), Inches(x), Inches(y), Inches(w), Inches(h)
                )
                pic.name = path.stem
            elif kind == "text":
                _, x, y, w, h, paras, align, anchor, spacing = item
                tb = sl.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
                tf = tb.text_frame
                tf.word_wrap = True
                tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
                tf.vertical_anchor = {
                    "t": MSO_ANCHOR.TOP,
                    "m": MSO_ANCHOR.MIDDLE,
                    "b": MSO_ANCHOR.BOTTOM,
                }[anchor]
                for i, (t, o) in enumerate(paras):
                    p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                    p.alignment = {"l": PP_ALIGN.LEFT, "c": PP_ALIGN.CENTER}[align]
                    p.space_after = Pt(spacing)
                    if o["bullet"]:
                        pPr = p._p.get_or_add_pPr()
                        pPr.set("marL", str(Emu(Inches(0.28))))
                        pPr.set("indent", str(-Emu(Inches(0.28))))
                        bu = pPr.makeelement(
                            "{http://schemas.openxmlformats.org/drawingml/2006/main}buChar",
                            {"char": "\u2022"},
                        )
                        pPr.append(bu)
                    run = p.add_run()
                    run.text = t
                    run.font.size, run.font.bold = Pt(o["size"]), o["bold"]
                    run.font.name = o["font"]
                    run.font.color.rgb = rgb(o["color"])
            elif kind == "play":
                _, x, y, w, h = item
                tri = sl.shapes.add_shape(
                    MSO_SHAPE.ISOSCELES_TRIANGLE, Inches(x), Inches(y), Inches(h), Inches(w)
                )
                tri.rotation = 90
                tri.fill.solid()
                tri.fill.fore_color.rgb = rgb(WHITE)
                tri.line.fill.background()
                tri.name = "Play symbol"
            elif kind == "bar":
                _, x, y, w, h, cats, values, colors, ttl, fmt, maximum = item
                data = CategoryChartData()
                data.categories = cats
                data.add_series("value", values)
                gf = sl.shapes.add_chart(
                    XL_CHART_TYPE.BAR_CLUSTERED,
                    Inches(x),
                    Inches(y),
                    Inches(w),
                    Inches(h),
                    data,
                )
                chart = gf.chart
                chart.has_legend = False
                style_chart(chart, ttl, maximum, fmt)
                chart.category_axis.reverse_order = True  # first category on top
                plot = chart.plots[0]
                plot.gap_width = 60
                plot.has_data_labels = True
                labels = plot.data_labels
                labels.number_format, labels.number_format_is_linked = fmt, False
                labels.position = XL_LABEL_POSITION.OUTSIDE_END
                labels.font.size, labels.font.bold = Pt(12), True
                labels.font.color.rgb = rgb(INK)
                for i, color in enumerate(colors):
                    point = plot.series[0].points[i]
                    point.format.fill.solid()
                    point.format.fill.fore_color.rgb = rgb(color)
            elif kind == "line":
                _, x, y, w, h, cats, series, colors, ttl = item
                data = CategoryChartData()
                data.categories = cats
                for name, values in series.items():
                    data.add_series(name, values)
                gf = sl.shapes.add_chart(
                    XL_CHART_TYPE.LINE_MARKERS,
                    Inches(x),
                    Inches(y),
                    Inches(w),
                    Inches(h),
                    data,
                )
                chart = gf.chart
                style_chart(chart, ttl, 1.0, "0.0")
                chart.has_legend = True
                chart.legend.position = XL_LEGEND_POSITION.BOTTOM
                chart.legend.include_in_layout = False
                chart.legend.font.size = Pt(12)
                for ser, color in zip(chart.plots[0].series, colors):
                    ser.format.line.color.rgb = rgb(color)
                    ser.format.line.width = Pt(2.5)
                    ser.smooth = False
                    ser.marker.size = 9
                    ser.marker.format.fill.solid()
                    ser.marker.format.fill.fore_color.rgb = rgb(color)
                    ser.marker.format.line.color.rgb = rgb(WHITE)
        add_speaker_badge(sl, s)
        if not s["dark"]:
            tb = sl.shapes.add_textbox(
                Inches(W - 1.2), Inches(H - 0.45), Inches(0.7), Inches(0.3)
            )
            p = tb.text_frame.paragraphs[0]
            p.alignment = PP_ALIGN.RIGHT
            r = p.add_run()
            r.text = str(number)
            r.font.size, r.font.name = Pt(11), BODY
            r.font.color.rgb = rgb(MUTED)
        sl.notes_slide.notes_text_frame.text = (
            f"Speaker: {SPEAKERS[s['speaker']]}\n\n" + s["notes"]
        )
    prs.core_properties.title = "Finding polyps in colonoscopy images"
    prs.save(OUT)


# Preview -------------------------------------------------------------------------------

DPI = 100
warnings = []


def font(name, bold, size_pt):
    file = FONT_FILES.get((name, bold), "consola.ttf" if name == "Consolas" else "calibri.ttf")
    return ImageFont.truetype(str(FONTS / file), int(round(size_pt / 72 * DPI)))


def wrap(draw, t, f, width):
    words, lines_, cur = t.split(" "), [], ""
    for word in words:
        trial = (cur + " " + word).strip()
        if draw.textlength(trial, font=f) <= width or not cur:
            if draw.textlength(word, font=f) > width:
                warnings.append(f"word too wide: {word!r}")
            cur = trial
        else:
            lines_.append(cur)
            cur = word
    lines_.append(cur)
    return lines_


def chart_png(item, w, h):
    kind = item[0]
    fig, ax = plt.subplots(figsize=(w, h), dpi=DPI)
    if kind == "bar":
        _, _, _, _, _, cats, values, colors, ttl, fmt, maximum = item
        ax.barh(cats, values, color=["#" + c for c in colors], height=0.6)
        ax.invert_yaxis()
        for i, v in enumerate(values):
            ax.text(
                v,
                i,
                f" {v:.{len(fmt.split('.')[-1]) if '.' in fmt else 0}f}",
                va="center",
                fontsize=12 * 0.75,
                fontweight="bold",
            )
        if maximum:
            ax.set_xlim(0, maximum)
    else:
        _, _, _, _, _, cats, series, colors, ttl = item
        for (name, values), c in zip(series.items(), colors):
            ax.plot(cats, values, marker="o", color="#" + c, label=name, lw=2.5)
        ax.set_ylim(0, 1)
        ax.legend(
            loc="lower center", bbox_to_anchor=(0.5, -0.3), ncol=3, frameon=False, fontsize=9
        )
    ax.set_title(ttl, fontsize=10.5, fontweight="bold")
    ax.spines[:].set_visible(False)
    ax.tick_params(labelsize=9)
    fig.tight_layout()
    fig.canvas.draw()
    image = Image.frombuffer(
        "RGBA", fig.canvas.get_width_height(), fig.canvas.buffer_rgba()
    ).convert("RGB")
    plt.close(fig)
    return image


def preview():
    PREVIEW.mkdir(parents=True, exist_ok=True)
    for number, s in enumerate(slides, 1):
        img = Image.new(
            "RGB", (int(W * DPI), int(H * DPI)), "#" + (DARK if s["dark"] else WHITE)
        )
        draw = ImageDraw.Draw(img)
        px = lambda v: int(round(v * DPI))  # noqa: E731
        for item in s["items"]:
            kind = item[0]
            if kind == "box":
                _, x, y, w, h, fill, round_, _ = item
                draw.rounded_rectangle(
                    [px(x), px(y), px(x + w), px(y + h)],
                    radius=12 if round_ else 0,
                    fill="#" + fill,
                )
            elif kind == "image":
                _, path, x, y, w, h = item
                img.paste(
                    Image.open(path).convert("RGB").resize((px(w), px(h))), (px(x), px(y))
                )
            elif kind == "play":
                _, x, y, w, h = item
                draw.polygon(
                    [(px(x), px(y)), (px(x), px(y + h)), (px(x + w), px(y + h / 2))],
                    fill="white",
                )
            elif kind in ("bar", "line"):
                x, y, w, h = item[1:5]
                img.paste(chart_png(item, w, h).resize((px(w), px(h))), (px(x), px(y)))
            elif kind == "text":
                _, x, y, w, h, paras, align, anchor, spacing = item
                laid = []
                for t, o in paras:
                    f = font(o["font"], o["bold"], o["size"])
                    indent = 0.28 if o["bullet"] else 0
                    ls = wrap(draw, t, f, px(w - indent))
                    lh = o["size"] / 72 * DPI * 1.2
                    laid.append((ls, f, lh, o, indent))
                total = sum(len(ls) * lh + spacing / 72 * DPI for ls, _, lh, _, _ in laid)
                total -= spacing / 72 * DPI
                if total > px(h) + 2:
                    warnings.append(
                        f"slide {number}: text overflows box ({total:.0f} > "
                        f"{px(h)} px): {paras[0][0][:40]!r}"
                    )
                cy = px(y) + {"t": 0, "m": (px(h) - total) / 2, "b": px(h) - total}[anchor]
                for ls, f, lh, o, indent in laid:
                    for k, line in enumerate(ls):
                        lw = draw.textlength(line, font=f)
                        cx = px(x) + (px(w) - lw) / 2 if align == "c" else px(x + indent)
                        if o["bullet"] and k == 0:
                            draw.text((px(x), cy), "\u2022", font=f, fill="#" + o["color"])
                        draw.text((cx, cy), line, font=f, fill="#" + o["color"])
                        cy += lh
                    cy += spacing / 72 * DPI
                if px(x + w) > px(W) or px(y + h) > px(H):
                    warnings.append(f"slide {number}: box beyond slide edge")
        code = s["speaker"]
        draw.ellipse(
            [px(W - 1.15), px(0.45), px(W - 0.53), px(1.07)],
            fill="#" + (SPEAKER_COLOR[code] if not s["dark"] else "17394C"),
        )
        f = font(BODY, True, 14)
        draw.text(
            (px(W - 0.84) - draw.textlength(code, font=f) / 2, px(0.62)),
            code,
            font=f,
            fill="white",
        )
        img.save(PREVIEW / f"slide{number:02d}.png")


write_pptx()
preview()
print(f"{len(slides)} slides written to {OUT}")
for w_ in warnings:
    print("WARNING", w_)
