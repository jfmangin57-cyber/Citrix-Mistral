"""Animated guided tour of a NsConf2Visio diagram.

Renders the PDF produced by NsConf2Visio.ps1, then moves a 16:9 camera
between the boxes of the topology (CS vserver -> policy -> LB vserver ->
service group -> back-end server -> backup LB) using the exact node
coordinates dumped from the script's layout engine.
"""
import json
import subprocess
import sys

import imageio_ffmpeg
import pymupdf
from PIL import Image

PDF = sys.argv[1] if len(sys.argv) > 1 else "out/opt/sample.pdf"
LAYOUT = sys.argv[2] if len(sys.argv) > 2 else "/tmp/layout.json"
MP4 = sys.argv[3] if len(sys.argv) > 3 else "out/tour.mp4"

DPI = 300
OUT_W, OUT_H = 1280, 720
FPS = 30
PAGE_AR = OUT_W / OUT_H

doc = pymupdf.open(PDF)
pix = doc[0].get_pixmap(dpi=DPI)
img = Image.frombytes("RGB", (pix.width, pix.height), pix.samples)
PW, PH = pix.width / DPI, pix.height / DPI

lay = json.load(open(LAYOUT))
nodes = {n["Id"]: n for n in lay["Nodes"]}


def rect_in(node_id):
    n = nodes[node_id]
    x0, y0 = n["X"], n["Y"]
    return x0, y0, x0 + n["W"], y0 + n["H"]


def focus(node_id, pad=1.55, min_w=3.4):
    x0, y0, x1, y1 = rect_in(node_id)
    w = max(x1 - x0, y1 - y0) * PAGE_AR * pad
    w = max(w, min_w)
    h = w / PAGE_AR
    cx, cy = (x0 + x1) / 2, (y0 + y1) / 2
    return clamp(cx - w / 2, cy - h / 2, w, h)


def full():
    if PW / PH > PAGE_AR:
        w, h = PW, PW / PAGE_AR
    else:
        h, w = PH, PH * PAGE_AR
    return clamp((PW - w) / 2, (PH - h) / 2, w, h)


def clamp(x, y, w, h):
    w = min(w, PW)
    h = min(h, PH)
    x = max(0.0, min(x, PW - w))
    y = max(0.0, min(y, PH - h))
    return x, y, w, h


def smooth(t):
    return t * t * (3 - 2 * t)


def lerp(a, b, t):
    return a + (b - a) * t


def lerp_rect(a, b, t):
    return (lerp(a[0], b[0], t), lerp(a[1], b[1], t), lerp(a[2], b[2], t), lerp(a[3], b[3], t))


STOPS = [
    ("full", 2.6),
    ("cs:cs_main", 1.7),
    ("pol:cs_main:0:pol_www", 1.8),
    ("lb:lb_web", 1.7),
    ("sg:sg_web", 1.7),
    ("srv:srv1", 1.6),
    ("lb:lb_web_bk", 1.8),
    ("full", 3.0),
]


def shot_rect(stop):
    return full() if stop == "full" else focus(stop)


timeline = []
for i, (stop, dwell) in enumerate(STOPS):
    if i > 0:
        a, b = shot_rect(STOPS[i - 1][0]), shot_rect(stop)
        dist = ((a[0] - b[0]) ** 2 + (a[1] - b[1]) ** 2) ** 0.5 + abs(a[2] - b[2])
        pan = min(1.5, max(0.75, dist / 6.0))
        timeline.append((pan, "pan", a, b))
    timeline.append((dwell, "dwell", shot_rect(stop), None))

frames = []
for dur, kind, a, b in timeline:
    n = max(1, round(dur * FPS))
    for f in range(n):
        t = f / max(1, n - 1)
        if kind == "pan":
            r = lerp_rect(a, b, smooth(t))
        else:
            zoom = 1.0 - 0.04 * t
            cx, cy = a[0] + a[2] / 2, a[1] + a[3] / 2
            w, h = a[2] * zoom, a[3] * zoom
            r = clamp(cx - w / 2, cy - h / 2, w, h)
        frames.append(r)

proc = subprocess.Popen(
    [imageio_ffmpeg.get_ffmpeg_exe(), "-y", "-hide_banner", "-loglevel", "error",
     "-f", "rawvideo", "-pix_fmt", "rgb24", "-s", f"{OUT_W}x{OUT_H}", "-r", str(FPS),
     "-i", "-", "-c:v", "libx264", "-preset", "medium", "-crf", "20",
     "-pix_fmt", "yuv420p", "-movflags", "+faststart", MP4],
    stdin=subprocess.PIPE)

for x, y, w, h in frames:
    crop = img.crop((round(x * DPI), round(y * DPI), round((x + w) * DPI), round((y + h) * DPI)))
    if crop.size != (OUT_W, OUT_H):
        crop = crop.resize((OUT_W, OUT_H), Image.BILINEAR)
    proc.stdin.write(crop.tobytes())

proc.stdin.close()
proc.wait()
print(f"{MP4}: {len(frames)} frames, {len(frames) / FPS:.1f}s, rc={proc.returncode}")
