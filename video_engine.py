"""Short animated product demonstration (1920x1080, 5-15 s) built with Pillow frames + MoviePy/FFmpeg.

Scenes: intro -> dashboard (animated zoom/pan, KPI chips) -> worksheet tour (tabs switch) -> feature list -> outro.
Frames are rendered from the real workbook previews. No paid video API is used.
"""
from __future__ import annotations

import numpy as np
from pathlib import Path

from PIL import Image

from blueprints import derive_features
from config import VIDEO_FPS, VIDEO_SIZE
from design import (background, card, contain, cover, draw_block, draw_text, ease_in_out, ease_out, fill_rounded, icon, paste_with_shadow,
                    pill, rgba, shadow, window)
from utils import ProgressFn, noop_progress

VW, VH = VIDEO_SIZE
SCENE_SHARE = [0.18, 0.28, 0.24, 0.18, 0.12]


def build_narration(bp: dict, seconds: int) -> list[str]:
    """One short caption/narration line per scene, trimmed to what can be spoken in `seconds`."""
    dash = next((s for s in bp["sheets"] if s["type"] == "dashboard"), None)
    n = len(bp["sheets"])
    lines = [
        f"Meet the {bp['product_name']}.",
        "A dashboard that updates automatically." if dash else "Everything is organised in one workbook.",
        f"{n} connected worksheets, ready to use.",
        "Pick from dropdowns, and formulas do the rest.",
        "Instant download for Excel and Google Sheets.",
    ]
    budget = int(seconds * 2.2)  # words that can be spoken in the video length
    keep = [True] * len(lines)
    for drop in (3, 2, 1):  # least important scenes lose their voice-over first
        if sum(len(l.split()) for l, k in zip(lines, keep) if k) <= budget:
            break
        keep[drop] = False
    return [l if k else "" for l, k in zip(lines, keep)]


class Scenes:
    def __init__(self, bp, previews, theme, style, captions: list[str] | None):
        self.bp, self.pv, self.t = bp, previews, theme
        self.cap = captions
        self.sheets = bp["sheets"]
        self.tabs = [s["name"] for s in self.sheets]
        self.dash = next((s for s in self.sheets if s["type"] == "dashboard"), None)
        self.bg = [background((VW, VH), theme, i) for i in range(5)]
        self.feats = (bp.get("features") or derive_features(bp))[:4]
        self._win_cache: dict = {}
        self._text_cache: dict = {}

    # ---- helpers
    def _img(self, name):
        return self.pv.get(name) or next(iter(self.pv.values()))

    def _window(self, name: str, width: int, active: int | None = None) -> Image.Image:
        key = (name, width, active)
        if key not in self._win_cache:
            im = self._img(name)
            aspect = max(0.42, min(0.82, im.height / im.width))
            idx = self.tabs.index(name) if active is None and name in self.tabs else (active or 0)
            self._win_cache[key] = window(im, width, self.t, self.tabs, idx, aspect)
        return self._win_cache[key]

    @staticmethod
    def _fade(layer: Image.Image, a: float) -> Image.Image:
        if a >= 0.999:
            return layer
        out = layer.copy()
        out.putalpha(out.getchannel("A").point(lambda v: int(v * max(0.0, a))))
        return out

    def _caption(self, img: Image.Image, i: int, p: float) -> None:
        if not self.cap or not self.cap[i]:
            return
        key = ("cap", i)
        if key not in self._text_cache:
            lay = Image.new("RGBA", (VW, 170), (0, 0, 0, 0))
            from design import get_font
            f = get_font(46, True)
            w = int(f.getlength(self.cap[i])) + 110
            fill_rounded(lay, ((VW - w) // 2, 20, (VW + w) // 2, 130), 55, "111827", alpha=215)
            draw_text(lay, (VW // 2, 76), self.cap[i], 46, "FFFFFF", True, "mm")
            self._text_cache[key] = lay
        a = min(1.0, p / 0.12)
        img.alpha_composite(self._fade(self._text_cache[key], a), (0, VH - 210))

    def _title_layer(self, key, text, size, color, box, bold=True, align="left") -> Image.Image:
        if key not in self._text_cache:
            lay = Image.new("RGBA", (VW, VH), (0, 0, 0, 0))
            draw_block(lay, box, text, color, size, 30, bold, align, "top", 1.05)
            self._text_cache[key] = lay
        return self._text_cache[key]

    # ---- scenes: each returns an RGBA frame for local progress p in [0, 1]
    def intro(self, p: float) -> Image.Image:
        t, bp = self.t, self.bp
        f = self.bg[0].copy()
        a = ease_out(p / 0.35)
        dy = int((1 - ease_out(p / 0.5)) * 50)
        title = self._title_layer("i_t", bp["product_name"], 118, t["text"], (140, 180, 900, 640))
        f.alpha_composite(self._fade(title, a), (0, dy))
        sub = self._title_layer("i_s", bp.get("tagline") or "Automated Excel workbook", 50, t["muted"], (140, 700, 900, 900), False)
        f.alpha_composite(self._fade(sub, ease_out((p - 0.15) / 0.35)), (0, dy))
        w = self._window(self.dash["name"] if self.dash else self.sheets[0]["name"], 860)
        x = int(VW - 920 + (1 - ease_out(p / 0.6)) * 260)
        lay = Image.new("RGBA", (VW, VH), (0, 0, 0, 0))
        shadow(lay, (x, 260, x + w.width, 260 + w.height), 18, 30, 22, 80)
        lay.alpha_composite(w, (x, 260))
        f.alpha_composite(self._fade(lay, ease_out(p / 0.5)))
        return f

    def dashboard(self, p: float) -> Image.Image:
        t = self.t
        f = self.bg[1].copy()
        name = self.dash["name"] if self.dash else self.sheets[0]["name"]
        base = self._window(name, 1700)
        z = 0.80 + 0.16 * ease_in_out(p)
        w = int(base.width * z)
        scaled = base.resize((w, int(base.height * z)), Image.BILINEAR)
        x = (VW - w) // 2
        y = 70 - int(40 * ease_in_out(p))
        lay = Image.new("RGBA", (VW, VH), (0, 0, 0, 0))
        shadow(lay, (x, y, x + w, y + scaled.height), 16, 30, 22, 80)
        lay.alpha_composite(scaled, (x, y))
        f.alpha_composite(self._fade(lay, ease_out(p / 0.2)))
        # KPI chips pop in
        kp = (self.dash or {}).get("kpis", [])[:4]
        for i, k in enumerate(kp):
            a = ease_out((p - 0.25 - i * 0.12) / 0.2)
            if a <= 0:
                continue
            key = ("kpi", i)
            if key not in self._text_cache:
                lay2 = Image.new("RGBA", (460, 100), (0, 0, 0, 0))
                fill_rounded(lay2, (0, 0, 460, 100), 50, t["primary"])
                icon(lay2, "check", 52, 50, 28, "FFFFFF", t["primary"])
                draw_block(lay2, (100, 6, 445, 94), k["label"], t["header_text"], 36, 20, True, "left", "middle", 1.05)
                self._text_cache[key] = lay2
            chip = self._fade(self._text_cache[key], a)
            f.alpha_composite(chip, (90 + i * 450, VH - 330 + int((1 - a) * 30)))
        return f

    def tour(self, p: float) -> Image.Image:
        f = self.bg[2].copy()
        order = [s["name"] for s in self.sheets if s["type"] != "instructions"][:4] or [self.sheets[0]["name"]]
        n = len(order)
        pos = min(p * n, n - 1e-6)
        i = int(pos)
        local = pos - i
        cur = self._window(order[i], 1480, self.tabs.index(order[i]))
        x = (VW - cur.width) // 2
        zoom = 1.0 + 0.04 * local
        w = int(cur.width * zoom)
        scaled = cur.resize((w, int(cur.height * zoom)), Image.BILINEAR)
        lay = Image.new("RGBA", (VW, VH), (0, 0, 0, 0))
        xx, yy = (VW - w) // 2, 90
        shadow(lay, (xx, yy, xx + w, yy + scaled.height), 16, 30, 22, 80)
        lay.alpha_composite(scaled, (xx, yy))
        a_in = ease_out(local / 0.25) if i > 0 else ease_out(p / 0.15)
        f.alpha_composite(self._fade(lay, a_in))
        # sheet-name label
        key = ("lab", order[i])
        if key not in self._text_cache:
            lab = Image.new("RGBA", (900, 90), (0, 0, 0, 0))
            pill(lab, 0, 8, order[i], self.t["primary"], self.t["header_text"], 44, 36, 14)
            self._text_cache[key] = lab
        f.alpha_composite(self._text_cache[key], (140, 20))
        return f

    def features(self, p: float) -> Image.Image:
        t = self.t
        f = self.bg[3].copy()
        head = self._title_layer("f_h", "Everything you need", 100, t["text"], (140, 120, 1780, 300))
        f.alpha_composite(self._fade(head, ease_out(p / 0.2)))
        for i, ft in enumerate(self.feats):
            a = ease_out((p - 0.1 - i * 0.14) / 0.2)
            if a <= 0:
                continue
            key = ("ft", i)
            if key not in self._text_cache:
                lay = Image.new("RGBA", (1500, 150), (0, 0, 0, 0))
                card(lay, (10, 10, 1490, 140), t, 30)
                icon(lay, "check", 90, 75, 38, t["primary"])
                draw_block(lay, (160, 14, 1470, 136), ft, t["text"], 52, 28, True, "left", "middle", 1.05)
                self._text_cache[key] = lay
            f.alpha_composite(self._fade(self._text_cache[key], a), (210 + int((1 - a) * 80), 330 + i * 170))
        return f

    def outro(self, p: float) -> Image.Image:
        t, bp = self.t, self.bp
        f = self.bg[4].copy()
        a = ease_out(p / 0.4)
        title = self._title_layer("o_t", bp["product_name"], 104, t["text"], (140, 200, 1780, 560), True, "center")
        f.alpha_composite(self._fade(title, a))
        key = "o_b"
        if key not in self._text_cache:
            lay = Image.new("RGBA", (VW, 300), (0, 0, 0, 0))
            w1, _ = pill(lay, 0, 0, "Instant Download", t["primary"], t["header_text"], 56, 60, 26)
            w2, _ = pill(lay, 0, 0, "Google Sheets | Excel", t["surface"], t["text"], 46, 44, 24, outline=t["primary"])
            lay2 = Image.new("RGBA", (VW, 300), (0, 0, 0, 0))
            total = w1 + w2 + 30
            x = (VW - total) // 2
            pill(lay2, x, 40, "Instant Download", t["primary"], t["header_text"], 56, 60, 26)
            pill(lay2, x + w1 + 30, 46, "Google Sheets | Excel", t["surface"], t["text"], 46, 44, 24, outline=t["primary"])
            self._text_cache[key] = lay2
        f.alpha_composite(self._fade(self._text_cache[key], ease_out((p - 0.2) / 0.4)), (0, 620))
        return f


def render_video(bp: dict, previews: dict[str, Image.Image], theme: dict, style: dict | None, seconds: int, out_path: Path,
                 audio_path: Path | None = None, captions: list[str] | None = None, progress: ProgressFn = noop_progress) -> Path:
    from moviepy import AudioFileClip, VideoClip, afx

    seconds = max(5, min(15, int(seconds)))
    sc = Scenes(bp, previews, theme, style or {}, captions)
    funcs = [sc.intro, sc.dashboard, sc.tour, sc.features, sc.outro]
    starts = [0.0]
    for s in SCENE_SHARE[:-1]:
        starts.append(starts[-1] + s * seconds)
    ends = starts[1:] + [float(seconds)]
    last_frame: dict[int, Image.Image] = {}
    xf = 0.30
    total = int(seconds * VIDEO_FPS)
    counter = {"n": 0}

    def make(t: float):
        t = min(t, seconds - 1e-3)
        i = max(k for k in range(5) if t >= starts[k] - 1e-9)
        p = (t - starts[i]) / max(ends[i] - starts[i], 1e-6)
        fr = funcs[i](p)
        if i > 0 and (t - starts[i]) < xf:
            if (i - 1) not in last_frame:
                last_frame[i - 1] = funcs[i - 1](1.0)
            fr = Image.blend(last_frame[i - 1], fr, ease_in_out((t - starts[i]) / xf))
        sc._caption(fr, i, p)
        counter["n"] += 1
        if counter["n"] % 12 == 0:
            progress(min(0.95, counter["n"] / total), f"Rendering video frame {counter['n']}/{total}")
        return np.asarray(fr.convert("RGB"))

    clip = VideoClip(make, duration=seconds)
    audio = None
    if audio_path and Path(audio_path).exists():
        try:
            audio = AudioFileClip(str(audio_path))
            if audio.duration > seconds:
                audio = audio.subclipped(0, seconds).with_effects([afx.AudioFadeOut(0.3)])
            clip = clip.with_audio(audio)
        except Exception:
            audio = None
    out_path = Path(out_path)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    clip.write_videofile(str(out_path), fps=VIDEO_FPS, codec="libx264", audio_codec="aac", preset="veryfast", logger=None,
                         ffmpeg_params=["-pix_fmt", "yuv420p", "-crf", "22", "-movflags", "+faststart"])
    clip.close()
    if audio:
        audio.close()
    return out_path
