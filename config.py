"""Central configuration.

Every value can be overridden with Streamlit secrets or environment variables,
so nothing sensitive is ever hard-coded in the repository.
"""
from __future__ import annotations

import os
from pathlib import Path

APP_NAME = "Etsy Product Studio"

BASE_DIR = Path(__file__).resolve().parent
ASSETS_DIR = BASE_DIR / "assets"
FONTS_DIR = ASSETS_DIR / "fonts"          # optional: drop heading.ttf / body.ttf here
OUTPUT_ROOT = Path(os.environ.get("STUDIO_OUTPUT_DIR", str(BASE_DIR / "outputs")))
KEEP_RUNS = 6                              # old generation folders kept on disk

# ---- Gemini models (override in secrets / env if Google renames them) ----------
TEXT_MODEL_DEFAULT = "gemini-3.8-flash"
TEXT_MODEL_FALLBACKS = ("gemini-3.6-flash", "gemini-3.5-flash-lite")
TTS_MODEL_DEFAULT = ""        # blank = use free gTTS voice-over. e.g. "gemini-3.8-flash-tts"
IMAGE_MODEL_DEFAULT = ""      # blank = Pillow-only thumbnails. e.g. "gemini-nano-banana-2.1"

# ---- Output sizes ---------------------------------------------------------------
THUMB_SIZE = (2000, 1500)     # 4:3, Etsy-friendly
VIDEO_SIZE = (1920, 1080)     # 1080p landscape
VIDEO_FPS = 24

# ---- Limits ---------------------------------------------------------------------
THUMB_MIN, THUMB_MAX, THUMB_DEFAULT = 5, 10, 8
VIDEO_MIN, VIDEO_MAX, VIDEO_DEFAULT = 5, 15, 10
MAX_PROMPT_CHARS = 4000
MAX_IMAGE_MB = 5
MAX_AUDIO_MB = 10
MAX_SHEETS = 18
MAX_TABLE_ROWS = 1000
DEFAULT_TABLE_ROWS = 200
MAX_KPIS = 8
MAX_CHARTS = 6
LIBREOFFICE_TIMEOUT = 150     # seconds per conversion
GEMINI_TIMEOUT_S = 90        # one Gemini request
GEMINI_BUDGET_S = 150         # all attempts for one task, then fall back to the offline builder


def get_setting(name: str, default: str = "") -> str:
    """Read a setting from Streamlit secrets first, then environment variables."""
    try:
        import streamlit as st

        if name in st.secrets:
            return str(st.secrets[name])
    except Exception:
        pass
    return os.environ.get(name, default)


def text_model() -> str:
    return get_setting("GEMINI_TEXT_MODEL", TEXT_MODEL_DEFAULT)


def tts_model() -> str:
    return get_setting("GEMINI_TTS_MODEL", TTS_MODEL_DEFAULT)


def image_model() -> str:
    return get_setting("GEMINI_IMAGE_MODEL", IMAGE_MODEL_DEFAULT)


CATEGORIES = ["Personal Finance & Budget Planners", "Small Business Management", "Bookkeeping & Accounting", "Inventory Management",
              "Order & Sales Tracking", "Product Pricing Calculators", "Life & Habit Planners", "Project & Task Management",
              "Wedding & Event Planners", "Fitness & Meal Planners", "Travel Planners", "Student Planners"]
MAX_EXCEL_UPLOAD_MB = 5
