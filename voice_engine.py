"""Audio helpers: upload validation, text-to-speech (free gTTS by default, Gemini TTS optional)."""
from __future__ import annotations

import wave
from pathlib import Path

from config import MAX_AUDIO_MB

AUDIO_MIME = {".wav": "audio/wav", ".mp3": "audio/mp3", ".m4a": "audio/mp4", ".ogg": "audio/ogg", ".flac": "audio/flac",
              ".aac": "audio/aac", ".webm": "audio/webm"}


def validate_audio(data: bytes | None, filename: str = "recording.wav") -> tuple[bool, str, str]:
    """Returns (ok, message, mime)."""
    if not data:
        return False, "No audio received.", ""
    if len(data) > MAX_AUDIO_MB * 1024 * 1024:
        return False, f"Audio is larger than {MAX_AUDIO_MB} MB. Please record a shorter message.", ""
    ext = Path(filename).suffix.lower() or ".wav"
    if ext not in AUDIO_MIME:
        return False, f"Unsupported audio type '{ext}'. Use WAV, MP3, M4A, OGG, FLAC or AAC.", ""
    if len(data) < 800:
        return False, "The recording is empty or too short.", ""
    return True, "ok", AUDIO_MIME[ext]


def tts_gtts(text: str, out: Path, lang: str = "en") -> Path | None:
    try:
        from gtts import gTTS

        gTTS(text=text, lang=lang, slow=False).save(str(out))
        return out if out.exists() and out.stat().st_size > 0 else None
    except Exception:
        return None


def tts_gemini(client, model: str, text: str, out: Path, voice: str = "Kore") -> Path | None:
    """Gemini text-to-speech -> 24 kHz mono WAV. Returns None on any failure so callers can fall back."""
    try:
        from google.genai import types

        resp = client.models.generate_content(
            model=model, contents=text,
            config=types.GenerateContentConfig(
                response_modalities=["AUDIO"],
                speech_config=types.SpeechConfig(voice_config=types.VoiceConfig(
                    prebuilt_voice_config=types.PrebuiltVoiceConfig(voice_name=voice)))))
        pcm = resp.candidates[0].content.parts[0].inline_data.data
        with wave.open(str(out), "wb") as w:
            w.setnchannels(1)
            w.setsampwidth(2)
            w.setframerate(24000)
            w.writeframes(pcm)
        return out if out.exists() and out.stat().st_size > 0 else None
    except Exception:
        return None


def synthesize(text: str, out_dir: Path, client=None, gemini_model: str = "") -> tuple[Path | None, str]:
    """Best available voice-over. Returns (audio path or None, engine label)."""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    if client is not None and gemini_model:
        p = tts_gemini(client, gemini_model, text, out_dir / "voice.wav")
        if p:
            return p, f"Gemini TTS ({gemini_model})"
    p = tts_gtts(text, out_dir / "voice.mp3")
    if p:
        return p, "gTTS"
    return None, "none"
