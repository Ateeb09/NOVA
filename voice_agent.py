"""
Local Voice-Controlled Intelligent Agent
Offline task automation using Whisper (STT), Ollama (optional LLM), pyttsx3 (TTS),
pyautogui, OCR, and system automation. Works fully offline when Ollama is running locally.
"""

from __future__ import annotations

import json
import os
import random
import re
import shutil
import subprocess
import sys
if sys.stdout.encoding != 'utf-8':
    sys.stdout.reconfigure(encoding='utf-8')
import time
import winreg
from datetime import datetime
from pathlib import Path

import pyautogui
import pyttsx3
import sounddevice as sd
import whisper
import numpy as np
from scipy import signal
from scipy.io.wavfile import write

import nova_tools
import nova_hinglish
import threading
from collections import deque

# Optional: faster-whisper (4x faster CPU speech-to-text)
try:
    from faster_whisper import WhisperModel as _FasterWhisperModel
    _FASTER_WHISPER_AVAILABLE = True
except Exception:
    _FASTER_WHISPER_AVAILABLE = False

# Optional: Windows volume control
try:
    from pycaw.pycaw import AudioUtilities, IAudioEndpointVolume
    from comtypes import CLSCTX_ALL
    _PYCAW_AVAILABLE = True
except Exception:
    _PYCAW_AVAILABLE = False

# Optional: OCR for read screen
try:
    import pytesseract
    from PIL import Image, ImageEnhance, ImageOps
    _OCR_AVAILABLE = True
except Exception:
    _OCR_AVAILABLE = False
    Image = None  # type: ignore

# Optional: Ollama
try:
    import requests
    _REQUESTS_AVAILABLE = True
except Exception:
    _REQUESTS_AVAILABLE = False

# Optional: clipboard for typing any text
try:
    import pyperclip
    _PYPERCLIP_AVAILABLE = True
except Exception:
    _PYPERCLIP_AVAILABLE = False


# --------------- Config ---------------
CONFIG_PATH = Path(__file__).parent / "config.json"
DEFAULT_CONFIG = {
    "wake_word": "nova",
    "ollama": {"url": "http://127.0.0.1:11434/api/generate", "model": "qwen2.5:3b", "timeout_seconds": 20,
               "keep_alive": "30m", "compact_prompt": True},
    "audio": {
        "sample_rate": 16000,
        "duration_seconds": 5,
        "command_file": "command.wav",
        "device_id": None,
        "preprocess_audio": True,
        "noise_profile_seconds": 0.35,
        "noise_gate_multiplier": 2.0,
        "highpass_hz": 85,
        "calibrated_noise_floor": None,
        "calibrated_at": None,
        "auto_calibrate_on_startup": False,
        "auto_calibrate_seconds": 2.0,
        # Latency upgrade: record only while you speak (VAD) instead of a fixed window
        "vad": True,
        "vad_engine": "silero",          # "silero" (accurate) or "energy" (no extra deps)
        "silence_ms": 700,               # stop recording after this much silence
        "max_utterance_seconds": 10,
        "wait_for_speech_seconds": 30,
        "energy_vad_multiplier": 3.0,
    },
    "paths": {
        "chrome": r"C:\Program Files\Google\Chrome\Application\chrome.exe",
        "edge": r"C:\Program Files (x86)\Microsoft Edge\Application\msedge.exe",
        "tesseract": r"C:\Program Files\Tesseract-OCR\tesseract.exe",
    },
    "whisper_model": "small",
    "stt_engine": "faster-whisper",      # "faster-whisper" or "openai-whisper"
    "stt_language": "en",                # "en" (+ Hinglish hint, Roman script) or "auto" (en/hi detection)
    "hinglish": True,                    # understand "notepad kholo", "volume badhao", ...
    "tts": {
        "engine": "piper",               # "piper" (natural, offline) or "pyttsx3" (robotic)
        "voice": "en_US-lessac-medium",  # file voices/<voice>.onnx (+ .onnx.json)
        "voices_dir": "voices",
        "speed": 1.0,                    # >1 faster, <1 slower
    },
    "use_ollama": True,
    "confirm_chrome": False,
    "use_keyword_catch": True,
    "keyword_min_length": 2,
    "api": {
        "gemini_api_key": None,  # set GEMINI_API_KEY env var instead
        "use_gemini_llm": False,
        "gemini_model": "gemini-1.5-flash",
        "gemini_timeout_seconds": 30,
    },
    # Voice shortcuts: name -> https URL or Windows path to .exe/file (for internal tools / portals)
    "app_shortcuts": {
        "chatgpt": "https://chatgpt.com",
        "teams": "https://teams.microsoft.com",
        "outlook": "https://outlook.office.com",
    },
}

# Shared prompt for intent extraction (Ollama + OpenAI)
INTENT_SYSTEM_PROMPT = """You are a strict computer voice control agent. Reply with ONLY one action line, nothing else.

Allowed actions (return exactly one line):
- open notepad / open chrome / open edge / open files / open calculator
- open chatgpt
- open app <any installed app name, e.g. whatsapp, vlc, excel, teams>
- open task manager / open settings / open cmd / open powershell / open paint / open sticky notes
- open desktop / open documents / open downloads
- google search <query> / youtube search <query> / open url <url>
- whatsapp message <contact> | <message>
- scroll up / scroll down / scroll left / scroll right
- click center / move mouse left / move mouse right / move mouse up / move mouse down
- double click / right click
- type text <the exact text to type>
- press key <key> / press keys <key1> <key2>45
- copy text <phrase visible on screen to find and put on clipboard>
- copy / paste / cut / select all / undo / redo
- read screen / take screenshot / read clipboard
- close window / minimize window / maximize window
- snap window left / snap window right / show desktop / task view / next window
- refresh / go back / go forward / new tab / close tab
- volume up / volume down / mute volume / unmute volume
- play pause / next track / previous track
- lock computer / sleep / shutdown / restart
- what time / what date
- calibrate mic / calibration status / reset calibration
- repeat last action / do nothing / greet / appreciate
- run command <the exact command>
- create file <filename> / delete file <filename> / create folder <foldername> / delete folder <foldername>

Rules:
- if the user says hello, hi, hey, or greets you, return: greet (only for actual greetings, not praise)
- if the user expresses appreciation, praise, or says thanks (e.g., "you are awesome", "good job", "great work", "nice", "thank you"), return: appreciate
- For "type text X" return the exact text the user wants typed, in one line.
- For "copy the words …" or "copy text …" return one line: copy text <the phrase to find on screen>.
- For "press key X" use a single key name. For key combos use "press keys control c".
- If the user explicitly asks to run a system command or execute a terminal command, output ONE line: run command <the exact windows shell/powershell command>.
- For file/folder creation and deletion, extract the exact name and extension requested (e.g. "delete file script.py", "create folder photos").
- If user says "open whatsapp [name] ko message bhejo [message]", return: whatsapp message <name> | <message>
- If user says "youtube pe [query] dhundo", return: youtube search <query>
- If unclear or silence, return: do nothing. No explanations. Only the single action line."""

# Keyword catch: (list of keywords that must ALL appear in transcript, action).
# Order matters: more specific phrases first. Single-word triggers work even if rest is gibberish.
KEYWORD_ACTIONS = [
    # Two-word (more specific first)
    (["you", "are", "awesome"], "appreciate"),
    (["good", "job"], "appreciate"),
    (["great", "work"], "appreciate"),
    (["thank", "you"], "appreciate"),
    (["youtube", "search"], "youtube search"),  # query extracted in rule_based or we use last_query
    (["scroll", "down"], "scroll down"),
    (["scroll", "up"], "scroll up"),
    (["volume", "up"], "volume up"),
    (["volume", "down"], "volume down"),
    (["mouse", "left"], "move mouse left"),
    (["mouse", "right"], "move mouse right"),
    (["move", "left"], "move mouse left"),
    (["move", "right"], "move mouse right"),
    (["double", "click"], "double click"),
    (["right", "click"], "right click"),
    (["click", "center"], "click center"),
    (["close", "window"], "close window"),
    (["minimize", "window"], "minimize window"),
    (["maximize", "window"], "maximize window"),
    (["read", "screen"], "read screen"),
    (["take", "screenshot"], "take screenshot"),
    (["repeat", "last"], "repeat last action"),
    (["repeat", "again"], "repeat last action"),
    (["recycle", "bin"], "open recycle bin"),
    (["open", "notepad"], "open notepad"),
    (["open", "chrome"], "open chrome"),
    (["open", "edge"], "open edge"),
    (["open", "files"], "open files"),
    (["open", "calculator"], "open calculator"),
    (["open", "task", "manager"], "open task manager"),
    (["open", "settings"], "open settings"),
    (["open", "cmd"], "open cmd"),
    (["open", "powershell"], "open powershell"),
    (["open", "paint"], "open paint"),
    (["open", "desktop"], "open desktop"),
    (["open", "documents"], "open documents"),
    (["open", "downloads"], "open downloads"),
    (["open", "chatgpt"], "open chatgpt"),
    (["open", "chat", "gpt"], "open chatgpt"),
    (["scroll", "left"], "scroll left"),
    (["scroll", "right"], "scroll right"),
    (["move", "mouse", "up"], "move mouse up"),
    (["move", "mouse", "down"], "move mouse down"),
    (["snap", "left"], "snap window left"),
    (["snap", "right"], "snap window right"),
    (["show", "desktop"], "show desktop"),
    (["task", "view"], "task view"),
    (["next", "window"], "next window"),
    (["read", "clipboard"], "read clipboard"),
    (["what", "time"], "what time"),
    (["what", "date"], "what date"),
    (["calibrate", "mic"], "calibrate mic"),
    (["calibration", "status"], "calibration status"),
    (["reset", "calibration"], "reset calibration"),
    (["lock", "computer"], "lock computer"),
    (["play", "pause"], "play pause"),
    (["next", "track"], "next track"),
    (["previous", "track"], "previous track"),
    # Single keywords / mishearings (any one of these in transcript triggers)
    (["hello"], "greet"),
    (["hi"], "greet"),
    (["hey"], "greet"),
    (["greetings"], "greet"),
    (["thanks"], "appreciate"),
    (["appreciate"], "appreciate"),
    (["amazing"], "appreciate"),
    (["awesome"], "appreciate"),
    (["nice"], "appreciate"),
    (["notepad"], "open notepad"),
    (["note", "pad"], "open notepad"),
    (["chrome"], "open chrome"),
    (["edge"], "open edge"),
    (["calculator"], "open calculator"),
    (["calc"], "open calculator"),
    (["files"], "open files"),
    (["explorer"], "open files"),
    (["scroll"], "scroll down"),  # single "scroll" -> scroll down
    (["down"], "scroll down"),
    (["up"], "scroll up"),
    (["center"], "click center"),
    (["click"], "click center"),
    (["doubleclick"], "double click"),
    (["rightclick"], "right click"),
    (["minimize"], "minimize window"),
    (["maximize"], "maximize window"),
    (["screenshot"], "take screenshot"),
    (["capture"], "take screenshot"),
    (["screen"], "read screen"),
    (["read"], "read screen"),
    (["mute"], "mute volume"),
    (["unmute"], "unmute volume"),
    (["volume"], "volume up"),  # single "volume" -> volume up
    (["repeat"], "repeat last action"),
    (["again"], "repeat last action"),
    (["task", "manager"], "open task manager"),
    (["settings"], "open settings"),
    (["cmd"], "open cmd"),
    (["command", "prompt"], "open cmd"),
    (["powershell"], "open powershell"),
    (["paint"], "open paint"),
    (["sticky", "notes"], "open sticky notes"),
    (["desktop"], "open desktop"),
    (["documents"], "open documents"),
    (["downloads"], "open downloads"),
    (["copy"], "copy"),
    (["paste"], "paste"),
    (["cut"], "cut"),
    (["select", "all"], "select all"),
    (["undo"], "undo"),
    (["redo"], "redo"),
    (["clipboard"], "read clipboard"),
    (["time"], "what time"),
    (["date"], "what date"),
    (["calibrate"], "calibrate mic"),
    (["calibration"], "calibration status"),
    (["snap", "left"], "snap window left"),
    (["snap", "right"], "snap window right"),
    (["refresh"], "refresh"),
    (["back"], "go back"),
    (["forward"], "go forward"),
    (["new", "tab"], "new tab"),
    (["close", "tab"], "close tab"),
    (["play"], "play pause"),
    (["pause"], "play pause"),
    (["next"], "next track"),
    (["previous"], "previous track"),
]


def get_desktop_path() -> str:
    try:
        key = winreg.OpenKey(winreg.HKEY_CURRENT_USER, r"Software\Microsoft\Windows\CurrentVersion\Explorer\User Shell Folders")
        path, _ = winreg.QueryValueEx(key, "Desktop")
        return os.path.expandvars(path)
    except Exception:
        return os.path.join(os.environ.get("USERPROFILE", ""), "Desktop")

def load_config():
    if CONFIG_PATH.exists():
        with open(CONFIG_PATH, "r", encoding="utf-8") as f:
            cfg = json.load(f)
        # Deep merge with defaults for missing keys
        for k, v in DEFAULT_CONFIG.items():
            if k not in cfg:
                cfg[k] = v
            elif isinstance(v, dict) and isinstance(cfg.get(k), dict):
                for kk, vv in v.items():
                    if kk not in cfg[k]:
                        cfg[k][kk] = vv
        return cfg
    return DEFAULT_CONFIG.copy()


config = load_config()
WAKE_WORD = config["wake_word"].lower().strip()
STOP_WAKE_WORD = config.get("stop_wake_word", f"stop {WAKE_WORD}").lower().strip()
AUDIO_FILE = config["audio"].get("command_file", "command.wav")
SAMPLE_RATE = int(config["audio"].get("sample_rate", 16000))
DURATION = float(config["audio"].get("duration_seconds", 5))
DEVICE_ID = config["audio"].get("device_id")
PREPROCESS_AUDIO = bool(config["audio"].get("preprocess_audio", True))
NOISE_PROFILE_SECONDS = float(config["audio"].get("noise_profile_seconds", 0.35))
NOISE_GATE_MULTIPLIER = float(config["audio"].get("noise_gate_multiplier", 2.0))
HIGHPASS_HZ = float(config["audio"].get("highpass_hz", 85))
CALIBRATED_NOISE_FLOOR = config["audio"].get("calibrated_noise_floor")
CALIBRATED_AT = config["audio"].get("calibrated_at")
AUTO_CALIBRATE_ON_STARTUP = bool(config["audio"].get("auto_calibrate_on_startup", False))
AUTO_CALIBRATE_SECONDS = float(config["audio"].get("auto_calibrate_seconds", 2.0))
OLLAMA_URL = config["ollama"].get("url")
OLLAMA_MODEL = config["ollama"].get("model")
OLLAMA_TIMEOUT = int(config["ollama"].get("timeout_seconds", 20))
USE_OLLAMA = config.get("use_ollama", True)
CONFIRM_CHROME = config.get("confirm_chrome", False)
USE_KEYWORD_CATCH = config.get("use_keyword_catch", True)
KEYWORD_MIN_LEN = max(1, int(config.get("keyword_min_length", 2)))  # min transcript length to try keyword catch
PATH_CHROME = config["paths"].get("chrome")
PATH_EDGE = config["paths"].get("edge")
PATH_TESSERACT = config["paths"].get("tesseract")
WHISPER_MODEL_NAME = config.get("whisper_model", "base")
STT_ENGINE = config.get("stt_engine", "faster-whisper")
STT_LANGUAGE = config.get("stt_language", "en")
HINGLISH = bool(config.get("hinglish", True))
_tts_cfg = config.get("tts") or {}
TTS_ENGINE = _tts_cfg.get("engine", "piper")
TTS_VOICE = _tts_cfg.get("voice", "en_US-lessac-medium")
TTS_VOICES_DIR = Path(__file__).parent / _tts_cfg.get("voices_dir", "voices")
TTS_SPEED = float(_tts_cfg.get("speed", 1.0))
WHISPER_PROMPT = nova_hinglish.WHISPER_HINT if HINGLISH else None
OLLAMA_KEEP_ALIVE = config["ollama"].get("keep_alive", "30m")
OLLAMA_COMPACT_PROMPT = bool(config["ollama"].get("compact_prompt", True))
LAST_OLLAMA_STATS: dict = {}   # timing breakdown of the last Ollama call (for bench_intent.py)
VAD_ENABLED = bool(config["audio"].get("vad", True))
VAD_ENGINE = config["audio"].get("vad_engine", "silero")
SILENCE_MS = int(config["audio"].get("silence_ms", 700))
MAX_UTTERANCE_SECONDS = float(config["audio"].get("max_utterance_seconds", 10))
WAIT_FOR_SPEECH_SECONDS = float(config["audio"].get("wait_for_speech_seconds", 30))
ENERGY_VAD_MULTIPLIER = float(config["audio"].get("energy_vad_multiplier", 3.0))
_NO_SPEECH = False      # set by record_audio when nobody spoke; speech_to_text skips Whisper
_LAST_AUDIO = None      # last recording (float32 mono) passed straight to faster-whisper
_USING_FASTER = False

# Optional Gemini API (better understanding)
_api_cfg = config.get("api") or {}
GEMINI_API_KEY = _api_cfg.get("gemini_api_key") or os.environ.get("GEMINI_API_KEY")
GEMINI_API_KEY = (GEMINI_API_KEY or "").strip() or None
USE_GEMINI_LLM = bool(GEMINI_API_KEY and _api_cfg.get("use_gemini_llm", False))
GEMINI_MODEL = _api_cfg.get("gemini_model", "gemini-1.5-flash")
GEMINI_TIMEOUT = int(_api_cfg.get("gemini_timeout_seconds", 30))

# Global state for repeat last action
last_action = None
last_query = None

# Audio control globals
TTS_VOLUME = 0.8
MIC_SENSITIVITY = 0.4
IS_MUTED = False

# Lazy-loaded globals
_engine = None
_model = None
_volume_interface = None


class PiperEngine:
    """Natural offline TTS (Piper) with the same interface NOVA uses from pyttsx3."""

    def __init__(self, voice):
        self.voice = voice
        self.volume = 1.0
        self._queue = []

    @classmethod
    def load(cls, model_path: Path):
        try:
            from piper_tts import PiperVoice
        except ImportError:
            from piper import PiperVoice  # older piper-tts versions
        return cls(PiperVoice.load(str(model_path)))

    def setProperty(self, name, value):
        if name == "volume":
            self.volume = float(value)

    def getProperty(self, name):
        return self.volume if name == "volume" else None

    def say(self, text):
        if text:
            self._queue.append(str(text))

    def stop(self):
        self._queue.clear()
        sd.stop()

    def _synth(self, text):
        cfg = None
        try:
            from piper_tts.config import SynthesisConfig
            cfg = SynthesisConfig(length_scale=1.0 / max(TTS_SPEED, 0.1))
        except Exception:
            pass
        chunks = list(self.voice.synthesize(text, cfg) if cfg else self.voice.synthesize(text))
        if not chunks:
            return None, 22050
        audio = np.concatenate([c.audio_float_array for c in chunks]).astype(np.float32)
        return audio, chunks[0].sample_rate

    def runAndWait(self):
        queue, self._queue = self._queue, []
        for text in queue:
            if self.volume <= 0:
                continue
            audio, sr = self._synth(text)
            if audio is not None and audio.size:
                sd.play(np.clip(audio * self.volume, -1.0, 1.0), sr)
                sd.wait()


def _create_engine():
    if TTS_ENGINE == "piper":
        model = TTS_VOICES_DIR / f"{TTS_VOICE}.onnx"
        if model.exists():
            try:
                eng = PiperEngine.load(model)
                print(f"🗣 TTS: Piper ({TTS_VOICE})")
                return eng
            except Exception as e:
                print("⚠️ Piper failed to load, using pyttsx3:", e)
        else:
            print(f"ℹ️ Piper voice not found at {model}. Download it with:\n"
                  f"   python -m piper_tts.download_voices {TTS_VOICE} --download-dir {TTS_VOICES_DIR}\n"
                  "   Using pyttsx3 for now.")
    print("🗣 TTS: pyttsx3")
    return pyttsx3.init()


def get_engine():
    global _engine
    if _engine is None:
        _engine = _create_engine()
    _engine.setProperty('volume', 0.0 if IS_MUTED else TTS_VOLUME)
    return _engine


def get_whisper_model():
    global _model, _USING_FASTER
    if _model is None:
        if STT_ENGINE == "faster-whisper" and _FASTER_WHISPER_AVAILABLE:
            try:
                _model = _FasterWhisperModel(WHISPER_MODEL_NAME, device="cpu", compute_type="int8")
                _USING_FASTER = True
                print(f"⚡ STT: faster-whisper ({WHISPER_MODEL_NAME}, int8)")
                return _model
            except Exception as e:
                print("⚠️ faster-whisper failed, using openai-whisper:", e)
        _model = whisper.load_model(WHISPER_MODEL_NAME)
        _USING_FASTER = False
        print(f"🐢 STT: openai-whisper ({WHISPER_MODEL_NAME})")
    return _model


def get_volume_interface():
    global _volume_interface
    if not _PYCAW_AVAILABLE or _volume_interface is not None:
        return _volume_interface
    try:
        devices = AudioUtilities.GetSpeakers()
        _volume_interface = devices.EndpointVolume
        return _volume_interface
    except Exception:
        return None


# --------------- Audio ---------------
def save_config():
    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(config, f, indent=2)


def calibrate_microphone(seconds: float = 2.0) -> str:
    """
    Capture ambient room sound (no speaking) and store calibrated noise floor.
    """
    global CALIBRATED_NOISE_FLOOR, CALIBRATED_AT
    kwargs = {"samplerate": SAMPLE_RATE, "channels": 1}
    if DEVICE_ID is not None:
        kwargs["device"] = DEVICE_ID
    n = max(1, int(seconds * SAMPLE_RATE))
    print("🔧 Calibrating mic... stay silent.")
    audio = sd.rec(n, **kwargs)
    sd.wait()
    x = np.asarray(audio, dtype=np.float32).reshape(-1)
    if x.size == 0:
        return "Calibration failed"
    x = x - np.mean(x)
    noise_floor = float(np.sqrt(np.mean(x**2)))
    CALIBRATED_NOISE_FLOOR = noise_floor
    CALIBRATED_AT = datetime.now().isoformat(timespec="seconds")
    config.setdefault("audio", {})
    config["audio"]["calibrated_noise_floor"] = CALIBRATED_NOISE_FLOOR
    config["audio"]["calibrated_at"] = CALIBRATED_AT
    save_config()
    return f"Mic calibrated. Noise floor {noise_floor:.5f}"


def preprocess_audio(audio: np.ndarray, sample_rate: int) -> np.ndarray:
    """
    Light-weight denoise pipeline for better STT without increasing record time:
    1) remove DC offset, 2) high-pass filter, 3) adaptive noise gate, 4) normalize.
    """
    x = np.asarray(audio, dtype=np.float32).reshape(-1)
    if x.size == 0:
        return np.zeros((0, 1), dtype=np.float32)

    # Remove DC offset
    x = x - np.mean(x)

    # High-pass filter (keep speech, suppress low-frequency hum/rumble)
    hp = max(20.0, min(HIGHPASS_HZ, (sample_rate / 2.0) - 100.0))
    if hp > 20:
        b, a = signal.butter(2, hp / (sample_rate / 2.0), btype="highpass")
        x = signal.lfilter(b, a, x).astype(np.float32)

    # Estimate noise floor from initial slice
    noise_n = max(1, min(int(NOISE_PROFILE_SECONDS * sample_rate), x.size))
    noise_slice = x[:noise_n]
    measured_noise = float(np.sqrt(np.mean(noise_slice**2)))
    calibrated = float(CALIBRATED_NOISE_FLOOR) if CALIBRATED_NOISE_FLOOR is not None else 0.0
    if calibrated > 0:
        noise_floor = min(measured_noise, calibrated * 2.0)
        noise_floor = max(noise_floor, calibrated)
    else:
        noise_floor = measured_noise
    
    noise_floor = max(noise_floor, 1e-6)

    # Normalize to stable amplitude for recognizer
    peak = float(np.max(np.abs(x)))
    # For quiet mics, we normalize if peak is just 1.5x the noise floor
    if peak > noise_floor * 1.5:
        x = np.clip((x / peak) * 0.95, -1.0, 1.0)

    return x.reshape(-1, 1).astype(np.float32)


# --------------- Voice activity detection (VAD) ---------------
_VAD_FRAME = 512          # 32 ms at 16 kHz (Silero's required frame size)
_vad_model = None         # None = not loaded yet, False = unavailable


def get_vad_model():
    """Load Silero VAD once (ONNX first: works on new torch versions). False if unavailable."""
    global _vad_model
    if _vad_model is None:
        _vad_model = False
        if VAD_ENGINE == "silero" and SAMPLE_RATE == 16000:
            try:
                from silero_vad import load_silero_vad
                try:
                    _vad_model = load_silero_vad(onnx=True)
                except Exception:
                    _vad_model = load_silero_vad()
                print("🎙 VAD: Silero")
            except Exception as e:
                print("ℹ️ Silero VAD unavailable, using energy VAD:", e)
        if _vad_model is False:
            print("🎙 VAD: energy (noise-floor based)")
    return _vad_model


def _energy_threshold() -> float:
    floor = float(CALIBRATED_NOISE_FLOOR) if CALIBRATED_NOISE_FLOOR else 0.003
    return max(floor * ENERGY_VAD_MULTIPLIER, 0.002)


def is_speech_frame(frame: np.ndarray) -> bool:
    model = get_vad_model()
    if model:
        import torch
        return float(model(torch.from_numpy(frame.astype(np.float32)), SAMPLE_RATE)) > 0.5
    x = frame - np.mean(frame)
    return float(np.sqrt(np.mean(x ** 2))) > _energy_threshold()


def record_utterance(max_wait: float, frame_source=None):
    """
    Wait for speech, record until ~SILENCE_MS of silence, return float32 mono audio.
    Returns None if nobody spoke within max_wait seconds.
    frame_source: optional iterable of frames (used by tests instead of the mic).
    """
    model = get_vad_model()
    if model:
        model.reset_states()
    frames_per_sec = SAMPLE_RATE / _VAD_FRAME
    pre_roll = deque(maxlen=int(0.3 * frames_per_sec) + 1)     # keep 300 ms before speech starts
    start_needed = 3                                            # ~100 ms of speech to start
    silence_limit = max(1, int(SILENCE_MS / 1000 * frames_per_sec))
    max_frames = int(MAX_UTTERANCE_SECONDS * frames_per_sec)
    wait_frames = int(max_wait * frames_per_sec)

    def mic_frames():
        kwargs = {"samplerate": SAMPLE_RATE, "channels": 1, "dtype": "float32", "blocksize": _VAD_FRAME}
        if DEVICE_ID is not None:
            kwargs["device"] = DEVICE_ID
        with sd.InputStream(**kwargs) as stream:
            while True:
                block, _ = stream.read(_VAD_FRAME)
                yield block[:, 0].copy()

    voiced, started, run, silence, n = [], False, 0, 0, 0
    for frame in (frame_source if frame_source is not None else mic_frames()):
        n += 1
        speech = is_speech_frame(frame)
        if not started:
            pre_roll.append(frame)
            run = run + 1 if speech else 0
            if run >= start_needed:
                started, voiced = True, list(pre_roll)
            elif n >= wait_frames:
                return None
        else:
            voiced.append(frame)
            silence = 0 if speech else silence + 1
            if silence >= silence_limit or len(voiced) >= max_frames:
                break
    if not started:
        return None
    return np.concatenate(voiced).reshape(-1, 1)


def record_audio(prompt="🎤 Speak now...", max_wait: float | None = None):
    """Record one command. With VAD: stops when you stop talking. Without: fixed DURATION."""
    global _NO_SPEECH, _LAST_AUDIO
    print(prompt)
    _NO_SPEECH = False
    _LAST_AUDIO = None
    if VAD_ENABLED:
        audio = record_utterance(WAIT_FOR_SPEECH_SECONDS if max_wait is None else max_wait)
        if audio is None:
            _NO_SPEECH = True
            return
    else:
        kwargs = {"samplerate": SAMPLE_RATE, "channels": 1}
        if DEVICE_ID is not None:
            kwargs["device"] = DEVICE_ID
        audio = sd.rec(int(DURATION * SAMPLE_RATE), **kwargs)
        sd.wait()
    if PREPROCESS_AUDIO:
        audio = preprocess_audio(audio, SAMPLE_RATE)
    _LAST_AUDIO = np.asarray(audio, dtype=np.float32).reshape(-1)
    write(AUDIO_FILE, SAMPLE_RATE, audio)


def speech_to_text():
    """Transcribe audio with local Whisper (faster-whisper when available)."""
    global _model, _USING_FASTER
    if _NO_SPEECH:
        return ""
    m = get_whisper_model()
    if _USING_FASTER:
        # Pass audio as a numpy array: no file decoding (avoids PyAV version issues, faster)
        audio_in = _LAST_AUDIO
        if audio_in is None:
            from scipy.io import wavfile
            _sr, data = wavfile.read(AUDIO_FILE)
            audio_in = data.astype(np.float32).reshape(-1)
            if data.dtype == np.int16:
                audio_in /= 32768.0
        try:
            text = nova_hinglish.normalize_wake_word(_faster_transcribe(m, audio_in), WAKE_WORD)
            print("🗣 You said:", text)
            return text
        except Exception as e:
            print("⚠️ faster-whisper failed, switching to openai-whisper:", e)
            _model, _USING_FASTER = whisper.load_model(WHISPER_MODEL_NAME), False
            m = _model
    # openai-whisper path (default engine or fallback)
    result = m.transcribe(
        AUDIO_FILE,
        language=None if STT_LANGUAGE == "auto" else STT_LANGUAGE,
        initial_prompt=WHISPER_PROMPT,
        condition_on_previous_text=False,
        no_speech_threshold=0.6,
        logprob_threshold=-1.0,
        temperature=0.0
    )
    text = nova_hinglish.normalize_wake_word((result.get("text") or "").lower().strip(), WAKE_WORD)
    print("🗣 You said:", text)
    return text


def _faster_transcribe(m, audio_in) -> str:
    lang = None if STT_LANGUAGE == "auto" else STT_LANGUAGE
    segments, info = _faster_call(m, audio_in, lang)
    if lang is None and getattr(info, "language", "en") not in ("en", "hi"):
        # short clips are sometimes mis-detected (e.g. as Welsh): retry as English
        segments, info = _faster_call(m, audio_in, "en")
    return " ".join(seg.text for seg in segments).lower().strip()


def _faster_call(m, audio_in, lang):
    return m.transcribe(
        audio_in,
        language=lang,
        initial_prompt=WHISPER_PROMPT,
        beam_size=1,
        temperature=0.0,
        condition_on_previous_text=False,
        no_speech_threshold=0.6,
        log_prob_threshold=-1.0,
        hotwords=WAKE_WORD,          # bias recognition toward "nova"
    )


# --------------- LLM: Ollama (local) + Gemini (cloud, optional) ---------------
def ask_gemini_llm(user_text: str) -> str:
    """Use Gemini API for intent extraction when API key is set."""
    if not _REQUESTS_AVAILABLE or not USE_GEMINI_LLM or not GEMINI_API_KEY:
        return ""
    try:
        r = requests.post(
            f"https://generativelanguage.googleapis.com/v1beta/models/{GEMINI_MODEL}:generateContent?key={GEMINI_API_KEY}",
            headers={"Content-Type": "application/json"},
            json={
                "contents": [
                    {
                        "parts": [
                            {
                                "text": (
                                    f"{INTENT_SYSTEM_PROMPT}\n\n"
                                    f"User command: {user_text}\n\n"
                                    "Return only the single action line."
                                )
                            }
                        ]
                    }
                ],
                "generationConfig": {"temperature": 0.1, "maxOutputTokens": 120},
            },
            timeout=GEMINI_TIMEOUT,
        )
        r.raise_for_status()
        data = r.json()
        candidates = data.get("candidates") or []
        out = ""
        if candidates:
            parts = candidates[0].get("content", {}).get("parts", [])
            if parts:
                out = (parts[0].get("text") or "").lower().strip()
        out = out.split("\n")[0].strip()
        return out
    except Exception as e:
        print("⚠️ Gemini LLM error:", e)
        return ""


def ask_ollama(user_text: str, model: str | None = None, compact: bool | None = None) -> str:
    """Ask local Ollama for a tool call as schema-constrained JSON; return a validated action string."""
    if not _REQUESTS_AVAILABLE or not USE_OLLAMA:
        return ""
    compact = OLLAMA_COMPACT_PROMPT if compact is None else compact
    tools = nova_tools.llm_tool_list(compact) + ("\n" + nova_hinglish.LLM_HINT if HINGLISH else "")
    prompt = nova_tools.LLM_PROMPT.format(tools=tools, text=user_text)
    try:
        r = requests.post(
            OLLAMA_URL,
            json={
                "model": model or OLLAMA_MODEL,
                "prompt": prompt,
                "stream": False,
                "format": nova_tools.llm_json_schema(),
                "options": {"temperature": 0, "num_predict": 64},
                "keep_alive": OLLAMA_KEEP_ALIVE,   # keep llama3 in RAM between commands
            },
            timeout=OLLAMA_TIMEOUT,
        )
        data = r.json()
        raw = (data.get("response") or "").strip()
        LAST_OLLAMA_STATS.clear()
        LAST_OLLAMA_STATS.update({
            "prompt_tokens": data.get("prompt_eval_count", 0),
            "prompt_s": data.get("prompt_eval_duration", 0) / 1e9,
            "gen_tokens": data.get("eval_count", 0),
            "gen_s": data.get("eval_duration", 0) / 1e9,
            "load_s": data.get("load_duration", 0) / 1e9,
        })
    except Exception as e:
        print("⚠️ Ollama error:", e)
        return ""
    try:
        data = json.loads(raw)
        call = nova_tools.build_call(data.get("tool", ""), data.get("args") or {})
    except Exception:
        # Old Ollama without JSON-schema support: treat reply as a classic action line
        call = nova_tools.parse_action(raw.split("\n")[0])
    if call is None:
        print(f"🤷 Ollama gave no valid tool: {raw[:120]}")
        return ""
    return call.action


def warm_up_ollama() -> None:
    """Load the model into RAM at startup so the first command isn't slow."""
    if not (_REQUESTS_AVAILABLE and USE_OLLAMA):
        return
    try:
        requests.post(OLLAMA_URL, json={"model": OLLAMA_MODEL, "prompt": "", "keep_alive": OLLAMA_KEEP_ALIVE},
                      timeout=120)
        print("🔥 Ollama model warmed up")
    except Exception as e:
        print("⚠️ Ollama warm-up failed:", e)


UNKNOWN_LOG = Path(__file__).parent / "unknown_commands.log"


def log_unknown_command(user_text: str) -> None:
    """Record commands NOVA couldn't handle -> your backlog of tools to build next."""
    try:
        with open(UNKNOWN_LOG, "a", encoding="utf-8") as f:
            f.write(f"{datetime.now().isoformat(timespec='seconds')}\t{user_text}\n")
    except Exception:
        pass


YES_WORDS = {"yes", "yeah", "yep", "yup", "confirm", "confirmed", "haan", "han", "ha", "sure",
             "proceed", "send", "bhej", "bhejo", "karo"}
NO_WORDS = {"no", "nope", "cancel", "stop", "don't", "dont", "nahi", "mat"}


def is_yes(reply: str) -> bool:
    """Whole-word confirmation: 'yesterday' or 'yes... no wait' don't count."""
    words = set(re.findall(r"[a-z']+", (reply or "").lower()))
    return bool(words & YES_WORDS) and not (words & NO_WORDS)


def ask_confirmation(question: str) -> bool:
    set_state("confirm", question)
    get_engine().say(question)
    get_engine().runAndWait()
    record_audio("🎤 Say yes to confirm or no to cancel...", max_wait=8)
    return is_yes(speech_to_text())


# --------------- Rule-based fallback (offline when Ollama is down) ---------------
def _has(t: str, phrase: str) -> bool:
    """Whole-word / whole-phrase match (so 'cut' doesn't fire on 'execute')."""
    phrase = phrase.strip()
    return re.search(r"(?<![\w'])" + re.escape(phrase) + r"(?![\w'])", t) is not None


def rule_based_intent(text: str) -> str:
    t = text.lower().strip()
    if not t or len(t) < 2:
        return "do nothing"

    # Websites first: "open youtube.com" opens the site, it is not a YouTube search
    m_site = re.match(r"^(?:open|go to|visit)\s+(?:website\s+)?((?:https?://)?[\w\-]+(?:\.[\w\-]+)*\.(?:com|in|org|net|io|dev|ai|co|edu|gov|me|app|tv|info|xyz|gg|ly)(?:/\S*)?)$", t.rstrip("."))
    if m_site:
        url = m_site.group(1)
        return f"open url {url if url.startswith('http') else 'https://' + url}"

    # Files and Folders (Must be before apps so 'file' doesn't trigger 'open files')
    t_clean = re.sub(r"[^\w\s.\-]", "", t).rstrip(".").strip()  # keep file extensions
    if t_clean.startswith("create file "):
        filename = t_clean.replace("create file ", "", 1).strip()
        if filename:
            return f"create file {filename}"
    if t_clean.startswith("delete file "):
        filename = t_clean.replace("delete file ", "", 1).strip()
        if filename:
            return f"delete file {filename}"
    if t_clean.startswith("create folder ") or t_clean.startswith("make folder "):
        foldername = t_clean.replace("create folder ", "", 1).replace("make folder ", "", 1).strip()
        if foldername:
            return f"create folder {foldername}"
    if t_clean.startswith("delete folder ") or t_clean.startswith("remove folder "):
        foldername = t_clean.replace("delete folder ", "", 1).replace("remove folder ", "", 1).strip()
        if foldername:
            return f"delete folder {foldername}"

    # Apps
    if re.search(r"\b(open\s+)?notepad\b", t):
        return "open notepad"
    if re.search(r"\b(open\s+)?chrome\b", t):
        return "open chrome"
    if re.search(r"\b(open\s+)?edge\b", t):
        return "open edge"
    if _has(t, "recycle bin") or _has(t, "trash"):
        return "open recycle bin"
    if re.search(r"\b(open\s+)?(files?|explorer|file\s+explorer)\b", t):
        return "open files"
    if re.search(r"\b(open\s+)?calculator\b", t):
        return "open calculator"
    if re.search(r"\b(open\s+)?task\s+manager\b", t):
        return "open task manager"
    if re.search(r"\b(open\s+)?settings\b", t):
        return "open settings"
    if re.search(r"\b(open\s+)?(cmd|command\s+prompt)\b", t):
        return "open cmd"
    if re.search(r"\b(open\s+)?powershell\b", t):
        return "open powershell"
    if re.search(r"\b(open\s+)?paint\b", t):
        return "open paint"
    if re.search(r"\b(open\s+)?sticky\s+notes\b", t):
        return "open sticky notes"
    if re.search(r"\b(open\s+)?desktop\b", t):
        return "open desktop"
    if re.search(r"\b(open\s+)?documents\b", t):
        return "open documents"
    if re.search(r"\b(open\s+)?downloads\b", t):
        return "open downloads"
    if (
        re.search(r"\bopen\s+chatgpt\b", t)
        or re.search(r"\bopen\s+chat\s+gpt\b", t)
        or re.search(r"\bopen\s+chat\s*gpt\b", t)
    ):
        return "open chatgpt"
    m_app = re.search(r"\bopen\s+app\s+(.+)$", t.strip())
    if m_app:
        app_name = m_app.group(1).strip()[:200]
        if app_name:
            return f"open app {app_name}"
    
    # Catch generic "open X"
    if t.startswith("open ") and len(t.split()) <= 4:
        app_name = t[5:].strip().replace("the ", "")
        known = ["notepad", "chrome", "edge", "files", "calculator", "settings", "cmd", "powershell", "paint", "desktop", "documents", "downloads", "chatgpt"]
        if app_name and app_name not in known and "url" not in app_name:
            return f"open app {app_name}"
    if re.search(r"\bopen\s+teams\b", t):
        return "open app teams"
    if re.search(r"\bopen\s+outlook\b", t):
        return "open app outlook"

    # Browser
    if (_has(t, "google") or _has(t, "chrome")) and (_has(t, "search") or _has(t, "find")):
        q = re.sub(r"^(.*?)(search|find)\s+(for\s+)?", "", t, flags=re.I)
        q = re.sub(r"^(?:on\s+)?(?:google|chrome)\s+(?:for\s+)?", "", q, flags=re.I)
        q = re.sub(r"\s+(on|in)\s+(google|chrome).*$", "", q, flags=re.I).strip()
        if q:
            return f"google search {q}"
    if _has(t, "youtube") and (_has(t, "search") or _has(t, "play") or _has(t, "find") or _has(t, "dhundo")):
        q = re.sub(r"^(.*?)(search|play|find|dhundo)\s+(for\s+)?", "", t, flags=re.I)
        q = re.sub(r"\s+(on|in|pe)\s+youtube.*$", "", q, flags=re.I).strip()
        q = re.sub(r"^youtube\s*pe\s*", "", q, flags=re.I).strip()
        if q:
            return f"youtube search {q}"
        return "youtube search " + t.replace("youtube", "").replace("search", "").replace("play", "").replace("dhundo", "").replace("pe", "").strip() or "music"
    # Handle "youtube pe <query>" even when user does not say "search/play"
    m_yt = re.search(r"\byoutube\s*pe\s+(.+)$", t, flags=re.I)
    if m_yt:
        q = m_yt.group(1).strip()
        if q:
            return f"youtube search {q}"
        
    # WhatsApp
    m_wa = re.search(r"whatsapp\s+(.+?)\s+ko\s+message\s+bhejo\s+(.+)$", t)
    if m_wa:
        return f"whatsapp message {m_wa.group(1).strip()} | {m_wa.group(2).strip()}"
    if _has(t, "open url") or _has(t, "open website") or _has(t, "go to"):
        url = t.replace("open url", "").replace("open website", "").replace("go to", "").strip()
        if url and len(url) > 3:
            if not url.startswith("http"):
                url = "https://" + url
            return f"open url {url}"

    # Mouse
    if re.search(r"\b(scroll\s+)?down\b", t) and _has(t, "scroll") or _has(t, "scroll down"):
        return "scroll down"
    if _has(t, "scroll up"):
        return "scroll up"
    if _has(t, "scroll left"):
        return "scroll left"
    if _has(t, "scroll right"):
        return "scroll right"
    if _has(t, "move mouse up") or _has(t, "mouse up"):
        return "move mouse up"
    if _has(t, "move mouse down") or _has(t, "mouse down"):
        return "move mouse down"
    if _has(t, "click center") or _has(t, "click middle") or _has(t, "center click"):
        return "click center"
    if _has(t, "move left") or _has(t, "mouse left"):
        return "move mouse left"
    if _has(t, "move right") or _has(t, "mouse right"):
        return "move mouse right"
    if _has(t, "double click"):
        return "double click"
    if _has(t, "right click"):
        return "right click"

    # Keyboard / typing
    if _has(t, "type ") and len(t) > 6:
        rest = t.split("type", 1)[1].strip()
        if rest and not rest.startswith("text"):
            return f"type text {rest}"
        return f"type text {rest.replace('text', '').strip()}" if rest else "do nothing"
    m_keys = re.search(r"\bpress\s+(?:the\s+)?(?:keys?\s+)?([a-z0-9 +]+?)(?:\s+keys?)?$", t.rstrip(".!"))
    if m_keys:
        return f"press keys {m_keys.group(1)}"
    if re.search(r"\bpress\s+(key\s+)?(enter|tab|escape|space|backspace|delete)\b", t):
        key = re.search(r"(enter|tab|escape|space|backspace|delete)", t)
        if key:
            return f"press key {key.group(1)}"
    if _has(t, "alt f4") or _has(t, "close window") or _has(t, "close this"):
        return "close window"
    if _has(t, "minimize"):
        return "minimize window"
    if _has(t, "maximize"):
        return "maximize window"
    if t.startswith("run command "):
        return f"run command {t.replace('run command ', '', 1).strip()}"
    if _has(t, "snap left") or _has(t, "snap window left"):
        return "snap window left"
    if _has(t, "snap right") or _has(t, "snap window right"):
        return "snap window right"
    if _has(t, "show desktop") or _has(t, "desktop") and not _has(t, "open"):
        return "show desktop"
    if _has(t, "task view"):
        return "task view"
    if _has(t, "next window") or _has(t, "switch window"):
        return "next window"
    if re.search(r"\bcopy\b", t) and not _has(t, "paste"):
        m = re.search(r"\bcopy\s+(?:the\s+)?(?:text\s+)?(.+)$", t.strip())
        if m:
            rest = m.group(1).strip()
            rest = re.sub(r"\s+(from|on)\s+(the\s+)?screen\s*$", "", rest, flags=re.I).strip()
            if re.match(r"^(from|on)\s+(the\s+)?screen\s*$", rest, flags=re.I):
                return "copy"
            rest = re.sub(r"^(the\s+word\s+|the\s+words?\s+)", "", rest, flags=re.I).strip()
            if rest.lower() in ("text", "the", "the text", "the word", "words", "word"):
                return "copy"
            if rest and len(rest) <= 500:
                return f"copy text {rest}"
        return "copy"
    if _has(t, "paste"):
        return "paste"
    if _has(t, "cut"):
        return "cut"
    if _has(t, "select all"):
        return "select all"
    if _has(t, "undo"):
        return "undo"
    if _has(t, "redo"):
        return "redo"
    if _has(t, "read clipboard") or _has(t, "clipboard"):
        return "read clipboard"
    if _has(t, "what time") or _has(t, "what's the time") or _has(t, "current time"):
        return "what time"
    if _has(t, "what date") or _has(t, "what's the date") or _has(t, "today's date"):
        return "what date"
    if _has(t, "calibrate mic") or _has(t, "microphone calibration") or _has(t, "calibrate microphone"):
        return "calibrate mic"
    if _has(t, "calibration status") or _has(t, "mic status"):
        return "calibration status"
    if _has(t, "reset calibration") or _has(t, "clear calibration"):
        return "reset calibration"
    if _has(t, "refresh") or _has(t, "reload"):
        return "refresh"
    if _has(t, "go back") or _has(t, "back") and _has(t, "go"):
        return "go back"
    if _has(t, "go forward") or _has(t, "forward"):
        return "go forward"
    if _has(t, "new tab"):
        return "new tab"
    if _has(t, "close tab"):
        return "close tab"
    if _has(t, "play") and not _has(t, "pause") or _has(t, "play pause"):
        return "play pause"
    if _has(t, "pause") and not _has(t, "play"):
        return "play pause"
    if _has(t, "next track") or _has(t, "next song"):
        return "next track"
    if _has(t, "previous track") or _has(t, "previous song") or _has(t, "last track"):
        return "previous track"
    if _has(t, "lock computer") or _has(t, "lock pc") or _has(t, "lock screen"):
        return "lock computer"
    if _has(t, "sleep") and _has(t, "computer") or t.strip() == "sleep":
        return "sleep"
    if _has(t, "shutdown") or _has(t, "shut down"):
        return "shutdown"
    if _has(t, "restart") or _has(t, "reboot"):
        return "restart"

    # Screen
    if _has(t, "read screen") or _has(t, "read the screen") or _has(t, "what's on screen"):
        return "read screen"
    if _has(t, "screenshot") or _has(t, "take screenshot") or _has(t, "capture screen"):
        return "take screenshot"

    # Volume
    if re.search(r"\bvolume\s+up\b", t) or _has(t, "turn up volume"):
        return "volume up"
    if re.search(r"\bvolume\s+down\b", t) or _has(t, "turn down volume"):
        return "volume down"
    if _has(t, "mute") and not _has(t, "unmute"):
        return "mute volume"
    if _has(t, "unmute"):
        return "unmute volume"

    # Repeat
    if _has(t, "repeat") and (_has(t, "last") or _has(t, "again") or _has(t, "that")):
        return "repeat last action"

    # Greetings / appreciation last, so "type hello world" isn't a greeting
    filler = {"hello", "hi", "hey", "greetings", "namaste", "nova", "bhai", "brother", "bro",
              "there", "buddy", "good", "morning", "evening", "afternoon", "yo"}
    leftover = [w for w in re.findall(r"[a-z']+", t) if w not in filler]
    if len(t.split()) <= 5 and len(leftover) <= 1:
        if any(_has(t, w) for w in ("hello", "hi", "hey", "greetings", "namaste")):
            return "greet"
    if len(t.split()) <= 5:
        if any(_has(t, w) for w in ("thank you", "thanks", "appreciate", "amazing",
                                     "good job", "great work", "awesome", "nice", "shukriya",
                                     "very good", "well done", "great job", "perfect", "excellent",
                                     "badhiya", "shabash", "bahut accha")):
            return "appreciate"

    return "do nothing"


def _normalize_for_keywords(text: str) -> str:
    """Normalize transcript for keyword matching: lower, single spaces, no punctuation."""
    if not text:
        return ""
    t = text.lower().strip()
    t = re.sub(r"[^\w\s]", " ", t)
    t = re.sub(r"\s+", " ", t)
    return t.strip()


def keyword_catch(text: str) -> str:
    """
    Last-resort fuzzy match: fires when ALL keywords of an entry appear as whole words.
    Only tools marked keyword_ok in nova_tools can be triggered this way, so a misheard
    word can never shut down, delete, close a window or run a command.
    """
    if not USE_KEYWORD_CATCH or not text or len(text.strip()) < KEYWORD_MIN_LEN:
        return "do nothing"
    norm = _normalize_for_keywords(text)
    if not norm:
        return "do nothing"
    words = set(norm.split())
    short = len(norm.split()) <= 5
    for keywords, action in KEYWORD_ACTIONS:
        if not all(kw in words for kw in keywords):
            continue
        if len(keywords) == 1 and not short:
            continue  # single-word triggers only for short, garbled commands
        if action == "youtube search":
            rest = " ".join(w for w in norm.split() if w not in ("youtube", "search", "play", "find"))
            if len(rest) > 1:
                return f"youtube search {rest}"
            continue
        call = nova_tools.parse_action(action)
        if call and call.tool.keyword_ok:
            return action
    return "do nothing"


def normalize_decision_action(decision: str, user_text: str = "") -> str:
    """
    Normalize imperfect LLM/rule outputs into supported canonical actions.
    Helps route near-miss YouTube intents (e.g. "open youtube and search...").
    """
    d = (decision or "").strip().lower()
    if not d:
        return "do nothing"
    if d.startswith("open url "):
        return d  # a website (e.g. youtube.com) is not a YouTube search

    if "youtube" in d:
        if d.startswith("youtube search "):
            return d

        m = re.search(r"\b(search|find|play)\s+(.+?)\s+(?:on|in|pe)\s+youtube\b", d)
        if m:
            q = m.group(2).strip(" .,!?:;")
            if q:
                return f"youtube search {q}"

        m = re.search(r"\byoutube\b.*?\b(search|find|play)\s+(?:for\s+)?(.+)$", d)
        if m:
            q = m.group(2).strip(" .,!?:;")
            q = re.sub(r"\b(on|in|pe)\s+youtube\b", "", q).strip()
            if q:
                return f"youtube search {q}"

        m = re.search(r"\byoutube(?:\s+pe)?\s+(.+)$", d)
        if m:
            q = m.group(1).strip(" .,!?:;")
            q = re.sub(r"\b(search|find|play)\b", "", q).strip()
            if q:
                return f"youtube search {q}"

        return "youtube search"

    if d == "open0 calculator":
        return "open calculator"

    return d


def extract_youtube_query(text: str) -> str:
    """Extract a likely YouTube query from raw transcript text."""
    t = (text or "").strip().lower()
    if not t:
        return ""

    # remove wake word if present
    if WAKE_WORD and WAKE_WORD in t:
        t = t.replace(WAKE_WORD, " ").strip()

    # Common forms:
    # "search lofi on youtube", "find xyz on youtube", "play xyz on youtube"
    m = re.search(r"\b(?:search|find|play)\s+(.+?)\s+(?:on|in|pe)\s+youtube\b", t)
    if m:
        return m.group(1).strip(" .,!?:;")

    # "youtube pe xyz dhundo", "youtube pe xyz"
    m = re.search(r"\byoutube\s*pe\s+(.+)$", t)
    if m:
        q = re.sub(r"\b(?:dhundo|search|find|play)\b", "", m.group(1), flags=re.I).strip()
        return q.strip(" .,!?:;")

    # "youtube search xyz" / "search youtube xyz"
    m = re.search(r"\byoutube\s+(?:search|find|play)\s+(.+)$", t)
    if m:
        return m.group(1).strip(" .,!?:;")
    m = re.search(r"\b(?:search|find|play)\s+youtube\s+(.+)$", t)
    if m:
        return m.group(1).strip(" .,!?:;")

    # Generic fallback: if youtube exists, strip obvious control words
    if "youtube" in t:
        q = re.sub(r"\byoutube\b", " ", t)
        q = re.sub(r"\b(?:search|find|play|on|in|pe|for|please|open)\b", " ", q)
        q = re.sub(r"\s+", " ", q).strip(" .,!?:;")
        return q

    return ""


def perform_youtube_search_input(query: str) -> None:
    """
    Reliable YouTube in-page search:
    - Try to focus browser window
    - Use '/' shortcut to focus search box
    - Paste query (fallback to typing), then Enter
    """
    q = (query or "").strip()
    if not q:
        return

    # Give Chrome a moment to come to foreground naturally after launch.
    time.sleep(1.2)

    # Single submit; do not repeat typing after first Enter.
    for _ in range(1):
        pyautogui.press("esc")
        time.sleep(0.15)
        pyautogui.press("/")
        time.sleep(0.35)
        # Do not use Ctrl+A here; if focus is wrong it selects all page content.
        if _PYPERCLIP_AVAILABLE:
            try:
                pyperclip.copy(q)
                pyautogui.hotkey("ctrl", "v")
            except Exception:
                pyautogui.typewrite(q, interval=0.04)
        else:
            pyautogui.typewrite(q, interval=0.04)
        time.sleep(0.15)
        pyautogui.press("enter")
        break


def _validated(decision: str, user_text: str) -> str:
    """Normalize, then accept only actions that pass the tool registry."""
    d = normalize_decision_action(decision, user_text)
    if d == "youtube search":  # bare search: pull the query from what was said
        q = extract_youtube_query(user_text)
        d = f"youtube search {q}" if q else ""
    call = nova_tools.parse_action(d)
    if call is None:
        if d and d != "do nothing":
            print(f"🚫 Rejected invalid action: {d!r}")
        return ""
    return call.action


_POLITE = re.compile(r"^(?:(?:please|nova|hey|ok|okay|can you|could you)\s+)+|\s+please$")


def _clean_command(text: str) -> str:
    t = re.sub(r"[^\w\s.\-|]", " ", (text or "").lower())
    t = re.sub(r"\s+", " ", t).strip().rstrip(".").strip()
    return _POLITE.sub("", t).strip()


def decide_action(user_text: str) -> str:
    """Gemini -> Ollama -> rules -> keyword catch. Every tier is validated by the registry."""
    if len(re.sub(r"[^\w]", "", user_text or "")) < 2:
        return "do nothing"  # silence / noise: never ask the LLM to guess
    if HINGLISH:
        english = nova_hinglish.to_english(user_text)
        if english != user_text:
            print(f"🇮🇳 Hinglish -> {english!r}")
            user_text = english
    # Fast path: exact command phrase ("scroll down", "open notepad") skips the LLM entirely
    fast = nova_tools.parse_action(_clean_command(user_text))
    if fast:
        return fast.action
    # Short commands: trust the rules first (instant); long sentences go to the LLM
    if len(_clean_command(user_text).split()) <= 6:
        quick = _validated(rule_based_intent(user_text), user_text)
        if quick:
            return quick
    tiers = []
    if USE_GEMINI_LLM:
        tiers.append(ask_gemini_llm)
    if USE_OLLAMA:
        tiers.append(ask_ollama)
    tiers.append(rule_based_intent)
    if USE_KEYWORD_CATCH:
        tiers.append(keyword_catch)
    for tier in tiers:
        action = _validated(tier(user_text), user_text)
        if action:
            return action
    log_unknown_command(user_text)
    return "do nothing"


# --------------- Screen OCR (Tesseract) ---------------
# OEM 3 = LSTM; PSM 6 = single uniform text block (good for focused UI); PSM 3 = full page auto
_TESS_CONFIG_BLOCK = "--oem 3 --psm 6"
_TESS_CONFIG_PAGE = "--oem 3 --psm 3"


def _ensure_tesseract_cmd() -> None:
    if PATH_TESSERACT and os.path.isfile(PATH_TESSERACT):
        pytesseract.pytesseract.tesseract_cmd = PATH_TESSERACT


def preprocess_image_for_ocr(img: "Image.Image") -> "Image.Image":
    """Grayscale, contrast, mild sharpen, 2× upscale — improves UI text OCR."""
    if img.mode not in ("L", "RGB"):
        img = img.convert("RGB")
    gray = img.convert("L")
    gray = ImageOps.autocontrast(gray, cutoff=1)
    gray = ImageEnhance.Sharpness(gray).enhance(1.25)
    w, h = gray.size
    max_side = 8000
    gray = gray.resize(
        (min(w * 2, max_side), min(h * 2, max_side)),
        Image.LANCZOS,
    )
    return gray


def _ocr_word_entries(img: "Image.Image", config: str) -> list[dict]:
    """Parse image_to_data into word entries with line/block for phrase matching."""
    d = pytesseract.image_to_data(img, config=config, output_type=pytesseract.Output.DICT)
    n = len(d.get("text", []))
    words: list[dict] = []
    for i in range(n):
        txt = (d["text"][i] or "").strip()
        try:
            conf = int(d["conf"][i])
        except (ValueError, TypeError, KeyError):
            conf = -1
        if conf < 0 or not txt:
            continue
        words.append(
            {
                "text": txt,
                "line": d["line_num"][i],
                "block": d["block_num"][i],
                "par": d["par_num"][i],
            }
        )
    return words


def _norm_ocr_token(s: str) -> str:
    return re.sub(r"[^\w]", "", (s or "").lower())


def _find_phrase_in_word_sequence(words: list[dict], phrase: str) -> str | None:
    """Match consecutive OCR words to the user phrase (punctuation-tolerant)."""
    tokens = [_norm_ocr_token(t) for t in phrase.split() if _norm_ocr_token(t)]
    if not tokens:
        return None
    ocr_tokens = [_norm_ocr_token(w["text"]) for w in words]
    m = len(tokens)
    for i in range(len(words) - m + 1):
        if ocr_tokens[i : i + m] == tokens:
            return " ".join(words[j]["text"] for j in range(i, i + m))
    return None


def _extract_phrase_from_flat_ocr(ocr_text: str, phrase: str) -> str | None:
    """Find phrase in full OCR string (case/spacing tolerant)."""
    if not phrase.strip():
        return None
    ocr = ocr_text or ""
    flat = re.sub(r"\s+", " ", ocr.strip())
    pl = re.sub(r"\s+", " ", phrase.strip())
    tl = flat.lower()
    idx = tl.find(pl.lower())
    if idx >= 0:
        return flat[idx : idx + len(pl)]
    return None


def find_on_screen_text_to_copy(phrase: str) -> tuple[str | None, str]:
    """
    Locate user phrase on screen via OCR; return (exact substring to put on clipboard, error detail).
    """
    if not _OCR_AVAILABLE:
        return None, "OCR not available"
    if not phrase.strip():
        return None, "empty phrase"
    phrase = phrase.strip()[:500]
    raw = pyautogui.screenshot()
    img = preprocess_image_for_ocr(raw)
    _ensure_tesseract_cmd()

    flats: list[str] = []
    for cfg in (_TESS_CONFIG_BLOCK, _TESS_CONFIG_PAGE):
        try:
            words = _ocr_word_entries(img, cfg)
            hit = _find_phrase_in_word_sequence(words, phrase)
            if hit:
                return hit, ""
        except Exception:
            pass
        try:
            flat = (pytesseract.image_to_string(img, config=cfg) or "").strip()
            flats.append(flat)
            hit = _extract_phrase_from_flat_ocr(flat, phrase)
            if hit:
                return hit, ""
        except Exception:
            pass

    merged = "\n".join(flats)
    hit = _extract_phrase_from_flat_ocr(merged, phrase)
    if hit:
        return hit, ""
    return None, "not found"


def copy_phrase_to_clipboard(phrase: str) -> str:
    """OCR screen, copy only the matched phrase to the clipboard (pyperclip)."""
    if not _PYPERCLIP_AVAILABLE:
        return "Clipboard not available"
    found, err = find_on_screen_text_to_copy(phrase)
    if not found:
        return (
            f'Could not find "{phrase[:60]}" on screen. '
            f"{err or 'Try clearer text or zoom in.'}"
        )
    try:
        pyperclip.copy(found)
        preview = found[:80] + ("..." if len(found) > 80 else "")
        return f"Copied to clipboard: {preview}"
    except Exception as e:
        return f"Clipboard error: {e}"


def ocr_screen_for_reading(max_chars: int = 900) -> str:
    """Single capture, preprocessed OCR; pick richer result from two page-segmentation modes."""
    if not _OCR_AVAILABLE:
        return ""
    raw = pyautogui.screenshot()
    img = preprocess_image_for_ocr(raw)
    _ensure_tesseract_cmd()
    chunks: list[str] = []
    for cfg in (_TESS_CONFIG_BLOCK, _TESS_CONFIG_PAGE):
        try:
            chunks.append((pytesseract.image_to_string(img, config=cfg) or "").strip())
        except Exception:
            chunks.append("")
    text = max(chunks, key=len) if chunks else ""
    if not text.strip() and chunks:
        text = chunks[0] or ""
    text = re.sub(r"\s+", " ", (text or "").strip())
    return text[:max_chars]


def open_url_in_browser(url: str) -> None:
    """Open a https URL in Chrome when path is set; same behavior as open url."""
    if PATH_CHROME and os.path.isfile(PATH_CHROME):
        subprocess.Popen([PATH_CHROME, url])
    else:
        subprocess.Popen(["chrome", url])


def resolve_app_shortcut(name: str) -> str | None:
    """Resolve shortcut name against config app_shortcuts (case-insensitive, spaces vs underscores)."""
    raw = (name or "").strip()
    if not raw:
        return None
    apps = config.get("app_shortcuts") or {}

    def norm_key(s: str) -> str:
        return re.sub(r"[\s_]+", "_", s.strip().lower())

    target = norm_key(raw)
    for k, v in apps.items():
        if not isinstance(v, str) or not v.strip():
            continue
        if norm_key(str(k)) == target:
            return v.strip()
    return None


def launch_shortcut_target(path_or_url: str) -> None:
    """Open URL in browser; otherwise run file / hand off to OS (Windows: startfile)."""
    p = os.path.expandvars(os.path.expanduser((path_or_url or "").strip()))
    if re.match(r"^https?://", p, re.I):
        open_url_in_browser(p)
        return
    if os.path.isfile(p):
        subprocess.Popen([p], shell=False)
        return
    if sys.platform == "win32":
        os.startfile(p)
    else:
        subprocess.Popen(["xdg-open", p])


# --------------- Execute actions ---------------
#def execute_action(action: str) -> str:
def execute_action(action: str, original_text: str = "") -> str:
    global last_action, last_query, CALIBRATED_NOISE_FLOOR, CALIBRATED_AT
    if not action or action == "do nothing":
        return "I did nothing"

    action = action.lower().strip()

    # ---- Safety gate: everything must be a known, valid tool ----
    call = nova_tools.parse_action(action)
    if call is None:
        log_unknown_command(original_text or action)
        return "Sorry, I can't do that yet"
    action = call.action
    if call.risk == nova_tools.CONFIRM and call.tool.name not in nova_tools.SELF_CONFIRMING:
        print(f"⚠️ Needs confirmation: {action}")
        if not ask_confirmation(f"Are you sure you want to {action}?"):
            return "Cancelled"

    if action == "greet":
        last_action = action
        return "Hello Ateeb bhai. I am Nova, your voice agent."

    if action == "appreciate":
        last_action = action
        responses = [
            "Glad it actually made a difference — that's what matters.",
            "That means a lot — happy I could contribute.",
            "Anytime — keep it coming if you need more help.",
            "Haha, I'll take that — just doing my job well.",
            "Glad I could help out.",
            "Of course, happy to assist!"
        ]
        return random.choice(responses)

    if action.startswith("run command"):
        command = action.replace("run command", "").strip()
        last_action = action
        
        # Audio confirmation before doing something dangerous
        get_engine().say(f"Should I run the command: {command}?")
        get_engine().runAndWait()
        
        print(f"⚠️ Agent wants to run command: {command}")
        
        set_state("confirm", "Say yes to confirm or no to cancel")
        record_audio()
        confirmation = speech_to_text()
        
        if is_yes(confirmation):
            try:
                subprocess.Popen(command, shell=True)
                return f"Executed command: {command}"
            except Exception as e:
                return f"Command execution failed: {e}"
        else:
            return "Command cancelled."

    # ----- Files and Folders -----
    if action.startswith("create file "):
        filename = action.replace("create file ", "").strip()
        desktop = get_desktop_path()
        filepath = os.path.join(desktop, filename)
        try:
            with open(filepath, 'w') as f:
                pass
            last_action = action
            return f"Created file {filename} on Desktop"
        except Exception as e:
            return f"Failed to create file: {e}"

    if action.startswith("delete file "):
        filename = action.replace("delete file ", "").strip()
        desktop = get_desktop_path()
        filepath = os.path.join(desktop, filename)
        if not os.path.exists(filepath):
            return f"File {filename} not found on Desktop"
        
        get_engine().say(f"Are you sure you want to delete the file {filename}?")
        get_engine().runAndWait()
        print(f"⚠️ Agent wants to delete file: {filepath}")
        set_state("confirm", "Say yes to confirm or no to cancel")
        record_audio()
        confirmation = speech_to_text()
        
        if is_yes(confirmation):
            try:
                os.remove(filepath)
                return f"Deleted file {filename}"
            except Exception as e:
                return f"Failed to delete file: {e}"
        else:
            return "File deletion cancelled."

    if action.startswith("create folder "):
        foldername = action.replace("create folder ", "").strip()
        desktop = get_desktop_path()
        folderpath = os.path.join(desktop, foldername)
        try:
            os.makedirs(folderpath, exist_ok=True)
            last_action = action
            return f"Created folder {foldername} on Desktop"
        except Exception as e:
            return f"Failed to create folder: {e}"

    if action.startswith("delete folder "):
        foldername = action.replace("delete folder ", "").strip()
        desktop = get_desktop_path()
        folderpath = os.path.join(desktop, foldername)
        if not os.path.exists(folderpath):
            return f"Folder {foldername} not found on Desktop"
        
        get_engine().say(f"Are you sure you want to delete the folder {foldername}?")
        get_engine().runAndWait()
        print(f"⚠️ Agent wants to delete folder: {folderpath}")
        set_state("confirm", "Say yes to confirm or no to cancel")
        record_audio()
        confirmation = speech_to_text()
        
        if is_yes(confirmation):
            try:
                shutil.rmtree(folderpath)
                return f"Deleted folder {foldername}"
            except Exception as e:
                return f"Failed to delete folder: {e}"
        else:
            return "Folder deletion cancelled."

    # ----- Apps -----
    if action == "open notepad":
        subprocess.Popen("notepad.exe")
        last_action = action
        return "Opening Notepad"

    if action == "open chrome":
        if CONFIRM_CHROME:
            get_engine().say("Should I open Chrome?")
            get_engine().runAndWait()
            record_audio()
            if not is_yes(speech_to_text()):
                return "Cancelled"
        if PATH_CHROME and os.path.isfile(PATH_CHROME):
            subprocess.Popen([PATH_CHROME, "--start-maximized"])
        else:
            subprocess.Popen(["cmd", "/c", "start", "chrome", "--start-maximized"])
        last_action = action
        return "Opening Chrome"

    if action == "open edge":
        if PATH_EDGE and os.path.isfile(PATH_EDGE):
            subprocess.Popen(PATH_EDGE)
        else:
            subprocess.Popen(["cmd", "/c", "start", "msedge"])
        last_action = action
        return "Opening Microsoft Edge"

    if "open files" in action:
        subprocess.Popen("explorer.exe")
        last_action = action
        return "Opening File Explorer"

    if "open calculator" in action:
        subprocess.Popen("calc.exe")
        last_action = action
        return "Opening Calculator"

    if "open task manager" in action:
        subprocess.Popen("taskmgr.exe")
        last_action = action
        return "Opening Task Manager"

    if "open settings" in action:
        subprocess.Popen(["cmd", "/c", "start", "ms-settings:"])
        last_action = action
        return "Opening Settings"

    if "open cmd" in action:
        subprocess.Popen("cmd.exe")
        last_action = action
        return "Opening Command Prompt"

    if "open powershell" in action:
        subprocess.Popen("powershell.exe")
        last_action = action
        return "Opening PowerShell"

    if "open paint" in action:
        subprocess.Popen("mspaint.exe")
        last_action = action
        return "Opening Paint"

    if "open sticky notes" in action:
        subprocess.Popen("start ms-stickynotes:", shell=True)
        last_action = action
        return "Opening Sticky Notes"

    if "open desktop" in action:
        subprocess.Popen(["explorer", os.path.join(os.environ.get("USERPROFILE", ""), "Desktop")])
        last_action = action
        return "Opening Desktop folder"

    if "open documents" in action:
        subprocess.Popen(["explorer", os.path.join(os.environ.get("USERPROFILE", ""), "Documents")])
        last_action = action
        return "Opening Documents folder"

    if action == "open recycle bin":
        subprocess.Popen(["explorer", "shell:RecycleBinFolder"])
        last_action = action
        return "Opening Recycle Bin"
    if "open downloads" in action:
        subprocess.Popen(["explorer", os.path.join(os.environ.get("USERPROFILE", ""), "Downloads")])
        last_action = action
        return "Opening Downloads folder"

    a_norm = re.sub(r"\s+", " ", action.strip())
    if a_norm == "open chatgpt" or a_norm == "open chat gpt" or re.fullmatch(r"open\s+chat\s*gpt", action.strip()):
        url = resolve_app_shortcut("chatgpt") or "https://chatgpt.com"
        open_url_in_browser(url)
        last_action = action
        return "Opening ChatGPT"

    if action.startswith("open app "):
        name = action[len("open app ") :].strip()
        if not name:
            return "Say open app and the shortcut name, for example open app teams"
        target = resolve_app_shortcut(name)
        if not target:
            print(f"No config.json shortcut named '{name}'. Falling back to Windows Search...")
            pyautogui.press("win")
            time.sleep(0.5)
            pyautogui.write(name, interval=0.05)
            time.sleep(1.0)
            pyautogui.press("enter")
            last_action = action
            return f"Opening {name} via Start Menu"
        try:
            launch_shortcut_target(target)
        except Exception as e:
            return f"Could not open shortcut: {e}"
        last_action = action
        return f"Opening {name}"

    # ----- WhatsApp -----
    if action.startswith("whatsapp message"):
        parts = action.replace("whatsapp message", "", 1).split("|")
        if len(parts) == 2:
            contact = parts[0].strip()
            message = parts[1].strip()
            
            # 1. Open WhatsApp
            target = resolve_app_shortcut("whatsapp")
            if target:
                launch_shortcut_target(target)
            else:
                pyautogui.press("win")
                time.sleep(0.5)
                pyautogui.write("whatsapp", interval=0.05)
                time.sleep(1.0)
                pyautogui.press("enter")
                
            time.sleep(4.0)
            
            # 2. Search the contact
            pyautogui.hotkey("ctrl", "f")
            time.sleep(1.0)
            pyautogui.write(contact, interval=0.05)
            time.sleep(2.5)
            
            # 3. Open the chat
            pyautogui.press("down")
            time.sleep(0.5)
            pyautogui.press("enter")
            time.sleep(1.5)
            
            # 4. Type the message
            pyautogui.write(message, interval=0.05)
            
            # 5. Ask: "Bhejun?"
            get_engine().say("Bhejun?")
            get_engine().runAndWait()
            
            print(f"⚠️ Agent wants to send WhatsApp message to {contact}.")
            
            set_state("confirm", "Say yes to confirm or no to cancel")
            record_audio()
            confirmation = speech_to_text()
            
            if is_yes(confirmation):  # whole words; "nahi" no longer counts as "ha"
                pyautogui.press("enter")
                last_action = action
                return f"Sent WhatsApp message to {contact}"
            else:
                pyautogui.hotkey("ctrl", "a")
                pyautogui.press("backspace")
                return "WhatsApp message cancelled."
        else:
            return "Please specify both contact and message for WhatsApp."

    # ----- Web Search -----
    if action.startswith("youtube search"):
        query = action.replace("youtube search", "").strip()
        if not query:
            query = extract_youtube_query(original_text)
        if not query:
            query = last_query
        if not query:
            return "No search query detected"
        last_query = query
        last_action = f"youtube search {query}"
        
        # Open YouTube first, then type query in search box.
        if PATH_CHROME and os.path.isfile(PATH_CHROME):
            subprocess.Popen([PATH_CHROME, "--start-maximized", "https://www.youtube.com"])
        else:
            subprocess.Popen(["cmd", "/c", "start", "chrome", "--start-maximized", "https://www.youtube.com"])

        # Wait for page load and then inject query into YouTube search.
        time.sleep(4.0)
        perform_youtube_search_input(query)

        return f"Searching YouTube for {query}"

    if action.startswith("google search") or action.startswith("chrome search"):
        query = action.replace("google search", "").replace("chrome search", "").strip() or last_query
        if not query:
            return "No search query detected"
        last_query = query
        last_action = f"google search {query}"
        import urllib.parse
        url = f"https://www.google.com/search?q={urllib.parse.quote(query)}"
        if PATH_CHROME and os.path.isfile(PATH_CHROME):
            subprocess.Popen([PATH_CHROME, "--start-maximized", url])
        else:
            subprocess.Popen(["cmd", "/c", "start", "chrome", "--start-maximized", url])
        return f"Searching Google for {query}"

    # ----- Open URL -----
    if action.startswith("open url "):
        url = action.replace("open url", "").strip()
        if not url.startswith("http"):
            url = "https://" + url
        open_url_in_browser(url)
        last_action = action
        return f"Opening {url}"

    # ----- Scroll -----
    if "scroll down" in action:
        pyautogui.scroll(-800)
        last_action = action
        return "Scrolling down"
    if "scroll up" in action:
        pyautogui.scroll(800)
        last_action = action
        return "Scrolling up"
    if "scroll left" in action:
        try:
            if hasattr(pyautogui, "hscroll"):
                pyautogui.hscroll(-200)
            else:
                pyautogui.hotkey("shift"); pyautogui.scroll(200)
        except Exception:
            pyautogui.hotkey("shift"); pyautogui.scroll(200)
        last_action = action
        return "Scrolling left"
    if "scroll right" in action:
        try:
            if hasattr(pyautogui, "hscroll"):
                pyautogui.hscroll(200)
            else:
                pyautogui.hotkey("shift"); pyautogui.scroll(-200)
        except Exception:
            pyautogui.hotkey("shift"); pyautogui.scroll(-200)
        last_action = action
        return "Scrolling right"

    # ----- Mouse -----
    if "click center" in action:
        w, h = pyautogui.size()
        pyautogui.click(w // 2, h // 2)
        last_action = action
        return "Clicked center"
    if "move mouse left" in action:
        pyautogui.moveRel(-200, 0, duration=0.3)
        last_action = action
        return "Moved mouse left"
    if "move mouse right" in action:
        pyautogui.moveRel(200, 0, duration=0.3)
        last_action = action
        return "Moved mouse right"
    if "double click" in action:
        pyautogui.doubleClick()
        last_action = action
        return "Double clicked"
    if "right click" in action:
        pyautogui.rightClick()
        last_action = action
        return "Right clicked"
    if "move mouse up" in action:
        pyautogui.moveRel(0, -200, duration=0.3)
        last_action = action
        return "Moved mouse up"
    if "move mouse down" in action:
        pyautogui.moveRel(0, 200, duration=0.3)
        last_action = action
        return "Moved mouse down"

    # ----- Clipboard / edit shortcuts -----
    if action.startswith("copy text "):
        phrase = action[len("copy text ") :].strip()
        if not phrase:
            return "Say what to copy, for example copy text hello world"
        msg = copy_phrase_to_clipboard(phrase)
        last_action = action
        return msg
    if action.strip() == "copy":
        pyautogui.hotkey("ctrl", "c")
        last_action = action
        return "Copy"
    if action.strip() == "paste":
        pyautogui.hotkey("ctrl", "v")
        last_action = action
        return "Paste"
    if action.strip() == "cut":
        pyautogui.hotkey("ctrl", "x")
        last_action = action
        return "Cut"
    if "select all" in action:
        pyautogui.hotkey("ctrl", "a")
        last_action = action
        return "Select all"
    if action.strip() == "undo":
        pyautogui.hotkey("ctrl", "z")
        last_action = action
        return "Undo"
    if action.strip() == "redo":
        pyautogui.hotkey("ctrl", "y")
        last_action = action
        return "Redo"

    # ----- Type text -----
    if action.startswith("type text "):
        to_type = action.replace("type text", "").strip()
        if to_type:
            if _PYPERCLIP_AVAILABLE:
                try:
                    pyperclip.copy(to_type)
                    pyautogui.hotkey("ctrl", "v")
                    last_action = action
                    return f"Typed: {to_type[:50]}{'...' if len(to_type) > 50 else ''}"
                except Exception:
                    pass
            pyautogui.typewrite(to_type, interval=0.05)
            last_action = action
            return f"Typed: {to_type[:50]}{'...' if len(to_type) > 50 else ''}"
        return "Nothing to type"

    # ----- Press key(s) -----
    if action.startswith("press key") or action.startswith("press keys"):
        key_str = action.replace("press keys", "").replace("press key", "").strip()
        parts = key_str.split()
        if parts:
            pyautogui.hotkey(*parts[:4])  # hotkey supports 1 to 4 keys gracefully
            last_action = action
            return f"Pressed {'+'.join(parts[:4])}"
        return "Specify keys"

    # ----- Window -----
    if "close window" in action:
        pyautogui.hotkey("alt", "f4")
        last_action = action
        return "Closing window"
    if "minimize window" in action:
        pyautogui.hotkey("win", "down")
        last_action = action
        return "Minimized window"
    if "maximize window" in action:
        pyautogui.hotkey("win", "up")
        last_action = action
        return "Maximized window"
    if "snap window left" in action:
        pyautogui.hotkey("win", "left")
        last_action = action
        return "Snapped window left"
    if "snap window right" in action:
        pyautogui.hotkey("win", "right")
        last_action = action
        return "Snapped window right"
    if "show desktop" in action:
        pyautogui.hotkey("win", "d")
        last_action = action
        return "Show desktop"
    if "task view" in action:
        pyautogui.hotkey("win", "tab")
        last_action = action
        return "Task view"
    if "next window" in action:
        pyautogui.hotkey("alt", "tab")
        last_action = action
        return "Next window"

    # ----- Screen -----
    if "read screen" in action:
        if not _OCR_AVAILABLE:
            return "OCR not available. Install pytesseract and Tesseract."
        try:
            text = ocr_screen_for_reading(900)
            last_action = action
            if text:
                return "Screen contains: " + text[:220].replace("\n", " ")
            return "No text found on screen"
        except Exception as e:
            return f"OCR error: {e}"

    if "take screenshot" in action:
        path = os.path.join(os.getcwd(), "screenshot.png")
        pyautogui.screenshot().save(path)
        last_action = action
        return f"Screenshot saved to {path}"

    if "read clipboard" in action:
        if _PYPERCLIP_AVAILABLE:
            try:
                content = pyperclip.paste() or ""
                content = (content[:300] + "..." if len(content) > 300 else content).strip()
                last_action = action
                if content:
                    return "Clipboard: " + content.replace("\n", " ")[:150]
                return "Clipboard is empty"
            except Exception as e:
                return f"Clipboard error: {e}"
        return "Clipboard not available"

    if "what time" in action:
        now = datetime.now()
        msg = now.strftime("%I %M %p").lstrip("0").replace(" 0", " ")
        last_action = action
        return f"The time is {msg}"

    if "what date" in action:
        now = datetime.now()
        msg = now.strftime("%A, %B %d, %Y")
        last_action = action
        return f"Today is {msg}"

    if "calibrate mic" in action:
        last_action = action
        return calibrate_microphone(seconds=2.0)

    if "calibration status" in action:
        last_action = action
        if CALIBRATED_NOISE_FLOOR is None:
            return "Mic is not calibrated yet"
        stamp = CALIBRATED_AT or "unknown time"
        return f"Calibration active. Noise floor {float(CALIBRATED_NOISE_FLOOR):.5f}, set at {stamp}"

    if "reset calibration" in action:
        CALIBRATED_NOISE_FLOOR = None
        CALIBRATED_AT = None
        config.setdefault("audio", {})
        config["audio"]["calibrated_noise_floor"] = None
        config["audio"]["calibrated_at"] = None
        save_config()
        last_action = action
        return "Calibration reset"

    if action.strip() == "refresh":
        pyautogui.press("f5")
        last_action = action
        return "Refresh"
    if "go back" in action:
        pyautogui.hotkey("alt", "left")
        last_action = action
        return "Go back"
    if "go forward" in action:
        pyautogui.hotkey("alt", "right")
        last_action = action
        return "Go forward"
    if "new tab" in action:
        pyautogui.hotkey("ctrl", "t")
        last_action = action
        return "New tab"
    if "close tab" in action:
        pyautogui.hotkey("ctrl", "w")
        last_action = action
        return "Close tab"

    if "play pause" in action:
        pyautogui.press("playpause")
        last_action = action
        return "Play pause"
    if "next track" in action:
        pyautogui.press("nexttrack")
        last_action = action
        return "Next track"
    if "previous track" in action:
        pyautogui.press("prevtrack")
        last_action = action
        return "Previous track"

    if "lock computer" in action:
        if sys.platform == "win32":
            try:
                import ctypes
                ctypes.windll.user32.LockWorkStation()
                last_action = action
                return "Computer locked"
            except Exception as e:
                return f"Lock failed: {e}"
        return "Lock not supported on this platform"
    if action.strip() == "sleep":
        if sys.platform == "win32":
            try:
                subprocess.Popen(["rundll32.exe", "powrprof.dll,SetSuspendState", "0", "1", "0"])
                last_action = action
                return "Going to sleep"
            except Exception as e:
                return f"Sleep failed: {e}"
        return "Sleep not supported on this platform"
    if action.strip() == "shutdown":
        if sys.platform == "win32":
            try:
                subprocess.Popen(["shutdown", "/s", "/t", "0"])
                last_action = action
                return "Shutting down"
            except Exception as e:
                return f"Shutdown failed: {e}"
        return "Shutdown not supported on this platform"
    if action.strip() == "restart":
        if sys.platform == "win32":
            try:
                subprocess.Popen(["shutdown", "/r", "/t", "0"])
                last_action = action
                return "Restarting"
            except Exception as e:
                return f"Restart failed: {e}"
        return "Restart not supported on this platform"

    # ----- Volume -----
    if "volume up" in action:
        vol = get_volume_interface()
        if vol:
            try:
                vol.SetMasterVolumeLevelScalar(min(1.0, vol.GetMasterVolumeLevelScalar() + 0.1), None)
                last_action = action
                return "Volume up"
            except Exception:
                pass
        return "Volume control not available"
    if "volume down" in action:
        vol = get_volume_interface()
        if vol:
            try:
                vol.SetMasterVolumeLevelScalar(max(0.0, vol.GetMasterVolumeLevelScalar() - 0.1), None)
                last_action = action
                return "Volume down"
            except Exception:
                pass
        return "Volume control not available"
    if "mute volume" in action:
        vol = get_volume_interface()
        if vol:
            try:
                vol.SetMute(1, None)
                last_action = action
                return "Muted"
            except Exception:
                pass
        return "Volume control not available"
    if "unmute volume" in action:
        vol = get_volume_interface()
        if vol:
            try:
                vol.SetMute(0, None)
                last_action = action
                return "Unmuted"
            except Exception:
                pass
        return "Volume control not available"

    # ----- Repeat -----
    if "repeat last action" in action:
        if last_action:
            return execute_action(last_action)
        return "No previous action to repeat"

    # return "i did nothing"

    # Valid tool but no handler matched (shouldn't happen) -> log it
    log_unknown_command(original_text or action)
    return "Sorry, I can't do that yet"


# --------------- Events for the web dashboard ---------------
_EVENT_CB = None                 # set by main(); web_app passes its broadcaster
_COMMAND_LOCK = threading.Lock() # voice and typed commands never run at the same time


def emit_event(event_type: str, payload) -> None:
    if _EVENT_CB:
        try:
            _EVENT_CB(event_type, payload)
        except Exception as e:
            print("Event error:", e)


def set_state(state: str, detail: str = "") -> None:
    """state: sleeping | listening | thinking | working | confirm"""
    emit_event("state", {"state": state, "detail": detail})


def speak(text: str) -> None:
    get_engine().say(text)
    get_engine().runAndWait()


def handle_command(user_text: str, source: str = "voice", stt_s: float = 0.0) -> str:
    """Decide + execute one command, report it to the dashboard, speak the reply."""
    with _COMMAND_LOCK:
        emit_event("heard", {"text": user_text, "source": source})
        set_state("thinking")
        t_intent = time.perf_counter()
        decision = decide_action(user_text)
        intent_s = time.perf_counter() - t_intent
        print("🧠 Decided:", decision)

        if decision == "do nothing":
            print("🛑 No action taken")
            reply = "Sorry, I can't do that yet" if len(user_text.split()) >= 2 or source == "typed" else ""
            emit_event("result", {"said": user_text, "action": None, "reply": reply, "ok": False,
                                  "source": source, "timing": {"stt": stt_s, "intent": intent_s,
                                                               "action": 0.0, "total": stt_s + intent_s}})
            if reply:
                speak(reply)
            return reply

        set_state("working", decision)
        t_act = time.perf_counter()
        result = execute_action(decision, original_text=user_text)
        act_s = time.perf_counter() - t_act
        total = stt_s + intent_s + act_s
        print(f"⏱ STT {stt_s:.2f}s | intent {intent_s:.2f}s | action {act_s:.2f}s | "
              f"total {total:.2f}s after you stopped speaking")
        ok = not any(w in result.lower() for w in ("cancel", "fail", "can't", "not found", "not available"))
        emit_event("result", {"said": user_text, "action": decision, "reply": result, "ok": ok,
                              "source": source, "timing": {"stt": stt_s, "intent": intent_s,
                                                           "action": act_s, "total": total}})
        print("✅ Agent:", result)
        speak(result)
        return result


# --------------- Main loop ---------------
def main(event_callback=None):
    global _EVENT_CB
    _EVENT_CB = event_callback
    if sys.platform == "win32":
        try:
            import pythoncom
            pythoncom.CoInitialize()
        except Exception:
            pass

    emit_event('init', {'wake_word': WAKE_WORD, 'stop_phrase': STOP_WAKE_WORD})
    set_state('sleeping', 'Starting up...')
    print("🤖 Local Voice Agent (offline task automation)")
    print("   Wake word:", WAKE_WORD)
    print("   Stop phrase:", STOP_WAKE_WORD)
    if USE_GEMINI_LLM:
        print("   Intent: Gemini", GEMINI_MODEL, "(cloud)")
    elif USE_OLLAMA:
        print("   Intent: Ollama (local)", OLLAMA_MODEL)
    else:
        print("   Intent: rules + keyword catch")
    print("   Press Ctrl+C to exit completely, or say 'stop nova'.\n")

    if AUTO_CALIBRATE_ON_STARTUP:
        msg = calibrate_microphone(seconds=max(0.5, AUTO_CALIBRATE_SECONDS))
        print("🔧", msg)
        speak(msg)

    # Load heavy models now (in parallel) so the first command is fast
    threading.Thread(target=warm_up_ollama, daemon=True).start()
    get_whisper_model()
    get_vad_model()
    get_engine()

    active_mode = False
    set_state('sleeping')
    while True:
        if active_mode:
            record_audio("🎤 Speak now (listening for command)...")
        else:
            record_audio(f"💤 Waiting for wake word '{WAKE_WORD}'...")

        t_stt = time.perf_counter()
        user_text = speech_to_text()
        stt_s = time.perf_counter() - t_stt
        if not user_text:
            continue  # nobody spoke: keep waiting quietly

        # Stop phrases (exact, or misheard split words like 'stop. nova.')
        if STOP_WAKE_WORD in user_text or (("stop" in user_text or "exit" in user_text or "quit" in user_text or "bye" in user_text) and WAKE_WORD in user_text) or user_text in ["stop", "exit", "quit"]:
            print("🔴 Exiting agent completely.")
            set_state('sleeping', 'NOVA has stopped')
            speak("Goodbye")
            sys.exit(0)

        if not active_mode:
            if WAKE_WORD not in user_text:
                print("😴 Wake word not detected. Ignoring.")
                continue
            active_mode = True
            user_text = user_text.replace(WAKE_WORD, "").strip(" ,.")
            print("🟢 Listening mode ON")
            set_state('listening')
            speak("Listening mode on")
            if len(user_text) < 2:
                continue  # only the wake word: wait for the command
        elif "sleep agent" in user_text or "stop listening" in user_text:
            active_mode = False
            print("🔴 Listening mode OFF")
            set_state('sleeping')
            speak("Listening mode off")
            continue

        handle_command(user_text, "voice", stt_s)
        set_state('listening' if active_mode else 'sleeping')


if __name__ == "__main__":
    main()