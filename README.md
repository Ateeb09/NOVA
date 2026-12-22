# NOVA: offline voice assistant for Windows

NOVA controls your computer by voice, in **English and Hinglish**, without sending anything to the cloud.
Speech recognition, intent understanding, and the voice reply all run locally on a laptop CPU.

> “Nova, youtube pe lofi gaane chalao” → opens YouTube and searches *lofi songs*, within about 2 seconds of you finishing the sentence.

![NOVA dashboard](docs/dashboard-light.png)

---

## What it can do

| Area | Examples |
|---|---|
| Apps | “open notepad”, “whatsapp kholo”, “open app vlc” (any installed app) |
| Browser | “search google for weather in bangalore”, “youtube pe arijit ke gaane chalao”, “open youtube.com”, “go back”, “new tab” |
| Typing & clipboard | “type hello world”, “hello world likho”, “press control c”, “copy”, “paste” |
| Mouse & windows | “scroll down”, “neeche scroll karo”, “snap window left”, “minimize window” |
| Media & volume | “volume badhao”, “mute”, “next track”, “play pause” |
| Screen | “read screen” (OCR, read aloud), “screenshot lo” |
| Files | “create file notes.txt”, “create folder photos” (on the Desktop) |
| System | “lock computer”, “what's the time”, “time kya hai” |
| Guarded actions | shutdown, restart, sleep, delete file/folder, run command, WhatsApp message: **always ask for a spoken “yes” first** |

81 actions in total, all defined in one registry ([`nova_tools.py`](nova_tools.py)).
125 tested phrases (99 English, 26 Hinglish) work even with the LLM switched off; with Ollama running, other wordings work too.

---

## How it works

```mermaid
flowchart TD
    MIC([Microphone]) --> VAD["Silero VAD<br/>records only while you speak"]
    VAD --> STT["faster-whisper (int8)<br/>+ Hinglish prompt"]
    STT --> WAKE{"Wake word<br/>'nova'?"}
    WAKE -- no --> MIC
    WAKE -- yes --> HING["Hinglish normalizer<br/>'notepad kholo' → 'open notepad'"]

    subgraph INTENT["Intent: fastest tier that answers wins"]
        direction LR
        FAST["1. Exact command<br/>(instant)"] --> RULES["2. Rules for short commands<br/>(instant)"]
        RULES --> LLM["3. Local LLM via Ollama<br/>qwen2.5:3b, JSON-schema output"]
        LLM --> KW["4. Keyword catch<br/>(safe actions only)"]
    end

    HING --> FAST
    KW --> REG["Tool registry<br/>validates name + arguments"]
    REG --> GATE{"Risky action?"}
    GATE -- yes --> CONFIRM["Ask: 'Are you sure?'<br/>needs spoken yes"]
    GATE -- no --> EXEC
    CONFIRM -- yes --> EXEC["Execute<br/>pyautogui · subprocess · OCR · pycaw"]
    EXEC --> TTS["Piper TTS<br/>natural offline voice"]
    EXEC --> UI["Web dashboard<br/>live events (SSE)"]
```

**Design choices**

- **Everything goes through the registry.** No tier, not even the LLM, can run an action that isn't registered, and every argument is validated. File names with `..` or slashes are rejected, so “delete folder ..” cannot reach outside the Desktop.
- **The LLM is the slow path, not the default.** Exact phrases and short commands are matched instantly. Only longer, natural sentences go to the local model.
- **No code generation.** An earlier version executed Python written by the LLM; that was removed. Commands NOVA can't handle are logged to `unknown_commands.log`, which becomes the backlog of tools to add.
- **Every stage degrades gracefully.** No Silero → energy-based VAD. faster-whisper fails → openai-whisper. No Piper voice → pyttsx3. Ollama down → rules and keywords.

---

## Performance

Measured on a Windows 11 laptop (Intel, CPU-only inference).

### Speech to action

| Stage | Before | After | What changed |
|---|---|---|---|
| Recording | fixed 5.0 s window | ends ~0.7 s after you stop | Silero VAD. On a sample command it kept **1.7 s of a 5.0 s** recording |
| Speech-to-text | openai-whisper | **1.25–1.47 s** | faster-whisper `small`, int8, audio passed in memory |
| Intent (long sentences) | 4.5–6.3 s | **0.95 s** median | qwen2.5:3b + compact prompt + `127.0.0.1` fix |
| Intent (short commands) | 4.5 s | **~0 s** | exact match / rules skip the LLM |

Every command prints its own timing line (speech-to-text, intent, action and total), so you can check these numbers on your own machine.

### Choosing the intent model

`python bench_intent.py` runs 15 natural commands (including 2 that must be rejected) through each local model:

| Model | Prompt | Accuracy | Median latency |
|---|---|---|---|
| llama3 8B | full | **15/15** | 2.94 s |
| **qwen2.5:3b** (default) | compact | **14/15** | **0.95 s** |
| qwen2.5:3b | full | 12/15 | 1.00 s |
| llama3 8B | compact | 13/15 | 3.12 s |
| gemma3:1b | full | 6/15 | – |

qwen2.5:3b is 3× faster than llama3, and its one miss (“tell me a joke” → a Google search) is harmless.

### A 2-second bug worth knowing about

The benchmark also reports Ollama's own timings, and they didn't add up: the model needed about 0.4 s, but each call took 3.3 s.
The cause was `localhost`. On Windows, Python tries IPv6 (`::1`) first, Ollama listens only on IPv4, and every request waited about 2 s for the fallback:

| URL | Time per request |
|---|---|
| `http://localhost:11434` | 2.03 s |
| `http://127.0.0.1:11434` | 0.01 s |

---

## Safety

![NOVA asking for confirmation before a shutdown](docs/dashboard-confirm.png)

| Protection | Details |
|---|---|
| Spoken confirmation | shutdown, restart, sleep, deletes, shell commands, WhatsApp messages |
| Whole-word yes/no | “yesterday” isn't a yes; “nahi” isn't a “ha” |
| No accidental triggers | misheard single words can never shut down, delete, close a window or run a command |
| Argument validation | URLs, key names, file names (no path traversal), length limits |
| No `exec()` | LLM output is data, never code |
| Local only | the dashboard listens on `127.0.0.1`; API keys come from environment variables |

---

## Quick start

**Requirements:** Windows 10/11, Python 3.10+, a microphone, [Ollama](https://ollama.com).

```powershell
git clone https://github.com/Ateeb09/NOVA.git
cd NOVA
pip install -r requirements.txt

ollama pull qwen2.5:3b
python -m piper_tts.download_voices en_US-lessac-medium --download-dir voices
```

Run with the dashboard (recommended):

```powershell
python web_app.py
```

Then open http://127.0.0.1:5000. Or run in the terminal only: `python voice_agent.py`.

**Using it:** say **“nova”** and your command (“nova, open notepad”). NOVA stays in listening mode for follow-ups.
Say **“stop listening”** to pause, and **“stop nova”** to quit. You can also type commands in the dashboard.

Optional: [Tesseract OCR](https://github.com/UB-Mannheim/tesseract/wiki) for “read screen”.

---

## Configuration

NOVA runs with built-in defaults. To change them, create `config.json` (it's git-ignored). Common settings:

| Key | Default | Meaning |
|---|---|---|
| `wake_word` | `"nova"` | Phrase that wakes NOVA |
| `ollama.model` | `"qwen2.5:3b"` | Local model for intent |
| `ollama.compact_prompt` | `true` | Shorter prompt; faster on CPU |
| `whisper_model` | `"small"` | `tiny` / `base` / `small` / `medium` |
| `stt_language` | `"en"` | `"en"` (with Hinglish hint) or `"auto"` |
| `hinglish` | `true` | Understand Hinglish commands |
| `audio.silence_ms` | `700` | Silence that ends a command |
| `tts.engine` | `"piper"` | `"piper"` or `"pyttsx3"` |
| `tts.speed` | `1.0` | Voice speed |
| `app_shortcuts` | ChatGPT, Teams, Outlook | Voice shortcuts to URLs or `.exe` paths |

---

## Project structure

```
voice_agent.py      Main loop: VAD → STT → intent → registry → execute → TTS
nova_tools.py       Tool registry: 81 actions, risk levels, argument validation, LLM schema
nova_hinglish.py    Hinglish → English command rules + Whisper prompt
web_app.py          Flask dashboard: live events (SSE), typed commands, settings
templates/, static/ Dashboard UI (no internet needed)
bench_intent.py     Intent model benchmark: accuracy + latency breakdown
test_nova.py        51 tests (hardware mocked; runs anywhere in ~3 s)
```

## Tests and benchmarks

```powershell
python test_nova.py        # 51 tests: intents, Hinglish, safety, VAD, TTS, dashboard
python bench_intent.py     # compare Ollama models on your machine
```

The tests cover intent routing, Hinglish rules, false positives (“i think so” must do nothing),
path traversal, confirmation gates, VAD on a real recording, and that every registered tool has a handler.

---

## Roadmap

- [ ] **Screen understanding:** Windows UI Automation to click buttons and fill fields by name (“click Send”)
- [ ] **Multi-step tasks:** plan → act → check the screen → continue
- [ ] Custom “nova” wake-word model (openWakeWord)
- [ ] Hindi voice replies
- [ ] One-click installer and tray app

## Tech stack

Python · faster-whisper · Silero VAD · Ollama (qwen2.5:3b) · Piper TTS · Flask + Server-Sent Events · pyautogui · Tesseract OCR · pycaw

## License

MIT