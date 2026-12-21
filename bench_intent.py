"""
Benchmark local Ollama models for NOVA intent detection: accuracy + latency.

    python bench_intent.py                      # tests the models below that you have pulled
    python bench_intent.py llama3:latest qwen2.5:3b

Pull extra models first, e.g.:  ollama pull qwen2.5:3b
"""
import statistics
import sys
import time

import requests

import voice_agent as va

DEFAULT_MODELS = ["llama3:latest", "gemma3:1b", "qwen2.5:3b", "qwen2.5:1.5b", "llama3.2:3b"]

# Long / natural commands: the ones that actually reach the LLM
CASES = [
    ("could you open up the calculator for me", "open calculator"),
    ("i want to listen to some arijit singh songs on youtube", "youtube search arijit singh"),
    ("youtube pe lofi music chalao", "youtube search lofi"),
    ("search google for the weather in bangalore today", "google search weather in bangalore"),
    ("can you make the sound a bit louder please", "volume up"),
    ("i can't hear anything turn the volume down a little", "volume down"),
    ("take a picture of my screen", "take screenshot"),
    ("what is written on my screen right now", "read screen"),
    ("go to the previous page in the browser", "go back"),
    ("start whatsapp for me", "open app whatsapp"),
    ("make a new folder called project files on my desktop", "create folder project files"),
    ("what's the time right now", "what time"),
    ("move this window to the left side of the screen", "snap window left"),
    ("tell me a joke about cats", None),              # not a tool -> must be "do nothing"
    ("i am feeling hungry today", None),
]


def score(got: str, expected) -> bool:
    got = (got or "").lower()
    if expected is None:
        return got == ""
    return bool(got) and got.startswith(expected.split()[0]) and all(
        w in got for w in expected.split()[:3])


def installed_models() -> set:
    base = va.OLLAMA_URL.rsplit("/api/", 1)[0]
    try:
        return {m["name"] for m in requests.get(f"{base}/api/tags", timeout=5).json()["models"]}
    except Exception as e:
        sys.exit(f"Cannot reach Ollama ({e}). Is it running?")


def bench(model: str, compact: bool):
    va.ask_ollama("open notepad", model=model, compact=compact)  # warm up (load into RAM)
    times, correct, misses, stats = [], 0, [], []
    for text, expected in CASES:
        t = time.perf_counter()
        got = va.ask_ollama(text, model=model, compact=compact)
        times.append(time.perf_counter() - t)
        stats.append(dict(va.LAST_OLLAMA_STATS))
        if score(got, expected):
            correct += 1
        else:
            misses.append(f"    '{text}' -> '{got or 'do nothing'}' (expected '{expected or 'do nothing'}')")
    med = lambda k: statistics.median(st.get(k, 0) for st in stats)
    breakdown = (med("prompt_tokens"), med("prompt_s"), med("gen_tokens"), med("gen_s"))
    return correct, statistics.median(times), max(times), misses, breakdown


if __name__ == "__main__":
    va.USE_OLLAMA = True
    have = installed_models()
    models = sys.argv[1:] or [m for m in DEFAULT_MODELS if m in have]
    print(f"Testing {len(models)} model(s) on {len(CASES)} commands...\n")
    rows = []
    for m in models:
        if m not in have:
            print(f"⏭  {m}: not installed (ollama pull {m})")
            continue
        for compact in (False, True):
            label = f"{m} [{'compact' if compact else 'full'}]"
            print(f"▶ {label} ...")
            c, med, worst, misses, bd = bench(m, compact)
            rows.append((label, c, med, worst, bd))
            print("\n".join(misses) if misses else "    all correct")
    print(f"\n{'model [prompt]':<28}{'acc':>6}{'median':>9}{'worst':>8}   {'prompt tok/time':>16}  {'gen tok/time':>13}")
    for label, c, med, worst, (pt, ps, gt, gs) in sorted(rows, key=lambda r: (-r[1], r[2])):
        print(f"{label:<28}{c:>3}/{len(CASES):<3}{med:>8.2f}s{worst:>7.2f}s   {pt:>6.0f} / {ps:>5.2f}s  {gt:>5.0f} / {gs:>5.2f}s")
    print("\nIf 'prompt time' dominates -> use compact_prompt. Pick the fastest row with top accuracy:")
    print('config.json -> "ollama": {"model": "...", "compact_prompt": true/false}')