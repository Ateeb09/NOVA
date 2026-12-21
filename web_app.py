import json
import queue
import threading
from collections import deque

from flask import Flask, Response, jsonify, render_template, request

import voice_agent

app = Flask(__name__)

# ---------------- Live events (Server-Sent Events) ----------------
# Every open browser tab gets its own queue, so all tabs see every event.
_clients: list[queue.Queue] = []
_clients_lock = threading.Lock()
_history: deque = deque(maxlen=60)          # replayed to tabs opened later
_last_state = {"state": "sleeping", "detail": "Starting up..."}


def on_agent_event(evt_type, payload):
    """Callback passed to voice_agent: fan the event out to every open tab."""
    global _last_state
    msg = f"data: {json.dumps({'type': evt_type, 'payload': payload})}\n\n"
    if evt_type == "state":
        _last_state = payload
    elif evt_type in ("heard", "result", "init"):
        _history.append(msg)
    with _clients_lock:
        for q in list(_clients):
            q.put(msg)


@app.route("/")
def index():
    return render_template("index.html", wake_word=voice_agent.WAKE_WORD,
                           stop_phrase=voice_agent.STOP_WAKE_WORD)


@app.route("/events")
def events():
    q: queue.Queue = queue.Queue()
    with _clients_lock:
        _clients.append(q)
    backlog = list(_history) + [
        f"data: {json.dumps({'type': 'state', 'payload': _last_state})}\n\n"]

    def stream():
        try:
            for m in backlog:
                yield m
            while True:
                try:
                    yield q.get(timeout=15)
                except queue.Empty:
                    yield ": keep-alive\n\n"
        finally:
            with _clients_lock:
                if q in _clients:
                    _clients.remove(q)

    return Response(stream(), content_type="text/event-stream",
                    headers={"Cache-Control": "no-cache"})


# ---------------- Typed commands ----------------
@app.route("/command", methods=["POST"])
def command():
    text = str((request.json or {}).get("text", "")).strip()[:300]
    if len(text) < 2:
        return jsonify({"status": "error", "message": "Type a command first"}), 400
    threading.Thread(target=voice_agent.handle_command, args=(text.lower(), "typed"),
                     daemon=True).start()
    return jsonify({"status": "ok"})


# ---------------- Settings ----------------
@app.route("/set-volume", methods=["POST"])
def set_volume():
    data = request.json
    vol_percent = float(data.get("volume", 80))
    vol_scale = vol_percent / 100.0

    voice_agent.TTS_VOLUME = vol_scale
    if hasattr(voice_agent, '_engine') and voice_agent._engine:
        current_mute = getattr(voice_agent, 'IS_MUTED', False)
        voice_agent._engine.setProperty('volume', 0.0 if current_mute else vol_scale)

    return jsonify({"status": "ok", "volume": vol_scale})


@app.route("/set-mic", methods=["POST"])
def set_mic():
    data = request.json
    sens_percent = float(data.get("sensitivity", 40))
    sens_scale = sens_percent / 100.0
    multiplier = 10.0 - (sens_scale * 9.5)

    voice_agent.MIC_SENSITIVITY = sens_scale
    voice_agent.NOISE_GATE_MULTIPLIER = multiplier
    # Energy VAD: higher sensitivity = lower speech threshold (1.5x .. 6x the noise floor)
    voice_agent.ENERGY_VAD_MULTIPLIER = 6.0 - sens_scale * 4.5
    return jsonify({"status": "ok", "sensitivity": sens_scale, "multiplier": multiplier})


@app.route("/toggle-mute", methods=["POST"])
def toggle_mute():
    data = request.json
    muted = bool(data.get("muted", False))

    voice_agent.IS_MUTED = muted
    if hasattr(voice_agent, '_engine') and voice_agent._engine:
        vol = getattr(voice_agent, 'TTS_VOLUME', 0.8)
        voice_agent._engine.setProperty('volume', 0.0 if muted else vol)

    return jsonify({"status": "ok", "muted": muted})


def start_background_agent():
    print("Starting voice agent background thread...")
    agent_thread = threading.Thread(target=voice_agent.main, args=(on_agent_event,), daemon=True)
    agent_thread.start()


if __name__ == "__main__":
    start_background_agent()
    print("Dashboard: http://127.0.0.1:5000")
    # 127.0.0.1 = local only: never expose NOVA's controls to other devices on the network
    app.run(host="127.0.0.1", port=5000, debug=False, use_reloader=False, threaded=True)