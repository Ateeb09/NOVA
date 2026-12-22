"""
NOVA offline test suite: tests intent pipeline + audio preprocessing + Flask routes
without mic, Windows, Whisper, or Ollama. Run from the project folder:
    python test_nova.py
"""
import sys, types, os, unittest
from unittest import mock

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)

# ---- Stub hardware / Windows-only modules (only if not importable) ----
def _stub(name, **attrs):
    m = types.ModuleType(name)
    for k, v in attrs.items():
        setattr(m, k, v)
    sys.modules[name] = m
    return m

for name in ["winreg", "pyautogui", "pyttsx3", "sounddevice", "whisper"]:
    _stub(name)  # tests never touch real mic/keyboard/speaker
sys.modules["winreg"].HKEY_CURRENT_USER = 0
sys.modules["pyttsx3"].init = lambda: mock.MagicMock()
sys.modules["whisper"].load_model = lambda *_a, **_k: mock.MagicMock()

import voice_agent as va
import nova_tools

# Force offline: no LLMs, deterministic rules + keyword catch only
va.USE_OLLAMA = False
va.USE_GEMINI_LLM = False


class TestRuleBasedIntent(unittest.TestCase):
    CASES = {
        "open notepad": "open notepad",
        "please open chrome": "open chrome",
        "open calculator": "open calculator",
        "open task manager": "open task manager",
        "open whatsapp": "open app whatsapp",
        "open app vlc": "open app vlc",
        "scroll down": "scroll down",
        "scroll up": "scroll up",
        "double click": "double click",
        "right click": "right click",
        "type hello world": "type text hello world",
        "press control c": "press keys ctrl c",
        "press enter": "press keys enter",
        "close window": "close window",
        "minimize": "minimize window",
        "what time is it": "what time",
        "what's the date": "what date",
        "volume up": "volume up",
        "volume down": "volume down",
        "mute": "mute volume",
        "unmute": "unmute volume",
        "read screen": "read screen",
        "take a screenshot": "take screenshot",
        "lock computer": "lock computer",
        "next track": "next track",
        "new tab": "new tab",
        "create file notes.txt.": "create file notes.txt",
        "create folder photos": "create folder photos",
        "run command ping google.com": "run command ping google.com",
        "search lofi music on youtube": "youtube search lofi music",
        "search google for weather in bangalore": "google search weather in bangalore",
        "open youtube.com": "open url https://youtube.com",
        "go to github.com": "open url https://github.com",
        "youtube pe arijit songs": "youtube search arijit songs",
        "google search python tutorial": "google search python tutorial",
        "hello": "greet",
        "hello nova": "greet",
        "hello brother order pizza": "do nothing",
        "open recycle bin": "open recycle bin",
        "thank you": "appreciate",
        "": "do nothing",
    }

    def test_cases(self):
        fails = []
        for text, expected in self.CASES.items():
            got = va._validated(va.rule_based_intent(text), text) or "do nothing"
            if got != expected:
                fails.append(f"{text!r}: expected {expected!r}, got {got!r}")
        self.assertFalse(fails, "\n" + "\n".join(fails))


class TestKeywordCatch(unittest.TestCase):
    def test_basic(self):
        self.assertEqual(va.keyword_catch("uh notepad please"), "open notepad")
        self.assertEqual(va.keyword_catch("scroll"), "scroll down")

    def test_calculator_typo_is_normalized(self):
        # KEYWORD_ACTIONS has "open0 calculator"; decide_action must fix it
        raw = va.keyword_catch("open calculator")
        self.assertEqual(va.normalize_decision_action(raw), "open calculator")

    def test_gibberish_does_nothing(self):
        self.assertEqual(va.keyword_catch("asdfgh qwerty"), "do nothing")


class TestFalsePositives(unittest.TestCase):
    """Ordinary speech must not trigger actions."""
    CASES = {
        "i think so": "do nothing",
        "what is the update": "do nothing",
        "show me the history": "do nothing",
        "please execute the plan": "do nothing",
        "close the deal tomorrow": "do nothing",
        "i need to sleep": "do nothing",
        "this is a nice weather we are having today": "do nothing",
    }

    def test_cases(self):
        fails = [f"{t!r} -> {va.decide_action(t)!r}" for t, exp in self.CASES.items()
                 if va.decide_action(t) != exp]
        self.assertFalse(fails, "\n" + "\n".join(fails))


class TestSafety(unittest.TestCase):
    def test_keyword_catch_never_triggers_dangerous(self):
        for word in ["shutdown", "restart", "sleep", "lock", "close", "delete", "run"]:
            got = va.keyword_catch(f"uh {word} something")
            call = nova_tools.parse_action(got)
            self.assertTrue(call is None or call.tool.keyword_ok, f"{word} -> {got}")

    def test_path_traversal_blocked(self):
        for bad in ["delete folder ..", "delete folder ../..", "delete file ..\\boot.ini",
                    "delete file c:\\windows", "create file ../x.txt"]:
            self.assertIsNone(nova_tools.parse_action(bad), bad)

    def test_llm_json_validation(self):
        self.assertIsNone(nova_tools.build_call("format_disk", {}))
        self.assertIsNone(nova_tools.build_call("open url", {"url": "not a url"}))
        self.assertIsNone(nova_tools.build_call("type text", {}))
        self.assertEqual(nova_tools.build_call("open app", {"app": "VLC"}).action, "open app VLC")

    def test_risk_levels(self):
        for name in ["shutdown", "restart", "sleep", "delete file", "delete folder",
                     "run command", "whatsapp message"]:
            self.assertEqual(nova_tools.TOOLS[name].risk, nova_tools.CONFIRM, name)

    def test_is_yes(self):
        self.assertTrue(va.is_yes("yes do it"))
        self.assertTrue(va.is_yes("haan"))
        self.assertFalse(va.is_yes("yesterday"))
        self.assertFalse(va.is_yes("yes no wait cancel"))
        self.assertFalse(va.is_yes("nahi"))
        self.assertFalse(va.is_yes("what"))
        self.assertTrue(va.is_yes("haan bhejo"))

    def test_shutdown_requires_confirmation(self):
        with mock.patch.object(va, "ask_confirmation", return_value=False) as ask, \
             mock.patch.object(va.subprocess, "Popen") as popen:
            self.assertEqual(va.execute_action("shutdown"), "Cancelled")
            ask.assert_called_once()
            popen.assert_not_called()

    def test_unknown_action_not_executed(self):
        with mock.patch.object(va, "log_unknown_command"):
            self.assertIn("can't", va.execute_action("format c drive"))

    def test_no_exec_left(self):
        with open(os.path.join(HERE, "voice_agent.py"), encoding="utf-8") as f:
            src = f.read()
        self.assertNotIn("exec(", src)
        self.assertNotIn("AIzaSy", src)


class TestSilence(unittest.TestCase):
    def test_silence_never_calls_llm(self):
        with mock.patch.object(va, "USE_OLLAMA", True), \
             mock.patch.object(va, "ask_ollama") as ollama:
            for t in ["", " ", ".", "..."]:
                self.assertEqual(va.decide_action(t), "do nothing")
            ollama.assert_not_called()


class TestLatencyUpgrade(unittest.TestCase):
    def _frames(self, audio):
        import numpy as np
        f = va._VAD_FRAME
        return [audio[i:i + f].astype(np.float32) for i in range(0, len(audio) - f + 1, f)]

    def test_energy_vad_cuts_silence(self):
        import numpy as np
        sr = 16000
        rng = np.random.default_rng(0)
        silence = 0.001 * rng.standard_normal(2 * sr)
        tone = 0.2 * np.sin(2 * np.pi * 300 * np.arange(sr) / sr)
        audio = np.concatenate([silence, tone, silence, silence])  # 1s speech inside 7s
        with mock.patch.object(va, "_vad_model", False), \
             mock.patch.object(va, "CALIBRATED_NOISE_FLOOR", 0.001):
            out = va.record_utterance(max_wait=10, frame_source=self._frames(audio))
        self.assertIsNotNone(out)
        secs = len(out) / sr
        self.assertTrue(1.0 <= secs <= 2.2, f"utterance {secs:.2f}s")  # speech + pre-roll + 0.7s tail

    def test_energy_vad_returns_none_on_silence(self):
        import numpy as np
        audio = 0.001 * np.random.default_rng(1).standard_normal(16000 * 3)
        with mock.patch.object(va, "_vad_model", False), \
             mock.patch.object(va, "CALIBRATED_NOISE_FLOOR", 0.001):
            self.assertIsNone(va.record_utterance(max_wait=2, frame_source=self._frames(audio)))

    def test_silero_on_real_recording(self):
        try:
            from silero_vad import load_silero_vad  # noqa: F401
        except Exception:
            self.skipTest("silero-vad not installed")
        from scipy.io import wavfile
        p = os.path.join(HERE, "command.wav")
        if not os.path.exists(p):
            self.skipTest("command.wav missing")
        sr, data = wavfile.read(p)
        if sr != 16000:
            self.skipTest("needs 16 kHz recording")
        import numpy as np
        x = data.astype(np.float32).reshape(-1)
        if data.dtype == np.int16:
            x /= 32768
        old = va._vad_model
        va._vad_model = None
        try:
            if not va.get_vad_model():
                self.skipTest("Silero could not load")
            out = va.record_utterance(max_wait=10, frame_source=self._frames(x))
        finally:
            va._vad_model = old
        self.assertIsNotNone(out)
        self.assertLess(len(out) / sr, 4.0, "VAD should keep only the spoken part")

    def test_no_speech_skips_whisper(self):
        with mock.patch.object(va, "_NO_SPEECH", True), \
             mock.patch.object(va, "get_whisper_model") as gm:
            self.assertEqual(va.speech_to_text(), "")
            gm.assert_not_called()

    def test_faster_whisper_gets_array_not_file(self):
        import numpy as np
        seg = mock.MagicMock(); seg.text = " Nova open notepad"
        fake = mock.MagicMock(); fake.transcribe.return_value = ([seg], None)
        audio = np.zeros(16000, dtype=np.float32)
        with mock.patch.object(va, "_NO_SPEECH", False), mock.patch.object(va, "_LAST_AUDIO", audio), \
             mock.patch.object(va, "_USING_FASTER", True), mock.patch.object(va, "_model", fake):
            self.assertEqual(va.speech_to_text(), "nova open notepad")
        self.assertIsInstance(fake.transcribe.call_args.args[0], np.ndarray)

    def test_faster_whisper_crash_falls_back(self):
        import numpy as np
        broken = mock.MagicMock(); broken.transcribe.side_effect = TypeError("metadata_errors")
        old_model = mock.MagicMock(); old_model.transcribe.return_value = {"text": " hello"}
        with mock.patch.object(va, "_NO_SPEECH", False), \
             mock.patch.object(va, "_LAST_AUDIO", np.zeros(16000, dtype=np.float32)), \
             mock.patch.object(va, "_USING_FASTER", True), mock.patch.object(va, "_model", broken), \
             mock.patch.object(va.whisper, "load_model", return_value=old_model, create=True):
            self.assertEqual(va.speech_to_text(), "hello")
            self.assertFalse(va._USING_FASTER)

    def test_fast_path_skips_llm(self):
        with mock.patch.object(va, "USE_OLLAMA", True), \
             mock.patch.object(va, "ask_ollama") as ollama:
            self.assertEqual(va.decide_action("Scroll down."), "scroll down")
            self.assertEqual(va.decide_action("please open notepad"), "open notepad")
            self.assertEqual(va.decide_action("Nova, volume up."), "volume up")
            ollama.assert_not_called()

    def test_short_commands_skip_llm(self):
        with mock.patch.object(va, "USE_OLLAMA", True), \
             mock.patch.object(va, "ask_ollama", return_value="") as ollama:
            self.assertEqual(va.decide_action("very good"), "appreciate")
            self.assertEqual(va.decide_action("open the notepad"), "open notepad")
            ollama.assert_not_called()

    def test_long_sentences_still_use_llm(self):
        with mock.patch.object(va, "USE_OLLAMA", True), \
             mock.patch.object(va, "ask_ollama", return_value="google search realme buds") as ollama:
            self.assertEqual(
                va.decide_action("can you please tell me what you know about the realme buds on google"),
                "google search realme buds")
            ollama.assert_called_once()

    def test_fast_path_still_confirms_dangerous(self):
        self.assertEqual(va.decide_action("shutdown"), "shutdown")
        with mock.patch.object(va, "ask_confirmation", return_value=False), \
             mock.patch.object(va.subprocess, "Popen") as popen:
            self.assertEqual(va.execute_action("shutdown"), "Cancelled")
            popen.assert_not_called()


class TestHinglish(unittest.TestCase):
    CASES = {
        "Notepad kholo.": "open notepad",
        "whatsapp kholo": "open app whatsapp",
        "volume badhao": "volume up",
        "awaaz kam karo please": "volume down",
        "neeche scroll karo": "scroll down",
        "screenshot lo": "take screenshot",
        "time kya hai": "what time",
        "youtube pe arijit ke gaane chalao": "youtube search arijit songs",
        "google pe weather in bangalore search karo": "google search weather in bangalore",
        "hello world likho": "type text hello world",
        "wapas jao": "go back",
        "shukriya": "appreciate",
    }

    def test_hinglish_commands_without_llm(self):
        fails = []
        with mock.patch.object(va, "USE_OLLAMA", True), \
             mock.patch.object(va, "ask_ollama", return_value="") as ollama:
            for text, exp in self.CASES.items():
                got = va.decide_action(text)
                if got != exp:
                    fails.append(f"{text!r}: expected {exp!r}, got {got!r}")
            ollama.assert_not_called()
        self.assertFalse(fails, "\n" + "\n".join(fails))

    def test_english_unchanged(self):
        import nova_hinglish
        for t in ["open notepad", "what is the time", "scroll down"]:
            self.assertEqual(nova_hinglish.to_english(t), t)

    def test_wake_word_alias(self):
        import nova_hinglish
        self.assertEqual(nova_hinglish.normalize_wake_word("नोवा notepad kholo"), "nova notepad kholo")

    def test_hinglish_cannot_reach_dangerous_tools_silently(self):
        # "computer band karo" must not become shutdown without the confirmation gate
        got = va.decide_action("computer lock karo")
        self.assertEqual(got, "lock computer")
        self.assertFalse(nova_tools.TOOLS["lock computer"].keyword_ok)

    def test_whisper_gets_hinglish_prompt(self):
        import numpy as np
        fake = mock.MagicMock(); fake.transcribe.return_value = ([], None)
        va._faster_transcribe(fake, np.zeros(16000, dtype=np.float32))
        kw = fake.transcribe.call_args.kwargs
        self.assertIn("kholo", kw["initial_prompt"])
        self.assertEqual(kw["language"], "en")

    def test_auto_language_retries_english_on_misdetection(self):
        import numpy as np
        info = mock.MagicMock(); info.language = "cy"   # Welsh misdetection
        fake = mock.MagicMock(); fake.transcribe.return_value = ([], info)
        with mock.patch.object(va, "STT_LANGUAGE", "auto"):
            va._faster_transcribe(fake, np.zeros(16000, dtype=np.float32))
        self.assertEqual(fake.transcribe.call_count, 2)
        self.assertEqual(fake.transcribe.call_args.kwargs["language"], "en")


class TestPiperTTS(unittest.TestCase):
    def _fake_voice(self):
        import numpy as np
        chunk = mock.MagicMock(); chunk.audio_float_array = np.full(100, 0.5, dtype=np.float32)
        chunk.sample_rate = 22050
        voice = mock.MagicMock(); voice.synthesize.return_value = [chunk, chunk]
        return voice

    def test_say_and_play_with_volume(self):
        eng = va.PiperEngine(self._fake_voice())
        eng.setProperty("volume", 0.5)
        with mock.patch.object(va.sd, "play", create=True) as play, \
             mock.patch.object(va.sd, "wait", create=True):
            eng.say("Hello Ateeb")
            eng.runAndWait()
        audio, sr = play.call_args.args
        self.assertEqual(len(audio), 200)
        self.assertAlmostEqual(float(audio.max()), 0.25)
        self.assertEqual(sr, 22050)

    def test_muted_plays_nothing(self):
        eng = va.PiperEngine(self._fake_voice())
        eng.setProperty("volume", 0.0)
        with mock.patch.object(va.sd, "play", create=True) as play, \
             mock.patch.object(va.sd, "wait", create=True):
            eng.say("hi"); eng.runAndWait()
        play.assert_not_called()

    def test_missing_voice_falls_back_to_pyttsx3(self):
        import tempfile, pathlib
        with mock.patch.object(va, "TTS_ENGINE", "piper"), \
             mock.patch.object(va, "TTS_VOICES_DIR", pathlib.Path(tempfile.mkdtemp())), \
             mock.patch.object(va.pyttsx3, "init", return_value="PYTTSX3") as init:
            self.assertEqual(va._create_engine(), "PYTTSX3")
            init.assert_called_once()


class TestDashboardBackend(unittest.TestCase):
    def test_handle_command_emits_heard_and_result(self):
        events = []
        with mock.patch.object(va, "_EVENT_CB", lambda t, p: events.append((t, p))), \
             mock.patch.object(va, "execute_action", return_value="Opening Notepad"), \
             mock.patch.object(va, "speak"):
            va.handle_command("open notepad", "typed")
        types_ = [t for t, _ in events]
        self.assertEqual(types_[0], "heard")
        self.assertIn("result", types_)
        result = dict(events)["result"]
        self.assertEqual(result["reply"], "Opening Notepad")
        self.assertTrue(result["ok"])
        self.assertIn("total", result["timing"])

    def test_unknown_command_reports_failure(self):
        events = []
        with mock.patch.object(va, "_EVENT_CB", lambda t, p: events.append((t, p))), \
             mock.patch.object(va, "log_unknown_command"), mock.patch.object(va, "speak"):
            va.handle_command("order a pizza for me", "typed")
        self.assertFalse(dict(events)["result"]["ok"])

    def test_typed_command_endpoint(self):
        import web_app
        c = web_app.app.test_client()
        with mock.patch.object(web_app.voice_agent, "handle_command") as hc:
            r = c.post("/command", json={"text": "Open Notepad"})
            self.assertEqual(r.status_code, 200)
            import time as _t; _t.sleep(0.1)
            hc.assert_called_once_with("open notepad", "typed")
        self.assertEqual(c.post("/command", json={"text": ""}).status_code, 400)

    def test_every_tab_gets_every_event(self):
        import queue, web_app
        a, b = queue.Queue(), queue.Queue()
        with web_app._clients_lock:
            web_app._clients.extend([a, b])
        try:
            web_app.on_agent_event("heard", {"text": "hi", "source": "voice"})
            self.assertIn("heard", a.get_nowait())
            self.assertIn("heard", b.get_nowait())
        finally:
            with web_app._clients_lock:
                web_app._clients.remove(a); web_app._clients.remove(b)

    def test_page_has_no_external_requests(self):
        with open(os.path.join(HERE, "templates", "index.html"), encoding="utf-8") as f:
            html = f.read()
        self.assertNotIn("http://", html)
        self.assertNotIn("https://", html)


class TestOllamaJSON(unittest.TestCase):
    def _fake(self, response_text):
        r = mock.MagicMock()
        r.json.return_value = {"response": response_text}
        return r

    def test_valid_json(self):
        with mock.patch.object(va, "USE_OLLAMA", True), \
             mock.patch.object(va.requests, "post", return_value=self._fake(
                 '{"tool": "youtube search", "args": {"query": "lofi beats"}}')) as post:
            self.assertEqual(va.ask_ollama("youtube pe lofi beats chalao"), "youtube search lofi beats")
            self.assertIn("format", post.call_args.kwargs["json"])

    def test_hallucinated_tool_rejected(self):
        with mock.patch.object(va, "USE_OLLAMA", True), \
             mock.patch.object(va.requests, "post", return_value=self._fake(
                 '{"tool": "format_disk", "args": {}}')):
            self.assertEqual(va.ask_ollama("wipe everything"), "")

    def test_old_ollama_plain_text_fallback(self):
        with mock.patch.object(va, "USE_OLLAMA", True), \
             mock.patch.object(va.requests, "post", return_value=self._fake("open notepad")):
            self.assertEqual(va.ask_ollama("open notepad"), "open notepad")


class TestEveryToolHasHandler(unittest.TestCase):
    SAMPLE = {"app": "vlc", "query": "lofi", "url": "https://example.com", "contact": "ali",
              "message": "hi", "text": "hello", "keys": "ctrl c", "phrase": "hello",
              "name": "nova_test.txt", "command": "echo hi"}

    def test_all(self):
        import tempfile
        tmp = tempfile.mkdtemp()
        missing = []
        with mock.patch.object(va, "get_desktop_path", return_value=tmp), \
             mock.patch.object(va, "ask_confirmation", return_value=True), \
             mock.patch.object(va, "record_audio"), \
             mock.patch.object(va, "speech_to_text", return_value="yes"), \
             mock.patch.object(va, "subprocess"), mock.patch.object(va, "pyautogui"), \
             mock.patch.object(va, "time"), mock.patch.object(va, "save_config"), \
             mock.patch.object(va, "calibrate_microphone", return_value="ok"), \
             mock.patch.object(va, "log_unknown_command") as log:
            for name, tool in nova_tools.TOOLS.items():
                action = tool.fmt().format(**{p: self.SAMPLE[p] for p in tool.params})
                try:
                    va.execute_action(action, action)
                except Exception:
                    pass  # Windows-only internals may fail here; we only check routing
                if log.called:
                    missing.append(name)
                    log.reset_mock()
        self.assertFalse(missing, f"tools with no handler: {missing}")


class TestRegistryCoverage(unittest.TestCase):
    def test_every_keyword_action_is_registered(self):
        for _, action in va.KEYWORD_ACTIONS:
            if action == "youtube search":
                continue
            self.assertIsNotNone(nova_tools.parse_action(action), action)


class TestDecideActionNoLLM(unittest.TestCase):
    def test_pipeline(self):
        self.assertEqual(va.decide_action("open notepad"), "open notepad")
        with mock.patch.object(va, "log_unknown_command") as log:
            self.assertEqual(va.decide_action("asdfgh"), "do nothing")
            log.assert_called_once()


class TestAudioPreprocess(unittest.TestCase):
    def test_quiet_signal_normalized(self):
        import numpy as np
        sr = 16000
        t = np.arange(sr) / sr
        x = (0.01 * np.sin(2 * np.pi * 440 * t)).astype(np.float32).reshape(-1, 1)
        y = va.preprocess_audio(x, sr)
        self.assertEqual(y.shape, (sr, 1))
        self.assertGreater(float(abs(y).max()), 0.5)

    def test_empty(self):
        import numpy as np
        self.assertEqual(va.preprocess_audio(np.zeros(0), 16000).shape, (0, 1))

    def test_real_wav(self):
        from scipy.io import wavfile
        p = os.path.join(HERE, "command.wav")
        if not os.path.exists(p):
            self.skipTest("command.wav missing")
        sr, data = wavfile.read(p)
        y = va.preprocess_audio(data.astype("float32"), sr)
        self.assertTrue(len(y) > 0)


class TestFlaskRoutes(unittest.TestCase):
    def setUp(self):
        import web_app
        self.c = web_app.app.test_client()

    def test_index(self):
        self.assertEqual(self.c.get("/").status_code, 200)

    def test_volume(self):
        r = self.c.post("/set-volume", json={"volume": 50})
        self.assertEqual(r.get_json()["volume"], 0.5)

    def test_mic(self):
        r = self.c.post("/set-mic", json={"sensitivity": 100})
        self.assertAlmostEqual(r.get_json()["multiplier"], 0.5)

    def test_mute(self):
        self.assertTrue(self.c.post("/toggle-mute", json={"muted": True}).get_json()["muted"])


if __name__ == "__main__":
    unittest.main(verbosity=2)