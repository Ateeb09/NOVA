"""
NOVA tool registry.

Single source of truth for every action NOVA can perform:
  - name / description / parameters  -> used to build the LLM prompt + JSON schema
  - risk level                       -> "safe" runs directly, "confirm" needs a spoken yes
  - keyword_ok                       -> whether fuzzy keyword-catch may trigger it
  - argument validation              -> blocks path traversal, junk URLs, bad keys, etc.

Actions are still executed by voice_agent.execute_action() using the classic
action string ("open app whatsapp"), so all your tested Windows code stays as-is.
Every action string, from ANY source (Gemini, Ollama, rules, keywords, repeat),
must pass through parse_action() before it runs.
"""
from __future__ import annotations

import re
from dataclasses import dataclass, field

SAFE = "safe"
CONFIRM = "confirm"


@dataclass(frozen=True)
class Tool:
    name: str                      # canonical action prefix, e.g. "open app"
    description: str
    params: tuple = ()             # ordered param names used in the template
    risk: str = SAFE
    keyword_ok: bool = True        # may fuzzy keyword-catch trigger this?
    template: str = ""             # e.g. "open app {app}" (defaults to name)
    validators: dict = field(default_factory=dict)

    def fmt(self) -> str:
        return self.template or self.name


# ---------------- validators ----------------
_SAFE_NAME = re.compile(r"^[\w\- ()]+(\.[A-Za-z0-9]{1,10})?$")
_KEY = re.compile(r"^[a-z0-9]+( [a-z0-9]+){0,3}$")


def v_filename(s: str) -> str | None:
    s = s.strip().strip(".").strip()
    if not s or len(s) > 100 or ".." in s or "/" in s or "\\" in s or ":" in s:
        return None
    return s if _SAFE_NAME.match(s) else None


def v_text(max_len: int):
    def _v(s: str) -> str | None:
        s = s.strip()
        return s if 0 < len(s) <= max_len else None
    return _v


def v_url(s: str) -> str | None:
    s = s.strip().rstrip(".")
    if not s:
        return None
    if not re.match(r"^https?://", s):
        s = "https://" + s.replace(" ", "")
    return s if re.match(r"^https?://[\w\-.]+\.[a-z]{2,}(/\S*)?$", s, re.I) else None


def v_keys(s: str) -> str | None:
    s = re.sub(r"[+,]", " ", s.lower()).strip()
    s = re.sub(r"\s+", " ", s)
    s = " ".join({"control": "ctrl", "escape": "esc", "windows": "win"}.get(p, p) for p in s.split())
    return s if _KEY.match(s) else None


T = v_text

# ---------------- registry ----------------
_TOOLS: list[Tool] = [
    # conversation
    Tool("greet", "User greets the assistant (hello, hi, hey)"),
    Tool("appreciate", "User thanks or praises the assistant"),
    Tool("repeat last action", "Repeat the previous action"),
    # apps
    *[Tool(f"open {a}", f"Open {a}") for a in (
        "notepad", "chrome", "edge", "files", "calculator", "task manager", "settings",
        "cmd", "powershell", "paint", "sticky notes", "desktop", "documents",
        "downloads", "chatgpt", "recycle bin")],
    Tool("open app", "Open any other installed app by name (whatsapp, vlc, excel, spotify...)",
         ("app",), template="open app {app}", validators={"app": T(60)}),
    # browser
    Tool("youtube search", "Search YouTube", ("query",), template="youtube search {query}",
         validators={"query": T(200)}),
    Tool("google search", "Search Google", ("query",), template="google search {query}",
         validators={"query": T(200)}),
    Tool("open url", "Open a website URL", ("url",), template="open url {url}",
         validators={"url": v_url}),
    *[Tool(n, d) for n, d in (
        ("refresh", "Refresh the page"), ("go back", "Browser back"),
        ("go forward", "Browser forward"), ("new tab", "Open a new tab"),
        ("close tab", "Close the current tab"))],
    Tool("whatsapp message", "Send a WhatsApp message to a contact", ("contact", "message"),
         risk=CONFIRM, keyword_ok=False, template="whatsapp message {contact} | {message}",
         validators={"contact": T(60), "message": T(500)}),
    # mouse
    *[Tool(n, n.capitalize()) for n in (
        "scroll up", "scroll down", "scroll left", "scroll right", "click center",
        "move mouse left", "move mouse right", "move mouse up", "move mouse down",
        "double click", "right click")],
    # keyboard / clipboard
    Tool("type text", "Type the given text", ("text",), template="type text {text}",
         validators={"text": T(1000)}),
    Tool("press keys", "Press a key or key combo, e.g. 'enter' or 'ctrl c'", ("keys",),
         template="press keys {keys}", validators={"keys": v_keys}),
    Tool("copy text", "Find a phrase visible on screen and copy it", ("phrase",),
         template="copy text {phrase}", validators={"phrase": T(500)}),
    *[Tool(n, n.capitalize()) for n in ("copy", "paste", "cut", "select all", "undo", "redo")],
    # windows
    Tool("close window", "Close the active window (Alt+F4)", keyword_ok=False),
    *[Tool(n, n.capitalize()) for n in (
        "minimize window", "maximize window", "snap window left", "snap window right",
        "show desktop", "task view", "next window")],
    # screen / info
    *[Tool(n, d) for n, d in (
        ("read screen", "Read the text on screen aloud (OCR)"),
        ("take screenshot", "Save a screenshot"), ("read clipboard", "Read clipboard aloud"),
        ("what time", "Tell the current time"), ("what date", "Tell today's date"),
        ("calibrate mic", "Calibrate microphone noise floor"),
        ("calibration status", "Report mic calibration"),
        ("reset calibration", "Reset mic calibration"))],
    # media / volume
    *[Tool(n, n.capitalize()) for n in (
        "play pause", "next track", "previous track",
        "volume up", "volume down", "mute volume", "unmute volume")],
    # files (Desktop only)
    Tool("create file", "Create an empty file on the Desktop", ("name",),
         template="create file {name}", validators={"name": v_filename}),
    Tool("create folder", "Create a folder on the Desktop", ("name",),
         template="create folder {name}", validators={"name": v_filename}),
    Tool("delete file", "Delete a file from the Desktop", ("name",), risk=CONFIRM,
         keyword_ok=False, template="delete file {name}", validators={"name": v_filename}),
    Tool("delete folder", "Delete a folder from the Desktop", ("name",), risk=CONFIRM,
         keyword_ok=False, template="delete folder {name}", validators={"name": v_filename}),
    # system
    Tool("lock computer", "Lock the PC", keyword_ok=False),
    Tool("sleep", "Put the PC to sleep", risk=CONFIRM, keyword_ok=False),
    Tool("shutdown", "Shut down the PC", risk=CONFIRM, keyword_ok=False),
    Tool("restart", "Restart the PC", risk=CONFIRM, keyword_ok=False),
    Tool("run command", "Run a Windows shell command the user explicitly dictated", ("command",),
         risk=CONFIRM, keyword_ok=False, template="run command {command}",
         validators={"command": T(300)}),
]

TOOLS: dict[str, Tool] = {t.name: t for t in _TOOLS}
# Tools whose execute_action branch already asks for confirmation itself
SELF_CONFIRMING = {"delete file", "delete folder", "run command", "whatsapp message"}
# Legacy aliases still produced by older prompts / Gemini
_ALIASES = {"press key": "press keys", "chrome search": "google search",
            "open0 calculator": "open calculator", "do nothing": None, "none": None}


def _template_regex(tool: Tool) -> re.Pattern:
    pat = re.escape(tool.fmt())
    for p in tool.params:
        pat = pat.replace(re.escape("{" + p + "}"), f"(?P<{p}>.+?)")
    return re.compile("^" + pat + "$", re.I | re.S)


_REGEX = {name: _template_regex(t) for name, t in TOOLS.items()}
# Match longest names first so "open app x" isn't eaten by something shorter
_ORDER = sorted(TOOLS, key=len, reverse=True)


@dataclass
class ToolCall:
    tool: Tool
    args: dict

    @property
    def action(self) -> str:
        return self.tool.fmt().format(**self.args)

    @property
    def risk(self) -> str:
        return self.tool.risk


def build_call(name: str, args: dict | None) -> ToolCall | None:
    """Validate a (tool name, args) pair, e.g. from LLM JSON. None if invalid."""
    name = (name or "").strip().lower()
    if name in _ALIASES:
        name = _ALIASES[name]
        if name is None:
            return None
    tool = TOOLS.get(name)
    if not tool:
        return None
    args = args or {}
    clean = {}
    for p in tool.params:
        raw = args.get(p)
        if raw is None:
            return None
        val = str(raw)
        v = tool.validators.get(p)
        val = v(val) if v else val.strip()
        if not val:
            return None
        clean[p] = val
    return ToolCall(tool, clean)


def parse_action(action: str) -> ToolCall | None:
    """Turn a classic action string ("open app vlc") into a validated ToolCall."""
    a = re.sub(r"\s+", " ", (action or "").strip().lower()).rstrip(".!")
    if not a:
        return None
    for old, new in _ALIASES.items():
        if a == old or a.startswith(old + " "):
            if new is None:
                return None
            a = new + a[len(old):]
            break
    for name in _ORDER:
        tool = TOOLS[name]
        if not tool.params:
            if a == name:
                return ToolCall(tool, {})
            continue
        m = _REGEX[name].match(a)
        if m:
            return build_call(name, m.groupdict())
    return None


# ---------------- LLM prompt + JSON schema ----------------
def llm_tool_list(compact: bool = False) -> str:
    """Full list (name + args + description) or compact list (~3x fewer tokens, faster on CPU)."""
    if not compact:
        lines = []
        for t in _TOOLS:
            args = ", ".join(f'"{p}"' for p in t.params)
            lines.append(f"- {t.name}" + (f"  (args: {args})" if args else "") + f": {t.description}")
        return "\n".join(lines)
    simple = [t.name for t in _TOOLS if not t.params]
    with_args = [f"{t.name}({', '.join(t.params)})" for t in _TOOLS if t.params]
    return ("No-arg tools: " + ", ".join(simple) +
            "\nTools with args: " + ", ".join(with_args) +
            "\n(open app = any other installed app; snap window = move window to a screen side;"
            " read screen = read text on screen aloud)")


def llm_json_schema() -> dict:
    return {
        "type": "object",
        "properties": {
            "tool": {"type": "string", "enum": [t.name for t in _TOOLS] + ["none"]},
            "args": {"type": "object"},
        },
        "required": ["tool", "args"],
    }


LLM_PROMPT = """You are NOVA, a Windows voice-control agent. Map the user's spoken command
(English, Hindi or Hinglish) to exactly ONE tool from this list:

{tools}

Rules:
- Reply ONLY with JSON: {{"tool": "<tool name>", "args": {{...}}}}
- Use "none" with empty args if the command is unclear, silence, or not in the list.
- Never pick shutdown/restart/sleep/delete/run command unless the user clearly asked for it.
- "youtube pe X dhundo" -> youtube search X. "whatsapp X ko message bhejo Y" -> whatsapp message.

User command: {text}
"""