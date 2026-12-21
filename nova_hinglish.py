"""
Hinglish -> English command normalizer for NOVA.

Whisper (with the Hinglish prompt) writes Hindi words in Roman script, e.g.
"notepad kholo", "volume badhao", "youtube pe arijit ke gaane chalao".
This module rewrites those into the English command phrases NOVA's rules and
tool registry already understand, so they run instantly without the LLM.

Add new phrases to RULES as you find them in unknown_commands.log.
"""
from __future__ import annotations

import re

# Whisper prompt: biases transcription toward Roman-script Hinglish + NOVA's vocabulary
WHISPER_HINT = (
    "Nova, notepad kholo. YouTube pe lofi gaane chalao. Volume badhao. "
    "Awaaz kam karo. Neeche scroll karo. Google pe weather search karo. Screenshot lo."
)

# Devanagari / misheard spellings of the wake word -> "nova"
WAKE_ALIASES = ["नोवा", "नोवाह", "novaa", "nowa", "noba"]

_V = r"(?:karo|kar do|kardo|kijiye|karna|karde|kar)"          # "do it" verb endings
_OPEN = r"(?:kholo|khol do|kholdo|open karo|chalu karo|start karo)"
_PLAY = r"(?:chalao|chala do|bajao|baja do|lagao|laga do|play karo)"
_FIND = r"(?:dhundo|dhoondo|dhundho|search karo|search kar do|khojo)"
_FILL = r"(?:\s+(?:please|plz|na|zara|jaldi|bhai|yaar))*"

# (pattern, replacement) applied in order to the lowercased transcript.
RULES: list[tuple[str, str]] = [
    # search / play (keep the query)
    (rf"^youtube (?:pe|par|mein|me) (.+?) (?:{_PLAY}|{_FIND})$", r"youtube search \1"),
    (rf"^(.+?) youtube (?:pe|par) (?:{_PLAY}|{_FIND})$", r"youtube search \1"),
    (rf"^google (?:pe|par|mein|me) (.+?) {_FIND}$", r"google search \1"),
    (rf"^(.+?) google (?:pe|par) {_FIND}$", r"google search \1"),
    (rf"^(.+?) {_FIND}$", r"google search \1"),
    # typing
    (rf"^(?:type karo|likho|type kar do) (.+)$", r"type text \1"),
    (rf"^(.+?) (?:type karo|likho|likh do)$", r"type text \1"),
    # volume / media
    (rf"^(?:volume|awaaz|aawaz|awaz|sound) (?:badhao|badha do|tez {_V}|zyada {_V}|upar {_V})$", "volume up"),
    (rf"^(?:volume|awaaz|aawaz|awaz|sound) (?:kam {_V}|ghatao|ghata do|dheere {_V}|neeche {_V})$", "volume down"),
    (rf"^(?:mute {_V}|awaaz band {_V}|chup {_V})$", "mute volume"),
    (rf"^(?:unmute {_V}|awaaz chalu {_V})$", "unmute volume"),
    (rf"^(?:gaana|song|music|video) (?:roko|rok do|pause {_V}|chalao|play {_V})$", "play pause"),
    (rf"^(?:agla|next) (?:gaana|song|track)(?: {_PLAY})?$", "next track"),
    (rf"^(?:pichla|pehle wala|previous) (?:gaana|song|track)(?: {_PLAY})?$", "previous track"),
    # scrolling
    (rf"^(?:scroll )?(?:neeche|niche|nichay)(?: scroll)?(?: {_V})?$", "scroll down"),
    (rf"^(?:scroll )?(?:upar|uper|oopar)(?: scroll)?(?: {_V})?$", "scroll up"),
    # windows / tabs / browser
    (rf"^(?:window|khidki) band {_V}$", "close window"),
    (rf"^(?:tab) band {_V}$", "close tab"),
    (rf"^naya tab(?: {_OPEN}| {_V})?$", "new tab"),
    (rf"^(?:wapas|peeche|pichhe) (?:jao|chalo|jaao)$", "go back"),
    (rf"^aage (?:jao|chalo|jaao)$", "go forward"),
    (rf"^(?:window )?(?:chhota|chota|minimize) {_V}$", "minimize window"),
    (rf"^(?:window )?(?:bada|maximize) {_V}$", "maximize window"),
    # screen / info
    (rf"^screenshot (?:lo|le lo|lelo|khicho|{_V})$", "take screenshot"),
    (r"^screen (?:padho|padh do|pe kya likha hai|par kya likha hai)$", "read screen"),
    (r"^(?:time kya (?:hai|hua)|kitne baje (?:hai|hain)|abhi kya time hai|samay kya hai)$", "what time"),
    (r"^(?:aaj ki date(?: kya hai)?|date kya hai|aaj kya date hai|aaj kaunsi tarikh hai)$", "what date"),
    # clipboard
    (rf"^copy {_V}$", "copy"),
    (rf"^paste {_V}$", "paste"),
    (rf"^sab select {_V}$", "select all"),
    (rf"^(?:undo {_V}|wapas lao)$", "undo"),
    # system
    (rf"^(?:computer |pc |laptop )?lock {_V}$", "lock computer"),
    # thanks
    (r"^(?:shukriya|dhanyavaad|dhanyawad|bahut badhiya|ekdum badhiya|mast)$", "appreciate"),
    # generic "X kholo" last (so it doesn't eat the rules above)
    (rf"^(.+?) {_OPEN}$", r"open \1"),
]
_COMPILED = [(re.compile(p), r) for p, r in RULES]


def normalize_wake_word(text: str, wake_word: str = "nova") -> str:
    t = text
    for alias in WAKE_ALIASES:
        t = re.sub(rf"(?<!\w){re.escape(alias)}(?!\w)", wake_word, t, flags=re.I)
    return t


def to_english(text: str) -> str:
    """Rewrite a Hinglish command into NOVA's English phrasing. Unchanged if no rule matches."""
    t = re.sub(r"[^\w\s.\-]", " ", (text or "").lower())
    t = re.sub(r"\s+", " ", t).strip().rstrip(".").strip()
    t = re.sub(rf"(?:^nova\s+)|{_FILL}$", "", t).strip()
    for pat, rep in _COMPILED:
        if pat.search(t):
            out = pat.sub(rep, t).strip()
            out = re.sub(r"\s+(?:ke|ka|ki)\s+(gaane|gane|songs?|video|videos)$", r" \1", out)
            return re.sub(r"\b(?:gaane|gane|gana|gaana)\b", "songs", out)
    return text


LLM_HINT = ("Hinglish: kholo=open, band karo=close, badhao=increase, kam karo=decrease, "
            "chalao/bajao=play, dhundo/search karo=search, likho=type, neeche=down, upar=up, "
            "pe/par=on.")