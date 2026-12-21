// NOVA dashboard: live state, activity feed, typed commands, settings.
(() => {
    const $ = (id) => document.getElementById(id);
    const body = document.body;
    const WAKE = body.dataset.wake || "nova";

    // ---------- Theme (remembered per browser) ----------
    const store = {
        get(k) { try { return localStorage.getItem(k); } catch { return null; } },
        set(k, v) { try { localStorage.setItem(k, v); } catch { /* storage unavailable */ } },
    };
    const themeBtn = $("themeBtn");
    function applyTheme(t) {
        document.documentElement.dataset.theme = t;
        themeBtn.textContent = t === "dark" ? "Light" : "Dark";
    }
    applyTheme(store.get("nova-theme") ||
        (matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light"));
    themeBtn.addEventListener("click", () => {
        const next = document.documentElement.dataset.theme === "dark" ? "light" : "dark";
        applyTheme(next);
        store.set("nova-theme", next);
    });

    // ---------- Voice line bars ----------
    const line = $("voiceline");
    const BAR_COUNT = Math.max(32, Math.min(150, Math.floor(line.clientWidth / 8)));
    for (let i = 0; i < BAR_COUNT; i++) {
        const bar = document.createElement("i");
        const mid = 1 - Math.abs(i - BAR_COUNT / 2) / (BAR_COUNT / 2);       // taller in the middle
        bar.style.setProperty("--i", i);
        bar.style.setProperty("--r", (0.25 + 0.75 * mid * Math.random()).toFixed(2));
        line.appendChild(bar);
    }

    // ---------- State ----------
    const STATE_TEXT = {
        sleeping: () => `Say “${WAKE}” to wake me up`,
        listening: () => "Listening, go ahead",
        thinking: () => "Thinking…",
        working: (d) => d ? `Doing it: ${d}` : "Working…",
        confirm: (d) => d || "Waiting for your yes or no",
    };
    function setState(state, detail) {
        if (!STATE_TEXT[state]) state = "sleeping";
        body.dataset.state = state;
        const text = (state === "sleeping" && detail) ? detail : STATE_TEXT[state](detail);
        $("heroState").textContent = text;
        $("compactState").textContent = text;
        if (state === "confirm") {
            // Make the question the main thing on screen
            const said = $("heroSaid");
            said.classList.remove("placeholder");
            said.textContent = detail || "Do you want me to go ahead?";
            $("heroState").textContent = "Needs your answer";
            const reply = $("heroReply");
            reply.classList.remove("fail");
            reply.textContent = "Say “yes” to go ahead or “no” to cancel.";
            $("compactSaid").textContent = said.textContent;
            $("compactReply").textContent = reply.textContent;
        }
    }

    // ---------- Activity + stats ----------
    const feed = $("feed");
    const timings = [];
    let pendingTurn = null;

    const fmt = (s) => s < 10 ? `${s.toFixed(1)} s` : `${Math.round(s)} s`;
    const clock = () => new Date().toLocaleTimeString([], { hour: "2-digit", minute: "2-digit" });

    function addTurn(said, source) {
        $("feedEmpty")?.remove();
        const li = document.createElement("li");
        li.className = "turn pending enter";
        li.innerHTML = `<div class="turn-said"></div><div class="turn-meta"></div><div class="turn-reply">…</div>`;
        li.querySelector(".turn-said").textContent = `“${said}”`;
        const src = document.createElement("span");
        src.className = "src";
        src.textContent = source === "typed" ? "typed" : "spoken";
        li.querySelector(".turn-said").appendChild(src);
        li.querySelector(".turn-meta").textContent = clock();
        feed.prepend(li);
        while (feed.children.length > 50) feed.lastChild.remove();
        return li;
    }

    function finishTurn(r) {
        const li = pendingTurn || addTurn(r.said, r.source);
        pendingTurn = null;
        li.classList.remove("pending");
        li.classList.toggle("fail", !r.ok);
        li.querySelector(".turn-reply").textContent = r.reply || "No matching action";
        if (r.timing && r.timing.total > 0) {
            const sp = document.createElement("span");
            sp.className = "speed";
            sp.textContent = fmt(r.timing.total);
            li.querySelector(".turn-meta").appendChild(sp);
        }
    }

    function updateStats(r) {
        if (r.source === "voice" && r.timing && r.timing.total > 0) timings.push(r.timing.total);
        const count = feed.querySelectorAll(".turn").length;
        $("statCount").textContent = count;
        if (timings.length) {
            const avg = timings.reduce((a, b) => a + b, 0) / timings.length;
            $("statAvg").textContent = fmt(avg);
            $("statBest").textContent = fmt(Math.min(...timings));
        }
    }

    function showHeard(text) {
        const said = $("heroSaid");
        said.classList.remove("placeholder");
        said.textContent = `“${text}”`;
        $("heroReply").textContent = "";
        $("compactSaid").textContent = `“${text}”`;
        $("compactReply").textContent = "";
    }

    function showResult(r) {
        const reply = $("heroReply");
        reply.textContent = r.reply || "I don’t know how to do that yet. Try one of the suggestions.";
        reply.classList.toggle("fail", !r.ok);
        if (r.timing && r.timing.total > 0) {
            const t = document.createElement("span");
            t.className = "time";
            t.textContent = `in ${fmt(r.timing.total)}`;
            reply.appendChild(t);
        }
        $("compactReply").textContent = r.reply || "";
    }

    $("clearBtn").addEventListener("click", () => {
        feed.innerHTML = `<li class="feed-empty" id="feedEmpty">Your commands and NOVA’s replies will show up here.</li>`;
        pendingTurn = null;
        timings.length = 0;
        $("statCount").textContent = "0";
        $("statAvg").textContent = "–";
        $("statBest").textContent = "–";
    });

    // ---------- Live events ----------
    const conn = $("conn");
    function connect() {
        const es = new EventSource("/events");
        es.onopen = () => { conn.textContent = "Connected"; conn.className = "conn ok"; };
        es.onerror = () => { conn.textContent = "NOVA is not running. Retrying…"; conn.className = "conn bad"; };
        es.onmessage = (e) => {
            let msg;
            try { msg = JSON.parse(e.data); } catch { return; }
            const p = msg.payload;
            switch (msg.type) {
                case "state": setState(p.state, p.detail); break;
                case "heard": showHeard(p.text); pendingTurn = addTurn(p.text, p.source); break;
                case "result": showResult(p); finishTurn(p); updateStats(p); break;
            }
        };
    }
    connect();

    // ---------- Typed commands ----------
    const form = $("typeForm"), input = $("typeInput"), hint = $("typeHint");
    async function run(text) {
        text = text.trim();
        if (text.length < 2) { hint.textContent = "Type a command first."; hint.classList.add("error"); return; }
        hint.textContent = "Runs exactly like a spoken command.";
        hint.classList.remove("error");
        try {
            const res = await fetch("/command", {
                method: "POST",
                headers: { "Content-Type": "application/json" },
                body: JSON.stringify({ text }),
            });
            if (!res.ok) throw new Error((await res.json()).message || res.statusText);
            input.value = "";
        } catch (err) {
            hint.textContent = `Couldn’t send the command: ${err.message}. Is NOVA running?`;
            hint.classList.add("error");
        }
    }
    form.addEventListener("submit", (e) => { e.preventDefault(); run(input.value); });
    $("chips").addEventListener("click", (e) => {
        const chip = e.target.closest(".chip");
        if (chip) run(chip.dataset.cmd);
    });

    // ---------- Sound settings ----------
    let t;
    const post = (url, payload) => {
        clearTimeout(t);
        t = setTimeout(() => fetch(url, {
            method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify(payload),
        }).catch(() => {}), 120);
    };
    const vol = $("volume-slider"), mic = $("mic-slider");
    vol.addEventListener("input", () => { $("vol-val").textContent = `${vol.value}%`; post("/set-volume", { volume: +vol.value }); });
    mic.addEventListener("input", () => { $("mic-val").textContent = `${mic.value}%`; post("/set-mic", { sensitivity: +mic.value }); });
    const muteBtn = $("mute-btn");
    muteBtn.addEventListener("click", () => {
        const muted = muteBtn.getAttribute("aria-pressed") !== "true";
        muteBtn.setAttribute("aria-pressed", String(muted));
        muteBtn.textContent = muted ? "NOVA’s voice is muted. Unmute" : "Mute NOVA’s voice";
        fetch("/toggle-mute", {
            method: "POST", headers: { "Content-Type": "application/json" }, body: JSON.stringify({ muted }),
        }).catch(() => {});
    });

    // ---------- Compact view + bubble ----------
    const setMode = (m) => {
        body.classList.toggle("compact-mode", m === "compact");
        body.classList.toggle("bubble-mode", m === "bubble");
    };
    $("compactBtn").addEventListener("click", () => setMode("compact"));
    $("expandBtn").addEventListener("click", () => setMode("full"));
    $("shrinkBtn").addEventListener("click", () => setMode("bubble"));

    // Drag the compact card or the bubble; a drag never counts as a click
    function draggable(el, handle) {
        let sx, sy, ox, oy, moved = false, down = false;
        handle.addEventListener("pointerdown", (e) => {
            if (e.target.closest(".icon-btn")) return;
            down = true; moved = false;
            const r = el.getBoundingClientRect();
            sx = e.clientX; sy = e.clientY; ox = r.left; oy = r.top;
            handle.setPointerCapture(e.pointerId);
        });
        handle.addEventListener("pointermove", (e) => {
            if (!down) return;
            const dx = e.clientX - sx, dy = e.clientY - sy;
            if (Math.abs(dx) + Math.abs(dy) > 4) moved = true;
            el.style.left = `${Math.max(0, Math.min(innerWidth - el.offsetWidth, ox + dx))}px`;
            el.style.top = `${Math.max(0, Math.min(innerHeight - el.offsetHeight, oy + dy))}px`;
            el.style.right = "auto";
        });
        handle.addEventListener("pointerup", () => { down = false; });
        return () => moved;
    }
    draggable($("compact"), $("compactDrag"));
    const bubble = $("bubble");
    const bubbleMoved = draggable(bubble, bubble);
    bubble.addEventListener("click", () => { if (!bubbleMoved()) setMode("compact"); });
})();