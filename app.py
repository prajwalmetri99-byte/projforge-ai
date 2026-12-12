import os
from flask import Flask, render_template_string, jsonify, Response

app = Flask(__name__)

HTML_PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no" />
  <meta name="theme-color" content="#090d16" />
  <title>REFLEXRUSH — Friend Challenge Reflex &amp; Mind Arena</title>
  <link rel="icon" type="image/svg+xml" href="/favicon.ico" />
  <script src="https://cdn.tailwindcss.com"></script>
  <link href="https://fonts.googleapis.com/css2?family=Space+Grotesk:wght@600;700&family=Plus+Jakarta+Sans:wght@400;500;600;700;800&family=JetBrains+Mono:wght@700&display=swap" rel="stylesheet">
  <style>
    * { box-sizing: border-box; -webkit-tap-highlight-color: transparent; }
    body {
      background: #090d16;
      color: #f8fafc;
      font-family: 'Plus Jakarta Sans', sans-serif;
      overflow-x: hidden;
    }
    .brand-font { font-family: 'Space Grotesk', sans-serif; }
    .mono-font { font-family: 'JetBrains Mono', monospace; }
    .card-box {
      background: linear-gradient(155deg, #111827 0%, #0b1120 100%);
      border: 1px solid #1e293b;
      box-shadow: 0 14px 34px -12px rgba(0, 0, 0, 0.8);
    }
    .mode-panel { display: none; animation: popIn 0.2s ease; }
    .mode-panel.active { display: block; }
    @keyframes popIn { from { opacity: 0; transform: translateY(6px); } to { opacity: 1; transform: translateY(0); } }
  </style>
</head>
<body class="pb-14">

  <!-- TOP NAVBAR -->
  <header class="sticky top-0 z-40 bg-[#090d16]/95 backdrop-blur-md border-b border-slate-800">
    <div class="max-w-4xl mx-auto px-4 py-3 flex items-center justify-between gap-2">
      <div class="flex items-center gap-2.5 cursor-pointer" onclick="switchMode('mode-reflex')">
        <svg width="40" height="40" viewBox="0 0 100 100" fill="none" class="shrink-0">
          <defs>
            <linearGradient id="rrGrad" x1="0" y1="0" x2="100" y2="100">
              <stop offset="0%" stop-color="#a855f7"/>
              <stop offset="50%" stop-color="#ec4899"/>
              <stop offset="100%" stop-color="#f97316"/>
            </linearGradient>
          </defs>
          <rect x="4" y="4" width="92" height="92" rx="24" fill="#111827" stroke="url(#rrGrad)" stroke-width="5"/>
          <path d="M56 18L28 55H50L44 82L72 45H50L56 18Z" fill="url(#rrGrad)"/>
        </svg>
        <div>
          <span class="brand-font text-xl font-bold tracking-tight text-white">REFLEX<span class="text-fuchsia-400">RUSH</span></span>
          <p class="text-[10px] text-slate-400">Beat Your Friends • Instant Challenge</p>
        </div>
      </div>

      <div class="flex items-center gap-1.5 bg-slate-900 p-1 rounded-xl border border-slate-800">
        <button type="button" onclick="switchMode('mode-reflex')" id="btn-mode-reflex"
          class="mode-tab px-3 py-1.5 rounded-lg text-xs font-bold bg-fuchsia-600 text-white">⚡ Reflex Speed</button>
        <button type="button" onclick="switchMode('mode-mind')" id="btn-mode-mind"
          class="mode-tab px-3 py-1.5 rounded-lg text-xs font-semibold text-slate-400 hover:text-white">🧠 Mind Flash</button>
      </div>
    </div>
  </header>

  <main class="max-w-4xl mx-auto px-4 pt-5 space-y-5">

    <!-- PLAYER NICKNAME & FRIEND TARGET BAR -->
    <div class="card-box rounded-2xl p-4 flex flex-col sm:flex-row sm:items-center justify-between gap-3">
      <div class="flex flex-wrap items-center gap-2 flex-1">
        <input id="player-name" type="text" placeholder="Your Name (e.g., Prajwal)"
          class="px-3 py-2 rounded-xl bg-slate-950 border border-slate-700 text-xs sm:text-sm text-white w-44 focus:border-fuchsia-500 focus:outline-none" />
        <span id="friend-challenge-banner" class="text-xs text-amber-300 font-semibold hidden"></span>
      </div>
      <div class="text-xs text-slate-400">
        Best Reflex: <strong id="best-reflex-val" class="mono-font text-emerald-400">-- ms</strong> •
        Best Mind: <strong id="best-mind-val" class="mono-font text-fuchsia-400">0</strong>
      </div>
    </div>

    <!-- ==================== MODE 1: REACTION SPEED ==================== -->
    <section id="mode-reflex" class="mode-panel active space-y-4">
      <div id="reflex-pad" onclick="handleReflexTap()"
        class="cursor-pointer select-none rounded-3xl p-8 sm:p-12 text-center transition min-h-[270px] flex flex-col items-center justify-center bg-gradient-to-br from-slate-900 to-indigo-950 border-2 border-fuchsia-500/40">
        <span id="reflex-status" class="text-xs uppercase tracking-widest font-bold text-fuchsia-300">REACTION SPEED TEST</span>
        <h1 id="reflex-big-text" class="brand-font text-3xl sm:text-5xl font-bold text-white mt-2">TAP TO START</h1>
        <p id="reflex-sub-text" class="text-xs sm:text-sm text-slate-300 mt-2 max-w-md">
          Wait for the pad to turn <strong class="text-emerald-400">BRIGHT GREEN</strong>, then tap as fast as possible!
        </p>
      </div>
    </section>

    <!-- ==================== MODE 2: QUICK MIND FLASH ==================== -->
    <section id="mode-mind" class="mode-panel space-y-4">
      <div class="card-box rounded-3xl p-6 sm:p-8 text-center space-y-5">
        <div class="flex items-center justify-between text-xs font-bold">
          <span class="text-fuchsia-400 uppercase tracking-wider">MEMORY &amp; PATTERN RUSH</span>
          <span class="mono-font text-slate-300">Score: <span id="mind-score" class="text-emerald-400">0</span> | Round: <span id="mind-round">1</span></span>
        </div>

        <p id="mind-prompt" class="text-sm sm:text-base font-semibold text-white">Watch the glowing sequence, then repeat it!</p>

        <div class="grid grid-cols-2 gap-3 max-w-xs mx-auto">
          <button type="button" id="pad-0" onclick="pressMindPad(0)" class="h-24 rounded-2xl bg-rose-600/80 hover:bg-rose-500 font-bold text-white text-lg border-2 border-rose-300/30 transition">🔴 1</button>
          <button type="button" id="pad-1" onclick="pressMindPad(1)" class="h-24 rounded-2xl bg-amber-500/80 hover:bg-amber-400 font-bold text-slate-950 text-lg border-2 border-amber-200/30 transition">🟡 2</button>
          <button type="button" id="pad-2" onclick="pressMindPad(2)" class="h-24 rounded-2xl bg-emerald-600/80 hover:bg-emerald-500 font-bold text-white text-lg border-2 border-emerald-300/30 transition">🟢 3</button>
          <button type="button" id="pad-3" onclick="pressMindPad(3)" class="h-24 rounded-2xl bg-sky-600/80 hover:bg-sky-500 font-bold text-white text-lg border-2 border-sky-300/30 transition">🔵 4</button>
        </div>

        <button type="button" onclick="startMindRound()" id="btn-start-mind"
          class="px-6 py-3 rounded-xl bg-gradient-to-r from-fuchsia-600 to-orange-500 font-bold text-white text-xs sm:text-sm">
          ▶ Start Mind Round
        </button>
      </div>
    </section>

    <!-- SHAREABLE SCORE CARD & FRIEND CHALLENGE GENERATOR -->
    <div class="card-box rounded-2xl p-5 space-y-3 border-t-2 border-t-fuchsia-500">
      <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-2">
        <div>
          <span class="text-[10px] font-bold uppercase tracking-wider text-fuchsia-400">Viral Challenge Card</span>
          <h3 class="brand-font text-lg font-bold text-white">Challenge Your Friends on WhatsApp</h3>
        </div>
        <button type="button" onclick="shareOnWhatsApp()"
          class="px-4 py-2.5 rounded-xl bg-emerald-600 hover:bg-emerald-500 font-bold text-white text-xs shadow">
          📲 Share Challenge on WhatsApp
        </button>
      </div>
      <div id="challenge-preview-box" class="bg-slate-950 border border-slate-800 rounded-xl p-3.5 text-xs text-slate-300 mono-font leading-relaxed">
        Play a round to generate your personal challenge link &amp; score!
      </div>
    </div>

  </main>

  <script>
    let bestReflex = Number(localStorage.getItem("rr_best_reflex") || "0");
    let bestMind = Number(localStorage.getItem("rr_best_mind") || "0");
    let lastShareText = "";

    // Read friend challenge query params if someone clicked a shared link
    window.addEventListener("DOMContentLoaded", () => {
      refreshBestsUI();
      const params = new URLSearchParams(window.location.search);
      const challenger = params.get("by");
      const targetScore = params.get("score");
      const mode = params.get("mode");
      if (challenger && targetScore) {
        const banner = document.getElementById("friend-challenge-banner");
        banner.innerText = `🔥 ${challenger} challenged you to beat ${targetScore}!`;
        banner.classList.remove("hidden");
      }
      if (mode === "mind") switchMode("mode-mind");
      updateSharePreview("Reflex", bestReflex ? `${bestReflex} ms` : "195 ms");
    });

    function refreshBestsUI() {
      document.getElementById("best-reflex-val").innerText = bestReflex ? `${bestReflex} ms` : "-- ms";
      document.getElementById("best-mind-val").innerText = bestMind;
    }

    function switchMode(modeId) {
      document.querySelectorAll(".mode-panel").forEach(p => p.classList.remove("active"));
      document.getElementById(modeId).classList.add("active");
      document.querySelectorAll(".mode-tab").forEach(b => {
        b.classList.remove("bg-fuchsia-600", "text-white", "font-bold");
        b.classList.add("text-slate-400", "font-semibold");
      });
      const activeBtn = document.getElementById("btn-" + modeId);
      if (activeBtn) {
        activeBtn.classList.remove("text-slate-400", "font-semibold");
        activeBtn.classList.add("bg-fuchsia-600", "text-white", "font-bold");
      }
    }

    // ==================== REACTION SPEED GAME ====================
    let reflexState = "IDLE"; // IDLE, WAITING, GO
    let goTimestamp = 0;
    let waitTimeout = null;

    function handleReflexTap() {
      const pad = document.getElementById("reflex-pad");
      const status = document.getElementById("reflex-status");
      const big = document.getElementById("reflex-big-text");
      const sub = document.getElementById("reflex-sub-text");

      if (reflexState === "IDLE" || reflexState === "RESULT") {
        reflexState = "WAITING";
        pad.className = "cursor-pointer select-none rounded-3xl p-8 sm:p-12 text-center transition min-h-[270px] flex flex-col items-center justify-center bg-amber-600/30 border-2 border-amber-400";
        status.innerText = "WAIT FOR GREEN...";
        big.innerText = "HOLD STEADY";
        sub.innerText = "Do not tap yet! Wait for green.";
        const delay = 1200 + Math.random() * 2400;
        waitTimeout = setTimeout(() => {
          reflexState = "GO";
          goTimestamp = performance.now();
          pad.className = "cursor-pointer select-none rounded-3xl p-8 sm:p-12 text-center transition min-h-[270px] flex flex-col items-center justify-center bg-emerald-500 border-2 border-emerald-200";
          status.innerText = "TAP NOW!";
          big.innerText = "GO!!";
          big.className = "brand-font text-4xl sm:text-6xl font-extrabold text-slate-950 mt-2";
          sub.innerText = "Tap right now!";
          sub.className = "text-sm font-bold text-slate-950 mt-2";
        }, delay);
      } else if (reflexState === "WAITING") {
        clearTimeout(waitTimeout);
        reflexState = "IDLE";
        pad.className = "cursor-pointer select-none rounded-3xl p-8 sm:p-12 text-center transition min-h-[270px] flex flex-col items-center justify-center bg-rose-950/60 border-2 border-rose-500";
        status.innerText = "TOO EARLY!";
        big.className = "brand-font text-3xl sm:text-5xl font-bold text-rose-300 mt-2";
        big.innerText = "FALSE START";
        sub.className = "text-xs sm:text-sm text-slate-200 mt-2";
        sub.innerText = "Tap to try again.";
      } else if (reflexState === "GO") {
        const ms = Math.max(80, Math.round(performance.now() - goTimestamp));
        reflexState = "RESULT";
        if (!bestReflex || ms < bestReflex) {
          bestReflex = ms;
          localStorage.setItem("rr_best_reflex", String(bestReflex));
        }
        refreshBestsUI();
        pad.className = "cursor-pointer select-none rounded-3xl p-8 sm:p-12 text-center transition min-h-[270px] flex flex-col items-center justify-center bg-gradient-to-br from-slate-900 to-fuchsia-950 border-2 border-fuchsia-400";
        status.innerText = "YOUR REACTION TIME";
        big.className = "mono-font text-4xl sm:text-6xl font-extrabold text-emerald-400 mt-2";
        big.innerText = `${ms} ms`;
        sub.className = "text-xs sm:text-sm text-slate-200 mt-2";
        sub.innerText = "Share your score below or tap to play again!";
        updateSharePreview("Reflex", `${ms} ms`);
      }
    }

    // ==================== QUICK MIND FLASH GAME ====================
    let sequence = [];
    let playerStep = 0;
    let acceptingInput = false;
    let mindScore = 0;

    function flashPad(idx) {
      const el = document.getElementById("pad-" + idx);
      if (!el) return;
      el.classList.add("scale-105", "brightness-125");
      setTimeout(() => el.classList.remove("scale-105", "brightness-125"), 260);
    }

    function startMindRound() {
      if (sequence.length === 0) {
        mindScore = 0;
        document.getElementById("mind-score").innerText = "0";
      }
      acceptingInput = false;
      playerStep = 0;
      sequence.push(Math.floor(Math.random() * 4));
      document.getElementById("mind-round").innerText = sequence.length;
      document.getElementById("mind-prompt").innerText = "Watch carefully...";

      sequence.forEach((padIdx, i) => {
        setTimeout(() => {
          flashPad(padIdx);
          if (i === sequence.length - 1) {
            setTimeout(() => {
              acceptingInput = true;
              document.getElementById("mind-prompt").innerText = `Your turn! Repeat ${sequence.length} taps.`;
            }, 350);
          }
        }, (i + 1) * 550);
      });
    }

    function pressMindPad(idx) {
      if (!acceptingInput) return;
      flashPad(idx);
      if (sequence[playerStep] === idx) {
        playerStep += 1;
        if (playerStep === sequence.length) {
          acceptingInput = false;
          mindScore += sequence.length * 10;
          if (mindScore > bestMind) {
            bestMind = mindScore;
            localStorage.setItem("rr_best_mind", String(bestMind));
          }
          refreshBestsUI();
          document.getElementById("mind-score").innerText = mindScore;
          document.getElementById("mind-prompt").innerText = "🔥 Level Cleared! Next sequence coming...";
          updateSharePreview("Mind", `${mindScore} pts`);
          setTimeout(startMindRound, 900);
        }
      } else {
        acceptingInput = false;
        updateSharePreview("Mind", `${mindScore} pts`);
        document.getElementById("mind-prompt").innerText = `Game Over! Final Score: ${mindScore}. Tap Start for a new run.`;
        sequence = [];
      }
    }

    function updateSharePreview(modeLabel, scoreStr) {
      const name = (document.getElementById("player-name").value || "A Friend").trim();
      const baseUrl = `${window.location.origin}${window.location.pathname}`;
      const challengeUrl = `${baseUrl}?by=${encodeURIComponent(name)}&score=${encodeURIComponent(scoreStr)}&mode=${modeLabel.toLowerCase()}`;
      lastShareText = `⚡ ${name} scored ${scoreStr} on REFLEXRUSH (${modeLabel})! Think you can beat it? Play here: ${challengeUrl}`;
      document.getElementById("challenge-preview-box").innerText = lastShareText;
    }

    function shareOnWhatsApp() {
      const mode = document.getElementById("mode-mind").classList.contains("active") ? "Mind" : "Reflex";
      const val = mode === "Mind" ? `${bestMind} pts` : `${bestReflex || 195} ms`;
      updateSharePreview(mode, val);
      const waUrl = `https://wa.me/?text=${encodeURIComponent(lastShareText)}`;
      window.open(waUrl, "_blank");
    }
  </script>
</body>
</html>
"""


@app.route("/health")
def health():
    return jsonify({"status": "ok"}), 200


@app.route("/favicon.ico")
def favicon():
    svg = '''<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 100 100">
      <rect x="4" y="4" width="92" height="92" rx="24" fill="#111827" stroke="#a855f7" stroke-width="5"/>
      <path d="M56 18L28 55H50L44 82L72 45H50L56 18Z" fill="#ec4899"/>
    </svg>'''
    return Response(svg, mimetype="image/svg+xml")


@app.route("/")
def index():
    return render_template_string(HTML_PAGE)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))