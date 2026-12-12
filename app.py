import os
from flask import Flask, render_template_string, jsonify, Response

app = Flask(__name__)

HTML_PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no" />
  <meta name="theme-color" content="#0b1120" />
  <title>VEXA FIT — Smart Home & Gym Workout Studio</title>
  <link rel="icon" type="image/svg+xml" href="/favicon.ico" />
  <link rel="manifest" href="/manifest.json" />
  <script src="https://cdn.tailwindcss.com"></script>
  <link href="https://fonts.googleapis.com/css2?family=Chakra+Petch:wght@600;700&family=Plus+Jakarta+Sans:wght@400;500;600;700;800&family=JetBrains+Mono:wght@600;700&display=swap" rel="stylesheet">
  <style>
    * { box-sizing: border-box; -webkit-tap-highlight-color: transparent; }
    body {
      background: #070b14;
      color: #f1f5f9;
      font-family: 'Plus Jakarta Sans', sans-serif;
      overflow-x: hidden;
    }
    .display-font { font-family: 'Chakra Petch', sans-serif; }
    .mono-font { font-family: 'JetBrains Mono', monospace; }
    .surface-card {
      background: linear-gradient(160deg, #0f172a 0%, #0b1120 100%);
      border: 1px solid #1e293b;
      box-shadow: 0 12px 32px -12px rgba(0, 0, 0, 0.75);
    }
    .tab-panel { display: none; animation: fadeIn 0.2s ease; }
    .tab-panel.active { display: block; }
    @keyframes fadeIn { from { opacity: 0; transform: translateY(5px); } to { opacity: 1; transform: translateY(0); } }
    svg.ring-svg { transform: rotate(-90deg); }
    .muscle-active { fill: #f97316 !important; fill-opacity: 0.85 !important; stroke: #fde047 !important; stroke-width: 2 !important; }
    .muscle-secondary { fill: #38bdf8 !important; fill-opacity: 0.55 !important; }
    .muscle-idle { fill: #334155; fill-opacity: 0.25; stroke: #64748b; stroke-width: 1; }
  </style>
</head>
<body class="pb-24 md:pb-10">

  <!-- TOP HEADER WITH NEW VEXA FIT LOGO -->
  <header class="sticky top-0 z-40 bg-[#070b14]/95 backdrop-blur-md border-b border-slate-800">
    <div class="max-w-6xl mx-auto px-4 py-3 flex items-center justify-between gap-2">
      <div class="flex items-center gap-2.5 cursor-pointer" onclick="switchTab('tab-home')">
        <!-- NEW VEXA FIT LOGO -->
        <svg width="42" height="42" viewBox="0 0 100 100" fill="none" class="shrink-0">
          <defs>
            <linearGradient id="vexaGrad" x1="0" y1="0" x2="100" y2="100">
              <stop offset="0%" stop-color="#38bdf8"/>
              <stop offset="55%" stop-color="#f97316"/>
              <stop offset="100%" stop-color="#ef4444"/>
            </linearGradient>
          </defs>
          <rect x="4" y="4" width="92" height="92" rx="24" fill="#0f172a" stroke="url(#vexaGrad)" stroke-width="4.5"/>
          <path d="M23 28L50 74L77 28" stroke="url(#vexaGrad)" stroke-width="9" stroke-linecap="round" stroke-linejoin="round"/>
          <path d="M36 28L50 52L64 28" stroke="#f8fafc" stroke-width="4" stroke-linecap="round" stroke-linejoin="round" opacity="0.85"/>
          <circle cx="50" cy="24" r="5" fill="#38bdf8"/>
        </svg>
        <div>
          <div class="flex items-center gap-1.5">
            <span class="display-font text-xl font-bold tracking-wider text-white">VEXA FIT</span>
            <span class="text-[10px] px-2 py-0.5 rounded-full bg-cyan-500/15 text-cyan-300 border border-cyan-500/30 font-bold">FREE</span>
          </div>
          <p class="text-[10px] text-slate-400">Anatomy • Mat &amp; No-Mat • Auto Timer</p>
        </div>
      </div>

      <!-- DESKTOP NAV -->
      <nav class="hidden md:flex items-center gap-1 bg-slate-900 p-1 rounded-xl border border-slate-800">
        <button type="button" onclick="switchTab('tab-home')" id="dnav-home" class="dnav-btn px-3.5 py-2 rounded-lg text-xs font-bold bg-orange-500 text-white">🏠 Home Workout</button>
        <button type="button" onclick="switchTab('tab-gym')" id="dnav-gym" class="dnav-btn px-3.5 py-2 rounded-lg text-xs font-semibold text-slate-400 hover:text-white">🏋️ Gym Workout</button>
        <button type="button" onclick="switchTab('tab-timer')" id="dnav-timer" class="dnav-btn px-3.5 py-2 rounded-lg text-xs font-semibold text-slate-400 hover:text-white">⏱️ Auto Coach &amp; Body</button>
        <button type="button" onclick="switchTab('tab-run')" id="dnav-run" class="dnav-btn px-3.5 py-2 rounded-lg text-xs font-semibold text-slate-400 hover:text-white">🏃 Run Sensor</button>
      </nav>

      <!-- LEVEL PILL -->
      <div class="px-3 py-1.5 rounded-xl bg-slate-900 border border-slate-800 text-right">
        <span id="hdr-level-text" class="text-xs font-bold text-orange-400 block">LVL 1 • Starter</span>
        <span id="hdr-xp-text" class="text-[10px] text-slate-400 block">0 XP</span>
      </div>
    </div>
  </header>

  <main class="max-w-6xl mx-auto px-4 pt-5 space-y-6">

    <!-- ==================== TAB 1: HOME WORKOUT (WITH MAT / NO MAT + TRANSPARENT BODY) ==================== -->
    <section id="tab-home" class="tab-panel active space-y-5">
      <div class="surface-card rounded-2xl p-5 sm:p-6 border-l-4 border-l-orange-500 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
        <div>
          <span class="text-[11px] font-bold uppercase tracking-wider text-orange-400">Home Training • Start From 0 or 30s×3 Sets</span>
          <h1 class="display-font text-2xl sm:text-3xl font-bold text-white mt-1">VEXA FIT Home Workouts &amp; Muscle Map</h1>
          <p class="text-xs sm:text-sm text-slate-300 mt-1">
            Switch between <strong>With Mat</strong> and <strong>Without Mat</strong> guidance, inspect which muscle works on the transparent body, and run hands-free intervals.
          </p>
        </div>
        <button type="button" onclick="startRoutine('abs_30day')"
          class="shrink-0 px-5 py-3.5 rounded-xl bg-gradient-to-r from-orange-500 to-red-600 font-bold text-white text-xs sm:text-sm shadow-lg">
          🔥 Start 30s × 3 Abs Circuit
        </button>
      </div>

      <!-- MAT MODE & LEVEL CONTROLS -->
      <div class="flex flex-wrap items-center justify-between gap-3 bg-slate-900/70 p-3 rounded-2xl border border-slate-800">
        <div class="flex flex-wrap items-center gap-2">
          <span class="text-xs font-bold text-slate-400">Level:</span>
          <button type="button" onclick="filterHomeLevel('all', this)" class="lvl-pill px-3 py-1.5 rounded-full bg-orange-500 text-white text-xs font-bold">All</button>
          <button type="button" onclick="filterHomeLevel('zero', this)" class="lvl-pill px-3 py-1.5 rounded-full bg-slate-800 text-slate-300 text-xs font-semibold">0-Start (Beginner)</button>
          <button type="button" onclick="filterHomeLevel('abs', this)" class="lvl-pill px-3 py-1.5 rounded-full bg-slate-800 text-slate-300 text-xs font-semibold">Abs &amp; Core</button>
          <button type="button" onclick="filterHomeLevel('beast', this)" class="lvl-pill px-3 py-1.5 rounded-full bg-slate-800 text-slate-300 text-xs font-semibold">Beast Burn</button>
        </div>

        <div class="flex items-center gap-1.5 bg-slate-950 p-1 rounded-xl border border-slate-800">
          <button type="button" onclick="setMatMode('with_mat', this)" id="btn-with-mat"
            class="mat-btn px-3 py-1.5 rounded-lg bg-cyan-500 text-slate-950 text-xs font-bold">🧘 With Mat</button>
          <button type="button" onclick="setMatMode('no_mat', this)" id="btn-no-mat"
            class="mat-btn px-3 py-1.5 rounded-lg text-slate-300 text-xs font-semibold">🪨 Without Mat (Floor/Towel)</button>
        </div>
      </div>

      <!-- HOME WORKOUT CARDS -->
      <div id="home-routines-grid" class="grid grid-cols-1 md:grid-cols-2 gap-4"></div>
    </section>

    <!-- ==================== TAB 2: GYM WORKOUT (SEPARATE SECTION) ==================== -->
    <section id="tab-gym" class="tab-panel space-y-5">
      <div class="surface-card rounded-2xl p-5 sm:p-6 border-l-4 border-l-cyan-400">
        <span class="text-[11px] font-bold uppercase tracking-wider text-cyan-400">Dedicated Gym Mode • Strength &amp; Hypertrophy</span>
        <h2 class="display-font text-2xl sm:text-3xl font-bold text-white mt-1">Gym Bodybuilding &amp; Muscle Splits</h2>
        <p class="text-xs sm:text-sm text-slate-300 mt-1">
          Push, Pull, and Legs routines with target muscle highlights and automatic rest timer between sets.
        </p>
      </div>
      <div id="gym-routines-grid" class="grid grid-cols-1 md:grid-cols-2 gap-4"></div>
    </section>

    <!-- ==================== TAB 3: AUTO COACH + TRANSPARENT MUSCLE BODY + POSE DIAGRAM ==================== -->
    <section id="tab-timer" class="tab-panel space-y-5">
      <div class="grid grid-cols-1 lg:grid-cols-12 gap-5">

        <!-- LEFT / TOP: TRANSPARENT BODY ANATOMY + POSE VISUAL -->
        <div class="lg:col-span-5 surface-card rounded-2xl p-5 space-y-4">
          <div class="flex items-center justify-between">
            <div>
              <span class="text-[10px] font-bold uppercase tracking-wider text-cyan-400">Transparent Anatomy View</span>
              <h3 class="display-font text-lg font-bold text-white">Targeted Muscles</h3>
            </div>
            <span id="target-muscle-pill" class="text-[11px] font-bold px-2.5 py-1 rounded-full bg-orange-500/20 text-orange-300 border border-orange-500/40">
              Abs &amp; Obliques
            </span>
          </div>

          <!-- TRANSPARENT HUMAN SILHOUETTE WITH HIGHLIGHTABLE MUSCLE GROUPS -->
          <div class="bg-slate-950/80 rounded-2xl p-3 border border-slate-800 flex flex-col items-center">
            <svg viewBox="0 0 220 340" width="190" height="295" xmlns="http://www.w3.org/2000/svg">
              <!-- Transparent Body Outer Silhouette -->
              <circle cx="110" cy="36" r="20" fill="#1e293b" fill-opacity="0.2" stroke="#94a3b8" stroke-width="2"/>
              <path d="M72 68 Q110 58 148 68 L162 155 L142 158 L134 115 L134 195 L142 325 L116 325 L110 215 L104 325 L78 325 L86 195 L86 115 L78 158 L58 155 Z"
                fill="#1e293b" fill-opacity="0.14" stroke="#94a3b8" stroke-width="2"/>

              <!-- SHOULDERS -->
              <ellipse id="m-shoulders" cx="76" cy="76" rx="13" ry="10" class="muscle-idle"/>
              <ellipse id="m-shoulders-r" cx="144" cy="76" rx="13" ry="10" class="muscle-idle"/>

              <!-- CHEST -->
              <path id="m-chest" d="M84 76 Q110 82 136 76 L132 108 L88 108 Z" class="muscle-idle"/>

              <!-- ARMS (BICEPS / TRICEPS) -->
              <rect id="m-arms" x="62" y="88" width="14" height="55" rx="6" transform="rotate(10 69 115)" class="muscle-idle"/>
              <rect id="m-arms-r" x="144" y="88" width="14" height="55" rx="6" transform="rotate(-10 151 115)" class="muscle-idle"/>

              <!-- ABS / CORE -->
              <rect id="m-abs" x="92" y="112" width="36" height="72" rx="8" class="muscle-idle"/>
              <line x1="110" y1="114" x2="110" y2="182" stroke="#94a3b8" stroke-width="1" stroke-dasharray="2,2"/>
              <line x1="94" y1="136" x2="126" y2="136" stroke="#94a3b8" stroke-width="1"/>
              <line x1="94" y1="160" x2="126" y2="160" stroke="#94a3b8" stroke-width="1"/>

              <!-- BACK / LATS -->
              <path id="m-back" d="M86 82 L134 82 L128 135 L92 135 Z" fill="none" stroke="transparent"/>

              <!-- LEGS / QUADS & GLUTES -->
              <rect id="m-legs" x="84" y="192" width="22" height="118" rx="9" class="muscle-idle"/>
              <rect id="m-legs-r" x="114" y="192" width="22" height="118" rx="9" class="muscle-idle"/>
            </svg>

            <div class="flex items-center gap-4 text-[11px] text-slate-400 mt-1">
              <span class="flex items-center gap-1"><span class="w-3 h-3 rounded-sm bg-orange-500 inline-block"></span> Primary Muscle</span>
              <span class="flex items-center gap-1"><span class="w-3 h-3 rounded-sm bg-sky-400/70 inline-block"></span> Secondary</span>
            </div>
          </div>

          <!-- POSE ILLUSTRATION & MAT/NO-MAT GUIDE -->
          <div class="bg-slate-900/90 rounded-xl p-3.5 border border-slate-800 space-y-2">
            <div class="flex items-center justify-between">
              <span class="text-xs font-bold text-white">📐 Posture &amp; Surface Guide</span>
              <span id="surface-badge" class="text-[10px] font-bold px-2 py-0.5 rounded bg-cyan-500/20 text-cyan-300">WITH MAT</span>
            </div>
            <div id="pose-diagram-box" class="w-full h-24 bg-slate-950 rounded-lg border border-slate-800 flex items-center justify-center p-2"></div>
            <p id="surface-instruction" class="text-xs text-slate-300 leading-relaxed"></p>
          </div>
        </div>

        <!-- RIGHT / MAIN: HANDS-FREE INTERVAL TIMER -->
        <div class="lg:col-span-7 space-y-4">
          <div class="surface-card rounded-2xl p-4 space-y-3">
            <div class="flex flex-wrap items-center justify-between gap-2">
              <h3 class="display-font text-base font-bold text-white uppercase">⚙️ 30s×3 / Custom Timer</h3>
              <div class="flex items-center gap-3 text-xs">
                <label class="flex items-center gap-1 text-slate-300 font-semibold cursor-pointer">
                  <input id="sound-toggle" type="checkbox" checked class="accent-orange-500 w-4 h-4" /> Beep
                </label>
                <label class="flex items-center gap-1 text-slate-300 font-semibold cursor-pointer">
                  <input id="voice-toggle" type="checkbox" checked class="accent-orange-500 w-4 h-4" /> Voice
                </label>
              </div>
            </div>

            <div class="grid grid-cols-3 gap-2.5">
              <div class="bg-slate-950 p-2.5 rounded-xl border border-slate-800">
                <label class="text-[10px] text-slate-400 font-bold block">WORK (SEC)</label>
                <input id="cfg-work-sec" type="number" min="5" max="300" value="30" onchange="applyCustomTiming()"
                  class="w-full mt-1 bg-slate-900 border border-slate-700 rounded-lg px-2 py-1 mono-font text-sm font-bold text-orange-400" />
              </div>
              <div class="bg-slate-950 p-2.5 rounded-xl border border-slate-800">
                <label class="text-[10px] text-slate-400 font-bold block">REST (SEC)</label>
                <input id="cfg-rest-sec" type="number" min="5" max="180" value="30" onchange="applyCustomTiming()"
                  class="w-full mt-1 bg-slate-900 border border-slate-700 rounded-lg px-2 py-1 mono-font text-sm font-bold text-emerald-400" />
              </div>
              <div class="bg-slate-950 p-2.5 rounded-xl border border-slate-800">
                <label class="text-[10px] text-slate-400 font-bold block">SETS</label>
                <input id="cfg-sets" type="number" min="1" max="10" value="3" onchange="applyCustomTiming()"
                  class="w-full mt-1 bg-slate-900 border border-slate-700 rounded-lg px-2 py-1 mono-font text-sm font-bold text-cyan-400" />
              </div>
            </div>
          </div>

          <div id="timer-stage-card" class="surface-card rounded-3xl p-6 text-center space-y-4 border-2 border-orange-500/40">
            <div class="flex items-center justify-between text-xs font-bold">
              <span id="active-routine-badge" class="px-3 py-1 rounded-full bg-slate-800 text-orange-400">30-Day Abs Circuit</span>
              <span id="step-progress-badge" class="px-3 py-1 rounded-full bg-slate-800 text-slate-300">Ex 1/6 • Set 1/3</span>
            </div>

            <div>
              <p id="phase-banner" class="display-font text-lg sm:text-xl font-bold uppercase tracking-widest text-orange-400">READY</p>
              <h2 id="current-ex-name" class="display-font text-2xl sm:text-3xl font-bold text-white mt-1">Forearm Plank Hold</h2>
              <p id="current-ex-tip" class="text-xs sm:text-sm text-slate-300 mt-1"></p>
            </div>

            <div class="relative w-48 h-48 mx-auto flex items-center justify-center">
              <svg class="ring-svg w-full h-full" viewBox="0 0 120 120">
                <circle cx="60" cy="60" r="52" stroke="#1e293b" stroke-width="8" fill="none" />
                <circle id="timer-ring" cx="60" cy="60" r="52" stroke="#f97316" stroke-width="8" fill="none"
                  stroke-dasharray="326.7" stroke-dashoffset="0" stroke-linecap="round" />
              </svg>
              <div class="absolute inset-0 flex flex-col items-center justify-center">
                <span id="timer-seconds-display" class="mono-font text-5xl font-extrabold text-white">30</span>
                <span class="text-[10px] uppercase tracking-wider text-slate-400 font-bold mt-1">SEC</span>
              </div>
            </div>

            <div class="flex flex-wrap items-center justify-center gap-2.5">
              <button type="button" onclick="startOrResumeTimer()" id="btn-start-timer"
                class="px-5 py-3 rounded-xl bg-gradient-to-r from-orange-500 to-red-600 font-bold text-white text-xs sm:text-sm">
                ▶ START WORKOUT
              </button>
              <button type="button" onclick="pauseTimer()" class="px-4 py-3 rounded-xl bg-slate-800 font-bold text-white text-xs sm:text-sm">⏸ Pause</button>
              <button type="button" onclick="skipStep()" class="px-4 py-3 rounded-xl bg-slate-800 font-bold text-slate-200 text-xs sm:text-sm">⏭ Skip</button>
              <button type="button" onclick="resetTimer()" class="px-3.5 py-3 rounded-xl bg-slate-900 font-semibold text-slate-400 text-xs border border-slate-800">🔄 Reset</button>
            </div>
          </div>

          <div class="surface-card rounded-2xl p-4 space-y-2">
            <h3 class="display-font text-sm font-bold text-white uppercase">📋 Exercises in This Routine (Tap to Preview Muscle &amp; Jump)</h3>
            <div id="queue-list" class="space-y-2"></div>
          </div>
        </div>

      </div>
    </section>

    <!-- ==================== TAB 4: RUNNING SENSOR ==================== -->
    <section id="tab-run" class="tab-panel space-y-5">
      <div class="surface-card rounded-2xl p-6 border-l-4 border-l-cyan-400 space-y-4">
        <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <span class="text-[11px] font-bold uppercase tracking-wider text-cyan-400">Mobile Accelerometer Sensor</span>
            <h2 class="display-font text-2xl font-bold text-white mt-0.5">🏃 Running &amp; Step Tracker</h2>
            <p class="text-xs text-slate-300 mt-1">Tracks steps, distance &amp; calories using your phone's motion sensor.</p>
          </div>
          <button type="button" onclick="toggleRunSensor()" id="btn-run-sensor"
            class="px-5 py-3 rounded-xl bg-cyan-400 hover:bg-cyan-300 font-bold text-slate-950 text-xs sm:text-sm">
            📡 Start Run Sensor
          </button>
        </div>

        <div class="grid grid-cols-2 sm:grid-cols-4 gap-3">
          <div class="bg-slate-950 p-4 rounded-2xl border border-slate-800 text-center">
            <span class="text-[11px] text-slate-400 font-bold">STEPS</span>
            <p id="run-steps" class="mono-font text-3xl font-extrabold text-cyan-400 mt-1">0</p>
          </div>
          <div class="bg-slate-950 p-4 rounded-2xl border border-slate-800 text-center">
            <span class="text-[11px] text-slate-400 font-bold">KM</span>
            <p id="run-dist" class="mono-font text-3xl font-extrabold text-white mt-1">0.00</p>
          </div>
          <div class="bg-slate-950 p-4 rounded-2xl border border-slate-800 text-center">
            <span class="text-[11px] text-slate-400 font-bold">TIME</span>
            <p id="run-time" class="mono-font text-3xl font-extrabold text-orange-400 mt-1">00:00</p>
          </div>
          <div class="bg-slate-950 p-4 rounded-2xl border border-slate-800 text-center">
            <span class="text-[11px] text-slate-400 font-bold">KCAL</span>
            <p id="run-kcal" class="mono-font text-3xl font-extrabold text-emerald-400 mt-1">0</p>
          </div>
        </div>
      </div>
    </section>

  </main>

  <!-- MOBILE BOTTOM NAV -->
  <nav class="md:hidden fixed bottom-0 inset-x-0 z-40 bg-[#070b14]/95 backdrop-blur-md border-t border-slate-800 grid grid-cols-4 py-2 px-1">
    <button type="button" onclick="switchTab('tab-home')" id="mnav-home" class="mnav-btn flex flex-col items-center text-orange-400 font-bold"><span class="text-lg">🏠</span><span class="text-[10px]">Home</span></button>
    <button type="button" onclick="switchTab('tab-gym')" id="mnav-gym" class="mnav-btn flex flex-col items-center text-slate-400"><span class="text-lg">🏋️</span><span class="text-[10px]">Gym</span></button>
    <button type="button" onclick="switchTab('tab-timer')" id="mnav-timer" class="mnav-btn flex flex-col items-center text-slate-400"><span class="text-lg">⏱️</span><span class="text-[10px]">Body/Timer</span></button>
    <button type="button" onclick="switchTab('tab-run')" id="mnav-run" class="mnav-btn flex flex-col items-center text-slate-400"><span class="text-lg">🏃</span><span class="text-[10px]">Run</span></button>
  </nav>

  <script>
    let matMode = "with_mat"; // "with_mat" or "no_mat"
    let xpPoints = parseInt(localStorage.getItem("vexa_xp") || "0", 10);

    function awardXP(pts) {
      xpPoints += pts;
      localStorage.setItem("vexa_xp", String(xpPoints));
      const lvl = xpPoints >= 1000 ? 4 : xpPoints >= 400 ? 3 : xpPoints >= 150 ? 2 : 1;
      document.getElementById("hdr-level-text").innerText = `LVL ${lvl} • VEXA`;
      document.getElementById("hdr-xp-text").innerText = `${xpPoints} XP`;
    }

    const ROUTINES = {
      zero_start: {
        id: "zero_start",
        category: "home",
        level: "zero",
        badge: "🟢 0-START BEGINNER",
        title: "Zero-to-Fit Starter Routine",
        desc: "Starts from 0 with gentle movements, clear posture & steady 30s intervals.",
        workSec: 30, restSec: 30, sets: 3,
        exercises: [
          { name: "Slow Marching & Arm Swing", tip: "Lift knees smoothly, breathe evenly.", primary: ["legs"], secondary: ["abs"], pose: "standing" },
          { name: "Wall / Knee Push-Ups", tip: "Keep hips in line, lower chest with control.", primary: ["chest", "arms"], secondary: ["shoulders"], pose: "plank" },
          { name: "Assisted Bodyweight Squats", tip: "Sit back gently, weight on mid-foot.", primary: ["legs"], secondary: ["abs"], pose: "squat" },
          { name: "Glute Bridges", tip: "Lift hips up, squeeze glutes at top.", primary: ["legs", "abs"], secondary: [], pose: "floor" }
        ]
      },
      abs_30day: {
        id: "abs_30day",
        category: "home",
        level: "abs",
        badge: "🔥 ABS 30s × 3 SETS",
        title: "Core & Abs Shred Circuit",
        desc: "Plank, Crunches, Leg Raises & Mountain Climbers with live muscle highlight.",
        workSec: 30, restSec: 30, sets: 3,
        exercises: [
          { name: "Forearm Plank Hold", tip: "Elbows under shoulders, lock core tight.", primary: ["abs"], secondary: ["shoulders"], pose: "plank" },
          { name: "Bicycle Crunches", tip: "Slowly twist torso, elbow toward opposite knee.", primary: ["abs"], secondary: ["legs"], pose: "floor" },
          { name: "Lying Leg Raises", tip: "Lower legs slowly without arching lower back.", primary: ["abs"], secondary: ["legs"], pose: "floor" },
          { name: "Mountain Climbers", tip: "Drive knees toward chest while keeping plank flat.", primary: ["abs", "shoulders"], secondary: ["legs"], pose: "plank" }
        ]
      },
      home_beast: {
        id: "home_beast",
        category: "home",
        level: "beast",
        badge: "🔴 BEAST BURN",
        title: "Full-Body Bodyweight Power",
        desc: "High-output home circuit targeting chest, legs, shoulders & core.",
        workSec: 30, restSec: 25, sets: 3,
        exercises: [
          { name: "Standard Push-Ups", tip: "Full extension, core braced.", primary: ["chest", "arms"], secondary: ["shoulders", "abs"], pose: "plank" },
          { name: "Squat Pulses / Jumps", tip: "Soft landing, strong drive up.", primary: ["legs"], secondary: ["abs"], pose: "squat" },
          { name: "Pike Shoulder Push-Ups", tip: "Hips up, lower head toward floor.", primary: ["shoulders", "arms"], secondary: ["abs"], pose: "plank" }
        ]
      },
      gym_push: {
        id: "gym_push",
        category: "gym",
        level: "gym",
        badge: "🏋️ GYM • PUSH DAY",
        title: "Chest, Shoulders & Triceps",
        desc: "Gym pressing & isolation movements with muscle map.",
        workSec: 40, restSec: 40, sets: 3,
        exercises: [
          { name: "Bench / Dumbbell Press", tip: "Controlled eccentric, press strong.", primary: ["chest"], secondary: ["arms", "shoulders"], pose: "floor" },
          { name: "Overhead Shoulder Press", tip: "Keep ribcage down, press overhead.", primary: ["shoulders"], secondary: ["arms", "abs"], pose: "standing" },
          { name: "Tricep Pushdowns / Dips", tip: "Lock out smoothly at bottom/top.", primary: ["arms"], secondary: ["chest"], pose: "standing" }
        ]
      },
      gym_pull_legs: {
        id: "gym_pull_legs",
        category: "gym",
        level: "gym",
        badge: "💪 GYM • BACK & LEGS",
        title: "Back, Biceps & Leg Strength",
        desc: "Compound lower & upper pull movements.",
        workSec: 40, restSec: 40, sets: 3,
        exercises: [
          { name: "Barbell / Goblet Squats", tip: "Knees track toes, strong hip drive.", primary: ["legs"], secondary: ["abs"], pose: "squat" },
          { name: "Lat Pulldown / Rows", tip: "Pull with elbows, squeeze back.", primary: ["chest", "shoulders"], secondary: ["arms"], pose: "standing" }
        ]
      }
    };

    function setMatMode(mode, btn) {
      matMode = mode;
      document.querySelectorAll(".mat-btn").forEach(b => {
        b.classList.remove("bg-cyan-500", "text-slate-950", "font-bold");
        b.classList.add("text-slate-300", "font-semibold");
      });
      btn.classList.remove("text-slate-300", "font-semibold");
      btn.classList.add("bg-cyan-500", "text-slate-950", "font-bold");
      updateAnatomyAndPose(activeRoutine.exercises[exIndex]);
    }

    function updateAnatomyAndPose(ex) {
      const allIds = ["m-shoulders", "m-shoulders-r", "m-chest", "m-arms", "m-arms-r", "m-abs", "m-legs", "m-legs-r"];
      allIds.forEach(id => {
        const el = document.getElementById(id);
        if (el) el.className.baseVal = "muscle-idle";
      });

      const highlightGroup = (grp, cls) => {
        if (grp === "shoulders") {
          ["m-shoulders", "m-shoulders-r"].forEach(id => document.getElementById(id).className.baseVal = cls);
        } else if (grp === "chest") {
          document.getElementById("m-chest").className.baseVal = cls;
        } else if (grp === "arms") {
          ["m-arms", "m-arms-r"].forEach(id => document.getElementById(id).className.baseVal = cls);
        } else if (grp === "abs") {
          document.getElementById("m-abs").className.baseVal = cls;
        } else if (grp === "legs") {
          ["m-legs", "m-legs-r"].forEach(id => document.getElementById(id).className.baseVal = cls);
        }
      };

      (ex.primary || []).forEach(g => highlightGroup(g, "muscle-active"));
      (ex.secondary || []).forEach(g => highlightGroup(g, "muscle-secondary"));

      const labels = [...(ex.primary || []), ...(ex.secondary || [])].map(s => s.toUpperCase());
      document.getElementById("target-muscle-pill").innerText = labels.join(" + ") || "FULL BODY";

      const isMat = matMode === "with_mat";
      document.getElementById("surface-badge").innerText = isMat ? "WITH YOGA/GYM MAT" : "WITHOUT MAT (FLOOR/TOWEL)";
      document.getElementById("surface-instruction").innerText = isMat
        ? "Cushioned mat active: extra elbow & spine comfort for floor/plank sets."
        : "No-mat mode: use a folded towel/blanket under elbows/knees on clean floor.";

      const matLine = isMat
        ? `<rect x="18" y="68" width="224" height="7" rx="3" fill="#06b6d4"/>`
        : `<line x1="18" y1="72" x2="242" y2="72" stroke="#64748b" stroke-width="2" stroke-dasharray="5,4"/>`;

      let stickPose = "";
      if (ex.pose === "plank") {
        stickPose = `<line x1="55" y1="45" x2="185" y2="66" stroke="#f97316" stroke-width="5" stroke-linecap="round"/>
                     <line x1="75" y1="49" x2="75" y2="68" stroke="#f8fafc" stroke-width="4" stroke-linecap="round"/>
                     <line x1="185" y1="66" x2="185" y2="68" stroke="#f8fafc" stroke-width="4"/>
                     <circle cx="46" cy="43" r="7" fill="#f8fafc"/>`;
      } else if (ex.pose === "squat") {
        stickPose = `<polyline points="125,25 105,46 130,68" fill="none" stroke="#f97316" stroke-width="5" stroke-linecap="round" stroke-linejoin="round"/>
                     <line x1="115" y1="36" x2="145" y2="36" stroke="#38bdf8" stroke-width="4" stroke-linecap="round"/>
                     <circle cx="126" cy="18" r="7" fill="#f8fafc"/>`;
      } else if (ex.pose === "floor") {
        stickPose = `<line x1="65" y1="62" x2="155" y2="62" stroke="#f97316" stroke-width="5" stroke-linecap="round"/>
                     <polyline points="155,62 175,42 190,66" fill="none" stroke="#38bdf8" stroke-width="4" stroke-linecap="round"/>
                     <circle cx="55" cy="60" r="7" fill="#f8fafc"/>`;
      } else {
        stickPose = `<line x1="125" y1="26" x2="125" y2="48" stroke="#f97316" stroke-width="5" stroke-linecap="round"/>
                     <line x1="125" y1="48" x2="112" y2="68" stroke="#f8fafc" stroke-width="4" stroke-linecap="round"/>
                     <line x1="125" y1="48" x2="138" y2="68" stroke="#f8fafc" stroke-width="4" stroke-linecap="round"/>
                     <circle cx="125" cy="17" r="7" fill="#f8fafc"/>`;
      }

      document.getElementById("pose-diagram-box").innerHTML = `
        <svg viewBox="0 0 260 82" width="240" height="78" xmlns="http://www.w3.org/2000/svg">
          ${stickPose}
          ${matLine}
        </svg>
      `;
    }

    function renderCards(filter = "all") {
      const homeGrid = document.getElementById("home-routines-grid");
      const gymGrid = document.getElementById("gym-routines-grid");
      homeGrid.innerHTML = "";
      gymGrid.innerHTML = "";

      Object.values(ROUTINES).forEach(r => {
        const card = `
          <div class="surface-card rounded-2xl p-5 flex flex-col justify-between gap-4">
            <div>
              <span class="text-[10px] font-bold uppercase px-2.5 py-1 rounded-full bg-slate-800 text-orange-400">${r.badge}</span>
              <h3 class="display-font text-xl font-bold text-white mt-2">${r.title}</h3>
              <p class="text-xs text-slate-400 mt-1">${r.desc}</p>
              <div class="flex flex-wrap gap-1.5 mt-3">
                ${r.exercises.map(e => `<span class="text-[11px] px-2 py-0.5 rounded bg-slate-950 border border-slate-800 text-slate-300">${e.name}</span>`).join("")}
              </div>
            </div>
            <div class="flex items-center justify-between pt-3 border-t border-slate-800">
              <span class="mono-font text-xs text-slate-300">${r.workSec}s Work • ${r.restSec}s Rest • ${r.sets} Sets</span>
              <button type="button" onclick="startRoutine('${r.id}')"
                class="px-4 py-2 rounded-xl bg-orange-500 hover:bg-orange-400 font-bold text-white text-xs">
                ▶ Start
              </button>
            </div>
          </div>
        `;
        if (r.category === "home") {
          if (filter === "all" || r.level === filter) homeGrid.innerHTML += card;
        } else {
          gymGrid.innerHTML += card;
        }
      });
    }

    function filterHomeLevel(lvl, btn) {
      document.querySelectorAll(".lvl-pill").forEach(p => {
        p.classList.remove("bg-orange-500", "text-white", "font-bold");
        p.classList.add("bg-slate-800", "text-slate-300", "font-semibold");
      });
      btn.classList.add("bg-orange-500", "text-white", "font-bold");
      renderCards(lvl);
    }

    function switchTab(tabId) {
      document.querySelectorAll(".tab-panel").forEach(p => p.classList.remove("active"));
      document.getElementById(tabId).classList.add("active");
      const key = tabId.replace("tab-", "");
      document.querySelectorAll(".dnav-btn").forEach(b => {
        b.classList.remove("bg-orange-500", "text-white", "font-bold");
        b.classList.add("text-slate-400", "font-semibold");
      });
      const db = document.getElementById("dnav-" + key);
      if (db) { db.classList.add("bg-orange-500", "text-white", "font-bold"); db.classList.remove("text-slate-400", "font-semibold"); }
      document.querySelectorAll(".mnav-btn").forEach(b => {
        b.classList.remove("text-orange-400", "font-bold");
        b.classList.add("text-slate-400");
      });
      const mb = document.getElementById("mnav-" + key);
      if (mb) { mb.classList.add("text-orange-400", "font-bold"); mb.classList.remove("text-slate-400"); }
      window.scrollTo({ top: 0, behavior: "smooth" });
    }

    // ==================== TIMER & AUDIO ====================
    let audioCtx = null;
    function beep(freq = 880, dur = 0.22, times = 1) {
      if (!document.getElementById("sound-toggle").checked) return;
      try {
        if (!audioCtx) audioCtx = new (window.AudioContext || window.webkitAudioContext)();
        if (audioCtx.state === "suspended") audioCtx.resume();
        for (let i = 0; i < times; i++) {
          const osc = audioCtx.createOscillator();
          const gain = audioCtx.createGain();
          osc.frequency.value = freq;
          gain.gain.setValueAtTime(0.28, audioCtx.currentTime + i * 0.3);
          gain.gain.exponentialRampToValueAtTime(0.001, audioCtx.currentTime + i * 0.3 + dur);
          osc.connect(gain); gain.connect(audioCtx.destination);
          osc.start(audioCtx.currentTime + i * 0.3);
          osc.stop(audioCtx.currentTime + i * 0.3 + dur);
        }
      } catch (_) {}
    }
    function say(msg) {
      if (!document.getElementById("voice-toggle").checked) return;
      try {
        if ("speechSynthesis" in window) {
          window.speechSynthesis.cancel();
          window.speechSynthesis.speak(new SpeechSynthesisUtterance(msg));
        }
      } catch (_) {}
    }

    let activeRoutine = ROUTINES.abs_30day;
    let workSec = 30, restSec = 30, setsCount = 3;
    let exIndex = 0, setNum = 1, phase = "WORK", remSec = 30, phaseTotal = 30;
    let ticker = null, running = false;

    function startRoutine(id) {
      activeRoutine = ROUTINES[id] || ROUTINES.abs_30day;
      document.getElementById("cfg-work-sec").value = activeRoutine.workSec;
      document.getElementById("cfg-rest-sec").value = activeRoutine.restSec;
      document.getElementById("cfg-sets").value = activeRoutine.sets;
      applyCustomTiming();
      switchTab("tab-timer");
      startOrResumeTimer();
    }

    function applyCustomTiming() {
      pauseTimer();
      workSec = Math.max(5, parseInt(document.getElementById("cfg-work-sec").value || "30", 10));
      restSec = Math.max(5, parseInt(document.getElementById("cfg-rest-sec").value || "30", 10));
      setsCount = Math.max(1, parseInt(document.getElementById("cfg-sets").value || "3", 10));
      exIndex = 0; setNum = 1; phase = "WORK"; remSec = workSec; phaseTotal = workSec;
      renderQueue();
      syncTimerScreen();
    }

    function renderQueue() {
      document.getElementById("queue-list").innerHTML = activeRoutine.exercises.map((e, i) => `
        <div onclick="jumpEx(${i})" class="cursor-pointer p-3 rounded-xl border flex items-center justify-between ${i === exIndex ? 'bg-orange-500/15 border-orange-500' : 'bg-slate-950 border-slate-800'}">
          <div>
            <p class="text-xs font-bold text-white">${i + 1}. ${e.name}</p>
            <p class="text-[11px] text-slate-400">${e.tip}</p>
          </div>
          <span class="mono-font text-xs font-bold text-orange-400">${workSec}s × ${setsCount}</span>
        </div>
      `).join("");
    }

    function jumpEx(idx) {
      pauseTimer();
      exIndex = idx; setNum = 1; phase = "WORK"; remSec = workSec; phaseTotal = workSec;
      renderQueue();
      syncTimerScreen();
    }

    function syncTimerScreen() {
      const ex = activeRoutine.exercises[exIndex];
      updateAnatomyAndPose(ex);
      document.getElementById("active-routine-badge").innerText = activeRoutine.title;
      document.getElementById("step-progress-badge").innerText = `Ex ${exIndex + 1}/${activeRoutine.exercises.length} • Set ${setNum}/${setsCount}`;
      const banner = document.getElementById("phase-banner");
      const ring = document.getElementById("timer-ring");

      if (phase === "WORK") {
        banner.innerText = running ? "🔥 WORK NOW" : "READY";
        banner.className = "display-font text-lg sm:text-xl font-bold uppercase tracking-widest text-orange-400";
        document.getElementById("current-ex-name").innerText = ex.name;
        document.getElementById("current-ex-tip").innerText = ex.tip;
        ring.setAttribute("stroke", "#f97316");
      } else {
        banner.innerText = "😮‍💨 REST";
        banner.className = "display-font text-lg sm:text-xl font-bold uppercase tracking-widest text-emerald-400";
        document.getElementById("current-ex-name").innerText = `Rest ${restSec}s`;
        document.getElementById("current-ex-tip").innerText = "Recover & get ready for next set.";
        ring.setAttribute("stroke", "#10b981");
      }
      document.getElementById("timer-seconds-display").innerText = remSec;
      const offset = 326.7 * (1 - (remSec / Math.max(1, phaseTotal)));
      ring.setAttribute("stroke-dashoffset", offset.toFixed(1));
    }

    function startOrResumeTimer() {
      if (running) return;
      running = true;
      document.getElementById("btn-start-timer").innerText = "🔥 RUNNING...";
      const ex = activeRoutine.exercises[exIndex];
      if (remSec === phaseTotal) {
        beep(920, 0.22, 1);
        say(`${ex.name}, ${workSec} seconds`);
      }
      syncTimerScreen();

      ticker = setInterval(() => {
        remSec -= 1;
        if (remSec <= 3 && remSec > 0) beep(660, 0.1, 1);
        if (remSec <= 0) {
          if (phase === "WORK") {
            awardXP(25);
            if (setNum >= setsCount && exIndex >= activeRoutine.exercises.length - 1) {
              pauseTimer();
              beep(1040, 0.25, 3);
              say("Workout complete!");
              awardXP(100);
              document.getElementById("phase-banner").innerText = "🏆 DONE (+100 XP)";
              return;
            }
            phase = "REST"; remSec = restSec; phaseTotal = restSec;
            beep(520, 0.28, 2);
            say(`Rest ${restSec} seconds`);
          } else {
            if (setNum < setsCount) setNum += 1;
            else { setNum = 1; exIndex += 1; }
            phase = "WORK"; remSec = workSec; phaseTotal = workSec;
            beep(960, 0.25, 1);
            say(`Go! ${activeRoutine.exercises[exIndex].name}`);
            renderQueue();
          }
        }
        syncTimerScreen();
      }, 1000);
    }

    function pauseTimer() {
      running = false;
      clearInterval(ticker);
      document.getElementById("btn-start-timer").innerText = "▶ RESUME";
      syncTimerScreen();
    }

    function skipStep() {
      remSec = 0;
      clearInterval(ticker);
      running = false;
      startOrResumeTimer();
    }

    function resetTimer() {
      applyCustomTiming();
      document.getElementById("btn-start-timer").innerText = "▶ START WORKOUT";
    }

    // ==================== RUN SENSOR ====================
    let runOn = false, steps = 0, secs = 0, runTimer = null, lastStepTs = 0;
    function onMotion(ev) {
      if (!runOn) return;
      const a = ev.accelerationIncludingGravity || ev.acceleration;
      if (!a) return;
      const mag = Math.sqrt((a.x || 0) ** 2 + (a.y || 0) ** 2 + (a.z || 0) ** 2);
      const now = Date.now();
      if (mag > 11.8 && (now - lastStepTs) > 320) {
        lastStepTs = now;
        steps += 1;
        if (steps % 40 === 0) awardXP(10);
        updateRunUI();
      }
    }
    async function toggleRunSensor() {
      const btn = document.getElementById("btn-run-sensor");
      if (runOn) {
        runOn = false; clearInterval(runTimer);
        window.removeEventListener("devicemotion", onMotion);
        btn.innerText = "📡 Resume Run";
        return;
      }
      try {
        if (typeof DeviceMotionEvent !== "undefined" && typeof DeviceMotionEvent.requestPermission === "function") {
          await DeviceMotionEvent.requestPermission();
        }
      } catch (_) {}
      runOn = true;
      btn.innerText = "⏸ Pause Run";
      window.addEventListener("devicemotion", onMotion);
      runTimer = setInterval(() => { secs += 1; updateRunUI(); }, 1000);
    }
    function updateRunUI() {
      document.getElementById("run-steps").innerText = steps;
      document.getElementById("run-dist").innerText = (steps * 0.00076).toFixed(2);
      document.getElementById("run-kcal").innerText = Math.round(steps * 0.045);
      document.getElementById("run-time").innerText = `${String(Math.floor(secs / 60)).padStart(2, "0")}:${String(secs % 60).padStart(2, "0")}`;
    }

    window.addEventListener("DOMContentLoaded", () => {
      awardXP(0);
      renderCards("all");
      applyCustomTiming();
    });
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
      <rect x="4" y="4" width="92" height="92" rx="24" fill="#0f172a" stroke="#f97316" stroke-width="5"/>
      <path d="M23 28L50 74L77 28" stroke="#f97316" stroke-width="9" fill="none" stroke-linecap="round" stroke-linejoin="round"/>
    </svg>'''
    return Response(svg, mimetype="image/svg+xml")


@app.route("/manifest.json")
def manifest():
    return jsonify({
        "name": "VEXA FIT",
        "short_name": "VEXA FIT",
        "start_url": "/",
        "display": "standalone",
        "background_color": "#070b14",
        "theme_color": "#f97316",
        "icons": [{"src": "/favicon.ico", "sizes": "192x192 512x512", "type": "image/svg+xml"}]
    })


@app.route("/")
def index():
    return render_template_string(HTML_PAGE)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))