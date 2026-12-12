import os
from flask import Flask, render_template_string, jsonify, Response

app = Flask(__name__)

HTML_PAGE = r"""<!DOCTYPE html>
<html lang="en">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0, maximum-scale=1.0, user-scalable=no" />
  <meta name="theme-color" content="#090d16" />
  <title>IRONPULSE — Hands-Free Home & Gym Workout Timer</title>
  <link rel="icon" type="image/svg+xml" href="/favicon.ico" />
  <link rel="manifest" href="/manifest.json" />
  <script src="https://cdn.tailwindcss.com"></script>
  <link href="https://fonts.googleapis.com/css2?family=Oswald:wght@600;700&family=Plus+Jakarta+Sans:wght@500;600;700;800&family=JetBrains+Mono:wght@600;700&display=swap" rel="stylesheet">
  <style>
    * { box-sizing: border-box; -webkit-tap-highlight-color: transparent; }
    body {
      background: #090d16;
      color: #f8fafc;
      font-family: 'Plus Jakarta Sans', sans-serif;
      overflow-x: hidden;
    }
    .heading-font { font-family: 'Oswald', sans-serif; letter-spacing: 0.5px; }
    .mono-font { font-family: 'JetBrains Mono', monospace; }
    .glass-card {
      background: linear-gradient(145deg, #111827 0%, #0f172a 100%);
      border: 1px solid #1e293b;
      box-shadow: 0 10px 30px -10px rgba(0, 0, 0, 0.7);
    }
    .neon-glow { box-shadow: 0 0 25px rgba(249, 115, 22, 0.35); }
    .rest-glow { box-shadow: 0 0 25px rgba(16, 185, 129, 0.35); }
    .tab-panel { display: none; animation: fadeSlide 0.22s ease; }
    .tab-panel.active { display: block; }
    @keyframes fadeSlide {
      from { opacity: 0; transform: translateY(6px); }
      to { opacity: 1; transform: translateY(0); }
    }
    svg.ring-svg { transform: rotate(-90deg); }
  </style>
</head>
<body class="pb-24 md:pb-10">

  <!-- LOGIN / ATHLETE PROFILE MODAL -->
  <div id="login-modal" class="fixed inset-0 z-50 hidden items-center justify-center bg-black/80 backdrop-blur-sm p-4">
    <div class="glass-card max-w-md w-full rounded-2xl p-6 border border-orange-500/30">
      <div class="flex items-center gap-3 mb-3">
        <!-- CUSTOM ATHLETIC LOGO -->
        <svg width="44" height="44" viewBox="0 0 100 100" fill="none">
          <defs>
            <linearGradient id="logoGrad1" x1="0" y1="0" x2="100" y2="100">
              <stop offset="0%" stop-color="#f97316"/>
              <stop offset="100%" stop-color="#dc2626"/>
            </linearGradient>
          </defs>
          <rect x="4" y="4" width="92" height="92" rx="22" fill="#0f172a" stroke="url(#logoGrad1)" stroke-width="5"/>
          <path d="M22 36V64M30 30V70M70 30V70M78 36V64M30 50H70" stroke="url(#logoGrad1)" stroke-width="7" stroke-linecap="round"/>
          <path d="M44 50L50 38L54 50L60 44L52 62L48 50H44Z" fill="#facc15"/>
        </svg>
        <div>
          <h2 class="heading-font text-xl font-bold uppercase text-white">Athlete Profile &amp; Level</h2>
          <p class="text-xs text-slate-400">100% Free Forever • Tracks XP, Levels &amp; 30-Day Streak</p>
        </div>
      </div>
      <form id="login-form" class="space-y-3">
        <div>
          <label class="text-xs font-semibold text-slate-300">Your Name / Nickname *</label>
          <input id="user-name-input" type="text" required placeholder="e.g., Prajwal / BeastMode"
            class="w-full mt-1 px-3.5 py-2.5 rounded-xl bg-slate-900 border border-slate-700 text-sm text-white focus:border-orange-500 focus:outline-none" />
        </div>
        <div>
          <label class="text-xs font-semibold text-slate-300">Fitness Goal</label>
          <select id="user-goal-input" class="w-full mt-1 px-3.5 py-2.5 rounded-xl bg-slate-900 border border-slate-700 text-sm text-white">
            <option value="Zero to Fit (Beginner Start)">Zero to Fit (Start from 0)</option>
            <option value="Abs & Six-Pack 30-Day Challenge">Abs &amp; Core 30-Day Challenge</option>
            <option value="Muscle Gain & Bodybuilding">Muscle Gain &amp; Bodybuilding</option>
            <option value="Fat Loss & Stamina">Fat Loss &amp; Running Stamina</option>
          </select>
        </div>
        <button type="submit" class="w-full py-3 rounded-xl bg-gradient-to-r from-orange-500 to-red-600 font-bold text-white text-sm shadow-lg">
          Start Training (Free) →
        </button>
      </form>
      <button type="button" onclick="continueAsGuest()" class="w-full mt-3 text-xs text-slate-400 hover:text-white underline">
        Continue as Guest Athlete
      </button>
    </div>
  </div>

  <!-- TOP HEADER -->
  <header class="sticky top-0 z-40 bg-[#090d16]/95 backdrop-blur-md border-b border-slate-800">
    <div class="max-w-5xl mx-auto px-4 py-3 flex items-center justify-between gap-2">
      <div class="flex items-center gap-2.5 cursor-pointer" onclick="switchTab('tab-home')">
        <svg width="40" height="40" viewBox="0 0 100 100" fill="none" class="shrink-0">
          <defs>
            <linearGradient id="hdrGrad" x1="0" y1="0" x2="100" y2="100">
              <stop offset="0%" stop-color="#f97316"/>
              <stop offset="100%" stop-color="#ef4444"/>
            </linearGradient>
          </defs>
          <rect x="4" y="4" width="92" height="92" rx="22" fill="#111827" stroke="url(#hdrGrad)" stroke-width="5"/>
          <path d="M22 36V64M30 30V70M70 30V70M78 36V64M30 50H70" stroke="url(#hdrGrad)" stroke-width="7" stroke-linecap="round"/>
          <circle cx="50" cy="50" r="6" fill="#facc15"/>
        </svg>
        <div>
          <div class="flex items-center gap-1.5">
            <span class="heading-font text-xl font-bold tracking-wide text-white">IRONPULSE</span>
            <span class="text-[10px] px-2 py-0.5 rounded-full bg-emerald-500/15 text-emerald-400 border border-emerald-500/30 font-bold">100% FREE</span>
          </div>
          <p class="text-[10px] text-slate-400">Hands-Free Home &amp; Gym Interval Coach</p>
        </div>
      </div>

      <!-- DESKTOP NAV -->
      <nav class="hidden md:flex items-center gap-1 bg-slate-900 p-1 rounded-xl border border-slate-800">
        <button type="button" onclick="switchTab('tab-home')" id="dnav-home" class="dnav-btn px-3.5 py-2 rounded-lg text-xs font-bold bg-orange-500 text-white">🏠 Home Workout</button>
        <button type="button" onclick="switchTab('tab-gym')" id="dnav-gym" class="dnav-btn px-3.5 py-2 rounded-lg text-xs font-semibold text-slate-400 hover:text-white">🏋️ Gym Workout</button>
        <button type="button" onclick="switchTab('tab-timer')" id="dnav-timer" class="dnav-btn px-3.5 py-2 rounded-lg text-xs font-semibold text-slate-400 hover:text-white">⏱️ Auto Coach</button>
        <button type="button" onclick="switchTab('tab-run')" id="dnav-run" class="dnav-btn px-3.5 py-2 rounded-lg text-xs font-semibold text-slate-400 hover:text-white">🏃 Run &amp; Sensor</button>
      </nav>

      <!-- LEVEL & PROFILE BADGE -->
      <button type="button" onclick="openLoginModal()" class="flex items-center gap-2 px-3 py-1.5 rounded-xl bg-slate-900 border border-slate-700 hover:border-orange-500 text-left">
        <div>
          <div class="flex items-center gap-1.5">
            <span id="hdr-user-name" class="text-xs font-bold text-white">Athlete</span>
            <span id="hdr-level-badge" class="text-[10px] px-1.5 py-0.5 rounded bg-orange-500/20 text-orange-400 font-bold">LVL 1</span>
          </div>
          <p id="hdr-xp-text" class="text-[10px] text-slate-400">0 XP • 0 Day Streak</p>
        </div>
      </button>
    </div>
  </header>

  <main class="max-w-5xl mx-auto px-4 pt-5 space-y-6">

    <!-- ==================== TAB 1: HOME WORKOUT (MAIN — ZERO TO HERO) ==================== -->
    <section id="tab-home" class="tab-panel active space-y-5">
      <!-- HERO BANNER -->
      <div class="glass-card rounded-2xl p-5 sm:p-6 border-l-4 border-l-orange-500 flex flex-col sm:flex-row sm:items-center justify-between gap-4">
        <div>
          <span class="text-[11px] font-bold uppercase tracking-wider text-orange-400">Main Home Arena • No Equipment Needed</span>
          <h1 class="heading-font text-2xl sm:text-3xl font-bold text-white mt-1">30 Seconds × 3 Sets — Hands-Free Home Workouts</h1>
          <p class="text-xs sm:text-sm text-slate-300 mt-1">
            Keep your phone on the floor, tap <strong>Start Routine</strong> once—auto sound &amp; voice guides every 30s exercise and 30s rest!
          </p>
        </div>
        <button type="button" onclick="loadRoutineAndStart('abs_30day')"
          class="shrink-0 px-5 py-3.5 rounded-xl bg-gradient-to-r from-orange-500 to-red-600 hover:from-orange-400 hover:to-red-500 font-bold text-white text-xs sm:text-sm shadow-lg neon-glow">
          🔥 Start 30-Day Abs Challenge
        </button>
      </div>

      <!-- LEVEL FILTER PILLS (0 TO ADVANCED) -->
      <div class="flex flex-wrap items-center gap-2">
        <span class="text-xs font-bold text-slate-400 mr-1">Filter Level:</span>
        <button type="button" onclick="filterHomeLevel('all', this)" class="lvl-pill px-3 py-1.5 rounded-full bg-orange-500 text-white text-xs font-bold">All Programs</button>
        <button type="button" onclick="filterHomeLevel('zero', this)" class="lvl-pill px-3 py-1.5 rounded-full bg-slate-900 border border-slate-700 text-slate-300 text-xs font-semibold">🟢 Level 0 (Beginner Start)</button>
        <button type="button" onclick="filterHomeLevel('intermediate', this)" class="lvl-pill px-3 py-1.5 rounded-full bg-slate-900 border border-slate-700 text-slate-300 text-xs font-semibold">🟡 Intermediate (30-Day)</button>
        <button type="button" onclick="filterHomeLevel('beast', this)" class="lvl-pill px-3 py-1.5 rounded-full bg-slate-900 border border-slate-700 text-slate-300 text-xs font-semibold">🔴 Beast Mode</button>
      </div>

      <!-- HOME WORKOUT CARDS GRID -->
      <div id="home-routines-grid" class="grid grid-cols-1 md:grid-cols-2 gap-4"></div>
    </section>

    <!-- ==================== TAB 2: GYM WORKOUT (SEPARATE SECTION) ==================== -->
    <section id="tab-gym" class="tab-panel space-y-5">
      <div class="glass-card rounded-2xl p-5 sm:p-6 border-l-4 border-l-amber-400">
        <span class="text-[11px] font-bold uppercase tracking-wider text-amber-400">Iron &amp; Hypertrophy Split • Separate Gym Mode</span>
        <h2 class="heading-font text-2xl sm:text-3xl font-bold text-white mt-1">Gym Bodybuilding &amp; Strength Splits</h2>
        <p class="text-xs sm:text-sm text-slate-300 mt-1">
          Structured Push / Pull / Legs &amp; Pump routines with rest timer alerts between heavy sets.
        </p>
      </div>
      <div id="gym-routines-grid" class="grid grid-cols-1 md:grid-cols-2 gap-4"></div>
    </section>

    <!-- ==================== TAB 3: HANDS-FREE AUTO COACH & CUSTOM TIMER ==================== -->
    <section id="tab-timer" class="tab-panel space-y-5">
      <!-- CUSTOM TIMER SETTINGS BAR -->
      <div class="glass-card rounded-2xl p-4 sm:p-5 space-y-3">
        <div class="flex flex-wrap items-center justify-between gap-2">
          <h3 class="heading-font text-lg font-bold text-white uppercase">⚙️ Custom Interval &amp; Rest Settings</h3>
          <div class="flex items-center gap-3 text-xs">
            <label class="flex items-center gap-1.5 cursor-pointer text-slate-300 font-semibold">
              <input id="sound-toggle" type="checkbox" checked class="accent-orange-500 w-4 h-4" />
              🔔 Beep Sound
            </label>
            <label class="flex items-center gap-1.5 cursor-pointer text-slate-300 font-semibold">
              <input id="voice-toggle" type="checkbox" checked class="accent-orange-500 w-4 h-4" />
              🗣️ Voice Coach
            </label>
          </div>
        </div>

        <div class="grid grid-cols-3 gap-3">
          <div class="bg-slate-900/90 p-3 rounded-xl border border-slate-800">
            <label class="text-[11px] text-slate-400 font-semibold block">Work Time (Sec)</label>
            <input id="cfg-work-sec" type="number" min="10" max="300" value="30" onchange="applyCustomTiming()"
              class="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 mono-font text-base font-bold text-orange-400" />
          </div>
          <div class="bg-slate-900/90 p-3 rounded-xl border border-slate-800">
            <label class="text-[11px] text-slate-400 font-semibold block">Rest Time (Sec)</label>
            <input id="cfg-rest-sec" type="number" min="5" max="180" value="30" onchange="applyCustomTiming()"
              class="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 mono-font text-base font-bold text-emerald-400" />
          </div>
          <div class="bg-slate-900/90 p-3 rounded-xl border border-slate-800">
            <label class="text-[11px] text-slate-400 font-semibold block">Sets / Exercise</label>
            <input id="cfg-sets" type="number" min="1" max="10" value="3" onchange="applyCustomTiming()"
              class="w-full mt-1 bg-slate-950 border border-slate-700 rounded-lg px-2.5 py-1.5 mono-font text-base font-bold text-sky-400" />
          </div>
        </div>
      </div>

      <!-- LIVE HANDS-FREE COUNTDOWN DISPLAY -->
      <div id="timer-stage-card" class="glass-card rounded-3xl p-6 text-center space-y-4 border-2 border-orange-500/40 neon-glow">
        <div class="flex items-center justify-between text-xs font-bold">
          <span id="active-routine-badge" class="px-3 py-1 rounded-full bg-slate-800 text-orange-400">30-Day Abs Challenge</span>
          <span id="step-progress-badge" class="px-3 py-1 rounded-full bg-slate-800 text-slate-300">Exercise 1/6 • Set 1/3</span>
        </div>

        <div>
          <p id="phase-banner" class="heading-font text-xl sm:text-2xl font-bold uppercase tracking-widest text-orange-400">READY TO WORK</p>
          <h2 id="current-ex-name" class="heading-font text-3xl sm:text-4xl font-bold text-white mt-1">Forearm Plank Hold</h2>
          <p id="current-ex-tip" class="text-xs sm:text-sm text-slate-300 mt-1 max-w-xl mx-auto">Keep core tight, body straight from head to heels. Breathe steadily.</p>
        </div>

        <!-- CIRCULAR RING TIMER -->
        <div class="relative w-52 h-52 mx-auto flex items-center justify-center">
          <svg class="ring-svg w-full h-full" viewBox="0 0 120 120">
            <circle cx="60" cy="60" r="52" stroke="#1e293b" stroke-width="8" fill="none" />
            <circle id="timer-ring" cx="60" cy="60" r="52" stroke="#f97316" stroke-width="8" fill="none"
              stroke-dasharray="326.7" stroke-dashoffset="0" stroke-linecap="round" />
          </svg>
          <div class="absolute inset-0 flex flex-col items-center justify-center">
            <span id="timer-seconds-display" class="mono-font text-5xl font-extrabold text-white">30</span>
            <span id="timer-sub-label" class="text-[11px] uppercase tracking-wider text-slate-400 font-bold mt-1">SECONDS</span>
          </div>
        </div>

        <p id="next-up-preview" class="text-xs text-slate-400">Next: 30s Rest → Set 2/3</p>

        <!-- CONTROLS -->
        <div class="flex flex-wrap items-center justify-center gap-3 pt-1">
          <button type="button" onclick="startOrResumeTimer()" id="btn-start-timer"
            class="px-6 py-3.5 rounded-2xl bg-gradient-to-r from-orange-500 to-red-600 hover:from-orange-400 hover:to-red-500 font-bold text-white text-sm shadow-lg">
            ▶ START WORKOUT
          </button>
          <button type="button" onclick="pauseTimer()"
            class="px-5 py-3.5 rounded-2xl bg-slate-800 hover:bg-slate-700 font-bold text-white text-sm border border-slate-700">
            ⏸ Pause
          </button>
          <button type="button" onclick="skipStep()"
            class="px-5 py-3.5 rounded-2xl bg-slate-800 hover:bg-slate-700 font-bold text-slate-200 text-sm border border-slate-700">
            ⏭ Skip
          </button>
          <button type="button" onclick="resetTimer()"
            class="px-4 py-3.5 rounded-2xl bg-slate-900 hover:bg-slate-800 font-semibold text-slate-400 text-xs border border-slate-800">
            🔄 Reset
          </button>
        </div>
      </div>

      <!-- FULL STEP QUEUE LIST -->
      <div class="glass-card rounded-2xl p-5 space-y-3">
        <h3 class="heading-font text-base font-bold text-white uppercase">📋 Workout Queue (Click any exercise to jump)</h3>
        <div id="queue-list" class="space-y-2"></div>
      </div>
    </section>

    <!-- ==================== TAB 4: RUNNING & MOBILE MOTION SENSOR ==================== -->
    <section id="tab-run" class="tab-panel space-y-5">
      <div class="glass-card rounded-2xl p-5 sm:p-6 border-l-4 border-l-sky-400 space-y-4">
        <div class="flex flex-col sm:flex-row sm:items-center justify-between gap-3">
          <div>
            <span class="text-[11px] font-bold uppercase tracking-wider text-sky-400">Mobile Accelerometer Sensor Mode</span>
            <h2 class="heading-font text-2xl sm:text-3xl font-bold text-white mt-0.5">🏃 Running &amp; Live Step Sensor Tracker</h2>
            <p class="text-xs text-slate-300 mt-1">Uses your phone's built-in motion sensor to count steps, distance, pace &amp; calories while running or jogging.</p>
          </div>
          <button type="button" onclick="toggleRunSensor()" id="btn-run-sensor"
            class="px-5 py-3 rounded-xl bg-sky-500 hover:bg-sky-400 font-bold text-slate-950 text-xs sm:text-sm shadow-lg">
            📡 Enable Sensor &amp; Start Run
          </button>
        </div>

        <div class="grid grid-cols-2 sm:grid-cols-4 gap-3 pt-2">
          <div class="bg-slate-900/90 p-4 rounded-2xl border border-slate-800 text-center">
            <span class="text-[11px] text-slate-400 font-bold">STEPS</span>
            <p id="run-steps" class="mono-font text-3xl font-extrabold text-sky-400 mt-1">0</p>
          </div>
          <div class="bg-slate-900/90 p-4 rounded-2xl border border-slate-800 text-center">
            <span class="text-[11px] text-slate-400 font-bold">DISTANCE (KM)</span>
            <p id="run-dist" class="mono-font text-3xl font-extrabold text-white mt-1">0.00</p>
          </div>
          <div class="bg-slate-900/90 p-4 rounded-2xl border border-slate-800 text-center">
            <span class="text-[11px] text-slate-400 font-bold">RUN TIME</span>
            <p id="run-time" class="mono-font text-3xl font-extrabold text-orange-400 mt-1">00:00</p>
          </div>
          <div class="bg-slate-900/90 p-4 rounded-2xl border border-slate-800 text-center">
            <span class="text-[11px] text-slate-400 font-bold">CALORIES</span>
            <p id="run-kcal" class="mono-font text-3xl font-extrabold text-emerald-400 mt-1">0</p>
          </div>
        </div>

        <div class="flex flex-wrap items-center justify-between gap-2 bg-slate-900/70 p-3 rounded-xl border border-slate-800 text-xs">
          <span id="sensor-status-msg" class="text-slate-300">Sensor Status: Ready (Tap Start Run on phone while walking/running)</span>
          <button type="button" onclick="resetRunTracker()" class="px-3 py-1.5 rounded-lg bg-slate-800 text-slate-300 font-semibold">Reset Run</button>
        </div>
      </div>
    </section>

  </main>

  <!-- MOBILE BOTTOM NAVIGATION -->
  <nav class="md:hidden fixed bottom-0 inset-x-0 z-40 bg-[#0b1120]/95 backdrop-blur-md border-t border-slate-800 grid grid-cols-4 py-2 px-1">
    <button type="button" onclick="switchTab('tab-home')" id="mnav-home" class="mnav-btn flex flex-col items-center text-orange-400 font-bold">
      <span class="text-lg">🏠</span><span class="text-[10px]">Home</span>
    </button>
    <button type="button" onclick="switchTab('tab-gym')" id="mnav-gym" class="mnav-btn flex flex-col items-center text-slate-400">
      <span class="text-lg">🏋️</span><span class="text-[10px]">Gym</span>
    </button>
    <button type="button" onclick="switchTab('tab-timer')" id="mnav-timer" class="mnav-btn flex flex-col items-center text-slate-400">
      <span class="text-lg">⏱️</span><span class="text-[10px]">Coach</span>
    </button>
    <button type="button" onclick="switchTab('tab-run')" id="mnav-run" class="mnav-btn flex flex-col items-center text-slate-400">
      <span class="text-lg">🏃</span><span class="text-[10px]">Run</span>
    </button>
  </nav>

  <script>
    // ==================== WORKOUT DATABASE (HOME + GYM) ====================
    const WORKOUT_ROUTINES = {
      zero_start: {
        id: "zero_start",
        category: "home",
        level: "zero",
        badge: "🟢 LEVEL 0 • ZERO START",
        title: "Zero-to-Fit Foundation (Day 1 Start)",
        desc: "Designed for complete beginners starting from 0. Joint-friendly, builds stamina & core control.",
        workSec: 30,
        restSec: 30,
        sets: 3,
        exercises: [
          { name: "Marching in Place (High Knees Slow)", tip: "Lift knees to waist height, swing arms naturally." },
          { name: "Wall / Knee Push-Ups", tip: "Keep back flat, lower chest slowly, push up strong." },
          { name: "Bodyweight Chair Squats", tip: "Push hips back, heels flat on floor, chest proud." },
          { name: "Standing Bird-Dog / Balance Reach", tip: "Extend opposite arm and leg slowly for core stability." },
          { name: "Glute Bridges (Floor)", tip: "Squeeze glutes at the top for 2 seconds each rep." }
        ]
      },
      abs_30day: {
        id: "abs_30day",
        category: "home",
        level: "intermediate",
        badge: "🔥 30 DAYS CHALLENGE • 30s × 3 SETS",
        title: "30-Day Shredded Abs & Core Circuit",
        desc: "Inspired by classic floor abs circuits: Plank, Bicycle Crunch, Leg Raises, Russian Twist & Walkouts.",
        workSec: 30,
        restSec: 30,
        sets: 3,
        exercises: [
          { name: "Forearm Plank Hold", tip: "Elbows under shoulders, squeeze abs and glutes tight." },
          { name: "Bicycle Crunches", tip: "Touch opposite elbow to knee with controlled twist." },
          { name: "Lying Leg Raises", tip: "Keep lower back pressed into the mat; lower legs slowly." },
          { name: "Seated Russian Twists", tip: "Lean back 45 degrees, rotate torso side to side." },
          { name: "Mountain Climbers", tip: "Drive knees fast toward chest while keeping hips level." },
          { name: "Plank Walkouts (Inchworms)", tip: "Walk hands forward to full plank and return smoothly." }
        ]
      },
      home_fullbody: {
        id: "home_fullbody",
        category: "home",
        level: "intermediate",
        badge: "⚡ FULL BODY FAT BURN",
        title: "Home Full-Body Athletic Burn",
        desc: "High-energy bodyweight circuit for chest, legs, shoulders & cardio endurance.",
        workSec: 30,
        restSec: 30,
        sets: 3,
        exercises: [
          { name: "Jumping Jacks", tip: "Land softly on balls of feet, full overhead arm reach." },
          { name: "Standard Push-Ups", tip: "Elbows at 45 degrees, full range of motion." },
          { name: "Alternating Reverse Lunges", tip: "Step back smoothly, keep front knee aligned over ankle." },
          { name: "Pike Shoulder Push-Ups", tip: "Hips high in inverted V, lower head toward floor." },
          { name: "Burpees (Step or Jump)", tip: "Explode upward at the top, keep pace steady." }
        ]
      },
      home_beast: {
        id: "home_beast",
        category: "home",
        level: "beast",
        badge: "🔴 BEAST MODE • 45s WORK / 20s REST",
        title: "Calisthenics Beast Endurance",
        desc: "Advanced bodyweight challenge for maximum muscle endurance and core power.",
        workSec: 45,
        restSec: 20,
        sets: 3,
        exercises: [
          { name: "Diamond / Close-Grip Push-Ups", tip: "Focus on triceps and inner chest tension." },
          { name: "Jump Squats", tip: "Explode upward, absorb landing softly into next squat." },
          { name: "Hollow Body Hold", tip: "Press lower back flat, arms and legs hovering off floor." },
          { name: "Plank to Push-Up (Commandos)", tip: "Alternate leading arm every set without hip sway." }
        ]
      },
      gym_push: {
        id: "gym_push",
        category: "gym",
        level: "gym",
        badge: "🏋️ GYM SPLIT • PUSH DAY",
        title: "Chest, Shoulders & Triceps Hypertrophy",
        desc: "Controlled tempo sets with 45s timed rest for maximum muscle pump.",
        workSec: 40,
        restSec: 45,
        sets: 3,
        exercises: [
          { name: "Flat Barbell / Dumbbell Bench Press", tip: "2-second negative down, explosive press up." },
          { name: "Incline Dumbbell Press", tip: "30-degree bench angle, squeeze upper chest at top." },
          { name: "Seated Dumbbell Overhead Press", tip: "Brace core, press dumbbells cleanly overhead." },
          { name: "Dumbbell Lateral Raises", tip: "Lead with elbows up to shoulder height, no swinging." },
          { name: "Cable Tricep Rope Pushdowns", tip: "Lock elbows at sides, spread rope at bottom." }
        ]
      },
      gym_pull_legs: {
        id: "gym_pull_legs",
        category: "gym",
        level: "gym",
        badge: "💪 GYM SPLIT • BACK, BICEPS & LEGS",
        title: "Back Width, Biceps & Quad Power",
        desc: "Compound strength and isolation finisher with auto rest timer.",
        workSec: 40,
        restSec: 45,
        sets: 3,
        exercises: [
          { name: "Lat Pulldowns / Pull-Ups", tip: "Pull bar to upper chest, drive elbows down." },
          { name: "Seated Cable Rows", tip: "Keep chest up, squeeze shoulder blades together." },
          { name: "Barbell / Goblet Squats", tip: "Break parallel with controlled depth and strong drive." },
          { name: "Romanian Deadlifts (RDL)", tip: "Hinge at hips, feel deep hamstring stretch." },
          { name: "EZ-Bar / Dumbbell Bicep Curls", tip: "Full stretch at bottom, hard squeeze at top." }
        ]
      }
    };

    // ==================== PROFILE, XP & LEVELS ====================
    let athlete = JSON.parse(localStorage.getItem("ironpulse_athlete") || "null");

    function getLevelFromXP(xp) {
      if (xp >= 1500) return { lvl: 5, title: "Beast Legend" };
      if (xp >= 800) return { lvl: 4, title: "Iron Athlete" };
      if (xp >= 400) return { lvl: 3, title: "Consistent" };
      if (xp >= 150) return { lvl: 2, title: "Rookie+" };
      return { lvl: 1, title: "Starter" };
    }

    function updateAthleteUI() {
      if (!athlete) return;
      const info = getLevelFromXP(athlete.xp || 0);
      document.getElementById("hdr-user-name").innerText = athlete.name || "Athlete";
      document.getElementById("hdr-level-badge").innerText = `LVL ${info.lvl} • ${info.title}`;
      document.getElementById("hdr-xp-text").innerText = `${athlete.xp || 0} XP • ${athlete.streak || 0} Day Streak`;
    }

    function addXP(points) {
      if (!athlete) athlete = { name: "Athlete", goal: "Fitness", xp: 0, streak: 1 };
      athlete.xp = (athlete.xp || 0) + points;
      localStorage.setItem("ironpulse_athlete", JSON.stringify(athlete));
      updateAthleteUI();
    }

    function openLoginModal() {
      const m = document.getElementById("login-modal");
      m.classList.remove("hidden"); m.classList.add("flex");
    }
    function closeLoginModal() {
      const m = document.getElementById("login-modal");
      m.classList.add("hidden"); m.classList.remove("flex");
    }
    function continueAsGuest() {
      if (!athlete) {
        athlete = { name: "Guest Athlete", goal: "Zero to Fit", xp: 0, streak: 1 };
        localStorage.setItem("ironpulse_athlete", JSON.stringify(athlete));
      }
      updateAthleteUI(); closeLoginModal();
    }
    document.getElementById("login-form").addEventListener("submit", (e) => {
      e.preventDefault();
      athlete = {
        name: document.getElementById("user-name-input").value.trim() || "Athlete",
        goal: document.getElementById("user-goal-input").value,
        xp: (athlete && athlete.xp) || 50,
        streak: (athlete && athlete.streak) || 1
      };
      localStorage.setItem("ironpulse_athlete", JSON.stringify(athlete));
      updateAthleteUI(); closeLoginModal();
    });

    // ==================== NAVIGATION ====================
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

    // ==================== RENDER WORKOUT CARDS ====================
    function renderWorkoutCards(levelFilter = "all") {
      const homeGrid = document.getElementById("home-routines-grid");
      const gymGrid = document.getElementById("gym-routines-grid");
      homeGrid.innerHTML = "";
      gymGrid.innerHTML = "";

      Object.values(WORKOUT_ROUTINES).forEach(r => {
        const cardHtml = `
          <div class="glass-card rounded-2xl p-5 flex flex-col justify-between gap-4 hover:border-orange-500/50 transition">
            <div>
              <span class="text-[10px] font-bold uppercase px-2.5 py-1 rounded-full bg-slate-800 text-orange-400">${r.badge}</span>
              <h3 class="heading-font text-xl font-bold text-white mt-2">${r.title}</h3>
              <p class="text-xs text-slate-400 mt-1">${r.desc}</p>
              <div class="flex flex-wrap gap-1.5 mt-3">
                ${r.exercises.map(e => `<span class="text-[11px] px-2 py-0.5 rounded bg-slate-900 border border-slate-800 text-slate-300">${e.name}</span>`).join("")}
              </div>
            </div>
            <div class="flex items-center justify-between pt-2 border-t border-slate-800">
              <span class="mono-font text-xs text-slate-300">${r.workSec}s Work • ${r.restSec}s Rest • ${r.sets} Sets</span>
              <button type="button" onclick="loadRoutineAndStart('${r.id}')"
                class="px-4 py-2 rounded-xl bg-orange-500 hover:bg-orange-400 font-bold text-white text-xs">
                ▶ Start Auto Timer
              </button>
            </div>
          </div>
        `;
        if (r.category === "home") {
          if (levelFilter === "all" || r.level === levelFilter) homeGrid.innerHTML += cardHtml;
        } else {
          gymGrid.innerHTML += cardHtml;
        }
      });
    }

    function filterHomeLevel(lvl, btn) {
      document.querySelectorAll(".lvl-pill").forEach(p => {
        p.classList.remove("bg-orange-500", "text-white", "font-bold");
        p.classList.add("bg-slate-900", "text-slate-300", "font-semibold");
      });
      btn.classList.add("bg-orange-500", "text-white", "font-bold");
      renderWorkoutCards(lvl);
    }

    // ==================== HANDS-FREE AUDIO & VOICE ENGINE ====================
    let audioCtx = null;
    function playBeep(freq = 880, duration = 0.25, count = 1) {
      if (!document.getElementById("sound-toggle").checked) return;
      try {
        if (!audioCtx) audioCtx = new (window.AudioContext || window.webkitAudioContext)();
        if (audioCtx.state === "suspended") audioCtx.resume();
        for (let i = 0; i < count; i++) {
          const osc = audioCtx.createOscillator();
          const gain = audioCtx.createGain();
          osc.type = "sine";
          osc.frequency.value = freq;
          gain.gain.setValueAtTime(0.3, audioCtx.currentTime + i * 0.32);
          gain.gain.exponentialRampToValueAtTime(0.001, audioCtx.currentTime + i * 0.32 + duration);
          osc.connect(gain);
          gain.connect(audioCtx.destination);
          osc.start(audioCtx.currentTime + i * 0.32);
          osc.stop(audioCtx.currentTime + i * 0.32 + duration);
        }
      } catch (e) {}
    }

    function speakCoach(text) {
      if (!document.getElementById("voice-toggle").checked) return;
      try {
        if ("speechSynthesis" in window) {
          window.speechSynthesis.cancel();
          const utter = new SpeechSynthesisUtterance(text);
          utter.rate = 1.05;
          utter.pitch = 1.0;
          window.speechSynthesis.speak(utter);
        }
      } catch (e) {}
    }

    // ==================== CONTINUOUS INTERVAL TIMER STATE MACHINE ====================
    let activeRoutine = WORKOUT_ROUTINES.abs_30day;
    let workDuration = 30;
    let restDuration = 30;
    let totalSets = 3;

    let exIndex = 0;
    let setNumber = 1;
    let phase = "WORK"; // "WORK" or "REST"
    let remainingSec = 30;
    let totalPhaseSec = 30;
    let timerInterval = null;
    let isRunning = false;

    function loadRoutineAndStart(routineId) {
      activeRoutine = WORKOUT_ROUTINES[routineId] || WORKOUT_ROUTINES.abs_30day;
      document.getElementById("cfg-work-sec").value = activeRoutine.workSec;
      document.getElementById("cfg-rest-sec").value = activeRoutine.restSec;
      document.getElementById("cfg-sets").value = activeRoutine.sets;
      applyCustomTiming();
      switchTab("tab-timer");
      startOrResumeTimer();
    }

    function applyCustomTiming() {
      pauseTimer();
      workDuration = Math.max(5, parseInt(document.getElementById("cfg-work-sec").value || "30", 10));
      restDuration = Math.max(5, parseInt(document.getElementById("cfg-rest-sec").value || "30", 10));
      totalSets = Math.max(1, parseInt(document.getElementById("cfg-sets").value || "3", 10));
      exIndex = 0;
      setNumber = 1;
      phase = "WORK";
      remainingSec = workDuration;
      totalPhaseSec = workDuration;
      updateTimerUI();
      renderQueue();
    }

    function renderQueue() {
      const list = document.getElementById("queue-list");
      list.innerHTML = activeRoutine.exercises.map((ex, i) => `
        <div onclick="jumpToExercise(${i})" class="cursor-pointer p-3 rounded-xl border flex items-center justify-between ${i === exIndex ? 'bg-orange-500/15 border-orange-500' : 'bg-slate-900/70 border-slate-800 hover:border-slate-700'}">
          <div>
            <p class="text-xs font-bold text-white">${i + 1}. ${ex.name}</p>
            <p class="text-[11px] text-slate-400">${ex.tip}</p>
          </div>
          <span class="mono-font text-xs font-bold text-orange-400">${workDuration}s × ${totalSets}</span>
        </div>
      `).join("");
    }

    function jumpToExercise(idx) {
      pauseTimer();
      exIndex = idx;
      setNumber = 1;
      phase = "WORK";
      remainingSec = workDuration;
      totalPhaseSec = workDuration;
      updateTimerUI();
      renderQueue();
    }

    function updateTimerUI() {
      const ex = activeRoutine.exercises[exIndex];
      document.getElementById("active-routine-badge").innerText = activeRoutine.title;
      document.getElementById("step-progress-badge").innerText = `Exercise ${exIndex + 1}/${activeRoutine.exercises.length} • Set ${setNumber}/${totalSets}`;

      const card = document.getElementById("timer-stage-card");
      const banner = document.getElementById("phase-banner");
      const ring = document.getElementById("timer-ring");

      if (phase === "WORK") {
        banner.innerText = isRunning ? "🔥 WORK NOW!" : "READY TO WORK";
        banner.className = "heading-font text-xl sm:text-2xl font-bold uppercase tracking-widest text-orange-400";
        document.getElementById("current-ex-name").innerText = ex.name;
        document.getElementById("current-ex-tip").innerText = ex.tip;
        ring.setAttribute("stroke", "#f97316");
        card.classList.remove("rest-glow");
        card.classList.add("neon-glow");
      } else {
        banner.innerText = "😮‍💨 REST & BREATHE";
        banner.className = "heading-font text-xl sm:text-2xl font-bold uppercase tracking-widest text-emerald-400";
        const nextEx = (setNumber < totalSets) ? ex.name : (activeRoutine.exercises[exIndex + 1]?.name || "Finish");
        document.getElementById("current-ex-name").innerText = `Rest ${restDuration} Seconds`;
        document.getElementById("current-ex-tip").innerText = `Prepare for: ${nextEx}`;
        ring.setAttribute("stroke", "#10b981");
        card.classList.remove("neon-glow");
        card.classList.add("rest-glow");
      }

      document.getElementById("timer-seconds-display").innerText = remainingSec;
      const circumference = 326.7;
      const offset = circumference * (1 - (remainingSec / Math.max(1, totalPhaseSec)));
      ring.setAttribute("stroke-dashoffset", offset.toFixed(1));

      if (phase === "WORK") {
        document.getElementById("next-up-preview").innerText = `Next: ${restDuration}s Rest`;
      } else {
        const nextLabel = (setNumber < totalSets)
          ? `Set ${setNumber + 1}/${totalSets} of ${ex.name}`
          : (activeRoutine.exercises[exIndex + 1] ? `Next Exercise: ${activeRoutine.exercises[exIndex + 1].name}` : "Final Finish!");
        document.getElementById("next-up-preview").innerText = `Up Next → ${nextLabel}`;
      }
    }

    function startOrResumeTimer() {
      if (isRunning) return;
      isRunning = true;
      document.getElementById("btn-start-timer").innerText = "🔥 RUNNING...";
      const ex = activeRoutine.exercises[exIndex];
      if (remainingSec === totalPhaseSec) {
        playBeep(920, 0.25, 1);
        speakCoach(`Start ${ex.name} for ${workDuration} seconds`);
      }
      updateTimerUI();

      timerInterval = setInterval(() => {
        remainingSec -= 1;

        if (remainingSec === 3 || remainingSec === 2 || remainingSec === 1) {
          playBeep(660, 0.12, 1);
        }

        if (remainingSec <= 0) {
          advancePhaseAutomatically();
        } else {
          updateTimerUI();
        }
      }, 1000);
    }

    function advancePhaseAutomatically() {
      const currentEx = activeRoutine.exercises[exIndex];

      if (phase === "WORK") {
        addXP(25);
        // Check if this was the very last set of the very last exercise
        if (setNumber >= totalSets && exIndex >= activeRoutine.exercises.length - 1) {
          pauseTimer();
          playBeep(1040, 0.3, 3);
          speakCoach("Workout Complete! Great job athlete!");
          addXP(100);
          document.getElementById("phase-banner").innerText = "🏆 WORKOUT COMPLETE (+100 XP)!";
          document.getElementById("timer-seconds-display").innerText = "DONE";
          return;
        }
        // Switch automatically to REST
        phase = "REST";
        remainingSec = restDuration;
        totalPhaseSec = restDuration;
        playBeep(520, 0.3, 2);
        speakCoach(`Rest for ${restDuration} seconds`);
      } else {
        // REST finished -> Move to next set or next exercise automatically
        if (setNumber < totalSets) {
          setNumber += 1;
        } else {
          setNumber = 1;
          exIndex += 1;
        }
        phase = "WORK";
        remainingSec = workDuration;
        totalPhaseSec = workDuration;
        const nextEx = activeRoutine.exercises[exIndex];
        playBeep(960, 0.3, 1);
        speakCoach(`Go! Set ${setNumber}, ${nextEx.name}`);
        renderQueue();
      }
      updateTimerUI();
    }

    function pauseTimer() {
      isRunning = false;
      clearInterval(timerInterval);
      document.getElementById("btn-start-timer").innerText = "▶ RESUME";
      updateTimerUI();
    }

    function skipStep() {
      advancePhaseAutomatically();
    }

    function resetTimer() {
      applyCustomTiming();
      document.getElementById("btn-start-timer").innerText = "▶ START WORKOUT";
    }

    // ==================== RUNNING & MOBILE MOTION SENSOR TRACKER ====================
    let runActive = false;
    let runSteps = 0;
    let runSeconds = 0;
    let runClock = null;
    let lastPeakTime = 0;

    function handleMotionEvent(event) {
      if (!runActive) return;
      const acc = event.accelerationIncludingGravity || event.acceleration;
      if (!acc) return;
      const mag = Math.sqrt((acc.x || 0) ** 2 + (acc.y || 0) ** 2 + (acc.z || 0) ** 2);
      const now = Date.now();
      // Detect step peak (~11.8 m/s^2 threshold with 320ms debounce)
      if (mag > 11.8 && (now - lastPeakTime) > 320) {
        lastPeakTime = now;
        runSteps += 1;
        if (runSteps % 50 === 0) addXP(10);
        updateRunStatsUI();
      }
    }

    async function toggleRunSensor() {
      const btn = document.getElementById("btn-run-sensor");
      if (runActive) {
        runActive = false;
        clearInterval(runClock);
        window.removeEventListener("devicemotion", handleMotionEvent);
        btn.innerText = "📡 Resume Run";
        document.getElementById("sensor-status-msg").innerText = "Run Paused.";
        return;
      }

      // Request iOS / Mobile Motion Sensor permission if needed
      try {
        if (typeof DeviceMotionEvent !== "undefined" && typeof DeviceMotionEvent.requestPermission === "function") {
          const perm = await DeviceMotionEvent.requestPermission();
          if (perm !== "granted") {
            alert("Motion sensor permission denied. Timer will still run.");
          }
        }
      } catch (e) {}

      runActive = true;
      btn.innerText = "⏸ Pause Run";
      document.getElementById("sensor-status-msg").innerText = "🟢 Live Sensor Active: Counting steps as you move your phone!";
      window.addEventListener("devicemotion", handleMotionEvent);

      runClock = setInterval(() => {
        runSeconds += 1;
        updateRunStatsUI();
      }, 1000);
    }

    function updateRunStatsUI() {
      document.getElementById("run-steps").innerText = runSteps;
      const distKm = (runSteps * 0.00076).toFixed(2);
      const kcal = Math.round(runSteps * 0.045);
      const mins = String(Math.floor(runSeconds / 60)).padStart(2, "0");
      const secs = String(runSeconds % 60).padStart(2, "0");
      document.getElementById("run-dist").innerText = distKm;
      document.getElementById("run-kcal").innerText = kcal;
      document.getElementById("run-time").innerText = `${mins}:${secs}`;
    }

    function resetRunTracker() {
      runActive = false;
      clearInterval(runClock);
      window.removeEventListener("devicemotion", handleMotionEvent);
      runSteps = 0;
      runSeconds = 0;
      document.getElementById("btn-run-sensor").innerText = "📡 Enable Sensor & Start Run";
      document.getElementById("sensor-status-msg").innerText = "Sensor Status: Reset & Ready.";
      updateRunStatsUI();
    }

    // ==================== INIT ====================
    window.addEventListener("DOMContentLoaded", () => {
      renderWorkoutCards("all");
      applyCustomTiming();
      if (!athlete) {
        openLoginModal();
      } else {
        updateAthleteUI();
      }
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
      <rect x="4" y="4" width="92" height="92" rx="22" fill="#0f172a" stroke="#f97316" stroke-width="6"/>
      <path d="M22 36V64M30 30V70M70 30V70M78 36V64M30 50H70" stroke="#f97316" stroke-width="8" stroke-linecap="round"/>
      <circle cx="50" cy="50" r="7" fill="#facc15"/>
    </svg>'''
    return Response(svg, mimetype="image/svg+xml")


@app.route("/manifest.json")
def manifest():
    return jsonify({
        "name": "IRONPULSE Workout & Interval Coach",
        "short_name": "IRONPULSE",
        "start_url": "/",
        "display": "standalone",
        "background_color": "#090d16",
        "theme_color": "#f97316",
        "icons": [{"src": "/favicon.ico", "sizes": "192x192 512x512", "type": "image/svg+xml"}]
    })


@app.route("/")
def index():
    return render_template_string(HTML_PAGE)


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))