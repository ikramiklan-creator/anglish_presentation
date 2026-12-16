$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.IO.Compression.FileSystem

$root = "C:\Users\ikram\.gemini\antigravity\scratch\educational-video-podcast-deck"
$pagesPath = Join-Path $root "pages_data.json"
$pages = Get-Content $pagesPath -Raw -Encoding UTF8 | ConvertFrom-Json
$pageCount = $pages.Count

$utf8NoBom = New-Object System.Text.UTF8Encoding($false)
function Write-Utf8($path, $content) {
    $dir = Split-Path $path -Parent
    if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    [System.IO.File]::WriteAllText($path, $content, $utf8NoBom)
}
function Esc($s) {
    if ($null -eq $s) { return "" }
    return [System.Security.SecurityElement]::Escape([string]$s)
}
function Emu([double]$inches) {
    return [int64][Math]::Round($inches * 914400)
}

# ==============================================================================
# PART 1: BUILD SCRIPT-FREE, RICHLY ANIMATED HTML PRESENTATION (SELF-CONTAINED)
# ==============================================================================
$pagesJson = $pages | ConvertTo-Json -Depth 10 -Compress

function ToDataUri($imgPath) {
    $bytes = [System.IO.File]::ReadAllBytes($imgPath)
    return "data:image/png;base64," + [Convert]::ToBase64String($bytes)
}
$uriBgCover   = ToDataUri (Join-Path $root "assets\bg_cover.png")
$uriBgContent = ToDataUri (Join-Path $root "assets\bg_content.png")
$uriBrandMark = ToDataUri (Join-Path $root "assets\brand_mark.png")
$uriHeroMic   = ToDataUri (Join-Path $root "assets\hero_mic.png")

$htmlTemplate = @'
<!DOCTYPE html>
<html lang="en">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>Create an Educational Video or Podcast — Animated Presentation</title>
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link href="https://fonts.googleapis.com/css2?family=Poppins:wght@400;500;600;700;800&display=swap" rel="stylesheet">
<style>
  :root {
    --hot-pink: #EA488E;
    --soft-pink: #FADCEB;
    --blush-pink: #F7B9D7;
    --jet-black: #111111;
    --taupe: #9E989B;
    --card-border: #F4C7DC;
  }
  * { box-sizing: border-box; margin: 0; padding: 0; }
  body {
    font-family: 'Poppins', 'Segoe UI', system-ui, sans-serif;
    background: radial-gradient(circle at top, #2B2429 0%, #141215 100%);
    color: var(--jet-black);
    min-height: 100vh;
    display: flex;
    flex-direction: column;
    align-items: center;
    justify-content: center;
    padding: 18px;
    overflow-x: hidden;
  }

  /* Top subtle bar */
  .topbar {
    width: 100%;
    max-width: 1180px;
    display: flex;
    align-items: center;
    justify-content: space-between;
    color: #fff;
    margin-bottom: 12px;
    gap: 12px;
    flex-wrap: wrap;
  }
  .brand-title { display: flex; align-items: center; gap: 10px; font-weight: 600; font-size: 14px; color: #F7EDF2; }
  .pill-count {
    background: var(--hot-pink); color: #fff; padding: 4px 12px; border-radius: 999px; font-size: 12px; font-weight: 700;
  }
  .controls { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; }
  button.ctrl {
    background: rgba(255,255,255,0.09); color: #fff; border: 1px solid rgba(255,255,255,0.16);
    padding: 8px 15px; border-radius: 999px; cursor: pointer; font-family: inherit;
    font-size: 13px; font-weight: 600; transition: all .22s ease; backdrop-filter: blur(8px);
  }
  button.ctrl:hover, button.ctrl.active {
    background: var(--hot-pink); border-color: var(--hot-pink); transform: translateY(-1px);
    box-shadow: 0 6px 18px rgba(234,72,142,0.35);
  }

  /* Stage */
  .stage-shell {
    width: 100%;
    max-width: 1180px;
    aspect-ratio: 16 / 9;
    border-radius: 24px;
    overflow: hidden;
    position: relative;
    box-shadow: 0 32px 75px rgba(0,0,0,0.55);
    background: #FADCEB;
  }

  .slide-layer {
    position: absolute;
    inset: 0;
    background-size: cover;
    background-position: center;
    padding: 4.2% 5.6%;
    display: flex;
    flex-direction: column;
    will-change: transform, opacity;
  }
  .bg-cover { background-image: url('assets/bg_cover.png'); }
  .bg-content { background-image: url('assets/bg_content.png'); }

  /* Page-to-page transition animations */
  .slide-enter-next { animation: enterFromRight .62s cubic-bezier(0.22, 1, 0.36, 1) forwards; }
  .slide-exit-next  { animation: exitToLeft .52s cubic-bezier(0.4, 0, 0.2, 1) forwards; pointer-events: none; }
  .slide-enter-prev { animation: enterFromLeft .62s cubic-bezier(0.22, 1, 0.36, 1) forwards; }
  .slide-exit-prev  { animation: exitToRight .52s cubic-bezier(0.4, 0, 0.2, 1) forwards; pointer-events: none; }

  @keyframes enterFromRight {
    0%   { opacity: 0; transform: translateX(7%) scale(0.97); }
    100% { opacity: 1; transform: translateX(0) scale(1); }
  }
  @keyframes exitToLeft {
    0%   { opacity: 1; transform: translateX(0) scale(1); }
    100% { opacity: 0; transform: translateX(-7%) scale(0.97); }
  }
  @keyframes enterFromLeft {
    0%   { opacity: 0; transform: translateX(-7%) scale(0.97); }
    100% { opacity: 1; transform: translateX(0) scale(1); }
  }
  @keyframes exitToRight {
    0%   { opacity: 1; transform: translateX(0) scale(1); }
    100% { opacity: 0; transform: translateX(7%) scale(0.97); }
  }

  /* Pinterest Pin Signature Transition Burst Overlay (morphing pink dots + concentric ring wipe) */
  .pin-wipe {
    position: absolute; inset: 0; pointer-events: none; z-index: 20;
    display: flex; align-items: center; justify-content: center;
    opacity: 0;
  }
  .pin-wipe.run { animation: wipeFade .65s ease-out forwards; }
  @keyframes wipeFade {
    0% { opacity: 1; }
    100% { opacity: 0; }
  }
  .wipe-ring {
    width: 140px; height: 140px; border-radius: 50%;
    border: 4px solid rgba(234,72,142,0.55);
    animation: ringExpand .65s cubic-bezier(0.16, 1, 0.3, 1) forwards;
  }
  @keyframes ringExpand {
    0%   { transform: scale(0.2); opacity: 0.9; }
    100% { transform: scale(8.5); opacity: 0; }
  }
  .wipe-dot {
    position: absolute; width: 18px; height: 18px; border-radius: 50%; background: var(--hot-pink);
    animation: dotBurst .6s cubic-bezier(0.22, 1, 0.36, 1) forwards;
  }
  .wipe-dot.d1 { --tx: -190px; --ty: -110px; }
  .wipe-dot.d2 { --tx: 210px;  --ty: -95px; background: var(--jet-black); }
  .wipe-dot.d3 { --tx: -160px; --ty: 130px; background: var(--jet-black); }
  .wipe-dot.d4 { --tx: 185px;  --ty: 115px; }
  @keyframes dotBurst {
    0%   { transform: translate(0,0) scale(0.4); opacity: 0.95; }
    100% { transform: translate(var(--tx), var(--ty)) scale(1.2); opacity: 0; }
  }

  /* Inside-slide staggered element animations */
  .anim-pop {
    opacity: 0;
    animation: animPop .55s cubic-bezier(0.34, 1.56, 0.64, 1) var(--d, .1s) forwards;
  }
  .anim-up {
    opacity: 0;
    animation: animUp .58s cubic-bezier(0.22, 1, 0.36, 1) var(--d, .15s) forwards;
  }
  .anim-right {
    opacity: 0;
    animation: animRight .65s cubic-bezier(0.22, 1, 0.36, 1) var(--d, .25s) forwards;
  }
  @keyframes animPop {
    0%   { opacity: 0; transform: scale(0.75) translateY(8px); }
    100% { opacity: 1; transform: scale(1) translateY(0); }
  }
  @keyframes animUp {
    0%   { opacity: 0; transform: translateY(24px); }
    100% { opacity: 1; transform: translateY(0); }
  }
  @keyframes animRight {
    0%   { opacity: 0; transform: translateX(30px) scale(0.94); }
    100% { opacity: 1; transform: translateX(0) scale(1); }
  }

  /* Header */
  .header-row {
    display: flex; align-items: center; justify-content: space-between; margin-bottom: 2.2%;
  }
  .header-left { display: flex; align-items: center; gap: 14px; }
  .brand-mini { height: 36px; width: auto; }
  .kicker-pill {
    background: #fff; border: 1.5px solid #F5C1DA; color: var(--hot-pink);
    font-size: 11.5px; font-weight: 700; letter-spacing: 0.08em; text-transform: uppercase;
    padding: 6px 15px; border-radius: 999px; box-shadow: 0 6px 14px rgba(234,72,142,0.10);
  }
  .num-pill {
    background: var(--jet-black); color: #fff; font-size: 12px; font-weight: 700;
    padding: 6px 15px; border-radius: 999px;
  }

  /* Cover & Closing */
  .split-hero {
    flex: 1; display: grid; grid-template-columns: 1.25fr 0.9fr; align-items: center; gap: 28px;
  }
  .cover-brand { display: flex; align-items: center; gap: 16px; margin-bottom: 20px; }
  .cover-brand img { height: 68px; }
  .cover-title {
    font-size: clamp(32px, 4.3vw, 56px); font-weight: 800; color: var(--hot-pink);
    line-height: 0.95; letter-spacing: -0.03em; margin-bottom: 18px; white-space: pre-line;
  }
  .cover-para {
    font-size: clamp(14px, 1.35vw, 18.5px); color: #2A282B; line-height: 1.58; margin-bottom: 24px; max-width: 94%;
  }
  .tags-row { display: flex; gap: 10px; flex-wrap: wrap; }
  .tag-pill {
    background: #fff; border: 1.5px solid #F5C1DA; padding: 8px 17px; border-radius: 999px;
    font-size: 12.5px; font-weight: 700; color: var(--jet-black);
    box-shadow: 0 8px 18px rgba(234,72,142,0.11);
  }
  .tag-pill.dark { background: var(--jet-black); border-color: var(--jet-black); color: #fff; }
  .hero-mic-wrap { position: relative; display: flex; justify-content: center; align-items: center; }
  .hero-mic-wrap img {
    width: min(88%, 380px); height: auto; position: relative; z-index: 2;
    filter: drop-shadow(0 18px 34px rgba(130,45,86,0.22));
    animation: floatMic 4.2s ease-in-out infinite;
  }
  @keyframes floatMic { 0%, 100% { transform: translateY(0) rotate(0deg); } 50% { transform: translateY(-10px) rotate(1.2deg); } }

  /* Single-Paragraph Focus Layout */
  .focus-grid {
    flex: 1; display: grid; grid-template-columns: 1.32fr 0.78fr; align-items: center; gap: 36px;
  }
  .badge-pill {
    display: inline-block; align-self: flex-start; padding: 6px 16px; border-radius: 999px;
    color: #fff; font-size: 12px; font-weight: 700; letter-spacing: 0.06em; margin-bottom: 14px;
    background: var(--hot-pink);
  }
  .badge-pill.black { background: var(--jet-black); }
  .focus-title {
    font-size: clamp(24px, 2.9vw, 40px); font-weight: 800; color: var(--jet-black);
    line-height: 1.12; margin-bottom: 18px; letter-spacing: -0.02em;
  }
  .para-card {
    background: rgba(255,255,255,0.92); backdrop-filter: blur(10px);
    border: 1.5px solid var(--card-border); border-radius: 22px;
    padding: 26px 28px; margin-bottom: 20px; position: relative;
    box-shadow: 0 16px 36px rgba(150,85,120,0.12);
  }
  .para-card::before {
    content: ""; position: absolute; left: 0; top: 22px; bottom: 22px; width: 6px;
    border-radius: 0 6px 6px 0; background: var(--hot-pink);
  }
  .para-card p {
    font-size: clamp(14.5px, 1.45vw, 19.5px); line-height: 1.65; color: #333036; font-weight: 500;
  }

  /* Dynamic Animated Visuals on Right Side of Focus Pages */
  .visual-box {
    display: flex; align-items: center; justify-content: center; position: relative; height: 100%;
  }
  .studio-disc {
    width: min(92%, 310px); aspect-ratio: 1 / 1; border-radius: 50%;
    background: radial-gradient(circle at 35% 30%, #FFFFFF 0%, #FCE5F0 58%, #F6BDD8 100%);
    border: 6px solid #fff;
    box-shadow: 0 22px 45px rgba(234,72,142,0.18), inset 0 0 25px rgba(234,72,142,0.12);
    display: flex; align-items: center; justify-content: center; position: relative;
  }
  .pulse-ring {
    position: absolute; inset: -18px; border-radius: 50%; border: 2px solid rgba(234,72,142,0.32);
    animation: pulseOut 2.8s ease-out infinite;
  }
  .pulse-ring.r2 { animation-delay: 1.4s; }
  @keyframes pulseOut {
    0%   { transform: scale(0.92); opacity: 0.85; }
    100% { transform: scale(1.24); opacity: 0; }
  }

  /* Waveform animation */
  .wave-bars { display: flex; align-items: center; gap: 9px; height: 110px; }
  .wave-bar {
    width: 12px; border-radius: 999px; background: var(--hot-pink);
    animation: eqWave 1.15s ease-in-out infinite alternate;
  }
  .wave-bar.blk { background: var(--jet-black); }
  .wave-bar:nth-child(1) { height: 38px; animation-delay: 0.0s; }
  .wave-bar:nth-child(2) { height: 78px; animation-delay: 0.15s; }
  .wave-bar:nth-child(3) { height: 104px; animation-delay: 0.30s; }
  .wave-bar:nth-child(4) { height: 64px; animation-delay: 0.45s; }
  .wave-bar:nth-child(5) { height: 92px; animation-delay: 0.60s; }
  .wave-bar:nth-child(6) { height: 48px; animation-delay: 0.75s; }
  @keyframes eqWave {
    0%   { transform: scaleY(0.45); }
    100% { transform: scaleY(1.08); }
  }

  /* Orbiting 6-dot triangle + black bars */
  .brand-float {
    width: 68%; animation: gentleBob 3.6s ease-in-out infinite;
  }
  @keyframes gentleBob { 0%, 100% { transform: translateY(0) scale(1); } 50% { transform: translateY(-10px) scale(1.03); } }

  /* Studio mini mic disc */
  .mini-mic { width: 78%; animation: floatMic 4s ease-in-out infinite; }

  /* Card orbit preview */
  .orbit-dots { position: absolute; inset: 0; animation: spinSlow 14s linear infinite; }
  .orbit-dot {
    position: absolute; width: 16px; height: 16px; border-radius: 50%; background: var(--hot-pink);
    box-shadow: 0 4px 12px rgba(234,72,142,0.4);
  }
  .orbit-dot.od1 { top: -8px; left: 50%; transform: translateX(-50%); }
  .orbit-dot.od2 { bottom: -8px; left: 50%; transform: translateX(-50%); background: var(--jet-black); }
  @keyframes spinSlow { from { transform: rotate(0deg); } to { transform: rotate(360deg); } }

  /* Auto-play progress bar */
  .progress-track {
    position: absolute; left: 0; right: 0; bottom: 0; height: 5px; background: rgba(17,17,17,0.1); z-index: 30;
  }
  .progress-fill {
    height: 100%; width: 0%; background: linear-gradient(90deg, #EA488E, #111111);
    transition: width .35s ease;
  }

  /* Bottom dots */
  .dots-nav {
    display: flex; gap: 5px; margin-top: 12px; flex-wrap: wrap; justify-content: center; max-width: 1180px;
  }
  .dot-btn {
    width: 18px; height: 7px; border-radius: 999px; border: none; background: rgba(255,255,255,0.22);
    cursor: pointer; transition: all .2s ease;
  }
  .dot-btn.active { background: var(--hot-pink); width: 34px; }

  @page { size: 13.333in 7.5in; margin: 0; }
  #printDeck { display: none; }
  @media print {
    body { background: #fff; padding: 0; display: block; }
    .topbar, .dots-nav, .stage-shell { display: none !important; }
    #printDeck { display: block !important; }
    #printDeck .slide-layer {
      position: relative; width: 13.333in; height: 7.5in;
      page-break-after: always; break-after: page;
      -webkit-print-color-adjust: exact; print-color-adjust: exact;
    }
    #printDeck .anim-pop, #printDeck .anim-up, #printDeck .anim-right { opacity: 1 !important; animation: none !important; }
  }
</style>
</head>
<body>
  <div class="topbar">
    <div class="brand-title">
      <span class="pill-count" id="pageIndicator">01 / 12</span>
      <span>Create an Educational Video or Podcast</span>
    </div>
    <div class="controls">
      <button class="ctrl" onclick="go(-1)">← Prev</button>
      <button class="ctrl" id="btnAuto" onclick="toggleAuto()">▶ Auto-Play</button>
      <button class="ctrl" onclick="go(1)">Next →</button>
      <button class="ctrl" onclick="toggleFullscreen()">⛶ Fullscreen</button>
      <button class="ctrl" onclick="window.print()">Save PDF</button>
    </div>
  </div>

  <div class="stage-shell" id="stageShell">
    <div id="slidesHost"></div>
    <div class="pin-wipe" id="pinWipe">
      <div class="wipe-ring"></div>
      <div class="wipe-dot d1"></div>
      <div class="wipe-dot d2"></div>
      <div class="wipe-dot d3"></div>
      <div class="wipe-dot d4"></div>
    </div>
    <div class="progress-track"><div class="progress-fill" id="progressFill"></div></div>
  </div>

  <div class="dots-nav" id="dotsNav"></div>
  <div id="printDeck"></div>

<script>
const PAGES = __PAGES_JSON__;
let idx = 0;
let autoTimer = null;
let isTransitioning = false;

function esc(s) {
  return String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;');
}

function visualMarkup(p) {
  if (p.layout === 'focus_wave') {
    return `
      <div class="visual-box anim-right" style="--d:.26s">
        <div class="studio-disc">
          <div class="pulse-ring"></div>
          <div class="pulse-ring r2"></div>
          <div class="wave-bars">
            <div class="wave-bar"></div><div class="wave-bar blk"></div>
            <div class="wave-bar"></div><div class="wave-bar blk"></div>
            <div class="wave-bar"></div><div class="wave-bar"></div>
          </div>
        </div>
      </div>`;
  }
  if (p.layout === 'focus_dots') {
    return `
      <div class="visual-box anim-right" style="--d:.26s">
        <div class="studio-disc">
          <div class="pulse-ring"></div>
          <div class="orbit-dots"><div class="orbit-dot od1"></div><div class="orbit-dot od2"></div></div>
          <img class="brand-float" src="assets/brand_mark.png" alt="Geometric Mark" />
        </div>
      </div>`;
  }
  if (p.layout === 'focus_rings') {
    return `
      <div class="visual-box anim-right" style="--d:.26s">
        <div class="studio-disc">
          <div class="pulse-ring"></div>
          <div class="pulse-ring r2"></div>
          <img class="mini-mic" src="assets/hero_mic.png" alt="Studio Microphone" />
        </div>
      </div>`;
  }
  return `
    <div class="visual-box anim-right" style="--d:.26s">
      <div class="studio-disc">
        <div class="orbit-dots"><div class="orbit-dot od1"></div><div class="orbit-dot od2"></div></div>
        <img class="mini-mic" src="assets/hero_mic.png" alt="Studio Badge" />
      </div>
    </div>`;
}

function buildPageHtml(p) {
  const numStr = String(p.page).padStart(2,'0') + ' / ' + String(PAGES.length).padStart(2,'0');
  const isHero = p.layout === 'cover' || p.layout === 'closing';
  const bgCls = isHero ? 'bg-cover' : 'bg-content';

  if (isHero) {
    return `
      <div class="slide-layer ${bgCls}">
        <div class="split-hero">
          <div>
            <div class="cover-brand anim-pop" style="--d:.08s">
              <img src="assets/brand_mark.png" alt="Brand Mark" />
              <span class="kicker-pill">${esc(p.kicker)}</span>
            </div>
            <div class="cover-title anim-up" style="--d:.18s">${esc(p.title)}</div>
            <p class="cover-para anim-up" style="--d:.28s">${esc(p.paragraph)}</p>
            <div class="tags-row">
              ${p.tags.map((t, k) => `<span class="tag-pill ${k===1?'dark':''} anim-pop" style="--d:${0.38 + k*0.08}s">${esc(t)}</span>`).join('')}
            </div>
          </div>
          <div class="hero-mic-wrap anim-right" style="--d:.22s">
            <div class="pulse-ring"></div>
            <div class="pulse-ring r2"></div>
            <img src="assets/hero_mic.png" alt="Retro Studio Microphone" />
          </div>
        </div>
      </div>`;
  }

  const badgeDark = p.page % 2 === 1 ? 'black' : '';
  return `
    <div class="slide-layer ${bgCls}">
      <div class="header-row anim-up" style="--d:.04s">
        <div class="header-left">
          <img class="brand-mini" src="assets/brand_mark.png" alt="Mark" />
          <span class="kicker-pill">${esc(p.kicker)}</span>
        </div>
        <span class="num-pill">${numStr}</span>
      </div>
      <div class="focus-grid">
        <div>
          <span class="badge-pill ${badgeDark} anim-pop" style="--d:.12s">${esc(p.badge)}</span>
          <h1 class="focus-title anim-up" style="--d:.20s">${esc(p.title)}</h1>
          <div class="para-card anim-up" style="--d:.30s">
            <p>${esc(p.paragraph)}</p>
          </div>
          <div class="tags-row">
            ${p.tags.map((t, k) => `<span class="tag-pill ${k===1?'dark':''} anim-pop" style="--d:${0.42 + k*0.08}s">${esc(t)}</span>`).join('')}
          </div>
        </div>
        ${visualMarkup(p)}
      </div>
    </div>`;
}

function triggerWipe() {
  const w = document.getElementById('pinWipe');
  w.classList.remove('run');
  void w.offsetWidth;
  w.classList.add('run');
}

function showPage(newIdx, dir) {
  if (isTransitioning || newIdx === idx) return;
  const host = document.getElementById('slidesHost');
  const prevEl = host.firstElementChild;

  const temp = document.createElement('div');
  temp.innerHTML = buildPageHtml(PAGES[newIdx]).trim();
  const nextEl = temp.firstElementChild;

  if (prevEl) {
    isTransitioning = true;
    nextEl.classList.add(dir >= 0 ? 'slide-enter-next' : 'slide-enter-prev');
    prevEl.classList.add(dir >= 0 ? 'slide-exit-next' : 'slide-exit-prev');
    host.appendChild(nextEl);
    triggerWipe();
    setTimeout(() => {
      if (prevEl.parentNode === host) host.removeChild(prevEl);
      nextEl.classList.remove('slide-enter-next', 'slide-enter-prev');
      isTransitioning = false;
    }, 580);
  } else {
    host.appendChild(nextEl);
  }

  idx = newIdx;
  updateChrome();
}

function updateChrome() {
  const numStr = String(idx + 1).padStart(2,'0') + ' / ' + String(PAGES.length).padStart(2,'0');
  document.getElementById('pageIndicator').textContent = numStr;
  document.getElementById('progressFill').style.width = (((idx + 1) / PAGES.length) * 100) + '%';
  document.querySelectorAll('.dot-btn').forEach((b, bi) => b.classList.toggle('active', bi === idx));
}

function go(delta) {
  const next = (idx + delta + PAGES.length) % PAGES.length;
  showPage(next, delta);
}

function toggleAuto() {
  const btn = document.getElementById('btnAuto');
  if (autoTimer) {
    clearInterval(autoTimer);
    autoTimer = null;
    btn.classList.remove('active');
    btn.textContent = '▶ Auto-Play';
  } else {
    btn.classList.add('active');
    btn.textContent = '⏸ Pause';
    autoTimer = setInterval(() => go(1), 6500);
  }
}

function toggleFullscreen() {
  const el = document.getElementById('stageShell');
  if (!document.fullscreenElement) el.requestFullscreen?.();
  else document.exitFullscreen?.();
}

document.addEventListener('keydown', e => {
  if (e.key === 'ArrowRight' || e.key === ' ') { e.preventDefault(); go(1); }
  if (e.key === 'ArrowLeft') { e.preventDefault(); go(-1); }
});

// Init
const host = document.getElementById('slidesHost');
host.innerHTML = buildPageHtml(PAGES[0]);

const nav = document.getElementById('dotsNav');
PAGES.forEach((p, i) => {
  const b = document.createElement('button');
  b.className = 'dot-btn';
  b.title = 'Page ' + p.page + ': ' + p.title.replace(/\n/g, ' ');
  b.onclick = () => showPage(i, i >= idx ? 1 : -1);
  nav.appendChild(b);
});
updateChrome();
document.getElementById('printDeck').innerHTML = PAGES.map(buildPageHtml).join('');
</script>
</body>
</html>
'@
$html = $htmlTemplate.Replace('__PAGES_JSON__', $pagesJson).Replace("assets/bg_cover.png", $uriBgCover).Replace("assets/bg_content.png", $uriBgContent).Replace("assets/brand_mark.png", $uriBrandMark).Replace("assets/hero_mic.png", $uriHeroMic)
$htmlOut = Join-Path $root "presentation.html"
$indexOut = Join-Path $root "index.html"
Write-Utf8 $htmlOut $html
Write-Utf8 $indexOut $html
Write-Output "Updated self-contained HTML: $indexOut and $htmlOut ($pageCount pages)"

# ==============================================================================
# PART 2: REBUILD PPTX WITH 1 PARAGRAPH PER SLIDE + POWERPOINT SLIDE TRANSITIONS
# ==============================================================================
$stage = Join-Path $root "_pptx_build"
if (Test-Path $stage) { Remove-Item -Recurse -Force $stage }
New-Item -ItemType Directory -Force -Path $stage | Out-Null

$mediaDir = Join-Path $stage "ppt\media"
New-Item -ItemType Directory -Force -Path $mediaDir | Out-Null
Copy-Item (Join-Path $root "assets\bg_cover.png") (Join-Path $mediaDir "bg_cover.png")
Copy-Item (Join-Path $root "assets\bg_content.png") (Join-Path $mediaDir "bg_content.png")
Copy-Item (Join-Path $root "assets\hero_mic.png") (Join-Path $mediaDir "hero_mic.png")
Copy-Item (Join-Path $root "assets\brand_mark.png") (Join-Path $mediaDir "brand_mark.png")

$ctSlides = ($pages | ForEach-Object {
    $n = $_.page
    "  <Override PartName=`"/ppt/slides/slide$n.xml`" ContentType=`"application/vnd.openxmlformats-officedocument.presentationml.slide+xml`"/>"
}) -join "`n"

$contentTypesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-officedocument.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Default Extension="png" ContentType="image/png"/>
  <Override PartName="/ppt/presentation.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"/>
  <Override PartName="/ppt/slideMasters/slideMaster1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"/>
  <Override PartName="/ppt/slideLayouts/slideLayout1.xml" ContentType="application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"/>
  <Override PartName="/ppt/theme/theme1.xml" ContentType="application/vnd.openxmlformats-officedocument.theme+xml"/>
  <Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-officedocument.core-properties+xml"/>
  <Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>
$ctSlides
</Types>
"@
Write-Utf8 (Join-Path $stage "[Content_Types].xml") $contentTypesXml

$rootRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="ppt/presentation.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>
</Relationships>
"@
Write-Utf8 (Join-Path $stage "_rels\.rels") $rootRels

$coreXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/">
  <dc:title>Create an Educational Video or Podcast</dc:title>
  <dc:creator>Antigravity Studio</dc:creator>
</cp:coreProperties>
"@
Write-Utf8 (Join-Path $stage "docProps\core.xml") $coreXml

$appXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">
  <Application>Microsoft Office PowerPoint</Application>
  <Slides>$pageCount</Slides>
  <PresentationFormat>Widescreen</PresentationFormat>
</Properties>
"@
Write-Utf8 (Join-Path $stage "docProps\app.xml") $appXml

$themeXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="PodcastStudioPink">
  <a:themeElements>
    <a:clrScheme name="PodcastStudioPink">
      <a:dk1><a:srgbClr val="111111"/></a:dk1>
      <a:lt1><a:srgbClr val="FFFFFF"/></a:lt1>
      <a:dk2><a:srgbClr val="333338"/></a:dk2>
      <a:lt2><a:srgbClr val="FAF7F9"/></a:lt2>
      <a:accent1><a:srgbClr val="EA488E"/></a:accent1>
      <a:accent2><a:srgbClr val="F7B9D7"/></a:accent2>
      <a:accent3><a:srgbClr val="111111"/></a:accent3>
      <a:accent4><a:srgbClr val="9E989B"/></a:accent4>
      <a:accent5><a:srgbClr val="FADCEB"/></a:accent5>
      <a:accent6><a:srgbClr val="D94083"/></a:accent6>
      <a:hlink><a:srgbClr val="EA488E"/></a:hlink>
      <a:folHlink><a:srgbClr val="9E989B"/></a:folHlink>
    </a:clrScheme>
    <a:fontScheme name="StudioSans">
      <a:majorFont><a:latin typeface="Segoe UI"/><a:ea typeface=""/><a:cs typeface=""/></a:majorFont>
      <a:minorFont><a:latin typeface="Segoe UI"/><a:ea typeface=""/><a:cs typeface=""/></a:minorFont>
    </a:fontScheme>
    <a:fmtScheme name="StudioFmt">
      <a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:fillStyleLst>
      <a:lnStyleLst><a:ln w="9525"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="19050"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln><a:ln w="25400"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:ln></a:lnStyleLst>
      <a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst>
      <a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"/></a:solidFill></a:bgFillStyleLst>
    </a:fmtScheme>
  </a:themeElements>
</a:theme>
"@
Write-Utf8 (Join-Path $stage "ppt\theme\theme1.xml") $themeXml

$slideMasterXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:bg><p:bgRef idx="1001"><a:schemeClr val="lt1"/></p:bgRef></p:bg>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/>
  <p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>
</p:sldMaster>
"@
Write-Utf8 (Join-Path $stage "ppt\slideMasters\slideMaster1.xml") $slideMasterXml

$slideMasterRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="../theme/theme1.xml"/>
</Relationships>
"@
Write-Utf8 (Join-Path $stage "ppt\slideMasters\_rels\slideMaster1.xml.rels") $slideMasterRels

$slideLayoutXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1">
  <p:cSld name="Blank">
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
</p:sldLayout>
"@
Write-Utf8 (Join-Path $stage "ppt\slideLayouts\slideLayout1.xml") $slideLayoutXml

$slideLayoutRels = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="../slideMasters/slideMaster1.xml"/>
</Relationships>
"@
Write-Utf8 (Join-Path $stage "ppt\slideLayouts\_rels\slideLayout1.xml.rels") $slideLayoutRels

$script:shapeId = 10
function NextId() { $script:shapeId++; return $script:shapeId }

function Make-Pic($rId, $x, $y, $w, $h, $name) {
    $id = NextId
    return @"
      <p:pic>
        <p:nvPicPr><p:cNvPr id="$id" name="$(Esc $name)"/><p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr/></p:nvPicPr>
        <p:blipFill><a:blip r:embed="$rId"/><a:stretch><a:fillRect/></a:stretch></p:blipFill>
        <p:spPr><a:xfrm><a:off x="$(Emu $x)" y="$(Emu $y)"/><a:ext cx="$(Emu $w)" cy="$(Emu $h)"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr>
      </p:pic>
"@
}

function Make-Shape($geom, $x, $y, $w, $h, $fillHex, $borderHex, $borderPt, $shadow, $avAdj) {
    $id = NextId
    $fillXml = if ($fillHex) { "<a:solidFill><a:srgbClr val=`"$fillHex`"/></a:solidFill>" } else { "<a:noFill/>" }
    $lnXml = if ($borderHex) {
        $bw = [int]([double]$borderPt * 12700)
        "<a:ln w=`"$bw`"><a:solidFill><a:srgbClr val=`"$borderHex`"/></a:solidFill></a:ln>"
    } else { "<a:ln><a:noFill/></a:ln>" }
    $effXml = if ($shadow) {
        "<a:effectLst><a:outerShdw blurRad=`"152400`" dist=`"50800`" dir=`"5400000`" algn=`"tl`"><a:srgbClr val=`"886677`"><a:alpha val=`"16000`"/></a:srgbClr></a:outerShdw></a:effectLst>"
    } else { "" }
    $avXml = if ($null -ne $avAdj) { "<a:avLst><a:gd name=`"adj`" fmla=`"val $avAdj`"/></a:avLst>" } else { "<a:avLst/>" }
    return @"
      <p:sp>
        <p:nvSpPr><p:cNvPr id="$id" name="Shape$id"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="$(Emu $x)" y="$(Emu $y)"/><a:ext cx="$(Emu $w)" cy="$(Emu $h)"/></a:xfrm>
          <a:prstGeom prst="$geom">$avXml</a:prstGeom>
          $fillXml
          $lnXml
          $effXml
        </p:spPr>
        <p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US"/></a:p></p:txBody>
      </p:sp>
"@
}

function Make-Para($text, $szPt, $colorHex, $bold, $align, $linePct) {
    $sz = [int]($szPt * 100)
    $bAttr = if ($bold) { " b=`"1`"" } else { " b=`"0`"" }
    $algn = if ($align) { $align } else { "l" }
    $lnSpc = if ($linePct) { "<a:lnSpc><a:spcPct val=`"$($linePct * 1000)`"/></a:lnSpc>" } else { "" }
    $out = ""
    foreach ($line in ($text -split "`n")) {
        $out += "<a:p><a:pPr algn=`"$algn`">$lnSpc</a:pPr><a:r><a:rPr lang=`"en-US`" sz=`"$sz`"$bAttr><a:solidFill><a:srgbClr val=`"$colorHex`"/></a:solidFill><a:latin typeface=`"Segoe UI`"/></a:rPr><a:t>$(Esc $line)</a:t></a:r></a:p>"
    }
    return $out
}

function Make-TextBox($x, $y, $w, $h, $paragraphsXml, $anchor="t") {
    $id = NextId
    return @"
      <p:sp>
        <p:nvSpPr><p:cNvPr id="$id" name="TextBox$id"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>
        <p:spPr>
          <a:xfrm><a:off x="$(Emu $x)" y="$(Emu $y)"/><a:ext cx="$(Emu $w)" cy="$(Emu $h)"/></a:xfrm>
          <a:prstGeom prst="rect"><a:avLst/></a:prstGeom>
          <a:noFill/>
        </p:spPr>
        <p:txBody>
          <a:bodyPr wrap="square" lIns="54000" tIns="36000" rIns="54000" bIns="36000" anchor="$anchor"/>
          <a:lstStyle/>
          $paragraphsXml
        </p:txBody>
      </p:sp>
"@
}

$transitions = @(
    '<p:transition spd="med"><p:fade/></p:transition>',
    '<p:transition spd="med"><p:push dir="l"/></p:transition>',
    '<p:transition spd="med"><p:wipe dir="r"/></p:transition>',
    '<p:transition spd="med"><p:cover dir="l"/></p:transition>'
)

$sldIdListXml = @()
$presRelsXml = @(
    '  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster" Target="slideMasters/slideMaster1.xml"/>',
    '  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme" Target="theme/theme1.xml"/>'
)

foreach ($p in $pages) {
    $n = [int]$p.page
    $script:shapeId = 10
    $elements = @()
    $isHero = ($p.layout -eq "cover" -or $p.layout -eq "closing")
    $bgFile = if ($isHero) { "../media/bg_cover.png" } else { "../media/bg_content.png" }

    $elements += Make-Pic "rId1" 0 0 13.3333 7.5 "StudioBackground"

    if ($isHero) {
        $elements += Make-Pic "rId2" 0.85 1.00 1.75 1.00 "BrandMark"
        $elements += Make-Shape "roundRect" 2.80 1.28 2.80 0.40 "FFFFFF" "F3B7D3" 1.0 $true 50000
        $elements += Make-TextBox 2.80 1.28 2.80 0.40 (Make-Para ($p.kicker.ToUpper()) 10.5 "EA488E" $true "ctr" 100) "ctr"
        $elements += Make-TextBox 0.85 2.18 6.80 2.40 (Make-Para $p.title 46 "EA488E" $true "l" 94) "t"
        $elements += Make-TextBox 0.85 4.65 6.50 1.15 (Make-Para $p.paragraph 15.5 "2A282B" $false "l" 132) "t"

        $tx = 0.85
        for ($k = 0; $k -lt $p.tags.Count; $k++) {
            $fill = if ($k -eq 1) { "111111" } else { "FFFFFF" }
            $txtC = if ($k -eq 1) { "FFFFFF" } else { "111111" }
            $brd  = if ($k -eq 1) { $null } else { "F5C1DA" }
            $elements += Make-Shape "roundRect" $tx 6.02 2.02 0.44 $fill $brd 1.0 $true 50000
            $elements += Make-TextBox $tx 6.02 2.02 0.44 (Make-Para $p.tags[$k] 11 $txtC $true "ctr" 100) "ctr"
            $tx += 2.20
        }
        $elements += Make-Pic "rId3" 7.80 1.30 4.75 4.75 "HeroMic"
    } else {
        # Header
        $numStr = "{0:D2} / {1:D2}" -f $n, $pageCount
        $elements += Make-Pic "rId2" 0.72 0.44 0.78 0.44 "BrandMark"
        $elements += Make-Shape "roundRect" 1.65 0.47 2.85 0.38 "FFFFFF" "F5C1DA" 1.0 $false 50000
        $elements += Make-TextBox 1.65 0.47 2.85 0.38 (Make-Para ($p.kicker.ToUpper()) 10.5 "EA488E" $true "ctr" 100) "ctr"
        $elements += Make-Shape "roundRect" 11.42 0.47 1.18 0.38 "111111" $null 0 $false 50000
        $elements += Make-TextBox 11.42 0.47 1.18 0.38 (Make-Para $numStr 10.5 "FFFFFF" $true "ctr" 100) "ctr"

        # Left column: Badge + Title + Single Paragraph Card + 3 Tags
        $badgeCol = if ($n % 2 -eq 1) { "111111" } else { "EA488E" }
        $elements += Make-Shape "roundRect" 0.72 1.38 2.40 0.40 $badgeCol $null 0 $false 50000
        $elements += Make-TextBox 0.72 1.38 2.40 0.40 (Make-Para $p.badge 11 "FFFFFF" $true "ctr" 100) "ctr"

        $elements += Make-TextBox 0.72 1.94 7.35 1.10 (Make-Para $p.title 30 "111111" $true "l" 108) "t"

        # Single focused paragraph card
        $elements += Make-Shape "roundRect" 0.72 3.16 7.35 2.45 "FFFFFF" "F4C7DC" 1.5 $true 8000
        $elements += Make-Shape "roundRect" 0.72 3.44 0.10 1.88 "EA488E" $null 0 $false 50000
        $elements += Make-TextBox 1.04 3.36 6.75 2.05 (Make-Para $p.paragraph 16.5 "333036" $false "l" 142) "ctr"

        $tx = 0.72
        for ($k = 0; $k -lt $p.tags.Count; $k++) {
            $fill = if ($k -eq 1) { "111111" } else { "FFFFFF" }
            $txtC = if ($k -eq 1) { "FFFFFF" } else { "111111" }
            $brd  = if ($k -eq 1) { $null } else { "F5C1DA" }
            $elements += Make-Shape "roundRect" $tx 5.90 2.25 0.44 $fill $brd 1.0 $true 50000
            $elements += Make-TextBox $tx 5.90 2.25 0.44 (Make-Para $p.tags[$k] 11 $txtC $true "ctr" 100) "ctr"
            $tx += 2.45
        }

        # Right studio circle visual
        $elements += Make-Shape "ellipse" 8.55 1.75 4.00 4.00 "FCE5F0" "FFFFFF" 4.5 $true $null
        if ($p.layout -eq "focus_dots") {
            $elements += Make-Pic "rId2" 9.35 3.05 2.40 1.37 "StudioBrandVisual"
        } else {
            $elements += Make-Pic "rId3" 9.05 2.25 3.00 3.00 "StudioMicVisual"
        }
    }

    $transXml = $transitions[($n - 1) % $transitions.Count]
    $slideXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main">
  <p:cSld>
    <p:spTree>
      <p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr>
      <p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>
$($elements -join "`n")
    </p:spTree>
  </p:cSld>
  <p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>
  $transXml
</p:sld>
"@
    Write-Utf8 (Join-Path $stage "ppt\slides\slide$n.xml") $slideXml

    $slideRelsXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="$bgFile"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/brand_mark.png"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="../media/hero_mic.png"/>
  <Relationship Id="rId4" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout" Target="../slideLayouts/slideLayout1.xml"/>
</Relationships>
"@
    Write-Utf8 (Join-Path $stage "ppt\slides\_rels\slide$n.xml.rels") $slideRelsXml

    $presRId = "rId$($n + 2)"
    $sldId = 255 + $n
    $sldIdListXml += "    <p:sldId id=`"$sldId`" r:id=`"$presRId`"/>"
    $presRelsXml += "  <Relationship Id=`"$presRId`" Type=`"http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide`" Target=`"slides/slide$n.xml`"/>"
}

$presentationXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<p:presentation xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" saveSubsetFonts="1">
  <p:sldMasterIdLst><p:sldMasterId id="2147483648" r:id="rId1"/></p:sldMasterIdLst>
  <p:sldIdLst>
$($sldIdListXml -join "`n")
  </p:sldIdLst>
  <p:sldSz cx="12192000" cy="6858000"/>
  <p:notesSz cx="6858000" cy="9144000"/>
</p:presentation>
"@
Write-Utf8 (Join-Path $stage "ppt\presentation.xml") $presentationXml

$presRelsFile = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
$($presRelsXml -join "`n")
</Relationships>
"@
Write-Utf8 (Join-Path $stage "ppt\_rels\presentation.xml.rels") $presRelsFile

$pptxOut = Join-Path $root "Create_Educational_Video_or_Podcast.pptx"
if (Test-Path $pptxOut) { Remove-Item -Force $pptxOut }
[System.IO.Compression.ZipFile]::CreateFromDirectory($stage, $pptxOut, [System.IO.Compression.CompressionLevel]::Optimal, $false)
Remove-Item -Recurse -Force $stage
Write-Output "Updated PPTX with transitions: $pptxOut ($pageCount slides)"
