/* ════════════════════════════════════════════════════════
   VNS PROJECT NETWORK PRESENTATION — APP.JS (FIXED)
   ════════════════════════════════════════════════════════ */

'use strict';

// ── State ────────────────────────────────────────────────
let currentSlide = 0;
let chartsInitialized = {};

// ── Slide Navigation ─────────────────────────────────────
function goToSlide(n) {
  const slides = document.querySelectorAll('.slide');
  const TOTAL  = slides.length;

  if (n < 0 || n >= TOTAL) return;

  slides[currentSlide].classList.remove('active');
  currentSlide = n;
  slides[currentSlide].classList.add('active');

  // Scroll to top of slide
  slides[currentSlide].scrollIntoView({ behavior: 'smooth', block: 'start' });
  window.scrollTo({ top: 0 });

  // Nav buttons
  document.querySelectorAll('.nav-btn').forEach((btn, i) => {
    btn.classList.toggle('active', i === n);
  });

  // Counter
  const counter = document.getElementById('slideCounter');
  if (counter) counter.textContent = `${n + 1} / ${TOTAL}`;

  // Progress bar
  const bar = document.getElementById('progressFill');
  if (bar) bar.style.width = `${((n + 1) / TOTAL) * 100}%`;

  // Init charts
  initChartsForSlide(n);
}

function nextSlide() {
  const total = document.querySelectorAll('.slide').length;
  if (currentSlide < total - 1) goToSlide(currentSlide + 1);
}

function prevSlide() {
  if (currentSlide > 0) goToSlide(currentSlide - 1);
}

// ── Keyboard Navigation ───────────────────────────────────
document.addEventListener('keydown', (e) => {
  // Ignore if user is typing in an input
  if (e.target.tagName === 'INPUT' || e.target.tagName === 'TEXTAREA') return;

  if (e.key === 'ArrowRight' || e.key === 'ArrowDown') {
    e.preventDefault();
    nextSlide();
  } else if (e.key === 'ArrowLeft' || e.key === 'ArrowUp') {
    e.preventDefault();
    prevSlide();
  } else if (e.key === ' ') {
    e.preventDefault();
    nextSlide();
  }
});

// Hide keyboard hint after 4s
setTimeout(() => {
  const hint = document.getElementById('keyboardHint');
  if (hint) hint.classList.add('hidden');
}, 4000);

// ── Step Navigation (Slide 6) ─────────────────────────────
function showStep(n) {
  for (let i = 0; i < 6; i++) {
    const content = document.getElementById(`stepContent${i}`);
    const btn     = document.getElementById(`stepBtn${i}`);
    if (content) content.classList.toggle('hidden', i !== n);
    if (btn)     btn.classList.toggle('active', i === n);
  }
  if (n === 0) setTimeout(drawExampleNetwork, 50);
  if (n === 5) setTimeout(drawConvergenceChart, 50);
}

// ── Python Tabs (Slide 7) ─────────────────────────────────
function showPyTab(n) {
  for (let i = 0; i < 4; i++) {
    const content = document.getElementById(`pyContent${i}`);
    const btn     = document.getElementById(`pyTab${i}`);
    if (content) {
      content.style.display = i === n ? 'block' : 'none';
      content.classList.toggle('active', i === n);
    }
    if (btn) btn.classList.toggle('active', i === n);
  }
  if (n === 3) setTimeout(initOutputCharts, 100);
}

// ── Chart Init by Slide ───────────────────────────────────
function initChartsForSlide(n) {
  if (chartsInitialized[n]) return;
  chartsInitialized[n] = true;

  switch (n) {
    case 0: drawCoverNetwork(); break;
    case 1: setTimeout(drawProjectNetwork, 50); break;
    case 3: setTimeout(drawAlgoRadarChart, 50); break;
    case 6: setTimeout(drawExampleNetwork, 100); break;
  }
}

// ── Arrow Helper ──────────────────────────────────────────
function drawArrow(ctx, x1, y1, x2, y2, color) {
  const angle  = Math.atan2(y2 - y1, x2 - x1);
  const r      = 22;
  const ex     = x2 - r * Math.cos(angle);
  const ey     = y2 - r * Math.sin(angle);
  const hLen   = 10;

  ctx.beginPath();
  ctx.moveTo(ex, ey);
  ctx.lineTo(ex - hLen * Math.cos(angle - 0.4), ey - hLen * Math.sin(angle - 0.4));
  ctx.moveTo(ex, ey);
  ctx.lineTo(ex - hLen * Math.cos(angle + 0.4), ey - hLen * Math.sin(angle + 0.4));
  ctx.strokeStyle = color;
  ctx.lineWidth   = 2;
  ctx.stroke();
}

// ── Cover Network (animated) ──────────────────────────────
function drawCoverNetwork() {
  const canvas = document.getElementById('coverNetworkCanvas');
  if (!canvas) return;
  const ctx = canvas.getContext('2d');
  const W = canvas.width, H = canvas.height;

  ctx.clearRect(0, 0, W, H);
  const t = Date.now() / 1000;

  const nodes = [
    { x: 60,  y: 190, label: '1' },
    { x: 160, y: 90,  label: '2' },
    { x: 160, y: 290, label: '3' },
    { x: 280, y: 90,  label: '4' },
    { x: 280, y: 290, label: '5' },
    { x: 360, y: 190, label: '6' },
  ];

  const arcs = [
    { from: 0, to: 1, label: '6', critical: true  },
    { from: 0, to: 2, label: '9', critical: false },
    { from: 1, to: 3, label: '7', critical: true  },
    { from: 1, to: 4, label: '8', critical: false },
    { from: 2, to: 4, label: '5', critical: false },
    { from: 3, to: 5, label: '12', critical: true },
    { from: 4, to: 5, label: '5', critical: false },
  ];

  arcs.forEach(arc => {
    const from = nodes[arc.from], to = nodes[arc.to];
    ctx.beginPath();
    ctx.moveTo(from.x, from.y);
    ctx.lineTo(to.x, to.y);
    ctx.strokeStyle = arc.critical
      ? `rgba(239,68,68,${0.7 + 0.3 * Math.sin(t * 2)})`
      : 'rgba(79,142,247,0.5)';
    ctx.lineWidth = arc.critical ? 2.5 : 1.5;
    ctx.stroke();
    drawArrow(ctx, from.x, from.y, to.x, to.y, arc.critical ? '#ef4444' : '#4f8ef7');

    const mx = (from.x + to.x) / 2 + 8;
    const my = (from.y + to.y) / 2 - 8;
    ctx.font = '11px JetBrains Mono, monospace';
    ctx.fillStyle = arc.critical ? '#fca5a5' : '#93c5fd';
    ctx.textAlign = 'left';
    ctx.textBaseline = 'middle';
    ctx.fillText(arc.label + 'd', mx, my);
  });

  const etValues = [0, 6, 9, 13, 14, 25];
  const critIdx  = [0, 1, 3, 5];

  nodes.forEach((node, i) => {
    const isCrit = critIdx.includes(i);
    const grd = ctx.createRadialGradient(node.x, node.y, 0, node.x, node.y, 28);
    grd.addColorStop(0, isCrit ? 'rgba(239,68,68,0.3)' : 'rgba(79,142,247,0.2)');
    grd.addColorStop(1, 'transparent');
    ctx.beginPath();
    ctx.arc(node.x, node.y, 28, 0, Math.PI * 2);
    ctx.fillStyle = grd;
    ctx.fill();

    ctx.beginPath();
    ctx.arc(node.x, node.y, 20, 0, Math.PI * 2);
    ctx.fillStyle   = isCrit ? 'rgba(239,68,68,0.9)' : 'rgba(79,142,247,0.9)';
    ctx.strokeStyle = isCrit ? '#fca5a5' : '#93c5fd';
    ctx.lineWidth   = 1.5;
    ctx.fill();
    ctx.stroke();

    ctx.font         = 'bold 14px Inter, sans-serif';
    ctx.fillStyle    = 'white';
    ctx.textAlign    = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(node.label, node.x, node.y);

    ctx.font         = '9px JetBrains Mono, monospace';
    ctx.fillStyle    = 'rgba(148,163,184,0.8)';
    ctx.textBaseline = 'top';
    ctx.fillText(`ET=${etValues[i]}`, node.x - 14, node.y + 24);
  });

  ctx.font      = 'bold 13px Inter, sans-serif';
  ctx.fillStyle = 'rgba(148,163,184,0.7)';
  ctx.textAlign = 'center';
  ctx.textBaseline = 'bottom';
  ctx.fillText('Proje Ağı (Kritik Yol = Kırmızı)', W / 2, H - 4);

  // Only animate while on slide 0
  if (currentSlide === 0) requestAnimationFrame(drawCoverNetwork);
}

// ── Project Network (Slide 1) ─────────────────────────────
function drawProjectNetwork() {
  const canvas = document.getElementById('projectNetworkCanvas');
  if (!canvas) return;
  const ctx = canvas.getContext('2d');
  const W = canvas.width, H = canvas.height;
  ctx.clearRect(0, 0, W, H);

  const nodes = [
    { x: 60,  y: H/2,    label: '1', et: 0,  lt: 0  },
    { x: 220, y: H/2,    label: '2', et: 4,  lt: 4  },
    { x: 400, y: H*0.25, label: '3', et: 14, lt: 14 },
    { x: 400, y: H*0.75, label: '4', et: 10, lt: 14 },
    { x: 560, y: H*0.25, label: '5', et: 18, lt: 18 },
    { x: 700, y: H/2,    label: '6', et: 21, lt: 21 },
  ];

  const arcs = [
    { from: 0, to: 1, label: 'A(4)',  critical: true  },
    { from: 1, to: 2, label: 'B(10)', critical: true  },
    { from: 1, to: 3, label: 'C(6)',  critical: false },
    { from: 2, to: 4, label: 'D(4)',  critical: true  },
    { from: 3, to: 4, label: 'E(2)',  critical: false },
    { from: 4, to: 5, label: 'F(3)',  critical: true  },
  ];

  arcs.forEach(arc => {
    const f = nodes[arc.from], t = nodes[arc.to];
    ctx.beginPath();
    ctx.moveTo(f.x, f.y);
    ctx.lineTo(t.x, t.y);
    ctx.strokeStyle = arc.critical ? 'rgba(239,68,68,0.85)' : 'rgba(79,142,247,0.6)';
    ctx.lineWidth   = arc.critical ? 3 : 1.8;
    ctx.setLineDash(arc.critical ? [] : [4, 3]);
    ctx.stroke();
    ctx.setLineDash([]);
    drawArrow(ctx, f.x, f.y, t.x, t.y, arc.critical ? '#ef4444' : '#4f8ef7');

    ctx.font         = 'bold 11px JetBrains Mono, monospace';
    ctx.fillStyle    = arc.critical ? '#fca5a5' : '#93c5fd';
    ctx.textAlign    = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(arc.label, (f.x + t.x) / 2, (f.y + t.y) / 2 - 14);
  });

  nodes.forEach(node => {
    const isCrit = node.et === node.lt;
    ctx.beginPath();
    ctx.arc(node.x, node.y, 22, 0, Math.PI * 2);
    ctx.fillStyle   = isCrit ? 'rgba(239,68,68,0.85)' : 'rgba(79,142,247,0.75)';
    ctx.strokeStyle = isCrit ? '#fca5a5' : '#bfdbfe';
    ctx.lineWidth   = 2;
    ctx.fill();
    ctx.stroke();

    ctx.font         = 'bold 14px Inter, sans-serif';
    ctx.fillStyle    = 'white';
    ctx.textAlign    = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(node.label, node.x, node.y);

    ctx.font         = '9px JetBrains Mono';
    ctx.fillStyle    = 'rgba(148,163,184,0.9)';
    ctx.textBaseline = 'top';
    ctx.fillText(`${node.et}|${node.lt}`, node.x, node.y + 26);
  });
}

// ── Example Network (Slide 6) ─────────────────────────────
function drawExampleNetwork() {
  const canvas = document.getElementById('exampleNetworkCanvas');
  if (!canvas) return;
  const ctx = canvas.getContext('2d');
  const W = canvas.width, H = canvas.height;
  ctx.clearRect(0, 0, W, H);

  const nodes = [
    { x: 50,  y: H/2,   label: '1' },
    { x: 160, y: H*0.3, label: '2' },
    { x: 160, y: H*0.7, label: '3' },
    { x: 260, y: H*0.3, label: '4' },
    { x: 300, y: H/2,   label: '5' },
  ];

  const arcs = [
    { from: 0, to: 1, label: 'A(6)',  critical: true  },
    { from: 0, to: 2, label: 'B(9)',  critical: false },
    { from: 1, to: 2, label: 'C(8)',  critical: false },
    { from: 1, to: 3, label: 'D(7)',  critical: true  },
    { from: 2, to: 4, label: 'E(5)',  critical: false },
    { from: 3, to: 4, label: 'F(12)', critical: true  },
  ];

  arcs.forEach(arc => {
    const f = nodes[arc.from], t = nodes[arc.to];
    ctx.beginPath();
    ctx.moveTo(f.x, f.y);
    ctx.lineTo(t.x, t.y);
    ctx.strokeStyle = arc.critical ? 'rgba(239,68,68,0.9)' : 'rgba(79,142,247,0.55)';
    ctx.lineWidth   = arc.critical ? 2.5 : 1.5;
    ctx.setLineDash(arc.critical ? [] : [3, 3]);
    ctx.stroke();
    ctx.setLineDash([]);
    drawArrow(ctx, f.x, f.y, t.x, t.y, arc.critical ? '#ef4444' : '#4f8ef7');

    ctx.font         = '10px JetBrains Mono, monospace';
    ctx.fillStyle    = arc.critical ? '#fca5a5' : '#93c5fd';
    ctx.textAlign    = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(arc.label, (f.x + t.x) / 2, (f.y + t.y) / 2 - 10);
  });

  const critNodes = [0, 1, 3, 4];
  nodes.forEach((node, i) => {
    const isCrit = critNodes.includes(i);
    ctx.beginPath();
    ctx.arc(node.x, node.y, 19, 0, Math.PI * 2);
    ctx.fillStyle   = isCrit ? 'rgba(239,68,68,0.85)' : 'rgba(79,142,247,0.75)';
    ctx.strokeStyle = isCrit ? '#fca5a5' : '#bfdbfe';
    ctx.lineWidth   = 2;
    ctx.fill();
    ctx.stroke();

    ctx.font         = 'bold 13px Inter';
    ctx.fillStyle    = 'white';
    ctx.textAlign    = 'center';
    ctx.textBaseline = 'middle';
    ctx.fillText(node.label, node.x, node.y);
  });
}

// ── Radar Chart (Slide 3) ─────────────────────────────────
function drawAlgoRadarChart() {
  const canvas = document.getElementById('algoRadarChart');
  if (!canvas || chartsInitialized['algoRadar']) return;
  chartsInitialized['algoRadar'] = true;

  new Chart(canvas, {
    type: 'radar',
    data: {
      labels: ['Çözüm Kalitesi', 'Hız', 'Parametre Kolaylığı', 'Ölçeklenebilirlik', 'Uygulanabilirlik'],
      datasets: [
        { label: 'VNS', data: [90, 82, 95, 88, 92],
          borderColor: '#4f8ef7', backgroundColor: 'rgba(79,142,247,0.12)',
          pointBackgroundColor: '#4f8ef7', borderWidth: 2.5, pointRadius: 4 },
        { label: 'SA',  data: [78, 70, 60, 75, 72],
          borderColor: '#ef4444', backgroundColor: 'rgba(239,68,68,0.08)',
          pointBackgroundColor: '#ef4444', borderWidth: 1.5, pointRadius: 3 },
        { label: 'GA',  data: [82, 55, 50, 85, 70],
          borderColor: '#10b981', backgroundColor: 'rgba(16,185,129,0.07)',
          pointBackgroundColor: '#10b981', borderWidth: 1.5, pointRadius: 3 },
      ]
    },
    options: {
      responsive: true,
      plugins: { legend: { labels: { color: '#9ba3b8', font: { size: 11 } } } },
      scales: {
        r: {
          min: 0, max: 100,
          grid:        { color: 'rgba(255,255,255,0.07)' },
          angleLines:  { color: 'rgba(255,255,255,0.07)' },
          ticks:       { color: '#6b7280', backdropColor: 'transparent', stepSize: 25, font: { size: 9 } },
          pointLabels: { color: '#9ba3b8', font: { size: 10 } },
        }
      },
    }
  });
}

// ── Convergence Chart (Slide 6 step 5) ───────────────────
function drawConvergenceChart() {
  const canvas = document.getElementById('convergenceChart');
  if (!canvas || chartsInitialized['convergence']) return;
  chartsInitialized['convergence'] = true;

  new Chart(canvas, {
    type: 'line',
    data: {
      labels: ['Başlangıç', 'İter 1', 'İter 2', 'İter 3', 'İter 4', 'İter 5', 'İter 6', 'Son'],
      datasets: [
        { label: 'VNS', data: [450, 300, 300, 100, 100, 100, 100, 100],
          borderColor: '#4f8ef7', backgroundColor: 'rgba(79,142,247,0.08)',
          fill: true, tension: 0.3, pointRadius: 5, pointBackgroundColor: '#4f8ef7', borderWidth: 2.5 },
        { label: 'SA',  data: [450, 420, 380, 300, 280, 250, 250, 250],
          borderColor: '#ef4444', backgroundColor: 'rgba(239,68,68,0.05)',
          fill: true, tension: 0.3, pointRadius: 3, pointBackgroundColor: '#ef4444', borderWidth: 1.8 },
        { label: 'Optimal ($100)', data: new Array(8).fill(100),
          borderColor: '#f59e0b', borderWidth: 1.5, pointRadius: 0, fill: false }
      ]
    },
    options: {
      responsive: true,
      plugins: { legend: { labels: { color: '#9ba3b8', font: { size: 11 } } } },
      scales: {
        x: { ticks: { color: '#6b7280', font: { size: 10 } }, grid: { color: 'rgba(255,255,255,0.05)' } },
        y: { ticks: { color: '#6b7280', font: { size: 10 }, callback: v => '$' + v },
             grid: { color: 'rgba(255,255,255,0.05)' }, min: 0, max: 500 }
      }
    }
  });
}

// ── Output Charts (Slide 7 tab 3) ────────────────────────
function initOutputCharts() {
  if (chartsInitialized['outputCharts']) return;
  chartsInitialized['outputCharts'] = true;

  const vnsCanvas = document.getElementById('vnsConvergeChart');
  if (vnsCanvas) {
    new Chart(vnsCanvas, {
      type: 'line',
      data: {
        labels: Array.from({length: 12}, (_, i) => `İter ${i}`),
        datasets: [
          { label: 'VNS Maliyeti', data: [450, 300, 300, 100, 100, 100, 100, 100, 100, 100, 100, 100],
            borderColor: '#6C63FF', backgroundColor: 'rgba(108,99,255,0.1)',
            fill: true, tension: 0.3, pointRadius: 4, pointBackgroundColor: '#6C63FF', borderWidth: 2.5 },
          { label: 'Optimal', data: new Array(12).fill(100),
            borderColor: '#FFD700', borderWidth: 1.5, pointRadius: 0, fill: false }
        ]
      },
      options: {
        responsive: true,
        plugins: { legend: { labels: { color: '#9ba3b8', font: { size: 10 } } } },
        scales: {
          x: { ticks: { color: '#6b7280', font: { size: 9 } }, grid: { color: 'rgba(255,255,255,0.05)' } },
          y: { ticks: { color: '#6b7280', font: { size: 9 }, callback: v => '$'+v },
               grid: { color: 'rgba(255,255,255,0.05)' }, min: 0, max: 500 }
        }
      }
    });
  }

  const costCanvas = document.getElementById('algoCostChart');
  if (costCanvas) {
    new Chart(costCanvas, {
      type: 'bar',
      data: {
        labels: ['LP (Optimal)', 'VNS', 'SA'],
        datasets: [{
          label: 'Crash Maliyeti ($)',
          data: [100, 100, 250],
          backgroundColor: ['rgba(16,185,129,0.7)', 'rgba(108,99,255,0.7)', 'rgba(239,68,68,0.7)'],
          borderColor: ['#10b981', '#6C63FF', '#ef4444'],
          borderWidth: 2, borderRadius: 6,
        }]
      },
      options: {
        responsive: true,
        plugins: { legend: { display: false } },
        scales: {
          x: { ticks: { color: '#9ba3b8', font: { size: 10 } }, grid: { display: false } },
          y: { ticks: { color: '#6b7280', font: { size: 9 }, callback: v => '$'+v },
               grid: { color: 'rgba(255,255,255,0.05)' }, min: 0, max: 350 }
        }
      }
    });
  }
}

// ── INIT ──────────────────────────────────────────────────
document.addEventListener('DOMContentLoaded', () => {
  // Make sure slide 0 is active, others hidden
  const slides = document.querySelectorAll('.slide');
  slides.forEach((s, i) => {
    if (i === 0) s.classList.add('active');
    else s.classList.remove('active');
  });

  // Update counter
  const counter = document.getElementById('slideCounter');
  if (counter) counter.textContent = `1 / ${slides.length}`;

  // Init cover chart
  drawCoverNetwork();

  // Touch / swipe support
  let touchStartX = 0;
  let touchStartY = 0;

  document.addEventListener('touchstart', (e) => {
    touchStartX = e.touches[0].clientX;
    touchStartY = e.touches[0].clientY;
  }, { passive: true });

  document.addEventListener('touchend', (e) => {
    const dx = e.changedTouches[0].clientX - touchStartX;
    const dy = e.changedTouches[0].clientY - touchStartY;
    if (Math.abs(dx) > Math.abs(dy) && Math.abs(dx) > 50) {
      if (dx < 0) nextSlide();
      else prevSlide();
    }
  }, { passive: true });
});
