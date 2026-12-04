// =============================================================================
// ScrollGrade — MODO INMERSIVO "FLOW DECK" (rama versiongame)
// Fusión de:
//   1. Papers, Please: sellos táctiles directos sobre el PDF (✓ / ✕ deducción) + sello físico final
//   2. Portal Flow: canvas reactivo al scroll + evolución por racha + armonía Web Audio
//   3. Mazo 3D: expedientes apilados que salen volando al despacharse hasta vaciar la mesa
// =============================================================================

(function () {
  const REDUCED_MOTION = window.matchMedia && window.matchMedia('(prefers-reduced-motion: reduce)').matches;
  const api = () => window.ScrollGradeAPI || {};

  // ---------------------------------------------------------------------------
  // 1. MOTOR DE AUDIO GENERATIVO (Web Audio API, 0 archivos externos)
  // ---------------------------------------------------------------------------
  const PENTATONIC_HZ = [261.63, 293.66, 329.63, 392.00, 440.00, 523.25, 587.33, 659.25, 783.99, 880.00, 1046.50];

  class SoundEngine {
    constructor() {
      this.ctx = null;
      this.enabled = true;
    }

    ensureCtx() {
      if (!this.enabled) return null;
      if (!this.ctx) {
        const AudioCtx = window.AudioContext || window.webkitAudioContext;
        if (!AudioCtx) return null;
        this.ctx = new AudioCtx();
      }
      if (this.ctx.state === 'suspended') {
        this.ctx.resume().catch(() => {});
      }
      return this.ctx;
    }

    playCheck() {
      const ctx = this.ensureCtx();
      if (!ctx) return;
      const now = ctx.currentTime;
      const osc = ctx.createOscillator();
      const gain = ctx.createGain();
      osc.type = 'triangle';
      osc.frequency.setValueAtTime(660, now);
      osc.frequency.exponentialRampToValueAtTime(990, now + 0.08);
      gain.gain.setValueAtTime(0.14, now);
      gain.gain.exponentialRampToValueAtTime(0.001, now + 0.14);
      osc.connect(gain).connect(ctx.destination);
      osc.start(now);
      osc.stop(now + 0.15);
    }

    playError() {
      const ctx = this.ensureCtx();
      if (!ctx) return;
      const now = ctx.currentTime;
      const osc = ctx.createOscillator();
      const gain = ctx.createGain();
      osc.type = 'sawtooth';
      osc.frequency.setValueAtTime(210, now);
      osc.frequency.exponentialRampToValueAtTime(125, now + 0.11);
      gain.gain.setValueAtTime(0.09, now);
      gain.gain.exponentialRampToValueAtTime(0.001, now + 0.13);
      osc.connect(gain).connect(ctx.destination);
      osc.start(now);
      osc.stop(now + 0.14);
    }

    playPaperSlide() {
      const ctx = this.ensureCtx();
      if (!ctx) return;
      const now = ctx.currentTime;
      const bufSize = Math.floor(ctx.sampleRate * 0.12);
      const buf = ctx.createBuffer(1, bufSize, ctx.sampleRate);
      const data = buf.getChannelData(0);
      for (let i = 0; i < bufSize; i++) {
        data[i] = (Math.random() * 2 - 1) * (1 - i / bufSize);
      }
      const src = ctx.createBufferSource();
      src.buffer = buf;
      const filter = ctx.createBiquadFilter();
      filter.type = 'bandpass';
      filter.frequency.setValueAtTime(1400, now);
      filter.frequency.exponentialRampToValueAtTime(2800, now + 0.12);
      const gain = ctx.createGain();
      gain.gain.setValueAtTime(0.06, now);
      gain.gain.exponentialRampToValueAtTime(0.001, now + 0.12);
      src.connect(filter).connect(gain).connect(ctx.destination);
      src.start(now);
    }

    playStamp(streak, ratio) {
      const ctx = this.ensureCtx();
      if (!ctx) return;
      const now = ctx.currentTime;

      // A) Golpe físico de sello de goma ("THUNK")
      const thump = ctx.createOscillator();
      const thumpGain = ctx.createGain();
      thump.type = 'sine';
      thump.frequency.setValueAtTime(145, now);
      thump.frequency.exponentialRampToValueAtTime(42, now + 0.11);
      thumpGain.gain.setValueAtTime(0.28, now);
      thumpGain.gain.exponentialRampToValueAtTime(0.001, now + 0.13);
      thump.connect(thumpGain).connect(ctx.destination);
      thump.start(now);
      thump.stop(now + 0.14);

      // B) Acorde pentatónico ascendente según la racha (Flow State)
      const baseIdx = Math.min(Math.max(0, streak - 1), PENTATONIC_HZ.length - 3);
      const notes = ratio >= 0.7
        ? [PENTATONIC_HZ[baseIdx], PENTATONIC_HZ[baseIdx + 2]]
        : [220, 196];

      notes.forEach((freq, i) => {
        const osc = ctx.createOscillator();
        const gain = ctx.createGain();
        osc.type = 'triangle';
        const t0 = now + 0.04 + i * 0.045;
        osc.frequency.setValueAtTime(freq, t0);
        gain.gain.setValueAtTime(0.001, t0);
        gain.gain.linearRampToValueAtTime(0.11, t0 + 0.015);
        gain.gain.exponentialRampToValueAtTime(0.001, t0 + 0.32);
        osc.connect(gain).connect(ctx.destination);
        osc.start(t0);
        osc.stop(t0 + 0.34);
      });
    }

    playVictory() {
      const ctx = this.ensureCtx();
      if (!ctx) return;
      const now = ctx.currentTime;
      const arpeggio = [523.25, 659.25, 783.99, 1046.50, 1318.51];
      arpeggio.forEach((freq, idx) => {
        const osc = ctx.createOscillator();
        const gain = ctx.createGain();
        osc.type = 'triangle';
        const t0 = now + idx * 0.08;
        osc.frequency.setValueAtTime(freq, t0);
        gain.gain.setValueAtTime(0.001, t0);
        gain.gain.linearRampToValueAtTime(0.14, t0 + 0.02);
        gain.gain.exponentialRampToValueAtTime(0.001, t0 + 0.45);
        osc.connect(gain).connect(ctx.destination);
        osc.start(t0);
        osc.stop(t0 + 0.48);
      });
    }
  }

  // ---------------------------------------------------------------------------
  // 2. CANVAS AMBIENTAL REACTIVO AL SCROLL Y RACHA (PORTAL FLOW)
  // ---------------------------------------------------------------------------
  const FLOW_TIERS = [
    { min: 0, name: 'Calma Nocturna', accent: '#38bdf8', secondary: '#1d4ed8', bgGlow: 'rgba(56,189,248,0.08)' },
    { min: 3, name: 'Ritmo Neón', accent: '#22d3ee', secondary: '#06b6d4', bgGlow: 'rgba(34,211,238,0.13)' },
    { min: 7, name: 'Zona Flow', accent: '#a78bfa', secondary: '#f59e0b', bgGlow: 'rgba(167,139,250,0.16)' },
    { min: 12, name: '🔥 HIPERFOCO CÓSMICO', accent: '#f472b6', secondary: '#fbbf24', bgGlow: 'rgba(244,114,182,0.18)' },
  ];

  function getFlowTier(streak) {
    let tier = FLOW_TIERS[0];
    for (const t of FLOW_TIERS) {
      if (streak >= t.min) tier = t;
    }
    return tier;
  }

  class FlowCanvas {
    constructor(canvasEl) {
      this.canvas = canvasEl;
      this.ctx = canvasEl ? canvasEl.getContext('2d') : null;
      this.running = false;
      this.rafId = null;
      this.scrollVelocity = 0;
      this.tier = FLOW_TIERS[0];
      this.stars = [];
      this.bursts = [];
      this.width = 0;
      this.height = 0;
      this._onResize = () => this.resize();
    }

    start() {
      if (!this.canvas || !this.ctx || this.running) return;
      this.running = true;
      this.resize();
      window.addEventListener('resize', this._onResize);
      this._seedStars();
      this._loop();
    }

    stop() {
      this.running = false;
      if (this.rafId) cancelAnimationFrame(this.rafId);
      window.removeEventListener('resize', this._onResize);
    }

    resize() {
      if (!this.canvas) return;
      const dpr = Math.min(window.devicePixelRatio || 1, 2);
      this.width = window.innerWidth;
      this.height = window.innerHeight;
      this.canvas.width = this.width * dpr;
      this.canvas.height = this.height * dpr;
      this.ctx.setTransform(dpr, 0, 0, dpr, 0, 0);
    }

    _seedStars() {
      this.stars = [];
      const count = REDUCED_MOTION ? 28 : 75;
      for (let i = 0; i < count; i++) {
        const side = i % 2 === 0 ? 0 : 1; // Concentrar energía visual en los márgenes izq/der
        const marginW = Math.max(120, (this.width - 820) / 2);
        const x = side === 0
          ? Math.random() * Math.min(marginW + 60, this.width * 0.35)
          : this.width - Math.random() * Math.min(marginW + 60, this.width * 0.35);
        this.stars.push({
          x,
          y: Math.random() * this.height,
          r: 1.1 + Math.random() * 2.3,
          speed: 0.25 + Math.random() * 0.75,
          alpha: 0.2 + Math.random() * 0.65,
          side,
        });
      }
    }

    pushScrollDelta(deltaY) {
      if (REDUCED_MOTION) return;
      this.scrollVelocity = Math.max(-28, Math.min(28, this.scrollVelocity + deltaY * 0.16));
    }

    setTier(tier) {
      this.tier = tier;
    }

    triggerBurst(color, count = 26) {
      if (REDUCED_MOTION) return;
      const cx = this.width / 2;
      const cy = this.height * 0.55;
      for (let i = 0; i < count; i++) {
        const angle = (Math.PI * 2 * i) / count + (Math.random() - 0.5) * 0.4;
        const speed = 3 + Math.random() * 7;
        this.bursts.push({
          x: cx + (Math.random() - 0.5) * 180,
          y: cy + (Math.random() - 0.5) * 80,
          vx: Math.cos(angle) * speed,
          vy: Math.sin(angle) * speed - 1.5,
          size: 3 + Math.random() * 4.5,
          color: i % 3 === 0 ? '#fde047' : color,
          life: 1.0,
          decay: 0.018 + Math.random() * 0.014,
          gravity: 0.12,
        });
      }
    }

    triggerVictoryConfetti() {
      if (REDUCED_MOTION) return;
      const palette = ['#38bdf8', '#22c55e', '#fbbf24', '#f472b6', '#a78bfa'];
      for (let i = 0; i < 110; i++) {
        this.bursts.push({
          x: Math.random() * this.width,
          y: -20 - Math.random() * 140,
          vx: (Math.random() - 0.5) * 4,
          vy: 2.5 + Math.random() * 4.5,
          size: 4 + Math.random() * 5,
          color: palette[i % palette.length],
          life: 1.4,
          decay: 0.006 + Math.random() * 0.005,
          gravity: 0.05,
        });
      }
    }

    _loop() {
      if (!this.running) return;
      const ctx = this.ctx;
      ctx.clearRect(0, 0, this.width, this.height);

      // Resplandor ambiental lateral según nivel de Flow
      const gradL = ctx.createLinearGradient(0, 0, 240, 0);
      gradL.addColorStop(0, this.tier.bgGlow);
      gradL.addColorStop(1, 'transparent');
      ctx.fillStyle = gradL;
      ctx.fillRect(0, 0, 240, this.height);

      const gradR = ctx.createLinearGradient(this.width, 0, this.width - 240, 0);
      gradR.addColorStop(0, this.tier.bgGlow);
      gradR.addColorStop(1, 'transparent');
      ctx.fillStyle = gradR;
      ctx.fillRect(this.width - 240, 0, 240, this.height);

      // Partículas/estelas reactivas al scroll en los márgenes
      const v = this.scrollVelocity;
      this.scrollVelocity *= 0.88;
      if (Math.abs(this.scrollVelocity) < 0.05) this.scrollVelocity = 0;

      for (const s of this.stars) {
        const dy = REDUCED_MOTION ? 0 : (-s.speed - v * 0.65);
        s.y += dy;
        if (s.y < -15) s.y = this.height + 15;
        if (s.y > this.height + 15) s.y = -15;

        const streakLen = Math.min(36, Math.abs(v) * 1.8 + 2);
        ctx.strokeStyle = s.side === 0 ? this.tier.accent : this.tier.secondary;
        ctx.globalAlpha = Math.min(0.9, s.alpha + Math.abs(v) * 0.02);
        ctx.lineWidth = s.r;
        ctx.lineCap = 'round';
        ctx.beginPath();
        ctx.moveTo(s.x, s.y);
        ctx.lineTo(s.x, s.y + (v >= 0 ? streakLen : -streakLen));
        ctx.stroke();
      }
      ctx.globalAlpha = 1;

      // Partículas de explosión / confeti
      for (let i = this.bursts.length - 1; i >= 0; i--) {
        const b = this.bursts[i];
        b.x += b.vx;
        b.y += b.vy;
        b.vy += b.gravity;
        b.life -= b.decay;
        if (b.life <= 0) {
          this.bursts.splice(i, 1);
          continue;
        }
        ctx.globalAlpha = Math.min(1, b.life);
        ctx.fillStyle = b.color;
        ctx.fillRect(b.x, b.y, b.size, b.size * 0.7);
      }
      ctx.globalAlpha = 1;

      this.rafId = requestAnimationFrame(() => this._loop());
    }
  }

  // ---------------------------------------------------------------------------
  // 3. CONTROLADOR PRINCIPAL "FLOW DECK" (MAZO 3D + SELLOS SOBRE PDF)
  // ---------------------------------------------------------------------------
  const FlowDeck = {
    active: false,
    sound: new SoundEngine(),
    canvas: null,
    deck: [],
    currentIndex: 0,
    onlyPending: true,
    stampsByStudent: {}, // estId -> [{ pageIdx, xPct, yPct, kind: 'ok'|'err', delta }]
    deductionStep: 2,
    streak: 0,
    maxStreak: 0,
    gradedInSession: 0,
    totalChecks: 0,
    totalErrors: 0,
    sessionStartTs: null,
    isDispatching: false,
    lastScrollTop: 0,

    open() {
      const feed = api().getFeed ? api().getFeed() : null;
      if (!feed || !feed.estudiantes || !feed.estudiantes.length) {
        api().showToast('Selecciona una tarea con alumnos primero para iniciar el Modo Inmersivo', 'error');
        return;
      }

      const overlay = document.getElementById('flow-deck-overlay');
      if (!overlay) return;

      this.active = true;
      this.isDispatching = false;
      this.streak = 0;
      this.maxStreak = 0;
      this.gradedInSession = 0;
      this.totalChecks = 0;
      this.totalErrors = 0;
      this.sessionStartTs = Date.now();
      this.stampsByStudent = {};

      // Sugerir paso de deducción proporcional al puntaje máximo de la tarea (ej. 100->5, 30->2, 20->2, 10->1)
      const maxPts = Number(feed.tarea.puntos_maximos) || 100;
      this.deductionStep = maxPts >= 50 ? 5 : (maxPts >= 15 ? 2 : 1);
      const dedSel = document.getElementById('flow-deduction-step');
      if (dedSel) dedSel.value = String(this.deductionStep);

      // Si hay alumnos pendientes, arrancar en "Solo pendientes"; si todos ya tienen nota, mostrar "Todos"
      const pendingCount = this._getPendingList().length;
      this.onlyPending = pendingCount > 0;
      const filterSel = document.getElementById('flow-deck-filter');
      if (filterSel) filterSel.value = this.onlyPending ? 'pending' : 'all';

      this._rebuildDeck(0);
      overlay.style.display = 'flex';

      if (!this.canvas) {
        this.canvas = new FlowCanvas(document.getElementById('flow-canvas'));
      }
      this.canvas.setTier(getFlowTier(0));
      this.canvas.start();
      this._bindEvents();
      this._renderCurrentCard('enter');
    },

    async close() {
      if (!this.active) return;
      this.active = false;
      this._unbindEvents();
      if (this.canvas) this.canvas.stop();
      const overlay = document.getElementById('flow-deck-overlay');
      if (overlay) overlay.style.display = 'none';
      // Refrescar el feed clásico para reflejar todas las notas recién estampadas
      const tid = api().getTareaId ? api().getTareaId() : null;
      if (tid && api().loadFeed) {
        await api().loadFeed(tid);
      }
    },

    toggleSound() {
      this.sound.enabled = !this.sound.enabled;
      const btn = document.getElementById('flow-sound-btn');
      if (btn) btn.textContent = this.sound.enabled ? '🔊 Audio ON' : '🔇 Silencio';
      if (this.sound.enabled) this.sound.playCheck();
    },

    setFilter(mode) {
      this.onlyPending = mode === 'pending';
      this._rebuildDeck(0);
      this._renderCurrentCard('enter');
    },

    setDeductionStep(val) {
      const n = parseFloat(val);
      if (!Number.isNaN(n) && n > 0) {
        this.deductionStep = n;
        const lbl = document.getElementById('flow-ded-hint');
        if (lbl) lbl.textContent = `-${api().formatScore(n)} pts`;
      }
    },

    _getPendingList() {
      const feed = api().getFeed ? api().getFeed() : null;
      const sorted = api().getSortedFeedEstudiantes ? api().getSortedFeedEstudiantes() : ((feed && feed.estudiantes) || []);
      return sorted.filter(e => !(e.estado === 'calificado' && e.calificacion !== null) && e.estado !== 'no_entrego');
    },

    _rebuildDeck(startIdx = 0) {
      const feed = api().getFeed ? api().getFeed() : null;
      const sorted = api().getSortedFeedEstudiantes ? api().getSortedFeedEstudiantes() : ((feed && feed.estudiantes) || []);
      if (this.onlyPending) {
        this.deck = sorted.filter(e => !(e.estado === 'calificado' && e.calificacion !== null) && e.estado !== 'no_entrego');
      } else {
        this.deck = [...sorted];
      }
      this.currentIndex = Math.max(0, Math.min(startIdx, Math.max(0, this.deck.length - 1)));
    },

    _updateHud() {
      const tier = getFlowTier(this.streak);
      if (this.canvas) this.canvas.setTier(tier);

      const remaining = Math.max(0, this.deck.length - this.currentIndex);
      document.getElementById('flow-deck-remaining').textContent =
        remaining === 0 ? '¡Mazo vacío!' : `${remaining} expediente${remaining === 1 ? '' : 's'} en la pila`;

      const tierBadge = document.getElementById('flow-tier-pill');
      tierBadge.textContent = `${tier.name} • 🔥 x${this.streak}`;
      tierBadge.style.borderColor = tier.accent;
      tierBadge.style.color = tier.accent;

      const speedEl = document.getElementById('flow-speed-pill');
      if (this.gradedInSession > 0 && this.sessionStartTs) {
        const secs = Math.max(1, Math.round((Date.now() - this.sessionStartTs) / 1000 / this.gradedInSession));
        speedEl.textContent = `⚡ ${secs}s/alumno (${this.gradedInSession} hoy)`;
      } else {
        speedEl.textContent = '⚡ Listo para despegar';
      }

      // Capas físicas del mazo 3D detrás del expediente
      const back1 = document.getElementById('deck-layer-1');
      const back2 = document.getElementById('deck-layer-2');
      const back3 = document.getElementById('deck-layer-3');
      if (back1) back1.style.opacity = remaining >= 2 ? '1' : '0';
      if (back2) back2.style.opacity = remaining >= 3 ? '1' : '0';
      if (back3) back3.style.opacity = remaining >= 5 ? '1' : '0';
    },

    _renderCurrentCard(anim = 'none') {
      this._updateHud();
      const cardEl = document.getElementById('flow-active-card');
      const victoryEl = document.getElementById('flow-victory-card');
      const dockEl = document.getElementById('flow-stamp-dock');

      if (!this.deck.length || this.currentIndex >= this.deck.length) {
        cardEl.style.display = 'none';
        dockEl.style.display = 'none';
        victoryEl.style.display = 'flex';
        this._renderVictory();
        return;
      }

      victoryEl.style.display = 'none';
      cardEl.style.display = 'flex';
      dockEl.style.display = 'flex';

      const est = this.deck[this.currentIndex];
      const tarea = api().getFeed().tarea;
      const maxPts = Number(tarea.puntos_maximos) || 100;

      // Nota inicial del expediente: si ya tenía nota, usarla; si estaba pendiente, sugerir la máxima para calificar por deducción directa!
      let initScore = maxPts;
      if (est.calificacion !== null && est.calificacion !== undefined && est.calificacion !== '') {
        initScore = Number(est.calificacion);
      } else if (est.estado === 'no_entrego') {
        initScore = 0;
      }

      // Header del expediente
      const sdHtml = est.sin_derecho
        ? `<span class="sd-badge" style="font-size:0.74rem; padding:2px 7px;">SD • ${est.asistencia_porcentaje}% asist.</span>`
        : '';
      const timeHtml = (est.fecha_subida && est.orden_subida)
        ? `<span class="upload-time-chip ${est.orden_subida <= 3 ? 'early' : ''}">🕒 #${est.orden_subida} • ${api().formatUploadShort(est.fecha_subida)}</span>`
        : '';
      const dupHtml = est.duplicado_grupo
        ? `<span class="dup-file-chip ${est.duplicado_grupo.es_primero ? 'first-uploader' : ''}">🔗 Idéntico (${est.duplicado_grupo.total} alumnos)</span>`
        : '';

      document.getElementById('flow-card-head').innerHTML = `
        <div class="student-card-title">
          <div class="student-index-circle">${est.numero_lista || (this.currentIndex + 1)}</div>
          <div class="student-meta">
            <h2>${est.sin_derecho ? '<span style="color:#fca5a5;">SD · </span>' : ''}${api().escapeHtml(est.nombre_completo)} ${sdHtml}</h2>
            <p>Matrícula: ${api().escapeHtml(est.matricula)} • ${api().escapeHtml(tarea.titulo)} (Máx ${api().formatScore(maxPts)} pts)</p>
          </div>
        </div>
        <div class="file-meta-chips">
          ${timeHtml}
          ${dupHtml}
          <span class="file-chip" title="${api().escapeHtml(est.pdf_filename || '')}">${est.total_paginas > 0 ? `📄 ${api().escapeHtml(est.pdf_filename || '')} (${est.total_paginas} págs)` : ((est.archivos_originales && est.archivos_originales.length) ? `📦 ${api().escapeHtml(est.pdf_filename || '')}` : '📝 Sin archivo')}</span>
          ${(est.archivos_originales && est.archivos_originales.length) ? `<a class="file-chip" href="${est.archivos_originales[0].url}" download="${api().escapeHtml(est.archivos_originales[0].name)}" style="text-decoration:none; color:var(--primary); border-color:rgba(56,189,248,0.4);">⬇️ Original</a>` : ''}
        </div>
      `;

      // Páginas interactivas (Papers, Please — clic izquierdo ✓, clic derecho ✕)
      const bodyEl = document.getElementById('flow-card-body');
      bodyEl.scrollTop = 0;
      this.lastScrollTop = 0;

      const stamps = this.stampsByStudent[est.estudiante_id] || [];
      if (est.pages && est.pages.length > 0) {
        bodyEl.innerHTML = est.pages.map((url, pIdx) => {
          const pageStamps = stamps.filter(s => s.pageIdx === pIdx);
          const stampsHtml = pageStamps.map(s => this._renderStampMarkerHtml(s)).join('');
          return `
            <div class="flow-page-wrap">
              <span class="page-number-indicator">Hoja ${pIdx + 1} de ${est.total_paginas} — Clic izq: ✓ acierto · Clic der: ✕ -${api().formatScore(this.deductionStep)}</span>
              <div class="flow-page-stage" data-page-idx="${pIdx}">
                <img src="${url}" class="page-img" draggable="false" alt="Hoja ${pIdx + 1}">
                <div class="flow-stamps-layer" id="flow-stamps-layer-${pIdx}">${stampsHtml}</div>
              </div>
            </div>
          `;
        }).join('');

        bodyEl.querySelectorAll('.flow-page-stage').forEach(stage => {
          stage.addEventListener('click', (e) => this._handlePageStamp(e, stage, 'ok'));
          stage.addEventListener('contextmenu', (e) => {
            e.preventDefault();
            this._handlePageStamp(e, stage, 'err');
          });
        });
      } else if (est.archivos_originales && est.archivos_originales.length > 0 && est.estado !== 'no_entrego') {
        const dlHtml = est.archivos_originales.map(f =>
          `<a class="btn btn-primary btn-sm" href="${f.url}" download="${api().escapeHtml(f.name)}" style="text-decoration:none;">⬇️ Descargar ${api().escapeHtml(f.name)}</a>`
        ).join(' ');
        bodyEl.innerHTML = `
          <div class="no-submission-box" style="padding:60px 24px; border-color:rgba(56,189,248,0.45);">
            <p style="font-size:1.1rem; color:#e0f2fe;">📦 Archivo entregado (${api().escapeHtml(est.pdf_filename || '')}) no previsualizable como imagen.</p>
            <div style="margin:14px 0; display:flex; gap:8px; justify-content:center; flex-wrap:wrap;">${dlHtml}</div>
            <span style="color:var(--text-muted); font-size:0.84rem; display:block;">Descárgalo para revisarlo y usa los sellos de abajo o presiona Enter para despachar.</span>
          </div>
        `;
      } else {
        bodyEl.innerHTML = `
          <div class="no-submission-box ${est.estado === 'no_entrego' ? 'missing' : ''}" style="padding:70px 24px;">
            <p style="font-size:1.2rem;">${est.estado === 'no_entrego' ? '⚠️ El estudiante no entregó archivo en el ZIP.' : '📝 Actividad sin PDF adjunto.'}</p>
            <span style="color:var(--text-muted); font-size:0.86rem; display:block; margin-top:8px;">Usa los sellos de abajo o presiona Enter para despachar este expediente.</span>
          </div>
        `;
      }

      // Dock inferior de sellos físicos
      const scoreInput = document.getElementById('flow-score-input');
      scoreInput.max = maxPts;
      scoreInput.value = api().formatScore(initScore);
      document.getElementById('flow-score-max-lbl').textContent = `/ ${api().formatScore(maxPts)}`;
      document.getElementById('flow-obs-input').value = est.observaciones || '';
      document.getElementById('flow-ded-hint').textContent = `-${api().formatScore(this.deductionStep)} pts`;

      const chips = api().computeQuickChips(maxPts).slice(0, 5);
      const stampsBar = document.getElementById('flow-quick-stamps');
      stampsBar.innerHTML = chips.map((val, idx) => {
        const cls = idx === 0 ? 'rubber-btn rubber-gold' : 'rubber-btn rubber-cyan';
        const icon = idx === 0 ? '★ ' : '';
        return `<button type="button" class="${cls}" onclick="FlowDeck.stampAndDispatch(${val})">${icon}${api().formatScore(val)}</button>`;
      }).join('') + `<button type="button" class="rubber-btn rubber-red" onclick="FlowDeck.stampAndDispatch(0)">✕ NP (0)</button>`;

      // Limpiar sello gigante previo y animar entrada desde el mazo
      const giantStamp = document.getElementById('flow-giant-stamp');
      giantStamp.className = 'flow-giant-stamp';
      cardEl.classList.remove('fly-right', 'fly-left', 'card-enter');
      if (anim === 'enter' && !REDUCED_MOTION) {
        void cardEl.offsetWidth;
        cardEl.classList.add('card-enter');
      }
    },

    _renderStampMarkerHtml(s) {
      if (s.kind === 'ok') {
        return `<span class="pdf-mark pdf-mark-ok" style="left:${s.xPct}%; top:${s.yPct}%;">✓</span>`;
      }
      return `<span class="pdf-mark pdf-mark-err" style="left:${s.xPct}%; top:${s.yPct}%;">✕ -${api().formatScore(s.delta)}</span>`;
    },

    _handlePageStamp(e, stageEl, kind) {
      if (this.isDispatching || !this.deck[this.currentIndex]) return;
      const rect = stageEl.getBoundingClientRect();
      const xPct = Math.max(3, Math.min(95, ((e.clientX - rect.left) / rect.width) * 100));
      const yPct = Math.max(3, Math.min(95, ((e.clientY - rect.top) / rect.height) * 100));
      const pageIdx = parseInt(stageEl.dataset.pageIdx, 10);
      const est = this.deck[this.currentIndex];

      if (!this.stampsByStudent[est.estudiante_id]) {
        this.stampsByStudent[est.estudiante_id] = [];
      }

      const delta = kind === 'err' ? this.deductionStep : 0;
      const stampObj = { pageIdx, xPct: Number(xPct.toFixed(2)), yPct: Number(yPct.toFixed(2)), kind, delta };
      this.stampsByStudent[est.estudiante_id].push(stampObj);

      const layer = document.getElementById(`flow-stamps-layer-${pageIdx}`);
      if (layer) {
        layer.insertAdjacentHTML('beforeend', this._renderStampMarkerHtml(stampObj));
      }

      if (kind === 'ok') {
        this.totalChecks++;
        this.sound.playCheck();
      } else {
        this.totalErrors++;
        this.sound.playError();
        // Restar automáticamente del puntaje vivo
        const inp = document.getElementById('flow-score-input');
        const cur = parseFloat(inp.value);
        const nextVal = Math.max(0, Math.round(((Number.isNaN(cur) ? 0 : cur) - delta) * 100) / 100);
        inp.value = api().formatScore(nextVal);
        inp.classList.add('score-pulse-err');
        setTimeout(() => inp.classList.remove('score-pulse-err'), 280);
      }
    },

    undoLastStamp() {
      const est = this.deck[this.currentIndex];
      if (!est) return;
      const list = this.stampsByStudent[est.estudiante_id];
      if (!list || !list.length) return;
      const removed = list.pop();
      if (removed.kind === 'err') {
        const inp = document.getElementById('flow-score-input');
        const maxPts = Number(api().getFeed().tarea.puntos_maximos) || 100;
        const cur = parseFloat(inp.value) || 0;
        inp.value = api().formatScore(Math.min(maxPts, Math.round((cur + removed.delta) * 100) / 100));
      }
      const layer = document.getElementById(`flow-stamps-layer-${removed.pageIdx}`);
      if (layer && layer.lastElementChild) layer.lastElementChild.remove();
    },

    clearStamps() {
      const est = this.deck[this.currentIndex];
      if (!est) return;
      this.stampsByStudent[est.estudiante_id] = [];
      const maxPts = Number(api().getFeed().tarea.puntos_maximos) || 100;
      document.getElementById('flow-score-input').value = api().formatScore(maxPts);
      document.querySelectorAll('.flow-stamps-layer').forEach(l => { l.innerHTML = ''; });
    },

    navigate(delta) {
      if (this.isDispatching || !this.deck.length) return;
      const next = this.currentIndex + delta;
      if (next < 0 || next >= this.deck.length) return;
      this.currentIndex = next;
      this.sound.playPaperSlide();
      this._renderCurrentCard('enter');
    },

    async stampAndDispatch(overrideScore = null) {
      if (this.isDispatching || !this.deck[this.currentIndex]) return;
      this.isDispatching = true;

      const est = this.deck[this.currentIndex];
      const maxPts = Number(api().getFeed().tarea.puntos_maximos) || 100;
      const scoreInput = document.getElementById('flow-score-input');
      const obsInput = document.getElementById('flow-obs-input');

      const score = overrideScore !== null
        ? Number(overrideScore)
        : (scoreInput.value !== '' ? parseFloat(scoreInput.value) : maxPts);

      if (Number.isNaN(score) || score < 0) {
        this.isDispatching = false;
        api().showToast('Ingresa una calificación válida', 'error');
        return;
      }
      scoreInput.value = api().formatScore(score);
      const obs = obsInput.value.trim();

      // 1. Guardar calificación real en SQLite
      try {
        const res = await fetch('/api/calificar', {
          method: 'POST',
          headers: { 'Content-Type': 'application/json' },
          body: JSON.stringify({
            tarea_id: api().getTareaId(),
            estudiante_id: est.estudiante_id,
            calificacion: score,
            observaciones: obs
          })
        });
        const data = await res.json();
        if (!res.ok) throw new Error(data.error || 'Error guardando calificación');

        est.calificacion = score;
        est.observaciones = obs;
        est.estado = 'calificado';
      } catch (e) {
        this.isDispatching = false;
        api().showToast(e.message, 'error');
        return;
      }

      // 2. Actualizar racha + audio + sello físico + vuelo del expediente
      this.streak++;
      if (this.streak > this.maxStreak) this.maxStreak = this.streak;
      this.gradedInSession++;

      const ratio = maxPts > 0 ? score / maxPts : 0;
      this.sound.playStamp(this.streak, ratio);

      const giantStamp = document.getElementById('flow-giant-stamp');
      let stampLabel = `APROBADO • ${api().formatScore(score)}/${api().formatScore(maxPts)}`;
      let stampColor = '#22c55e';
      let stampCls = 'stamp-pass';
      if (score === 0) {
        stampLabel = `NO PRESENTÓ • 0`;
        stampColor = '#ef4444';
        stampCls = 'stamp-fail';
      } else if (ratio >= 0.95) {
        stampLabel = `★ EXCELENTE • ${api().formatScore(score)}`;
        stampColor = '#fbbf24';
        stampCls = 'stamp-gold';
      } else if (ratio < 0.7) {
        stampLabel = `REVISAR • ${api().formatScore(score)}`;
        stampColor = '#ef4444';
        stampCls = 'stamp-fail';
      }

      giantStamp.textContent = stampLabel;
      giantStamp.className = `flow-giant-stamp ${stampCls} slam`;
      if (this.canvas) this.canvas.triggerBurst(stampColor, ratio >= 0.9 ? 34 : 20);

      const cardEl = document.getElementById('flow-active-card');
      const delaySlam = REDUCED_MOTION ? 120 : 340;
      const delayFly = REDUCED_MOTION ? 160 : 620;

      setTimeout(() => {
        cardEl.classList.add(ratio >= 0.7 ? 'fly-right' : 'fly-left');
        this.sound.playPaperSlide();
      }, delaySlam);

      setTimeout(() => {
        if (this.onlyPending) {
          this.deck.splice(this.currentIndex, 1);
        } else {
          this.currentIndex++;
        }
        this.isDispatching = false;
        this._renderCurrentCard('enter');
      }, delayFly);
    },

    _renderVictory() {
      this.sound.playVictory();
      if (this.canvas) this.canvas.triggerVictoryConfetti();
      const elapsedSec = Math.max(1, Math.round((Date.now() - (this.sessionStartTs || Date.now())) / 1000));
      const mins = Math.floor(elapsedSec / 60);
      const secs = elapsedSec % 60;
      const avg = this.gradedInSession > 0 ? Math.round(elapsedSec / this.gradedInSession) : 0;

      document.getElementById('flow-victory-stats').innerHTML = `
        <div class="victory-stat-box"><span>Expedientes</span><strong>${this.gradedInSession}</strong></div>
        <div class="victory-stat-box"><span>Tiempo</span><strong>${mins}m ${String(secs).padStart(2, '0')}s</strong></div>
        <div class="victory-stat-box"><span>Velocidad</span><strong>${avg}s / alumno</strong></div>
        <div class="victory-stat-box"><span>Racha máx.</span><strong>🔥 x${this.maxStreak}</strong></div>
        <div class="victory-stat-box"><span>Sellos en hoja</span><strong>${this.totalChecks} ✓ / ${this.totalErrors} ✕</strong></div>
      `;
    },

    reviewAllFromVictory() {
      this.onlyPending = false;
      const filterSel = document.getElementById('flow-deck-filter');
      if (filterSel) filterSel.value = 'all';
      this._rebuildDeck(0);
      this._renderCurrentCard('enter');
    },

    _bindEvents() {
      this._onScroll = (e) => {
        const st = e.target.scrollTop;
        const delta = st - this.lastScrollTop;
        this.lastScrollTop = st;
        if (this.canvas) this.canvas.pushScrollDelta(delta);
      };
      this._onKey = (e) => {
        if (!this.active) return;
        const inField = ['INPUT', 'TEXTAREA', 'SELECT'].includes(e.target.tagName);

        if (e.key === 'Escape') {
          e.preventDefault();
          this.close();
          return;
        }
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'z' && !inField) {
          e.preventDefault();
          this.undoLastStamp();
          return;
        }
        if (e.key === 'Enter' && (e.target.id === 'flow-score-input' || e.target.id === 'flow-obs-input' || !inField)) {
          e.preventDefault();
          this.stampAndDispatch();
          return;
        }
        if (inField) return;
        if (e.key === 'ArrowRight') {
          e.preventDefault();
          this.stampAndDispatch();
        } else if (e.key === 'ArrowLeft') {
          e.preventDefault();
          this.navigate(-1);
        }
      };

      const bodyEl = document.getElementById('flow-card-body');
      if (bodyEl) bodyEl.addEventListener('scroll', this._onScroll, { passive: true });
      window.addEventListener('keydown', this._onKey);
    },

    _unbindEvents() {
      const bodyEl = document.getElementById('flow-card-body');
      if (bodyEl && this._onScroll) bodyEl.removeEventListener('scroll', this._onScroll);
      if (this._onKey) window.removeEventListener('keydown', this._onKey);
    }
  };

  window.FlowDeck = FlowDeck;
})();
