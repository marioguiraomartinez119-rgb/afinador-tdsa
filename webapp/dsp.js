/* =========================================================================
 * dsp.js — Bloques de procesado de señal del afinador (todo programado a mano)
 * Trabajo TDSA 2026-27 · Mario Guirao Martínez y Sergio Antonio Medina Campillo
 *
 *   afinParams  : parámetros (idénticos a matlab/afin_params.m)
 *   disenarFir  : paso bajo FIR por el método de ventanas (Hamming)
 *   diezmar     : filtrado antialiasing + diezmado (sólo las muestras útiles)
 *   yin         : estimación de f0 (función diferencia, normalización, umbral,
 *                 interpolación parabólica)
 *   notaCents   : nota temperada más cercana y desviación en cents
 *   estimar     : cadena completa (diezmado → YIN → nota) sobre una trama
 *   estimarAuto : elige ×4 o ×2 según lo aguda que sea la nota
 *   fft         : FFT radix-2 (para el espectro en pantalla)
 * ========================================================================= */
'use strict';

const DSP = (() => {

  // Modo graves/guitarra: D = 4, N = 1024 (60–1500 Hz). Modo flauta: D = 2, N = 2048
  // (60–2600 Hz): con D = 4 el periodo de las notas agudas es de muy pocas muestras.
  function afinParams(N = 1024, D = 4, fs = 48000, fmax = (D === 4 ? 1500 : 2600)) {
    const p = { fs, D, fsd: fs / D, N };
    p.T = N / p.fsd;
    p.L = 63; p.fc = 4250;
    p.fmin = 60; p.fmax = fmax;
    p.tauMin = Math.floor(p.fsd / p.fmax);
    p.tauMax = Math.ceil(p.fsd / p.fmin);
    p.umbral = 0.15;
    p.rmsMin = 1e-3;
    p.fA4 = 440;
    p.nIn = D > 1 ? (N - 1) * D + p.L : N;     // muestras de entrada por trama
    return p;
  }

  // ------------------------------------------------------------- filtro FIR
  // h[n] = w[n]·(2fc/fs)·sinc(2fc/fs·(n−M)),  w = Hamming,  Σh = 1
  function disenarFir(L, fc, fs) {
    const h = new Float64Array(L), M = (L - 1) / 2, wc = 2 * fc / fs;
    let s = 0;
    for (let n = 0; n < L; n++) {
      const x = wc * (n - M);
      const sinc = x === 0 ? 1 : Math.sin(Math.PI * x) / (Math.PI * x);
      const w = 0.54 - 0.46 * Math.cos(2 * Math.PI * n / (L - 1));
      h[n] = wc * sinc * w; s += h[n];
    }
    for (let n = 0; n < L; n++) h[n] /= s;
    return h;
  }

  // ---------------------------------------------------------------- diezmado
  // y[m] = Σ_k h[k]·x[(L−1) + m·D − k], m = 0..N−1, sobre las últimas nIn muestras
  // de x. Se calculan sólo las N salidas que se conservan (N·L productos).
  function diezmar(x, h, D, N) {
    const L = h.length, y = new Float64Array(N);
    if (D === 1) { for (let m = 0; m < N; m++) y[m] = x[x.length - N + m]; return y; }
    const off = x.length - ((N - 1) * D + L);
    for (let m = 0; m < N; m++) {
      let acc = 0;
      const base = off + m * D + L - 1;
      for (let k = 0; k < L; k++) acc += h[k] * x[base - k];
      y[m] = acc;
    }
    return y;
  }

  // -------------------------------------------------------------------- YIN
  function yin(x, fs, tauMin, tauMax, umbral, interpolar = true) {
    const N = x.length, W = N - tauMax;
    const d = new Float64Array(tauMax + 1), dp = new Float64Array(tauMax + 1);
    // 1) función diferencia d(τ) = Σ_j (x[j] − x[j+τ])²
    for (let tau = 1; tau <= tauMax; tau++) {
      let s = 0;
      for (let j = 0; j < W; j++) { const e = x[j] - x[j + tau]; s += e * e; }
      d[tau] = s;
    }
    // 2) normalización por la media acumulada: d'(τ) = d(τ)·τ / Σ_{k≤τ} d(k)
    dp[0] = 1; let acum = 0;
    for (let tau = 1; tau <= tauMax; tau++) { acum += d[tau]; dp[tau] = d[tau] * tau / Math.max(acum, 1e-300); }
    // 3) umbral absoluto: primer τ bajo el umbral, bajando hasta el mínimo local
    let tau = 0;
    for (let t = tauMin; t < tauMax; t++) {
      if (dp[t] < umbral) { tau = t; while (tau + 1 <= tauMax && dp[tau + 1] < dp[tau]) tau++; break; }
    }
    if (tau === 0) { tau = tauMin; for (let t = tauMin; t <= tauMax; t++) if (dp[t] < dp[tau]) tau = t; }
    // 4) interpolación parabólica sobre d(τ)
    let tauEst = tau;
    if (interpolar && tau > 1 && tau < tauMax) {
      const a = d[tau - 1], b = d[tau], c = d[tau + 1], den = a - 2 * b + c;
      if (den > 0) tauEst = tau + 0.5 * (a - c) / den;
    }
    return { f0: fs / tauEst, conf: 1 - dp[tau], tau, tauEst, dp };
  }

  // ----------------------------------------------------------- nota y cents
  const NOTAS = ['Do', 'Do#', 'Re', 'Re#', 'Mi', 'Fa', 'Fa#', 'Sol', 'Sol#', 'La', 'La#', 'Si'];
  const NOTAS_EN = ['C', 'C#', 'D', 'D#', 'E', 'F', 'F#', 'G', 'G#', 'A', 'A#', 'B'];
  function notaCents(f0, fA4 = 440) {
    const midi = Math.round(69 + 12 * Math.log2(f0 / fA4));
    const fref = fA4 * Math.pow(2, (midi - 69) / 12);
    const oct = Math.floor(midi / 12) - 1, i = ((midi % 12) + 12) % 12;
    return { midi, fref, cents: 1200 * Math.log2(f0 / fref), nombre: NOTAS[i] + oct, nombreEn: NOTAS_EN[i] + oct };
  }

  // Afinador completo sobre las últimas muestras de la señal
  function estimar(x, p, h) {
    const y = diezmar(x, h, p.D, p.N);
    let e = 0; for (const v of y) e += v * v;
    const rms = Math.sqrt(e / y.length);
    if (rms < p.rmsMin) return { silencio: true, rms };
    const r = yin(y, p.fsd, p.tauMin, p.tauMax, p.umbral);
    return { ...r, ...notaCents(r.f0, p.fA4), rms, silencio: false };
  }

  // Modo automático: primero se analiza a 12 kHz (×4, barato). Si la nota sale
  // aguda (≥ fCambio) o dudosa, se repite a 24 kHz (×2), que tiene resolución
  // suficiente hasta 2,6 kHz. pG debe admitir hasta 2,6 kHz (τmin = 4) para que
  // una nota aguda no se confunda con su octava de abajo.
  function estimarAuto(x, pG, pF, h, fCambio = 1000) {
    const r = estimar(x, pG, h);
    if (r.silencio || (r.conf >= 0.5 && r.f0 < fCambio)) return { ...r, p: pG, modo: 'auto → ×' + pG.D };
    return { ...estimar(x, pF, h), p: pF, modo: 'auto → ×' + pF.D };
  }

  // ------------------------------------------------------------------- FFT
  function fft(re, im) {
    const N = re.length;
    for (let i = 1, j = 0; i < N; i++) {
      let bit = N >> 1; for (; j & bit; bit >>= 1) j ^= bit; j ^= bit;
      if (i < j) { let t = re[i]; re[i] = re[j]; re[j] = t; t = im[i]; im[i] = im[j]; im[j] = t; }
    }
    for (let len = 2; len <= N; len <<= 1) {
      const ang = -2 * Math.PI / len, wr = Math.cos(ang), wi = Math.sin(ang), half = len >> 1;
      for (let i = 0; i < N; i += len) {
        let cr = 1, ci = 0;
        for (let j = 0; j < half; j++) {
          const a = i + j, b = a + half;
          const tr = re[b] * cr - im[b] * ci, ti = re[b] * ci + im[b] * cr;
          re[b] = re[a] - tr; im[b] = im[a] - ti; re[a] += tr; im[a] += ti;
          const n = cr * wr - ci * wi; ci = cr * wi + ci * wr; cr = n;
        }
      }
    }
  }

  // ------------------------------------------------- señales de prueba
  function rngParkMiller(semilla = 12345) {
    let s = semilla;
    return () => (s = (16807 * s) % 2147483647) / 2147483647;
  }
  // Cuerda pulsada sintética + micrófono de móvil (paso alto de 2º orden a 150 Hz) + ruido
  function sintetizarCuerda(f0, dur, snrDb, semilla = 1, fs = 48000, B = 1e-4) {
    const u = rngParkMiller(semilla), N = Math.round(dur * fs), x = new Float64Array(N);
    const K = Math.floor(Math.min(8000, fs / 2 * 0.9) / f0);
    for (let k = 1; k <= K; k++) {
      const fk = k * f0 * Math.sqrt(1 + B * k * k);
      if (fk > 0.45 * fs) break;
      const ak = Math.abs(Math.sin(Math.PI * k * 0.18)) / k, tau = 1.2 / (1 + 0.6 * (k - 1)), ph = 2 * Math.PI * u();
      for (let n = 0; n < N; n++) { const t = n / fs; x[n] += ak * Math.exp(-t / tau) * Math.sin(2 * Math.PI * fk * t + ph); }
    }
    // Paso alto Butterworth de 2º orden por transformación bilineal (biquad)
    const K2 = Math.tan(Math.PI * 150 / fs), q = Math.SQRT1_2, nrm = 1 / (1 + K2 / q + K2 * K2);
    const b0 = nrm, b1 = -2 * nrm, b2 = nrm, a1 = 2 * (K2 * K2 - 1) * nrm, a2 = (1 - K2 / q + K2 * K2) * nrm;
    let x1 = 0, x2 = 0, y1 = 0, y2 = 0, mx = 0;
    for (let n = 0; n < N; n++) {
      const xn = x[n] * Math.min(1, n / (0.005 * fs));
      const yn = b0 * xn + b1 * x1 + b2 * x2 - a1 * y1 - a2 * y2;
      x2 = x1; x1 = xn; y2 = y1; y1 = yn; x[n] = yn; mx = Math.max(mx, Math.abs(yn));
    }
    let Ps = 0; const Nact = Math.min(N, Math.round(0.6 * fs));
    for (let n = 0; n < N; n++) { x[n] *= 0.5 / mx; if (n < Nact) Ps += x[n] * x[n]; }
    Ps /= Nact;
    const sigma = Math.sqrt(Ps * Math.pow(10, -snrDb / 10));
    for (let n = 0; n < N; n += 2) {                       // Box-Muller
      const r = Math.sqrt(-2 * Math.log(u() + 1e-300)), th = 2 * Math.PI * u();
      x[n] += sigma * r * Math.cos(th); if (n + 1 < N) x[n + 1] += sigma * r * Math.sin(th);
    }
    return x;
  }
  // Flauta sintética: fundamental fuerte, armónicos débiles, ataque de 40 ms,
  // ruido de soplido y ruido de fondo con la SNR pedida.
  function sintetizarFlauta(f0, dur, snrDb, semilla = 1, fs = 48000) {
    const u = rngParkMiller(semilla), N = Math.round(dur * fs), x = new Float64Array(N);
    const amp = [1, 0.3, 0.12, 0.05], ph = amp.map(() => 2 * Math.PI * u());
    let Ps = 0;
    for (let n = 0; n < N; n++) {
      const t = n / fs, env = Math.min(1, t / 0.04);
      let v = 0; amp.forEach((a, k) => { v += a * Math.sin(2 * Math.PI * (k + 1) * f0 * t + ph[k]); });
      x[n] = 0.4 * env * v + 0.02 * env * (u() - 0.5);   // tono + soplido
      Ps += x[n] * x[n];
    }
    Ps /= N;
    const sigma = Math.sqrt(Ps * Math.pow(10, -snrDb / 10));
    for (let n = 0; n < N; n += 2) {
      const r = Math.sqrt(-2 * Math.log(u() + 1e-300)), th = 2 * Math.PI * u();
      x[n] += sigma * r * Math.cos(th); if (n + 1 < N) x[n + 1] += sigma * r * Math.sin(th);
    }
    return x;
  }
  // Vector de prueba determinista para validar frente a MATLAB (validar_bloques.m)
  function vectorPrueba(N, fs = 48000) {
    const u = rngParkMiller(12345), x = new Float64Array(N);
    for (let n = 0; n < N; n++)
      x[n] = Math.sin(2 * Math.PI * 110 * n / fs) + 0.6 * Math.sin(2 * Math.PI * 220 * n / fs + 0.5) +
             0.3 * Math.sin(2 * Math.PI * 7000 * n / fs) + 0.1 * (u() - 0.5);
    return x;
  }

  return { afinParams, disenarFir, diezmar, yin, notaCents, estimar, estimarAuto, fft, sintetizarCuerda, sintetizarFlauta, vectorPrueba, rngParkMiller };
})();
