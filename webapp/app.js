/* =========================================================================
 * app.js — interfaz del afinador (Web Audio API + bloques de dsp.js)
 * Trabajo TDSA 2026-27 · Mario Guirao Martínez y Sergio Antonio Medina Campillo
 *
 * Aquí no hay procesado de señal propiamente dicho (está todo en dsp.js):
 * captura del micrófono, presentación (aguja, estroboscopio, espectro, d'(τ)),
 * afinación cuerda a cuerda, generador de tonos, medidas y banco de pruebas.
 * ========================================================================= */
'use strict';

const $ = id => document.getElementById(id);
const midiAHz = (m, fA4) => fA4 * Math.pow(2, (m - 69) / 12);
const NOMBRES = ['Do', 'Do#', 'Re', 'Re#', 'Mi', 'Fa', 'Fa#', 'Sol', 'Sol#', 'La', 'La#', 'Si'];
const nombreMidi = m => NOMBRES[m % 12] + (Math.floor(m / 12) - 1);

// Cuerdas al aire (número MIDI): guitarra Mi2 La2 Re3 Sol3 Si3 Mi4; ukelele Sol4 Do4 Mi4 La4
const INSTRUMENTOS = {
  cromatico: [],
  guitarra: [40, 45, 50, 55, 59, 64],
  ukelele: [67, 60, 64, 69],
};
// Notas del banco de pruebas
const CUERDAS = [['Mi2', 82.41], ['La2', 110.00], ['Re3', 146.83], ['Sol3', 196.00], ['Si3', 246.94], ['Mi4', 329.63]];
const FLAUTA = [['Do5', 523.25], ['La5', 880.00], ['Do6', 1046.50], ['Sol6', 1567.98], ['Re7', 2349.32]];   // flauta dulce soprano
const NOTAS_PRUEBA = [...CUERDAS.map(c => [...c, 'guitarra']), ...FLAUTA.map(c => [...c, 'flauta'])];

let ctx = null, mic = null, buf = null, len = 0, wakeLock = null;
let historial = [], invalidas = 0;      // suavizado: mediana de las 5 últimas estimaciones
let ultimo = null;                      // última estimación mostrada (para el estroboscopio)
let medida = null; const medidas = [], crudos = [];

// --------------------------------------------------------- configuración
// La trama dura siempre 85 ms (o 171 ms) sea cual sea el diezmado: N = 4096·k/D.
// En modo automático la etapa ×4 admite hasta 2,6 kHz (τmin = 4) para que una
// nota aguda no se confunda con su octava de abajo; si sale > 1 kHz se pasa a ×2.
function cfg(fs) {
  const k = +$('selN').value, fA4 = +$('fA4').value || 440, m = $('selD').value;
  const mk = (D, fmax) => Object.assign(DSP.afinParams(4096 * k / D, D, fs, fmax), { fA4 });
  if (m === 'auto') return { modo: m, pG: mk(4, 2600), pF: mk(2, 2600) };
  return { modo: m, p: mk(+m) };
}
const firCache = new Map();
function fir(p) {
  const k = p.L + ':' + p.fc + ':' + p.fs;
  if (!firCache.has(k)) firCache.set(k, DSP.disenarFir(p.L, p.fc, p.fs));
  return firCache.get(k);
}
function analizar(x, c) {
  if (c.modo === 'auto') return DSP.estimarAuto(x, c.pG, c.pF, fir(c.pG));
  return { ...DSP.estimar(x, c.p, fir(c.p)), p: c.p, modo: c.p.D > 1 ? '×' + c.p.D : '48 kHz' };
}

// --------------------------------------------- objetivo: nota o cuerda
function rellenarObjetivo() {
  const cu = INSTRUMENTOS[$('selInstr').value];
  $('lblObj').hidden = !cu.length;
  $('selObj').innerHTML = '<option value="auto">La más cercana</option>' +
    cu.map((m, i) => `<option value="${i}">${i + 1}.ª · ${nombreMidi(m)}</option>`).join('');
  const lista = cu.length ? cu.map(nombreMidi) : CUERDAS.map(c => c[0]);
  $('cuerdas').innerHTML = cu.length ? lista.map(n => `<span data-n="${n}">${n}</span>`).join('') : '';
  historial = [];
}
$('selInstr').onchange = rellenarObjetivo;
$('selObj').onchange = () => { historial = []; };
rellenarObjetivo();

// Devuelve la referencia con la que se compara f: la nota temperada más
// cercana (cromático) o la cuerda elegida / más cercana del instrumento.
function objetivo(f, fA4) {
  const cu = INSTRUMENTOS[$('selInstr').value];
  if (!cu.length) return { ...DSP.notaCents(f, fA4), cuerda: false };
  const o = $('selObj').value;
  const m = o === 'auto'
    ? cu.reduce((a, b) => Math.abs(Math.log2(f / midiAHz(b, fA4))) < Math.abs(Math.log2(f / midiAHz(a, fA4))) ? b : a)
    : cu[+o];
  const fref = midiAHz(m, fA4), n = DSP.notaCents(fref, fA4);
  return { nombre: nombreMidi(m), nombreEn: n.nombreEn, fref, cents: 1200 * Math.log2(f / fref), cuerda: true };
}

// ------------------------------------------------------------ aguja
// Arco de −50 a +50 cents; la aguja se mueve suavemente hacia el último valor
// (sólo es la animación de la pantalla: el valor medido no se suaviza aquí).
const gc = $('gauge').getContext('2d');
let agujaObj = null, agujaPos = 0;
function dibujarAguja(cents) { agujaObj = cents; }
function pintarAguja() {
  const W = 900, H = 540, cx = W / 2, cy = 505, R = 390;
  const ang = c => (c / 50) * (Math.PI / 2) * 0.9;              // ángulo desde la vertical
  const arco = (c1, c2, r) => { gc.beginPath(); gc.arc(cx, cy, r, ang(c1) - Math.PI / 2, ang(c2) - Math.PI / 2); };
  const P = (c, r) => [cx + r * Math.sin(ang(c)), cy - r * Math.cos(ang(c))];
  if (agujaObj !== null) agujaPos += (Math.max(-50, Math.min(50, agujaObj)) - agujaPos) * 0.25;
  gc.clearRect(0, 0, W, H);
  gc.lineCap = 'round';
  gc.lineWidth = 30; gc.strokeStyle = 'rgba(255,255,255,0.06)'; arco(-50, 50, R); gc.stroke();
  gc.strokeStyle = 'rgba(251,191,36,0.22)'; arco(-15, 15, R); gc.stroke();
  gc.strokeStyle = 'rgba(52,211,153,0.55)'; arco(-5, 5, R); gc.stroke();
  gc.lineCap = 'butt';
  for (let c = -50; c <= 50; c += 5) {
    const mayor = c % 25 === 0, [x1, y1] = P(c, R - 30), [x2, y2] = P(c, R - (mayor ? 62 : 44));
    gc.lineWidth = mayor ? 4 : 2; gc.strokeStyle = mayor ? 'rgba(232,238,247,0.7)' : 'rgba(232,238,247,0.25)';
    gc.beginPath(); gc.moveTo(x1, y1); gc.lineTo(x2, y2); gc.stroke();
  }
  gc.font = '600 26px -apple-system, system-ui, sans-serif'; gc.fillStyle = '#8a98ad'; gc.textAlign = 'center'; gc.textBaseline = 'middle';
  for (const c of [-50, -25, 0, 25, 50]) { const [x, y] = P(c, R + 44); gc.fillText(c > 0 ? '+' + c : c === 0 ? '0' : '−' + -c, x, y); }
  gc.font = '22px -apple-system, system-ui, sans-serif'; gc.fillStyle = 'rgba(138,152,173,0.7)';
  gc.fillText('grave', cx - R + 40, cy + 18); gc.fillText('aguda', cx + R - 40, cy + 18);
  if (agujaObj === null) return;
  const a = Math.abs(agujaPos), col = a <= 5 ? '#34d399' : a <= 15 ? '#fbbf24' : '#f87171';
  gc.lineCap = 'round'; gc.lineWidth = 30; gc.strokeStyle = col; gc.globalAlpha = 0.35;
  arco(Math.min(0, agujaPos), Math.max(0, agujaPos) + 0.01, R); gc.stroke(); gc.globalAlpha = 1;
  const [xa, ya] = P(agujaPos, R - 92), [xb, yb] = P(agujaPos, R + 16);
  gc.shadowColor = col; gc.shadowBlur = 24; gc.strokeStyle = col; gc.lineWidth = 10;
  gc.beginPath(); gc.moveTo(xa, ya); gc.lineTo(xb, yb); gc.stroke();
  const [xc, yc] = P(agujaPos, R); gc.fillStyle = col; gc.beginPath(); gc.arc(xc, yc, 17, 0, 2 * Math.PI); gc.fill();
  gc.shadowBlur = 0; gc.fillStyle = '#0b1220'; gc.beginPath(); gc.arc(xc, yc, 7, 0, 2 * Math.PI); gc.fill();
}

// ------------------------------------------------------ estroboscopio
// Las franjas avanzan (f0 − fref) franjas por segundo: es la frecuencia de batido
// entre la nota y la referencia, como en los afinadores estroboscópicos de disco.
const stc = $('strobe').getContext('2d');
let fase = 0, tPrev = performance.now();
function animarStrobe(t) {
  const dt = Math.min(0.1, (t - tPrev) / 1000); tPrev = t;
  const W = 920, H = 72, P = 56;                                 // P = anchura de un periodo de franjas (px)
  const activo = ultimo && t - ultimo.t < 500;
  if (activo) fase += Math.max(-8, Math.min(8, ultimo.f - ultimo.fref)) * P * dt;
  stc.fillStyle = '#0f1729'; stc.fillRect(0, 0, W, H);
  const enTono = activo && Math.abs(1200 * Math.log2(ultimo.f / ultimo.fref)) <= 3;
  stc.fillStyle = !activo ? 'rgba(255,255,255,0.08)' : enTono ? '#34d399' : '#fbbf24';
  const x0 = ((fase % P) + P) % P - P;
  for (let x = x0; x < W; x += P) stc.fillRect(x, 12, P / 2, H - 24);
  const g = stc.createLinearGradient(0, 0, W, 0);                // bordes difuminados
  g.addColorStop(0, '#0f1729'); g.addColorStop(0.12, 'rgba(15,23,41,0)'); g.addColorStop(0.88, 'rgba(15,23,41,0)'); g.addColorStop(1, '#0f1729');
  stc.fillStyle = g; stc.fillRect(0, 0, W, H);
  pintarAguja();
  requestAnimationFrame(animarStrobe);
}
requestAnimationFrame(animarStrobe);

// ------------------------------------------------------- presentación
function mostrar(r, ms, x, fs) {
  const p = r.p;
  $('cadena').innerHTML = cadenaTexto(p, r, ms);
  if (r.silencio || r.conf < 0.5) {
    $('estado').textContent = r.silencio ? `silencio (rms ${r.rms.toExponential(1)})` : `sin tono claro (confianza ${r.conf.toFixed(2)})`;
    if (++invalidas >= 3) historial = [];                        // tras ~130 ms sin nota, se olvida la anterior
    if (!r.silencio) dibujarDp(r);
    return;
  }
  invalidas = 0;
  historial.push(r.f0); if (historial.length > 5) historial.shift();
  const f = [...historial].sort((a, b) => a - b)[Math.floor(historial.length / 2)];  // mediana de 5
  const o = objetivo(f, p.fA4);
  $('nota').textContent = o.nombre;
  $('notaEn').textContent = o.nombreEn;
  const afinada = Math.abs(o.cents) <= 5;
  $('nota').style.color = afinada ? 'var(--ok)' : 'var(--ink)';
  $('tuner').classList.toggle('afinada', afinada);
  $('cents').textContent = `${o.cents >= 0 ? '+' : '−'}${Math.abs(o.cents).toFixed(1)} cents`;
  $('consejo').textContent = afinada ? '✓ Afinada' : o.cuerda ? (o.cents < 0 ? '↑ Tensa la cuerda (está grave)' : '↓ Afloja la cuerda (está aguda)')
                                                  : (o.cents < 0 ? 'Un poco grave' : 'Un poco aguda');
  $('consejo').style.color = afinada ? 'var(--ok)' : 'var(--warn)';
  $('hz').textContent = `${f.toFixed(2)} Hz (referencia ${o.fref.toFixed(2)} Hz)`;
  dibujarAguja(o.cents);
  document.querySelectorAll('#cuerdas span').forEach(s => s.classList.toggle('on', s.dataset.n === o.nombre));
  ultimo = { f, fref: o.fref, t: performance.now() };
  $('estado').textContent = `${r.modo} · confianza ${r.conf.toFixed(2)} · τ* = ${r.tauEst.toFixed(2)} muestras a ${p.fsd} Hz · proceso ${ms.toFixed(2)} ms`;
  espectro(f, x, fs);
  dibujarDp(r);
}

// Resumen de la cadena con los valores de la trama actual (para explicarla en clase)
function cadenaTexto(p, r, ms) {
  const mult = p.D > 1 ? p.N * p.L + p.N * p.tauMax : p.N * p.tauMax;
  return `micrófono → ${p.fs} Hz, float32, bloques de 2048 muestras (${(2048 / p.fs * 1000).toFixed(1)} ms)<br>` +
    `→ FIR paso bajo L = ${p.L}, fc = ${p.fc} Hz → diezmado ×${p.D} → f<sub>s</sub>' = ${p.fsd} Hz, trama N = ${p.N} (${(p.T * 1000).toFixed(1)} ms)<br>` +
    `→ YIN τ ∈ [${p.tauMin}, ${p.tauMax}] (${(p.fsd / p.tauMax).toFixed(0)}–${(p.fsd / p.tauMin).toFixed(0)} Hz), umbral ${p.umbral} → interpolación parabólica` +
    (r.silencio ? '' : ` → τ* = ${r.tauEst.toFixed(3)} → f0 = ${(p.fsd / r.tauEst).toFixed(2)} Hz`) +
    `<br>coste ≈ ${(mult / 1000).toFixed(0)} k multiplicaciones por trama · ${ms.toFixed(2)} ms en este dispositivo`;
}

// --------------------------------------------------------------- micrófono
async function arrancar() {
  ctx = ctx || new (window.AudioContext || window.webkitAudioContext)();
  await ctx.resume();
  const stream = await navigator.mediaDevices.getUserMedia({
    audio: { echoCancellation: false, noiseSuppression: false, autoGainControl: false, channelCount: 1 } });
  const src = ctx.createMediaStreamSource(stream);
  const proc = ctx.createScriptProcessor(2048, 1, 1);          // una estimación cada 2048 muestras (~43 ms)
  buf = new Float32Array(ctx.sampleRate); len = 0;             // último segundo de audio
  proc.onaudioprocess = e => {
    const x = e.inputBuffer.getChannelData(0);
    buf.copyWithin(0, x.length); buf.set(x, buf.length - x.length); len = Math.min(buf.length, len + x.length);
    const c = cfg(ctx.sampleRate);
    if (len < Math.max(c.p ? c.p.nIn : 0, c.pF ? c.pF.nIn : 0, c.pG ? c.pG.nIn : 0)) return;
    const t0 = performance.now();
    const r = analizar(buf, c);
    const ms = performance.now() - t0;
    mostrar(r, ms, buf, ctx.sampleRate);
    if (medida) registrar(r, ms);
  };
  src.connect(proc); proc.connect(ctx.destination);
  mic = { stream, src, proc };
  try { wakeLock = await navigator.wakeLock?.request('screen'); } catch (_) { /* no disponible */ }
  $('btnMic').textContent = 'Parar'; $('btnMic').classList.add('on');
}
function parar() {
  if (!mic) return;
  mic.proc.disconnect(); mic.src.disconnect(); mic.stream.getTracks().forEach(t => t.stop()); mic = null;
  wakeLock?.release?.(); wakeLock = null;
  $('btnMic').textContent = 'Activar micrófono'; $('btnMic').classList.remove('on');
}
$('btnMic').onclick = () => mic ? parar() : arrancar().catch(e =>
  alert('No se pudo abrir el micrófono: ' + e.message + '\n(La página debe servirse por HTTPS o desde localhost.)'));

// -------------------------------------------- espectro (FFT propia de dsp.js)
const sc = $('spec'), sg = sc.getContext('2d');
function espectro(f0, x, fs) {
  const NF = 4096, re = new Float64Array(NF), im = new Float64Array(NF);
  for (let n = 0; n < NF; n++) re[n] = x[x.length - NF + n] * (0.5 - 0.5 * Math.cos(2 * Math.PI * n / (NF - 1)));
  DSP.fft(re, im);
  const fMax = f0 > 700 ? 4000 : 1500;
  const W = sc.width, H = sc.height, kmax = Math.round(fMax / fs * NF);
  sg.fillStyle = '#0f1729'; sg.fillRect(0, 0, W, H);
  sg.strokeStyle = 'rgba(91,140,255,0.35)'; sg.lineWidth = 1; sg.setLineDash([4, 5]);
  for (let k = 1; f0 * k < fMax; k++) { const x = f0 * k / fMax * W; sg.beginPath(); sg.moveTo(x, 0); sg.lineTo(x, H); sg.stroke(); }
  sg.setLineDash([]);
  const mag = []; let mx = -1e9;
  for (let k = 0; k <= kmax; k++) { const v = 10 * Math.log10(re[k] * re[k] + im[k] * im[k] + 1e-12); mag.push(v); mx = Math.max(mx, v); }
  const yv = v => 8 + (H - 30) * Math.min(1, (mx - v) / 70);
  sg.beginPath(); mag.forEach((v, k) => { const x = k / kmax * W; k ? sg.lineTo(x, yv(v)) : sg.moveTo(x, yv(v)); });
  sg.strokeStyle = '#34d399'; sg.lineWidth = 2; sg.stroke();
  sg.lineTo(W, H); sg.lineTo(0, H); sg.closePath();
  const gr = sg.createLinearGradient(0, 0, 0, H); gr.addColorStop(0, 'rgba(52,211,153,0.35)'); gr.addColorStop(1, 'rgba(52,211,153,0)');
  sg.fillStyle = gr; sg.fill();
  sg.fillStyle = '#8a98ad'; sg.font = '13px system-ui';
  for (let f = 0; f <= fMax; f += fMax / 5) sg.fillText(f + ' Hz', Math.min(W - 50, f / fMax * W + 3), H - 4);
  $('specNota').textContent = `Espectro de la entrada, 0–${fMax / 1000} kHz (FFT propia de 4096 puntos con ventana de Hann, 70 dB de margen); las líneas verticales marcan los múltiplos de la f0 estimada.`;
}

// ------------------------------------------------ d'(τ) de la trama actual
function dibujarDp(r) {
  const cv = $('dpc'), g = cv.getContext('2d'), W = cv.width, H = cv.height, p = r.p, dp = r.dp;
  const x0 = 40, y0 = 10, w = W - 50, h = H - 34, yMax = 1.6;
  const X = t => x0 + t / p.tauMax * w, Y = v => y0 + h * (1 - Math.min(v, yMax) / yMax);
  g.fillStyle = '#0f1729'; g.fillRect(0, 0, W, H);
  g.fillStyle = 'rgba(255,255,255,0.05)'; g.fillRect(x0, y0, X(p.tauMin) - x0, h);           // fuera del rango de búsqueda
  g.strokeStyle = 'rgba(255,255,255,0.1)'; g.lineWidth = 1; g.strokeRect(x0, y0, w, h);
  g.fillStyle = '#8a98ad'; g.font = '13px system-ui'; g.textAlign = 'right';
  for (const v of [0, 0.5, 1, 1.5]) g.fillText(v.toFixed(1), x0 - 4, Y(v) + 4);
  g.textAlign = 'center';
  const paso = p.tauMax > 300 ? 100 : 50;
  for (let t = 0; t <= p.tauMax; t += paso) g.fillText(t, X(t), H - 10);
  g.textAlign = 'right'; g.fillText("τ (muestras a " + p.fsd + " Hz)", x0 + w - 6, y0 + 16); g.fillText("d'(τ)", x0 + w - 6, y0 + 32);
  g.strokeStyle = '#f87171'; g.setLineDash([5, 4]); g.beginPath(); g.moveTo(x0, Y(p.umbral)); g.lineTo(x0 + w, Y(p.umbral)); g.stroke(); g.setLineDash([]);
  g.strokeStyle = '#5b8cff'; g.lineWidth = 2; g.beginPath();
  for (let t = 0; t <= p.tauMax; t++) { t ? g.lineTo(X(t), Y(dp[t])) : g.moveTo(X(t), Y(dp[t])); }
  g.stroke();
  if (r.conf >= 0.5) {
    g.fillStyle = '#fbbf24'; g.beginPath(); g.arc(X(r.tauEst), Y(dp[r.tau]), 6, 0, 2 * Math.PI); g.fill();
    const txt = `τ* = ${r.tauEst.toFixed(2)} → f0 = ${(p.fsd / r.tauEst).toFixed(2)} Hz`, tw = g.measureText(txt).width;
    const tx = Math.min(X(r.tauEst) + 10, W - tw - 14), ty = Y(0.45);
    g.fillStyle = 'rgba(15,23,41,0.9)'; g.fillRect(tx - 3, ty - 13, tw + 6, 18);
    g.fillStyle = '#fbbf24'; g.textAlign = 'left'; g.fillText(txt, tx, ty);
  }
}

// ------------------------------------------------------ generador de tonos
let gen = null;
$('genNota').innerHTML = Array.from({ length: 59 }, (_, i) => 40 + i)
  .map(m => `<option value="${m}" ${m === 69 ? 'selected' : ''}>${nombreMidi(m)} (${midiAHz(m, 440).toFixed(2)} Hz)</option>`).join('');
function fGen() {
  const hz = parseFloat($('genHz').value);
  if (hz > 0) return hz;
  return midiAHz(+$('genNota').value, +$('fA4').value || 440) * Math.pow(2, (+$('genCents').value || 0) / 1200);
}
function actualizarGen() {
  const f = fGen();
  $('genOut').textContent = `f = ${f.toFixed(3)} Hz` + (gen ? ' · sonando' : '');
  if (gen) { gen.osc.frequency.setValueAtTime(f, ctx.currentTime); gen.osc.type = $('genForma').value; gen.g.gain.setTargetAtTime(+$('genVol').value, ctx.currentTime, 0.02); }
}
['genNota', 'genCents', 'genHz', 'genForma', 'genVol', 'fA4'].forEach(id => $(id).addEventListener('input', actualizarGen));
$('btnGen').onclick = async () => {
  if (gen) { gen.g.gain.setTargetAtTime(0, ctx.currentTime, 0.02); const o = gen.osc; setTimeout(() => o.stop(), 150); gen = null;
             $('btnGen').textContent = '▶ Tocar'; $('btnGen').classList.remove('on'); actualizarGen(); return; }
  ctx = ctx || new (window.AudioContext || window.webkitAudioContext)();
  await ctx.resume();
  const osc = ctx.createOscillator(), g = ctx.createGain();
  osc.type = $('genForma').value; osc.frequency.value = fGen(); g.gain.value = 0;
  osc.connect(g); g.connect(ctx.destination); osc.start();
  gen = { osc, g }; $('btnGen').textContent = '■ Parar'; $('btnGen').classList.add('on');
  $('medRef').value = fGen().toFixed(3);                       // la medida usará esta frecuencia como referencia
  actualizarGen();
};
actualizarGen();

// ---------------------------------------------------------------- medidas
const media = v => v.reduce((s, x) => s + x, 0) / v.length;
const desv = v => { const m = media(v); return Math.sqrt(v.reduce((s, x) => s + (x - m) ** 2, 0) / Math.max(1, v.length - 1)); };
const fmt = (v, d = 2) => Number.isFinite(v) ? v.toFixed(d) : '—';
$('btnMedir').onclick = () => {
  if (!mic) { alert('Activa primero el micrófono.'); return; }
  medida = { t0: performance.now(), dur: +$('medDur').value, fref: parseFloat($('medRef').value) || 0,
             fA4: +$('fA4').value || 440, etiq: $('medEtiq').value || '(sin etiqueta)', datos: [] };
  $('btnMedir').disabled = true;
};
function registrar(r, ms) {
  const t = (performance.now() - medida.t0) / 1000, ok = !r.silencio && r.conf >= 0.5;
  const fref = medida.fref || (ok ? DSP.notaCents(r.f0, medida.fA4).fref : NaN);
  medida.datos.push({ t, f0: ok ? r.f0 : NaN, conf: r.silencio ? 0 : r.conf, err: ok ? 1200 * Math.log2(r.f0 / fref) : NaN, ms, modo: r.modo });
  $('medEstado').textContent = `midiendo… ${t.toFixed(1)} / ${medida.dur} s · ${medida.datos.length} tramas`;
  if (t >= medida.dur) cerrarMedida();
}
function cerrarMedida() {
  const d = medida.datos, val = d.filter(x => Number.isFinite(x.err));
  const finos = val.map(x => x.err).filter(e => Math.abs(e) <= 50), abs = finos.map(Math.abs).sort((a, b) => a - b);
  const fila = { id: medidas.length + 1, etiq: medida.etiq, fref: medida.fref ? medida.fref.toFixed(3) : 'nota',
    tramas: d.length, validas: 100 * val.length / d.length, gruesos: val.length ? 100 * (val.length - finos.length) / val.length : NaN,
    media: media(finos), sd: desv(finos), mediana: abs[abs.length >> 1], max: abs[abs.length - 1],
    f0: media(val.map(x => x.f0)), ms: media(d.map(x => x.ms)) };
  medidas.push(fila);
  d.forEach(x => crudos.push([fila.id, fila.etiq, x.t, x.f0, x.conf, x.err, x.ms, x.modo, medida.fref || '']));
  $('medTabla').innerHTML = '<table><tr><th>#</th><th style="text-align:left">Etiqueta</th><th>f ref (Hz)</th><th>tramas</th><th>válidas</th><th>gruesos</th>' +
    '<th>f0 media (Hz)</th><th>error medio (c)</th><th>desv. típ. (c)</th><th>|err| mediana</th><th>|err| máx.</th><th>t proc. (ms)</th></tr>' +
    medidas.map(m => `<tr><td>${m.id}</td><td style="text-align:left">${m.etiq}</td><td>${m.fref}</td><td>${m.tramas}</td><td>${fmt(m.validas, 0)} %</td>` +
      `<td>${fmt(m.gruesos, 0)} %</td><td>${fmt(m.f0, 3)}</td><td>${fmt(m.media)}</td><td>${fmt(m.sd)}</td><td>${fmt(m.mediana)}</td><td>${fmt(m.max)}</td><td>${fmt(m.ms)}</td></tr>`).join('') + '</table>';
  $('medEstado').textContent = `Medida ${fila.id} terminada: error medio ${fmt(fila.media)} c, desviación típica ${fmt(fila.sd)} c.`;
  $('btnMedir').disabled = false; medida = null;
}
// CSV con separador «;» y coma decimal (se abre directamente en Excel en español)
function descargarCsv(nombre, filas) {
  const txt = filas.map(f => f.map(v => typeof v === 'number' ? (Number.isFinite(v) ? String(v).replace('.', ',') : '') : String(v).replace(/;/g, ',')).join(';')).join('\r\n');
  const a = document.createElement('a');
  a.href = URL.createObjectURL(new Blob(['﻿' + txt], { type: 'text/csv' }));
  a.download = nombre; a.click();
}
$('btnCsv').onclick = () => {
  if (!crudos.length) { alert('Todavía no hay medidas.'); return; }
  descargarCsv('medidas_afinador.csv', [['medida', 'etiqueta', 't_s', 'f0_Hz', 'confianza', 'error_cents', 't_proceso_ms', 'modo', 'f_ref_Hz'], ...crudos]);
};

// --------------------------------------------------------- banco de pruebas
$('selCuerda').innerHTML = NOTAS_PRUEBA.map((c, i) =>
  `<option value="${i}" ${i === 1 ? 'selected' : ''}>${c[2]} ${c[0]} (${c[1]} Hz)</option>`).join('');
function probar(fv, snr, semilla, c, tipo = 'guitarra') {
  const fs = (c.p || c.pG).fs;
  const x = tipo === 'flauta' ? DSP.sintetizarFlauta(fv, 0.4, snr, semilla, fs) : DSP.sintetizarCuerda(fv, 0.4, snr, semilla, fs);
  const seg = x.subarray(0, Math.round(0.35 * fs));            // se analizan las últimas muestras hasta t = 0,35 s
  const t0 = performance.now();
  const r = analizar(seg, c);
  return { r, ms: performance.now() - t0, err: 1200 * Math.log2(r.f0 / fv), x };
}
$('btnPrueba').onclick = () => {
  const c = cfg(48000), [nom, f, tipo] = NOTAS_PRUEBA[+$('selCuerda').value], fv = f * Math.pow(2, +$('desaf').value / 1200);
  const { r, ms, err, x } = probar(fv, +$('snr').value, 7, c, tipo);
  const fmax = c.p ? c.p.fmax : 2600;
  const aviso = fv > fmax ? ` <b style="color:var(--bad)">(por encima de ${fmax} Hz: usa el modo automático o flauta)</b>` : '';
  $('pruebaOut').innerHTML = `<p class="kv">Real: ${tipo} ${nom} ${fv.toFixed(3)} Hz → estimada ${r.f0.toFixed(3)} Hz = <b>${r.nombre} ${r.cents >= 0 ? '+' : ''}${r.cents.toFixed(1)} c</b> · error ${err.toFixed(2)} c · confianza ${r.conf.toFixed(2)} · ${r.modo} · ${ms.toFixed(2)} ms${aviso}</p>`;
  historial = []; mostrar(r, ms, x.subarray(0, Math.round(0.35 * 48000)), 48000);   // se ve también en el afinador
};
$('btnBarrido').onclick = () => {
  const filas = [], snr = +$('snr').value, fs = 48000;
  const fija = (N, D, fmax) => ({ modo: 'fija', p: Object.assign(DSP.afinParams(N, D, fs, fmax), { fA4: 440 }) });
  const auto = { modo: 'auto', pG: Object.assign(DSP.afinParams(1024, 4, fs, 2600), { fA4: 440 }), pF: Object.assign(DSP.afinParams(2048, 2, fs, 2600), { fA4: 440 }) };
  const casos = [['guitarra', CUERDAS, 'YIN ×4, N = 1024', fija(1024, 4, 1500)], ['guitarra', CUERDAS, 'YIN ×4, N = 2048', fija(2048, 4, 1500)],
                 ['guitarra', CUERDAS, 'YIN 48 kHz, N = 4096', fija(4096, 1, 1500)], ['guitarra', CUERDAS, 'automático', auto],
                 ['flauta', FLAUTA, 'YIN ×4, fmax 1500', fija(1024, 4, 1500)], ['flauta', FLAUTA, 'YIN ×4, fmax 2600', fija(1024, 4, 2600)],
                 ['flauta', FLAUTA, 'YIN ×2, N = 2048', fija(2048, 2, 2600)], ['flauta', FLAUTA, 'automático', auto]];
  for (const [tipo, notas, nombre, c] of casos) {
    let errs = [], gros = 0, ms = 0, n = 0;
    notas.forEach(([_, f], s) => {
      for (let k = 0; k < 10; k++) {
        const u = DSP.rngParkMiller(1000 * s + k + 1); u();
        const fv = f * Math.pow(2, (u() * 100 - 50) / 1200), t = probar(fv, snr, 1000 * s + k + 1, c, tipo);
        if (Math.abs(t.err) > 50) gros++; else errs.push(Math.abs(t.err));
        ms += t.ms; n++;
      }
    });
    errs.sort((a, b) => a - b);
    const T = c.p ? c.p.T : c.pG.T;
    filas.push(`<tr><td style="text-align:left">${tipo}</td><td style="text-align:left">${nombre}</td><td>${(T * 1000).toFixed(0)}</td><td>${errs.length ? errs[errs.length >> 1].toFixed(2) : '—'}</td><td>${errs.length ? errs[errs.length - 1].toFixed(2) : '—'}</td><td>${(100 * gros / n).toFixed(0)} %</td><td>${(ms / n).toFixed(2)}</td></tr>`);
  }
  $('pruebaOut').innerHTML = `<table><tr><th>Instrumento</th><th>Configuración</th><th>T (ms)</th><th>|err| mediana (c)</th><th>|err| máx. (c)</th><th>errores &gt;50 c</th><th>t proceso (ms)</th></tr>${filas.join('')}</table>` +
    `<p class="nota">10 notas por cada cuerda de guitarra (Mi2–Mi4, con el micrófono de móvil simulado) o nota de flauta dulce (Do5–Re7), con desafinación aleatoria de ±50 cents y SNR = ${snr} dB.</p>`;
};

// ------------------------------------------------------------- validación
function validar() {
  const fs = 48000, p = DSP.afinParams(1024, 4, fs), h = DSP.disenarFir(p.L, p.fc, fs);
  const x = DSP.vectorPrueba(p.nIn, fs);
  const y = DSP.diezmar(x, h, p.D, p.N);
  const r = DSP.yin(y, p.fsd, p.tauMin, p.tauMax, p.umbral);
  const idx = [0, 1, 100, 500, 1023];
  return { h_idx: [0, 15, 31, 47, 62], h: [0, 15, 31, 47, 62].map(i => h[i]), suma_h2: h.reduce((s, v) => s + v * v, 0),
           y_idx: idx, y: idx.map(i => y[i]), energia_y: y.reduce((s, v) => s + v * v, 0),
           dp_tau: [50, 100, 109, 110, 111, 150], dp: [50, 100, 109, 110, 111, 150].map(t => r.dp[t]),
           tau: r.tau, tauEst: r.tauEst, f0: r.f0, conf: r.conf };
}
$('btnVal').onclick = () => { $('valOut').textContent = JSON.stringify(validar(), null, 1); };
