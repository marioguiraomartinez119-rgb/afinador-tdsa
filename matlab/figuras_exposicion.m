%FIGURAS_EXPOSICION Figuras didácticas para la exposición
%   fig_fir.png       respuesta en frecuencia del FIR antialiasing
%   fig_diezmado.png  qué pasa al diezmar con y sin filtro (aliasing)
%   fig_yin.png       la idea de YIN: señal y copia retrasada, d(τ) y d'(τ)
%   fig_octava.png    por qué el pico de la FFT se equivoca de octava (Mi2 con el micrófono del móvil)
clear; close all;
aqui = fileparts(mfilename('fullpath'));
figdir = fullfile(aqui, '..', 'figuras');
fs = 48000; p = afin_params(1024, 4, fs); h = disenar_fir(p.L, p.fc, fs);

% ------------------------------------------------------------------ FIR
[H, f] = freqz(h, 1, 4096, fs);
f1 = figure('Theme','light','Color','w','Position',[50 50 900 380]);
HdB = 20*log10(abs(H)+1e-12);
fill([6000 24000 24000 6000], [-100 -100 5 5], [1 0.9 0.85], 'EdgeColor', 'none'); hold on;
plot(f/1000, HdB, 'Color', [0.1 0.35 0.7], 'LineWidth', 1.6);
xline(4.25, '--', 'f_c = 4,25 kHz', 'LabelVerticalAlignment', 'bottom');
xline(6, '-', 'f_s/(2D) = 6 kHz', 'Color', [0.7 0.2 0.1], 'LabelVerticalAlignment', 'bottom');
xline(2.6, ':', 'nota más aguda 2,6 kHz', 'Color', [0.1 0.5 0.2], 'LabelVerticalAlignment', 'bottom');
set(gca, 'Layer', 'top'); grid on; xlim([0 24]); ylim([-100 5]);
xlabel('f (kHz)'); ylabel('|H(e^{j\omega})| (dB)');
title(sprintf('FIR antialiasing: L = %d, Hamming, f_c = 4,25 kHz · atenuación ≥ %.0f dB por encima de 6 kHz, que se replegaría', ...
    p.L, -max(HdB(f >= 6000))));
exportgraphics(f1, fullfile(figdir, 'fig_fir.png'), 'Resolution', 160);

% ------------------------------------------------------------- diezmado
n = (0:8191).';
x = sin(2*pi*110*n/fs) + 0.6*sin(2*pi*220*n/fs + 0.5) + 0.3*sin(2*pi*7000*n/fs);
w = @(N) 0.5 - 0.5*cos(2*pi*(0:N-1).'/(N-1));
espec = @(v, fsv) deal((0:numel(v)/2-1)*fsv/numel(v), 20*log10(abs(fft(v.*w(numel(v))))/sum(w(numel(v)))*2 + 1e-9));
[fa, Xa] = espec(x, fs);
ySin = x(1:4:end);                                   % diezmar sin filtrar
yCon = filter(h, 1, x); yCon = yCon(1:4:end);         % filtrar y diezmar
[fb, Yb] = espec(ySin, fs/4); [fc2, Yc] = espec(yCon, fs/4);
f2 = figure('Theme','light','Color','w','Position',[50 50 1000 560]);
tiledlayout(3,1,'TileSpacing','compact','Padding','compact');
nexttile; plot(fa/1000, Xa(1:numel(fa)), 'Color', [0.3 0.3 0.3]); grid on; xlim([0 24]); ylim([-90 5]);
title('Señal original a 48 kHz: 110 Hz + 220 Hz + interferencia de 7 kHz'); ylabel('dB');
xline(6, 'r-', 'Nyquist tras diezmar (6 kHz)', 'LabelVerticalAlignment', 'middle');
nexttile; plot(fb/1000, Yb(1:numel(fb)), 'Color', [0.75 0.2 0.1]); grid on; xlim([0 6]); ylim([-90 5]);
title('Diezmada ×4 SIN filtro: los 7 kHz se repliegan a 12 − 7 = 5 kHz (aliasing)'); ylabel('dB');
nexttile; plot(fc2/1000, Yc(1:numel(fc2)), 'Color', [0.1 0.45 0.2]); grid on; xlim([0 6]); ylim([-90 5]);
title('Diezmada ×4 CON el FIR: la componente de 7 kHz desaparece'); ylabel('dB'); xlabel('f (kHz)');
exportgraphics(f2, fullfile(figdir, 'fig_diezmado.png'), 'Resolution', 150);

% -------------------------------------------------------------------- YIN
x = senal_guitarra(110*2^(15/1200), 0.6, 20, 3, fs, true);
y = diezmar(x(1:round(0.3*fs)), h, p.D, p.N);
[f0, conf, dp, tauEst] = yin_f0(y, p.fsd, p.tauMin, p.tauMax, p.umbral);
W = p.N - p.tauMax; d = zeros(p.tauMax+1, 1);
for t = 1:p.tauMax, d(t+1) = sum((y(1:W) - y(1+t:W+t)).^2); end
tau = round(tauEst);
f3 = figure('Theme','light','Color','w','Position',[50 50 1000 600]);
tiledlayout(3,1,'TileSpacing','compact','Padding','compact');
nexttile; j = 0:300;
plot(j, y(j+1), 'Color', [0.1 0.35 0.7], 'LineWidth', 1.3); hold on;
plot(j, y(j+1+tau), '--', 'Color', [0.85 0.4 0.1], 'LineWidth', 1.3);
plot(j, y(j+1+round(tau/2)), ':', 'Color', [0.5 0.5 0.5], 'LineWidth', 1.1);
legend({'x[j]', sprintf('x[j+τ], τ = %d (un periodo): casi igual', tau), sprintf('x[j+τ], τ = %d (medio periodo): distinta', round(tau/2))}, 'Location', 'eastoutside');
grid on; xlabel('j (muestras a 12 kHz)'); title('Idea de YIN: buscar el retardo τ en que la señal se parece a sí misma');
nexttile; plot(0:p.tauMax, d, 'Color', [0.1 0.35 0.7], 'LineWidth', 1.3); grid on; hold on;
plot(tau, d(tau+1), 'o', 'Color', [0.7 0.15 0.1], 'MarkerFaceColor', [0.7 0.15 0.1]);
ylabel('d(τ)'); title('Función diferencia d(τ) = Σ (x[j] − x[j+τ])²: mínimos en el periodo y sus múltiplos');
nexttile; plot([0; (1:p.tauMax).'], [1; dp], 'Color', [0.1 0.35 0.7], 'LineWidth', 1.3); grid on; hold on;
yline(p.umbral, 'r--', 'umbral 0,15', 'LabelHorizontalAlignment', 'left'); xline(p.tauMin, ':', 'τ_{mín}');
plot(tauEst, dp(tau), 'o', 'Color', [0.7 0.15 0.1], 'MarkerFaceColor', [0.7 0.15 0.1]);
text(tauEst+6, 0.75, sprintf('primer τ bajo el umbral → τ* = %.2f → f_0 = 12000/τ* = %.2f Hz', tauEst, f0));
ylabel('d''(τ)'); xlabel('τ (muestras a 12 kHz)'); title('Normalizada d''(τ) = d(τ) / [media de d(1)…d(τ)]: empieza en 1 y se compara con el umbral');
exportgraphics(f3, fullfile(figdir, 'fig_yin.png'), 'Resolution', 150);

% ------------------------------------------------------------------ octava
x = senal_guitarra(82.41, 0.6, 30, 4, fs, true);
seg = x(round(0.35*fs)-4095:round(0.35*fs));
X = 20*log10(abs(fft(seg.*w(4096)))); fx = (0:2047)*fs/4096; X = X(1:2048) - max(X);
f4 = figure('Theme','light','Color','w','Position',[50 50 900 360]);
plot(fx, X, 'Color', [0.1 0.35 0.7], 'LineWidth', 1.2); grid on; hold on; xlim([0 700]); ylim([-60 3]);
for k = 1:8, xline(82.41*k, ':', 'Color', [0.6 0.6 0.6]); end
[~, i1] = min(abs(fx - 82.41)); [~, ik] = max(X(fx > 60 & fx < 1500)); ik = ik + find(fx > 60, 1) - 1;
plot(fx(i1), X(i1), 'o', 'Color', [0.1 0.5 0.2], 'MarkerFaceColor', [0.1 0.5 0.2]);
plot(fx(ik), X(ik), 'v', 'Color', [0.75 0.2 0.1], 'MarkerFaceColor', [0.75 0.2 0.1], 'MarkerSize', 9);
text(fx(i1)+8, X(i1)-4, sprintf('fundamental %.0f Hz (%.0f dB)', 82.41, X(i1)), 'Color', [0.1 0.5 0.2]);
text(fx(ik)+8, X(ik)+1, sprintf('pico más alto: %.0f Hz → la FFT diría Mi3', fx(ik)), 'Color', [0.75 0.2 0.1]);
xlabel('f (Hz)'); ylabel('dB (relativo al máximo)');
title('Mi2 (82,4 Hz) captado por el micrófono del móvil (paso alto a 150 Hz): el 2.º armónico domina');
exportgraphics(f4, fullfile(figdir, 'fig_octava.png'), 'Resolution', 160);
fprintf('Figuras de la exposición generadas en %s\n', figdir);
