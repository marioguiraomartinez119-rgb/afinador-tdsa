%DEMO_AFINADOR Lo que hay «por dentro» del afinador para una cuerda La2
%   desafinada +15 cents, captada con el micrófono de un móvil (SNR = 20 dB).
clear; close all;
aqui = fileparts(mfilename('fullpath'));
figdir = fullfile(aqui, '..', 'figuras'); if ~exist(figdir,'dir'), mkdir(figdir); end

fs = 48000; p = afin_params(1024, 4, fs);
h  = disenar_fir(p.L, p.fc, fs);
fver = 110*2^(15/1200);
x = senal_guitarra(fver, 2.0, 20, 5, fs, true);
t = (0:numel(x)-1)/fs;

% Trama analizada: la que acaba en t = 0,3 s
n1 = round(0.3*fs); nin = (p.N-1)*p.D + p.L;
seg = x(n1-nin+1:n1);
y = diezmar(seg, h, p.D, p.N);
[f0, conf, dp, tauE] = yin_f0(y, p.fsd, p.tauMin, p.tauMax, p.umbral);
[nom, c] = nota_cents(f0);
fprintf('Real %.3f Hz -> estimada %.3f Hz: %s %+.1f cents (conf %.2f, τ* = %.3f)\n', fver, f0, nom, c, conf, tauE);

% Seguimiento en el tiempo (una estimación cada 2048 muestras = 43 ms, como en la web)
hop = 2048; tt = []; cc = []; ff = [];
for n = nin:hop:numel(x)
    yy = diezmar(x(n-nin+1:n), h, p.D, p.N);
    if sqrt(mean(yy.^2)) < p.rmsMin, continue; end
    [fe, cf] = yin_f0(yy, p.fsd, p.tauMin, p.tauMax, p.umbral);
    if cf < 0.5, continue; end
    [~, ce] = nota_cents(fe);
    tt(end+1) = n/fs; cc(end+1) = ce; ff(end+1) = fe; %#ok<SAGROW>
end

f = figure('Theme','light','Color','w','Position',[40 40 1150 900]);
tl = tiledlayout(3,2,'TileSpacing','compact','Padding','compact');

nexttile; plot(t, x, 'Color', [0.2 0.3 0.6]); hold on; grid on;
xregion((n1-nin+1)/fs, n1/fs, 'FaceColor', [1 0.6 0.1]);
xlim([0 1.2]); xlabel('t (s)'); ylabel('x[n]');
title({'Cuerda La2 (+15 cents), micrófono de móvil, SNR = 20 dB','trama analizada de 85 ms en naranja'});

nexttile;
N2 = 2^16; w = 0.5-0.5*cos(2*pi*(0:numel(seg)-1).'/(numel(seg)-1));
X = 20*log10(abs(fft(seg.*w, N2))+1e-9); X = X - max(X); fx = (0:N2-1)*fs/N2;
plot(fx, X, 'k'); grid on; xlim([0 1500]); ylim([-70 3]); hold on;
xline(fver*(1:13), ':', 'Color', [0.8 0.3 0.1]);
xlabel('f (Hz)'); ylabel('|X(f)| (dB)');
title({'Espectro de la trama (Hann, 48 kHz)','la fundamental (110 Hz) es más débil que el 2.º armónico'});

nexttile;
[Hh, wh] = freqz(h, 1, 4096, fs);
plot(wh/1000, 20*log10(abs(Hh)), 'b', 'LineWidth', 1.2); grid on; hold on;
xline(p.fsd/2/1000, 'r--', 'f_s/2D = 6 kHz'); xline(2.5, 'g--', 'banda útil 2,5 kHz');
ylim([-90 5]); xlabel('f (kHz)'); ylabel('|H(e^{j\omega})| (dB)');
title(sprintf('Filtro antialiasing FIR: L = %d, Hamming, f_c = %.2f kHz', p.L, p.fc/1000));

nexttile;
tau = 1:p.tauMax;
plot(tau, dp, 'k'); hold on; grid on;
yline(p.umbral, 'r--', 'umbral 0,15');
plot(tauE, interp1(tau, dp, tauE), 'ro', 'MarkerFaceColor', 'r');
xline(p.fsd/fver*[1 2], ':', {'P', '2P'});
xlabel('\tau (muestras a 12 kHz)'); ylabel('d''(\tau)');
title({'YIN: diferencia normalizada d''(\tau)', sprintf('primer mínimo bajo el umbral: \\tau* = %.2f → f_0 = %.2f Hz', tauE, f0)});

nexttile([1 2]);
plot(tt, cc, 'o-', 'Color', [0.1 0.45 0.2], 'MarkerFaceColor', [0.1 0.45 0.2]); grid on; hold on;
yline(15, 'r:', 'desafinación real +15 c'); yline(0, 'k-');
ylim([-50 50]); xlabel('t (s)'); ylabel('desviación (cents)');
title(sprintf('Salida del afinador cada 43 ms: %s, media %+.1f cents (desv. típ. %.2f c); el exceso sobre +15 c se debe a la inarmonicidad', ...
    nom, mean(cc), std(cc)));

exportgraphics(f, fullfile(figdir, 'fig_por_dentro.png'), 'Resolution', 160);
audiowrite(fullfile(figdir, 'ejemplo_La2_mas15c.wav'), x, fs);
