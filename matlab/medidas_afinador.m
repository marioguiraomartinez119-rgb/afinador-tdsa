%MEDIDAS_AFINADOR Medidas preliminares (simulación) y comparación de configuraciones
%   C1: YIN tras diezmar D = 4 (12 kHz), N = 1024 (85 ms)   <- configuración de la app
%   C2: YIN tras diezmar D = 4 (12 kHz), N = 2048 (171 ms)
%   C3: YIN sin diezmar (48 kHz),         N = 4096 (85 ms)
%   C4: pico de la FFT (48 kHz, Hann),    N = 4096 (85 ms)
clear; close all;
aqui = fileparts(mfilename('fullpath'));
figdir = fullfile(aqui, '..', 'figuras'); if ~exist(figdir,'dir'), mkdir(figdir); end
fs = 48000;
cuerdas = [82.41 110.00 146.83 196.00 246.94 329.63];
nombres = {'Mi2','La2','Re3','Sol3','Si3','Mi4'};
cfg = {'C1 YIN D=4 N=1024','C2 YIN D=4 N=2048','C3 YIN 48k N=4096','C4 pico FFT N=4096'};
pC = {afin_params(1024,4,fs), afin_params(2048,4,fs), afin_params(4096,1,fs,1500)};
h  = disenar_fir(63, 4250, fs);

% ------------------------------------------------ 1) cuerdas de guitarra
ntr = 20; rng(11);
err = nan(numel(cfg), numel(cuerdas), ntr); tms = nan(numel(cfg), numel(cuerdas)*ntr);
for s = 1:numel(cuerdas)
    for k = 1:ntr
        fv = cuerdas(s)*2^((rand*100-50)/1200);          % desafinada ±50 cents
        x  = senal_guitarra(fv, 0.6, 20, 1000*s+k, fs, true);
        n1 = round(0.35*fs);
        for c = 1:numel(cfg)
            [fe, ms] = estimar(c, x, n1, pC, h, fs);
            err(c,s,k) = 1200*log2(fe/fv);
            tms(c,(s-1)*ntr+k) = ms;
        end
    end
end
fprintf('\n=== Cuerdas de guitarra (micrófono de móvil, SNR = 20 dB, %d pulsaciones por cuerda) ===\n', ntr);
fprintf('%-22s %10s %12s %14s\n', 'Configuración', '|err| med.', 'errores >50c', 't/trama MATLAB');
tabla = cell(numel(cfg), 4);
for c = 1:numel(cfg)
    e = squeeze(err(c,:,:)); e = e(:);
    bruto = abs(e) > 50;
    tabla(c,:) = {cfg{c}, median(abs(e(~bruto))), 100*mean(bruto), median(tms(c,:))};
    fprintf('%-22s %8.2f c %10.1f %% %12.2f ms\n', tabla{c,:});
end
fprintf('Errores de octava del pico FFT por cuerda (%%):');
oct = 100*mean(abs(squeeze(err(4,:,:))) > 50, 2);
for s = 1:numel(cuerdas), fprintf('  %s %.0f', nombres{s}, oct(s)); end
fprintf('\n');
% Coste teórico por trama (multiplicaciones): diezmado N·L + YIN (N − τmax)·τmax
for c = 1:3
    q = pC{c};
    ops = q.N*q.L*(q.D>1) + (q.N - q.tauMax)*q.tauMax;
    fprintf('%-22s  %8.0f multiplicaciones/trama\n', cfg{c}, ops);
end

% ---------------------------------- 2) cuantificación del retardo tras diezmar
fp = logspace(log10(60), log10(1000), 300);
eI = zeros(size(fp)); eS = eI; q = pC{1};
for i = 1:numel(fp)
    tt = (0:(q.N-1)*q.D+q.L-1).'/fs;
    x = sin(2*pi*fp(i)*tt + 0.3) + 0.4*sin(2*pi*2*fp(i)*tt);
    y = diezmar(x, h, q.D, q.N);
    eI(i) = 1200*log2(yin_f0(y, q.fsd, q.tauMin, q.tauMax, q.umbral, true)/fp(i));
    eS(i) = 1200*log2(yin_f0(y, q.fsd, q.tauMin, q.tauMax, q.umbral, false)/fp(i));
end
f1 = figure('Theme','light','Color','w','Position',[60 60 820 420]);
semilogx(fp, eS, '-', 'Color', [0.85 0.4 0.1]); hold on; grid on;
semilogx(fp, eI, '-', 'Color', [0.1 0.35 0.7], 'LineWidth', 1.5);
xlabel('f_0 (Hz)'); ylabel('error (cents)'); xlim([60 1000]);
legend({'sin interpolación (\tau entero)', 'con interpolación parabólica'}, 'Location', 'northwest');
title({'YIN a f_s/D = 12 kHz: una muestra de retardo son 1200·log_2(\tau/(\tau-1)) cents', ...
    sprintf('error máx.: %.1f c sin interpolar, %.2f c interpolando', max(abs(eS)), max(abs(eI)))});
exportgraphics(f1, fullfile(figdir, 'fig_interpolacion.png'), 'Resolution', 160);
fprintf('\nTonos 60-1000 Hz: error máx. %.1f c sin interpolación, %.2f c con interpolación\n', max(abs(eS)), max(abs(eI)));

% ------------------------------------------------ 3) errores groseros frente a SNR
snr = -10:5:30; G = zeros(numel(cfg), numel(snr)); rng(5);
for j = 1:numel(snr)
    for s = 1:numel(cuerdas)
        for k = 1:8
            fv = cuerdas(s)*2^((rand*100-50)/1200);
            x  = senal_guitarra(fv, 0.6, snr(j), 50000+100*s+k, fs, true);
            for c = 1:numel(cfg)
                fe = estimar(c, x, round(0.35*fs), pC, h, fs);
                G(c,j) = G(c,j) + (abs(1200*log2(fe/fv)) > 50);
            end
        end
    end
end
G = 100*G/(numel(cuerdas)*8);
f2 = figure('Theme','light','Color','w','Position',[90 90 820 420]);
mk = {'o-','s-','^-','d-'};
for c = 1:numel(cfg), plot(snr, G(c,:), mk{c}, 'LineWidth', 1.3, 'MarkerSize', 6); hold on; end
grid on; xlabel('SNR (dB)'); ylabel('estimaciones erróneas (>50 cents) (%)');
legend(cfg, 'Location', 'northeast'); ylim([0 100]);
title('Errores groseros (octava o nota equivocada), 6 cuerdas × 8 pulsaciones por punto');
exportgraphics(f2, fullfile(figdir, 'fig_errores_snr.png'), 'Resolution', 160);
disp(array2table(round(G,1), 'RowNames', cfg, 'VariableNames', compose('SNR_%d', snr)));

save(fullfile(figdir, 'resultados_medidas.mat'), 'tabla', 'err', 'G', 'snr', 'fp', 'eI', 'eS');

% ---------------------------------------------------------------------------
function [fe, ms] = estimar(c, x, n1, pC, h, fs)
    t0 = tic;
    switch c
        case {1,2,3}
            q = pC{c};
            nin = (q.N-1)*q.D + q.L*(q.D>1) + (q.D==1);
            y = diezmar(x(n1-nin+1:n1), h, q.D, q.N);
            fe = yin_f0(y, q.fsd, q.tauMin, q.tauMax, q.umbral);
        case 4
            fe = fft_pico_f0(x(n1-4095:n1), fs, 60, 1500);
    end
    ms = 1e3*toc(t0);
end
