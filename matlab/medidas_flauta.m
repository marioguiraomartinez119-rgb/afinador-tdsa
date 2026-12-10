%MEDIDAS_FLAUTA Rango agudo (flauta dulce soprano, Do5–Re7 = 523–2349 Hz):
%   ¿cuánto hay que diezmar? Compara el diezmado ×4, ×2, sin diezmar y el modo
%   automático de la app (×4 y, si la nota sale > 1 kHz, se repite con ×2).
%     F1: YIN ×4 (12 kHz), N = 1024, fmax = 1500 Hz   (modo graves)
%     F2: YIN ×4 (12 kHz), N = 1024, fmax = 2600 Hz
%     F3: YIN ×2 (24 kHz), N = 2048, fmax = 2600 Hz   (modo flauta)
%     F4: YIN 48 kHz,      N = 4096, fmax = 2600 Hz
%     F5: automático (F2 y, si f0 > 1 kHz, F3)
%   Todas las tramas duran 85 ms.
clear; close all;
aqui = fileparts(mfilename('fullpath'));
figdir = fullfile(aqui, '..', 'figuras');
fs = 48000; h = disenar_fir(63, 4250, fs);
P = {afin_params(1024,4,fs,1500), afin_params(1024,4,fs,2600), afin_params(2048,2,fs,2600), afin_params(4096,1,fs,2600)};
cfg = {'F1 YIN x4 fmax 1500','F2 YIN x4 fmax 2600','F3 YIN x2 N=2048','F4 YIN 48k N=4096','F5 automatico'};

% -------------------------------------------- 1) notas de flauta desafinadas
notas = [523.25 880.00 1046.50 1567.98 2349.32]; nn = {'Do5','La5','Do6','Sol6','Re7'};
ntr = 20; rng(21);
err = nan(numel(cfg), numel(notas), ntr); tms = nan(numel(cfg), numel(notas)*ntr);
for s = 1:numel(notas)
    for k = 1:ntr
        fv = notas(s)*2^((rand*100-50)/1200);
        x = senal_flauta(fv, 0.4, 20, 2000*s+k, fs);
        x = x(1:round(0.35*fs));
        for c = 1:numel(cfg)
            t0 = tic; fe = estimar(c, x, P, h); tms(c,(s-1)*ntr+k) = 1e3*toc(t0);
            err(c,s,k) = 1200*log2(fe/fv);
        end
    end
end
fprintf('\n=== Flauta dulce sintética (Do5–Re7, ±50 c, SNR = 20 dB, %d notas por nota) ===\n', ntr);
fprintf('%-22s %10s %10s %12s %10s\n', 'Configuración', '|err| med.', '|err| máx.', 'errores >50c', 't MATLAB');
tablaF = cell(numel(cfg), 5);
for c = 1:numel(cfg)
    e = squeeze(err(c,:,:)); e = e(:); g = abs(e) > 50;
    tablaF(c,:) = {cfg{c}, median(abs(e(~g))), max(abs(e(~g))), 100*mean(g), median(tms(c,:))};
    fprintf('%-22s %8.2f c %8.2f c %10.1f %% %8.2f ms\n', tablaF{c,:});
end
fprintf('Errores >50 c de F1 por nota (%%):');
for s = 1:numel(notas), fprintf('  %s %.0f', nn{s}, 100*mean(abs(squeeze(err(1,s,:))) > 50)); end
fprintf('\n');
for c = 1:4
    q = P{c}; ops = q.N*q.L*(q.D>1) + (q.N - q.tauMax)*q.tauMax;
    fprintf('%-22s  %8.0f multiplicaciones/trama\n', cfg{c}, ops);
end

% ------------------------------- 2) error frente a f0 (tonos limpios, 250–2600 Hz)
fp = logspace(log10(250), log10(2600), 240);
E = nan(4, numel(fp));
for i = 1:numel(fp)
    x = senal_flauta(fp(i), 0.2, 40, 7000+i, fs);
    for c = 2:4, E(c-1,i) = 1200*log2(estimar(c, x, P, h)/fp(i)); end
    E(4,i) = 1200*log2(estimar(5, x, P, h)/fp(i));
end
f1 = figure('Theme','light','Color','w','Position',[60 60 860 430]);
col = [0.85 0.4 0.1; 0.1 0.35 0.7; 0.45 0.45 0.45];
for c = 1:3
    e = abs(E(c,:)); e(e > 50) = NaN;
    semilogx(fp, e, '-', 'Color', col(c,:), 'LineWidth', 1.4); hold on;
end
grid on; xlim([250 2600]); ylim([0 10]);
xlabel('f_0 (Hz)'); ylabel('|error| (cents)');
legend({'×4: f_s'' = 12 kHz', '×2: f_s'' = 24 kHz (modo flauta)', 'sin diezmar: 48 kHz'}, 'Location', 'northwest');
fino = @(e) max(abs(e(abs(e) <= 50)));  gros = @(e) sum(abs(e) > 50);
title({'Error de YIN con interpolación frente a la frecuencia (flauta, SNR = 40 dB)', ...
    sprintf('máx. en 1–2,6 kHz: ×4 %.1f c (+%d errores de octava) · ×2 %.1f c · 48 kHz %.1f c', ...
    fino(E(1,fp>1000)), gros(E(1,fp>1000)), fino(E(2,fp>1000)), fino(E(3,fp>1000)))});
xticks([250 500 1000 1500 2000 2600]);
exportgraphics(f1, fullfile(figdir, 'fig_rango_flauta.png'), 'Resolution', 160);
fprintf('\nTonos 1–2,6 kHz, |error| máx. sin contar errores >50 c: x4 %.2f c (%d errores de octava de %d), x2 %.2f c, 48k %.2f c, automático %.2f c\n', ...
    fino(E(1,fp>1000)), gros(E(1,fp>1000)), sum(fp>1000), fino(E(2,fp>1000)), fino(E(3,fp>1000)), fino(E(4,fp>1000)));
save(fullfile(figdir, 'resultados_flauta.mat'), 'tablaF', 'err', 'fp', 'E');

% ---------------------------------------------------------------------------
function fe = estimar(c, x, P, h)
    if c == 5                                        % modo automático de la app
        fe = estimar(2, x, P, h);
        if fe > 1000, fe = estimar(3, x, P, h); end
        return
    end
    q = P{c};
    nin = (q.N-1)*q.D + q.L*(q.D>1) + (q.D==1);
    y = diezmar(x(end-nin+1:end), h, q.D, q.N);
    fe = yin_f0(y, q.fsd, q.tauMin, q.tauMax, q.umbral);
end
