%VALIDAR_BLOQUES Validación de los bloques programados explícitamente
%   1) disenar_fir frente a fir1 y diezmar frente a filter + submuestreo,
%      ambos de MATLAB.
%   2) FIR, diezmado y YIN de la web (webapp/dsp.js) frente a MATLAB con las
%      MISMAS muestras de entrada: un vector de prueba determinista con el
%      generador de Park-Miller, generado igual en los dos lados.
%   Los resultados de JS salen del botón «Validación» de la web y están en
%   validacion/js_resultados.json.
clear;
aqui = fileparts(mfilename('fullpath'));
fs = 48000; p = afin_params(1024, 4, fs);

% Vector de prueba: 110 Hz + 220 Hz + 7 kHz (se replegaría a 5 kHz) + ruido
nIn = (p.N-1)*p.D + p.L;
s = 12345; u = zeros(nIn,1);
for n = 1:nIn, s = mod(16807*s, 2147483647); u(n) = s/2147483647; end
n = (0:nIn-1).';
x = sin(2*pi*110*n/fs) + 0.6*sin(2*pi*220*n/fs + 0.5) + 0.3*sin(2*pi*7000*n/fs) + 0.1*(u - 0.5);

% --- 1) frente a funciones de MATLAB
h  = disenar_fir(p.L, p.fc, fs);
h1 = fir1(p.L-1, p.fc/(fs/2), hamming(p.L)).';
y  = diezmar(x, h, p.D, p.N);
z  = filter(h, 1, x);  yref = z(p.L:p.D:end);  yref = yref(1:p.N);
fprintf('\n=== 1) Bloques propios frente a MATLAB ===\n');
fprintf('  disenar_fir vs fir1(hamming):          máx |Δh| = %.2e\n', max(abs(h - h1)));
fprintf('  diezmar vs filter()+submuestreo:       máx |Δy| = %.2e\n', max(abs(y - yref)));
[H, w] = freqz(h, 1, 8192, fs);
fprintf('  |H| a 7 kHz (componente que se replegaría): %.1f dB\n', 20*log10(abs(interp1(w, H, 7000))));
[f0, conf, dp, tau] = yin_f0(y, p.fsd, p.tauMin, p.tauMax, p.umbral);
fprintf('  YIN sobre el vector de prueba: f0 = %.4f Hz (real 110 Hz, error %.3f cents), conf = %.4f\n', ...
    f0, 1200*log2(f0/110), conf);

% --- 2) frente a JavaScript
fj = fullfile(aqui, '..', 'validacion', 'js_resultados.json');
if ~isfile(fj), fprintf('\n(Falta %s)\n', fj); return; end
J = jsondecode(fileread(fj));
fprintf('\n=== 2) JavaScript (webapp/dsp.js) frente a MATLAB, mismas muestras ===\n');
eh = max(abs(J.h(:) - h(J.h_idx+1)));
ey = max(abs(J.y(:) - y(J.y_idx+1)));
ee = abs(J.energia_y - sum(y.^2))/sum(y.^2);
ed = max(abs(J.dp(:) - dp(J.dp_tau)));
fprintf('  Coeficientes FIR:        máx |Δh| = %.2e   (Σh² JS %.12f, MATLAB %.12f)\n', eh, J.suma_h2, sum(h.^2));
fprintf('  Salida del diezmador:    máx |Δy| = %.2e   energía: error rel. %.2e\n', ey, ee);
fprintf('  d''(τ) de YIN:            máx |Δd''| = %.2e\n', ed);
fprintf('  τ* interpolado: JS %.10f, MATLAB %.10f\n', J.tauEst, tau);
fprintf('  f0: JS %.10f Hz, MATLAB %.10f Hz  (Δ = %.2e cents)\n', J.f0, f0, 1200*log2(J.f0/f0));
ok = eh < 1e-12 && ey < 1e-10 && ed < 1e-9 && abs(1200*log2(J.f0/f0)) < 1e-6;
fprintf('\nRESULTADO GLOBAL: %s\n', string(ok));
