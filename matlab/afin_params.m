function p = afin_params(N, D, fs, fmax)
%AFIN_PARAMS Parámetros del afinador.
%   p = afin_params(N, D, fs, fmax)
%     N    : longitud de la trama de análisis TRAS el diezmado   [defecto 1024]
%     D    : factor de diezmado (1 = sin diezmar)                 [defecto 4]
%     fs   : frecuencia de muestreo del micrófono (Hz)            [defecto 48000]
%     fmax : f0 máxima buscada (Hz) [1500 con D = 4; 2600 con D = 2 o 1 (flauta)]
%   Modo graves/guitarra: D = 4, N = 1024. Modo flauta: D = 2, N = 2048 (ambos 85 ms).
%   Con D = 4 por encima de ~1,6 kHz el periodo es de menos de 8 muestras y la
%   interpolación ya no basta (error de 4 c a 1,5 kHz, fallos de octava a 2,5 kHz);
%   con D = 2 el error es <= 1,4 c hasta 2,6 kHz.
%   Los mismos valores están en webapp/dsp.js (afinParams).
%
%   Trabajo TDSA 2026-27 · Mario Guirao Martínez y Sergio Antonio Medina Campillo
if nargin < 1 || isempty(N),  N  = 1024;  end
if nargin < 2 || isempty(D),  D  = 4;     end
if nargin < 3 || isempty(fs), fs = 48000; end

p.fs  = fs;
p.D   = D;
p.fsd = fs/D;                 % frecuencia de muestreo tras el diezmado (12 kHz)
p.N   = N;                    % muestras por trama (a fsd)
p.T   = N/p.fsd;              % duración de la trama (s): 85 ms con N = 1024

% Filtro antialiasing FIR (ventana de Hamming), sólo si D > 1.
% Banda útil 0–2,5 kHz (fundamental y primeros armónicos de cualquier cuerda);
% todo lo que esté por encima de fsd/2 = 6 kHz se replegaría al diezmar.
p.L   = 63;                   % coeficientes (orden 62, retardo de grupo 31 muestras = 0,65 ms)
p.fc  = 4250;                 % frecuencia de corte (Hz), centro de la banda de transición 2,5–6 kHz

% YIN: rango de búsqueda del periodo
if nargin < 4 || isempty(fmax), fmax = 1500*(D == 4) + 2600*(D ~= 4); end
p.fmin = 60;  p.fmax = fmax;  % Hz
p.tauMin = floor(p.fsd/p.fmax);
p.tauMax = ceil(p.fsd/p.fmin);
p.umbral = 0.15;              % umbral absoluto sobre d'(τ)
p.rmsMin = 1e-3;              % puerta de silencio
p.fA4 = 440;                  % diapasón
end
