function [x, fs] = senal_guitarra(f0, dur, SNR_dB, semilla, fs, conMovil, B)
%SENAL_GUITARRA Cuerda pulsada sintética captada por el micrófono de un móvil.
%   Síntesis aditiva de K parciales con:
%     - inarmonicidad de cuerda rígida: f_k = k·f0·sqrt(1 + B k²) (B = 1e-4 por defecto)
%     - amplitud según la posición de pulsación β: a_k ∝ |sin(π k β)| / k
%     - decaimiento exponencial más rápido en los armónicos altos
%   y, si conMovil, el micrófono del móvil modelado como un paso alto de
%   2º orden a 150 Hz (atenúa la fundamental de las cuerdas graves) + ruido.
if nargin < 4 || isempty(semilla), semilla = 1; end
if nargin < 5 || isempty(fs), fs = 48000; end
if nargin < 6 || isempty(conMovil), conMovil = true; end
if nargin < 7 || isempty(B), B = 1e-4; end
rng(semilla);
t = (0:round(dur*fs)-1).'/fs;
beta = 0.18; K = floor(min(8000, fs/2*0.9)/f0);
x = zeros(size(t));
for k = 1:K
    fk = k*f0*sqrt(1 + B*k^2);
    if fk > 0.45*fs, break; end
    ak = abs(sin(pi*k*beta))/k;
    tau = 1.2/(1 + 0.6*(k-1));
    x = x + ak*exp(-t/tau).*sin(2*pi*fk*t + 2*pi*rand);
end
x = x .* min(1, t/0.005);                     % ataque de 5 ms
if conMovil
    [b, a] = butter(2, 150/(fs/2), 'high');   % respuesta del micrófono del móvil
    x = filter(b, a, x);
end
x = 0.5*x/max(abs(x));
if ~isinf(SNR_dB)
    act = 1:round(min(dur,0.6)*fs);           % potencia durante la parte útil
    Ps = mean(x(act).^2);
    x = x + sqrt(Ps*10^(-SNR_dB/10))*randn(size(x));
end
end
