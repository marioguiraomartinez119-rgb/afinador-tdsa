function [x, fs] = senal_flauta(f0, dur, SNR_dB, semilla, fs)
%SENAL_FLAUTA Nota de flauta dulce sintética.
%   La flauta es casi sinusoidal: fundamental fuerte y armónicos débiles
%   (amplitudes 1, 0,3, 0,12 y 0,05), ataque de 40 ms, ruido de soplido y ruido
%   de fondo con la SNR pedida. Es el mismo modelo que sintetizarFlauta de dsp.js.
if nargin < 4 || isempty(semilla), semilla = 1; end
if nargin < 5 || isempty(fs), fs = 48000; end
rng(semilla);
t = (0:round(dur*fs)-1).'/fs;
amp = [1 0.3 0.12 0.05];
env = min(1, t/0.04);
x = zeros(size(t));
for k = 1:numel(amp)
    x = x + amp(k)*sin(2*pi*k*f0*t + 2*pi*rand);
end
x = 0.4*env.*x + 0.02*env.*(rand(size(t)) - 0.5);    % tono + soplido
if ~isinf(SNR_dB)
    Ps = mean(x.^2);
    x = x + sqrt(Ps*10^(-SNR_dB/10))*randn(size(x));
end
end
