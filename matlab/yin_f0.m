function [f0, conf, dp, tauEst] = yin_f0(x, fs, tauMin, tauMax, umbral, interpolar)
%YIN_F0 Estimación de la frecuencia fundamental con el algoritmo YIN
%   (de Cheveigné y Kawahara, 2002), programado paso a paso.
%
%   1) Función diferencia (parecida a la autocorrelación, pero mide el error):
%        d(τ) = Σ_{j=0}^{W−1} (x[j] − x[j+τ])²,      W = N − τmax
%      Si x es periódica de periodo P, d(P) ≈ 0.
%   2) Diferencia normalizada por su media acumulada (evita elegir τ = 0 y
%      reduce los errores de octava):
%        d'(0) = 1,   d'(τ) = d(τ) / [ (1/τ) Σ_{k=1}^{τ} d(k) ]
%   3) Umbral absoluto: el PRIMER τ con d'(τ) < umbral (y bajando hasta su
%      mínimo local). Coger el primero, y no el mínimo global, evita
%      quedarse con 2P, 3P... (errores de octava por debajo).
%   4) Interpolación parabólica de d(τ) alrededor de τ: resolución por debajo de una
%      muestra (imprescindible tras diezmar: a 12 kHz y 330 Hz, una muestra de
%      retardo son ~47 cents).
%   f0 = fs/τ*,   conf = 1 − d'(τ)
if nargin < 6, interpolar = true; end
x = x(:);
N = numel(x);
W = N - tauMax;
d = zeros(tauMax, 1);
for tau = 1:tauMax
    e = x(1:W) - x(1+tau:W+tau);
    d(tau) = sum(e.^2);
end
dp = d .* (1:tauMax).' ./ max(cumsum(d), eps);

tau = 0;
for t = tauMin:tauMax-1
    if dp(t) < umbral
        tau = t;
        while tau + 1 <= tauMax && dp(tau+1) < dp(tau), tau = tau + 1; end
        break
    end
end
if tau == 0                                    % ningún valor bajo el umbral
    [~, i] = min(dp(tauMin:tauMax)); tau = tauMin + i - 1;
end
tauEst = tau;
if interpolar && tau > 1 && tau < tauMax
    % Se interpola sobre d(τ) y no sobre d'(τ): la normalización deforma la
    % parábola y sesga el resultado (error máx. 6,3 c frente a 1,35 c en 60–1000 Hz).
    a = d(tau-1); b = d(tau); c = d(tau+1);
    den = a - 2*b + c;
    if den > 0, tauEst = tau + 0.5*(a - c)/den; end
end
f0   = fs/tauEst;
conf = 1 - dp(tau);
end
