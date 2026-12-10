function y = diezmar(x, h, D, N)
%DIEZMAR Filtrado antialiasing + diezmado por D, calculando SÓLO las muestras
%   que se conservan (estructura polifásica equivalente):
%       y[m] = Σ_{k=0}^{L−1} h[k] · x[(L−1) + m·D − k],   m = 0..N−1
%   x debe tener al menos (N−1)·D + L muestras (las últimas de la grabación).
%   Coste: N·L multiplicaciones, D veces menos que filtrar todo y descartar.
%   Igual que decimar() en webapp/dsp.js.
x = x(:); h = h(:);
L = numel(h);
if D == 1, y = x(end-N+1:end); return; end
x = x(end - ((N-1)*D + L) + 1 : end);     % últimas muestras necesarias
y = zeros(N,1);
hr = flipud(h);                             % h[L−1−j]
for m = 0:N-1
    seg = x(m*D + (1:L));                   % x[mD .. mD+L−1]
    y(m+1) = sum(hr .* seg);                % Σ_j h[L−1−j]·x[mD+j]
end
end
