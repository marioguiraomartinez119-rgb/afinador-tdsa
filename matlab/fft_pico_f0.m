function f0 = fft_pico_f0(x, fs, fmin, fmax)
%FFT_PICO_F0 Método de referencia (el más ingenuo): pico del espectro.
%   Ventana de Hann, |X[k]| y máximo en [fmin, fmax], con interpolación
%   parabólica sobre el logaritmo del módulo. Falla cuando un armónico es más
%   fuerte que la fundamental (error de octava), algo típico en las cuerdas
%   graves captadas con el micrófono de un móvil, que atenúa por debajo de ~150 Hz.
x = x(:); N = numel(x);
w = 0.5 - 0.5*cos(2*pi*(0:N-1).'/(N-1));
X = abs(fft(x.*w));
k1 = max(2, floor(fmin*N/fs)+1); k2 = min(N/2, ceil(fmax*N/fs)+1);
[~, i] = max(X(k1:k2)); k = k1 + i - 1;           % índice MATLAB (bin k-1)
a = log(X(k-1)+eps); b = log(X(k)+eps); c = log(X(k+1)+eps);
delta = 0.5*(a - c)/(a - 2*b + c);
f0 = (k - 1 + delta)*fs/N;
end
