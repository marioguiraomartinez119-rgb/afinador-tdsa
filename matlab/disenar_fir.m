function h = disenar_fir(L, fc, fs)
%DISENAR_FIR Paso bajo FIR de fase lineal por el método de ventanas:
%   h[n] = w[n] · (2fc/fs) · sinc(2fc/fs · (n − M)),   n = 0..L−1,  M = (L−1)/2
%   w[n] = 0,54 − 0,46·cos(2πn/(L−1))   (Hamming: ~53 dB de atenuación)
%   Se normaliza para que H(e^{j0}) = Σ h[n] = 1.
%   Equivale a fir1(L−1, fc/(fs/2), hamming(L)) (comprobado en validar_bloques.m).
n  = (0:L-1).';
M  = (L-1)/2;
wc = 2*fc/fs;
x  = wc*(n - M);
s  = ones(L,1);
nz = x ~= 0;
s(nz) = sin(pi*x(nz))./(pi*x(nz));
w  = 0.54 - 0.46*cos(2*pi*n/(L-1));
h  = wc * s .* w;
h  = h / sum(h);
end
