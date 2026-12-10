function [nombre, cents, fref, midi] = nota_cents(f0, fA4)
%NOTA_CENTS Nota temperada más cercana y desviación en cents.
%   midi  = round(69 + 12·log2(f0/fA4))
%   fref  = fA4 · 2^((midi − 69)/12)
%   cents = 1200·log2(f0/fref)     (100 cents = 1 semitono)
if nargin < 2, fA4 = 440; end
midi  = round(69 + 12*log2(f0/fA4));
fref  = fA4 * 2.^((midi - 69)/12);
cents = 1200*log2(f0./fref);
notas = {'Do','Do#','Re','Re#','Mi','Fa','Fa#','Sol','Sol#','La','La#','Si'};
nombre = sprintf('%s%d', notas{mod(midi,12)+1}, floor(midi/12) - 1);
end
