# Genera el diagrama de bloques del afinador (PowerPoint editable + PNG) con PowerPoint por COM.
param([string]$Salida = (Join-Path $PSScriptRoot '..\figuras'))
$Salida = [IO.Path]::GetFullPath($Salida)
function RGB($r,$g,$b){ return [int]($r + 256*$g + 65536*$b) }

$pp = New-Object -ComObject PowerPoint.Application
$pres = $pp.Presentations.Add(0)
$pres.PageSetup.SlideWidth  = 960
$pres.PageSetup.SlideHeight = 330
$sld = $pres.Slides.Add(1, 12)
$shp = $sld.Shapes

$azul = RGB 225 236 250; $azulB = RGB 31 72 140
$verde = RGB 226 242 232; $verdeB = RGB 29 110 64
$naranja = RGB 214 120 0; $tinta = RGB 27 31 36

function Caja($x,$y,$w,$h,$titulo,$detalle,$fill,$borde,[switch]$explicito){
  $b = $shp.AddShape(5, $x, $y, $w, $h)
  $b.Adjustments.Item(1) = 0.12
  $b.Fill.ForeColor.RGB = $fill
  $b.Line.ForeColor.RGB = if($explicito){$naranja}else{$borde}
  $b.Line.Weight = if($explicito){2.75}else{1.25}
  $tf = $b.TextFrame
  $tf.MarginLeft = 5; $tf.MarginRight = 5; $tf.MarginTop = 3; $tf.MarginBottom = 3; $tf.WordWrap = -1
  $t = if($explicito){ "$titulo ★" } else { $titulo }
  $tf.TextRange.Text = "$t`r$detalle"
  $tf.TextRange.Font.Name = 'Segoe UI'; $tf.TextRange.Font.Color.RGB = $tinta
  $tf.TextRange.ParagraphFormat.Alignment = 2
  $p1 = $tf.TextRange.Paragraphs(1,1); $p1.Font.Size = 12.5; $p1.Font.Bold = -1
  $p2 = $tf.TextRange.Paragraphs(2,1); $p2.Font.Size = 9
  return $b
}
function Flecha($x1,$y1,$x2,$y2){
  $l = $shp.AddLine($x1,$y1,$x2,$y2)
  $l.Line.ForeColor.RGB = RGB 60 60 60; $l.Line.Weight = 1.75; $l.Line.EndArrowheadStyle = 2
}
function Texto($x,$y,$w,$h,$txt,$size,[switch]$bold,$color=$tinta){
  $t = $shp.AddTextbox(1,$x,$y,$w,$h)
  $r = $t.TextFrame.TextRange
  $r.Text = $txt; $r.Font.Name = 'Segoe UI'; $r.Font.Size = [single]$size; $r.Font.Color.RGB = $color
  if($bold){ $r.Font.Bold = -1 }
  return $t
}

$w = 160; $g = 22; $x0 = 20
$xs = 0..4 | ForEach-Object { $x0 + $_*($w+$g) }
$y1 = 34; $h1 = 92; $y2 = 186; $h2 = 100

Texto 16 6 800 22 'ADQUISICIÓN Y DIEZMADO · móvil (página web, Web Audio API) · fs = 48 kHz → 12 kHz (×4) o 24 kHz (×2)' 12 -bold $azulB | Out-Null
Caja $xs[0] $y1 $w $h1 'Instrumento + micrófono' 'guitarra, ukelele, flauta, voz; el micrófono del móvil atenúa por debajo de ~150 Hz' $azul $azulB | Out-Null
Caja $xs[1] $y1 $w $h1 'ADC (Web Audio)' 'fs = 48 kHz (o 44,1), Float32, bloques de 2048 (≈43 ms); sin AGC, supresión de ruido ni AEC' $azul $azulB | Out-Null
Caja $xs[2] $y1 $w $h1 'Búfer de trama' 'anillo de 1 s; se usan las últimas (N−1)·D + L = 4155 (×4) o 4157 (×2) muestras ≈ 86,6 ms' $azul $azulB | Out-Null
Caja $xs[3] $y1 $w $h1 'FIR antialiasing' 'L = 63, Hamming, fc = 4,25 kHz; −55 dB por encima de 6 kHz' $azul $azulB -explicito | Out-Null
Caja $xs[4] $y1 $w $h1 'Diezmado ×4 / ×2' '×4: fs'' = 12 kHz, N = 1024; ×2: fs'' = 24 kHz, N = 2048 (85 ms). Sólo se calculan las N salidas' $azul $azulB -explicito | Out-Null
for($i=0;$i -lt 4;$i++){ Flecha ($xs[$i]+$w) ($y1+$h1/2) $xs[$i+1] ($y1+$h1/2) }

Caja $xs[4] $y2 $w $h2 'YIN' 'd(τ) = Σ(x[j]−x[j+τ])², d''(τ); primer τ con d'' < 0,15. ×4: τ ∈ [4, 200]; ×2: τ ∈ [9, 400] (60–2600 Hz)' $verde $verdeB -explicito | Out-Null
Caja $xs[3] $y2 $w $h2 'Interpolación parabólica' 'sobre d(τ): τ → τ*; f0 = fs''/τ*. Modo automático: si en ×4 sale f0 > 1 kHz, se repite en ×2' $verde $verdeB -explicito | Out-Null
Caja $xs[2] $y2 $w $h2 'Puerta y suavizado' 'descarta silencio (rms) y confianza < 0,5; mediana de las 5 últimas f0' $verde $verdeB | Out-Null
Caja $xs[1] $y2 $w $h2 'Nota y cents' 'n = round(69 + 12·log2(f0/440)); c = 1200·log2(f0/fref); fref = nota o cuerda elegida' $verde $verdeB | Out-Null
Caja $xs[0] $y2 $w $h2 'Pantalla' 'nota, aguja de ±50 c, estroboscopio (batido f0 − fref), espectro (FFT propia) y d''(τ)' $verde $verdeB | Out-Null
Flecha ($xs[4]+$w/2) ($y1+$h1) ($xs[4]+$w/2) $y2
for($i=4;$i -gt 0;$i--){ Flecha $xs[$i] ($y2+$h2/2) ($xs[$i-1]+$w) ($y2+$h2/2) }

Texto 16 296 600 22 'ESTIMACIÓN DE f0 Y PRESENTACIÓN · fs'' = 12 o 24 kHz, una estimación cada 43 ms' 12 -bold $verdeB | Out-Null
Texto 600 298 360 22 '★ programado explícitamente y validado frente a MATLAB' 10.5 -bold $naranja | Out-Null

if(-not (Test-Path $Salida)){ New-Item -ItemType Directory $Salida | Out-Null }
$sld.Export((Join-Path $Salida 'fig_diagrama.png'), 'PNG', 2880, 990)
$pres.SaveAs((Join-Path $Salida 'diagrama_bloques.pptx'))
$pres.Close(); $pp.Quit()
Write-Host "OK -> $Salida"
