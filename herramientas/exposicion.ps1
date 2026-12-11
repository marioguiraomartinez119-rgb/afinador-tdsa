# Genera las diapositivas de la exposición final (20 min, 2 personas) con PowerPoint por COM:
#   ENTREGAS\Exposicion_A1_Afinador_Guirao_Medina.pptx y .pdf
# Mario: diapositivas 1–8 (≈10 min) · Sergio: 9–16 (≈10 min). El guion está en las notas del orador.
# Diseño: poco texto en la diapositiva (una idea por diapositiva, cifras grandes y la figura como protagonista);
# el detalle está en las notas del orador.
param([string]$Raiz = (Join-Path $PSScriptRoot '..'))
$Raiz = [IO.Path]::GetFullPath($Raiz)
$fig = Join-Path $Raiz 'figuras'
$base = Join-Path $Raiz 'ENTREGAS\Exposicion_A1_Afinador_Guirao_Medina'
Add-Type -AssemblyName System.Drawing
function RGB($r,$g,$b){ return [int]($r + 256*$g + 65536*$b) }
# Paleta (la misma que la app)
$bg    = RGB 246 247 251; $white = RGB 255 255 255; $navy = RGB 11 18 32; $navy2 = RGB 26 44 82
$ink   = RGB 30 41 59;    $mut   = RGB 100 116 139; $line = RGB 226 232 240; $zebra = RGB 241 245 249
$acc   = RGB 59 111 224;  $ok    = RGB 5 150 105;   $amber = RGB 217 119 6; $red = RGB 220 38 38
$ice   = RGB 232 238 247; $mutD  = RGB 148 163 184; $okL = RGB 52 211 153
$TOTAL = 16
$FuenteN = 'Segoe UI'; $FuenteS = 'Segoe UI Semibold'

$pp = New-Object -ComObject PowerPoint.Application
$pres = $pp.Presentations.Add(0)
$pres.PageSetup.SlideWidth = 960; $pres.PageSetup.SlideHeight = 540

# ------------------------------------------------------------------ utilidades
function Caja($sl,$x,$y,$w,$h,$txt,$size,$color=$ink,[switch]$bold,[switch]$centro,[switch]$semi,$fuente=$null){
  $t = $sl.Shapes.AddTextbox(1,$x,$y,$w,$h); $t.TextFrame.WordWrap = -1
  $t.TextFrame.MarginLeft = 0; $t.TextFrame.MarginRight = 0; $t.TextFrame.MarginTop = 0; $t.TextFrame.MarginBottom = 0
  $r = $t.TextFrame.TextRange
  $r.Text = $txt; $r.Font.Name = $FuenteN; $r.Font.Size = [single]$size; $r.Font.Color.RGB = $color
  if($semi){ $r.Font.Name = $FuenteS }
  if($fuente){ $r.Font.Name = $fuente }
  if($bold){ $r.Font.Bold = -1 }
  if($centro){ $r.ParagraphFormat.Alignment = 2 }
  return $t
}
function Forma($sl,$x,$y,$w,$h,$fill,$radio=0.1,$tipo=5){
  $b = $sl.Shapes.AddShape($tipo,$x,$y,$w,$h)
  if($tipo -eq 5){ $b.Adjustments.Item(1) = $radio }
  $b.Fill.Solid(); $b.Fill.ForeColor.RGB = $fill; $b.Line.Visible = 0; $b.Shadow.Visible = 0
  return $b
}
function Sombra($b){
  $b.Shadow.Visible = -1; $b.Shadow.ForeColor.RGB = (RGB 15 23 42); $b.Shadow.Transparency = 0.9
  $b.Shadow.OffsetX = 0; $b.Shadow.OffsetY = 3; $b.Shadow.Blur = 12
}
function Tarjeta($sl,$x,$y,$w,$h,$fill=$white){ $b = Forma $sl $x $y $w $h $fill 0.06; Sombra $b; return $b }
function Diapo($n,$seccion,$titulo,$idea,$quien){
  $sl = $pres.Slides.Add($n, 12)
  $sl.FollowMasterBackground = 0; $sl.Background.Fill.Solid(); $sl.Background.Fill.ForeColor.RGB = $bg
  $tag = Caja $sl 40 24 600 16 ("{0:D2}  ·  {1}" -f $n, $seccion.ToUpper()) 10.5 $acc -bold
  $tag.TextFrame2.TextRange.Font.Spacing = 1.5
  Caja $sl 40 42 880 40 $titulo 28 $navy -semi | Out-Null
  if($idea){ Caja $sl 40 82 880 24 $idea 14 $mut | Out-Null }
  Caja $sl 40 514 500 14 'Afinador de instrumentos  ·  Tema A1  ·  TDSA 2026-27' 9 $mutD | Out-Null
  $p = Forma $sl 812 509 108 20 (RGB 230 236 248) 0.5
  $r = $p.TextFrame.TextRange; $r.Text = "$quien  ·  $n / $TOTAL"; $r.Font.Name = $FuenteN; $r.Font.Size = 9; $r.Font.Color.RGB = $acc; $r.Font.Bold = -1
  $p.TextFrame.MarginTop = 0; $p.TextFrame.MarginBottom = 0
  return $sl
}
function Notas($sl,$txt){ $sl.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = $txt }
# Imagen ajustada a la caja sin deformar y centrada
function Foto($sl,$ruta,$x,$y,$w,$h){
  $im = [System.Drawing.Image]::FromFile($ruta); $ar = $im.Width / $im.Height; $im.Dispose()
  $ww = $w; $hh = $w / $ar; if($hh -gt $h){ $hh = $h; $ww = $h * $ar }
  return $sl.Shapes.AddPicture($ruta, 0, -1, $x + ($w-$ww)/2, $y + ($h-$hh)/2, $ww, $hh)
}
# Figura de MATLAB sobre una tarjeta blanca
function Figura($sl,$archivo,$x,$y,$w,$h){ Tarjeta $sl $x $y $w $h | Out-Null; Foto $sl (Join-Path $fig $archivo) ($x+10) ($y+10) ($w-20) ($h-20) | Out-Null }
# Captura de la app dentro de un marco de móvil
function Movil($sl,$archivo,$x,$y,$h){
  $ruta = Join-Path $fig $archivo
  $im = [System.Drawing.Image]::FromFile($ruta); $ar = $im.Width / $im.Height; $im.Dispose()
  $w = ($h - 16) * $ar + 16
  $m = Forma $sl $x $y $w $h (RGB 20 26 40) 0.09; Sombra $m; $m.Shadow.Transparency = 0.75; $m.Shadow.Blur = 24; $m.Shadow.OffsetY = 8
  $sl.Shapes.AddPicture($ruta, 0, -1, $x + 8, $y + 8, $w - 16, $h - 16) | Out-Null
  return $w
}
# Cifra grande con su explicación
function Cifra($sl,$x,$y,$w,$h,$num,$txt,$color=$acc,$tam=30){
  Tarjeta $sl $x $y $w $h | Out-Null
  Caja $sl ($x+16) ($y+12) ($w-32) ($tam*1.3) $num $tam $color -bold | Out-Null
  Caja $sl ($x+16) ($y+16+$tam*1.3) ($w-32) ($h-$tam*1.3-22) $txt 11.5 $mut | Out-Null
}
# Tarjeta con barra de color, título y texto
function Nota($sl,$x,$y,$w,$h,$color,$tit,$txt,$tamT=13.5,$tam=11.5){
  Tarjeta $sl $x $y $w $h | Out-Null
  Forma $sl ($x) ($y+12) 4 ($h-24) $color 0 1 | Out-Null
  Caja $sl ($x+20) ($y+11) ($w-34) 20 $tit $tamT $ink -semi | Out-Null
  if($txt){ Caja $sl ($x+20) ($y+13+$tamT*1.45) ($w-34) ($h-34) $txt $tam $mut | Out-Null }
}
# Recuadro oscuro con las fórmulas
function Formula($sl,$x,$y,$w,$h,$txt,$size=14){
  $b = Forma $sl $x $y $w $h $navy 0.07
  $b.TextFrame.MarginLeft = 18; $b.TextFrame.MarginRight = 14; $b.TextFrame.WordWrap = -1
  $r = $b.TextFrame.TextRange; $r.Text = $txt; $r.Font.Name = 'Cambria Math'; $r.Font.Size = [single]$size; $r.Font.Color.RGB = $ice
  $r.ParagraphFormat.Alignment = 1; $r.ParagraphFormat.SpaceAfter = 3
  return $b
}
# Píldora de texto
function Chip($sl,$x,$y,$w,$h,$txt,$fill,$color,$size=11){
  $b = Forma $sl $x $y $w $h $fill 0.5
  $b.TextFrame.MarginLeft = 8; $b.TextFrame.MarginRight = 8; $b.TextFrame.MarginTop = 0; $b.TextFrame.MarginBottom = 0
  $r = $b.TextFrame.TextRange; $r.Text = $txt; $r.Font.Name = $FuenteS; $r.Font.Size = [single]$size; $r.Font.Color.RGB = $color
  return $b
}
# Flujo de bloques con flechas (pentágono + chevrones)
function Flujo($sl,$x,$y,$w,$h,$pasos,$colores,$size=11.5){
  $n = $pasos.Count; $paso = ($w + 10*($n-1)) / $n
  for($i=0;$i -lt $n;$i++){
    $tipo = if($i -eq 0){ 51 } else { 52 }
    $b = $sl.Shapes.AddShape($tipo, $x + $i*($paso-10), $y, $paso, $h)
    $b.Adjustments.Item(1) = 0.28
    $b.Fill.Solid(); $b.Fill.ForeColor.RGB = $colores[$i % $colores.Count]; $b.Line.Visible = 0
    $b.TextFrame.MarginLeft = 22; $b.TextFrame.MarginRight = 16; $b.TextFrame.WordWrap = -1
    $r = $b.TextFrame.TextRange; $r.Text = $pasos[$i]; $r.Font.Name = $FuenteS; $r.Font.Size = [single]$size; $r.Font.Color.RGB = $white
  }
}
# Puntos cortos con viñeta de color
function Puntos($sl,$x,$y,$w,$h,$items,$size=14){
  $t = $sl.Shapes.AddTextbox(1,$x,$y,$w,$h); $t.TextFrame.WordWrap = -1
  $t.TextFrame.MarginLeft = 0; $t.TextFrame.MarginRight = 0
  $r = $t.TextFrame.TextRange
  $r.Text = (($items | ForEach-Object { '●  ' + $_[1] }) -join "`r")
  $r.Font.Name = $FuenteN; $r.Font.Size = [single]$size; $r.Font.Color.RGB = $ink
  $r.ParagraphFormat.SpaceAfter = 10
  for($i=1; $i -le $items.Count; $i++){ $m = $r.Paragraphs($i,1).Characters(1,1); $m.Font.Color.RGB = $items[$i-1][0]; $m.Font.Size = [single]($size-3) }
  return $t
}
# Tabla limpia: cabecera oscura, filas alternas, sin bordes
function Tabla($sl,$x,$y,$filas,$anchos,$size=11.5,$resaltar=@(),$alto=24){
  $nf = $filas.Count; $nc = $filas[0].Count
  $tb = $sl.Shapes.AddTable($nf, $nc, $x, $y, ($anchos | Measure-Object -Sum).Sum, $alto*$nf)
  for($c=1;$c -le $nc;$c++){ $tb.Table.Columns($c).Width = $anchos[$c-1] }
  for($r=1;$r -le $nf;$r++){
    for($c=1;$c -le $nc;$c++){
      $cell = $tb.Table.Cell($r,$c); $sh = $cell.Shape; $tr = $sh.TextFrame.TextRange
      $tr.Text = $filas[$r-1][$c-1]; $tr.Font.Size = [single]$size; $tr.Font.Name = $FuenteN; $tr.Font.Color.RGB = $ink
      $sh.TextFrame.MarginTop = 3; $sh.TextFrame.MarginBottom = 3; $sh.TextFrame.MarginLeft = 9; $sh.TextFrame.VerticalAnchor = 3
      $sh.Fill.Solid()
      if($r -eq 1){ $sh.Fill.ForeColor.RGB = $navy; $tr.Font.Color.RGB = $white; $tr.Font.Name = $FuenteS }
      elseif($resaltar -contains $r){ $sh.Fill.ForeColor.RGB = (RGB 220 245 234); $tr.Font.Name = $FuenteS; $tr.Font.Color.RGB = (RGB 4 108 78) }
      elseif($r % 2 -eq 0){ $sh.Fill.ForeColor.RGB = $white } else { $sh.Fill.ForeColor.RGB = $zebra }
      for($k=1;$k -le 4;$k++){ try { $cell.Borders.Item($k).Visible = 0 } catch { try { $cell.Borders.Item($k).Transparency = 1 } catch {} } }
    }
    $tb.Table.Rows($r).Height = $alto
  }
  return $tb
}

# =============================================================== MARIO (1–8)
# ---------------------------------------------------------------- 1. portada
$s = $pres.Slides.Add(1, 12)
$s.FollowMasterBackground = 0; $s.Background.Fill.TwoColorGradient(1, 1)
$s.Background.Fill.ForeColor.RGB = $navy2; $s.Background.Fill.BackColor.RGB = $navy
$halo = $s.Shapes.AddShape(9, 600, 90, 340, 380); $halo.Fill.Solid(); $halo.Fill.ForeColor.RGB = $okL; $halo.Fill.Transparency = 0.82; $halo.Line.Visible = 0; $halo.SoftEdge.Radius = 60
Foto $s (Join-Path $Raiz 'webapp\icon-512.png') 60 70 76 76 | Out-Null
$t = Caja $s 60 170 520 16 'TEMA A1  ·  TRATAMIENTO DIGITAL DE SEÑAL APLICADO 2026-27' 10.5 $okL -bold; $t.TextFrame2.TextRange.Font.Spacing = 1.5
Caja $s 58 190 520 70 'Afinador' 56 $white -semi | Out-Null
Caja $s 60 265 500 60 "La nota y su desviación en cents, en tiempo real,`rcon FIR, diezmado y YIN" 18 $ice | Out-Null
Caja $s 60 345 500 24 'Mario Guirao Martínez' 17 $white -semi | Out-Null
Caja $s 60 370 500 24 'Sergio Antonio Medina Campillo' 17 $white -semi | Out-Null
Chip $s 60 430 430 30 'Pruébalo:  marioguiraomartinez119-rgb.github.io/afinador-tdsa' (RGB 30 45 78) (RGB 143 176 255) 11.5 | Out-Null
Movil $s 'portada_app_rec.png' 655 40 460 | Out-Null
Notas $s @'
MARIO · 0:00–0:30
Buenas tardes. Somos Mario y Sergio y hemos hecho el tema A1: un afinador de instrumentos que funciona en el navegador del móvil.
Os lo enseñamos funcionando y después os explicamos qué hay por dentro: cómo pasamos del sonido del micrófono a una nota y a un número de cents. Yo os cuento la adquisición, el filtro y el diezmado, y Sergio el algoritmo que encuentra la nota y los resultados.
'@

# ---------------------------------------------------------------- 2. demo
$s = Diapo 2 'Demostración' 'Qué hace la app' 'Tocas una nota → te dice cuál es y cuántos cents se desvía' 'Mario'
$pasos = @(
  @('Generador a 440 Hz', 'El móvil marca La4 y ≈ 0 c: lo que se ve es el error del afinador'),
  @('Generador a +20 c', 'La aguja va a +20 y el estroboscopio gira a f0 − fref ≈ 5 Hz'),
  @('Flauta dulce: Do5, La5, Re6', 'Por encima de 1 kHz el modo automático pasa solo a ×2'),
  @('Modo «Guitarra»', 'Compara con la cuerda más cercana: «tensa» o «afloja»'))
for($i=0;$i -lt 4;$i++){
  $y = 122 + $i*92
  Tarjeta $s 40 $y 540 82 | Out-Null
  $c = Forma $s 58 ($y+21) 40 40 $acc 0 9
  $r = $c.TextFrame.TextRange; $r.Text = "$($i+1)"; $r.Font.Name = $FuenteS; $r.Font.Size = 16; $r.Font.Color.RGB = $white
  Caja $s 116 ($y+16) 450 22 $pasos[$i][0] 15 $ink -semi | Out-Null
  Caja $s 116 ($y+42) 450 30 $pasos[$i][1] 12 $mut | Out-Null
}
Movil $s 'mem_guitarra_rec.png' 655 112 384 | Out-Null
Notas $s @'
MARIO · 0:30–2:30 (demo)
Preparación: el portátil con la app abierta en «Generador» y el volumen a la mitad; el móvil con la app en GitHub Pages y el micrófono ya activado. Si algo falla, poned el vídeo.
1) En el portátil toco La4, 440 Hz. El móvil marca La4 y unos 0 cents: el generador da una frecuencia exacta, así que lo que veis es el error del afinador.
2) Subo el generador 20 cents: la aguja se va a +20 y el estroboscopio empieza a girar hacia la derecha. Gira a f0 − fref, unos 5 Hz, que es la frecuencia de batido entre la nota y la referencia.
3) Ahora la flauta: Do5, La5 y una nota aguda. Por encima de 1 kHz la app cambia sola de modo; Sergio contará por qué.
4) Si cambio a «Guitarra», se compara con la cuerda más cercana y dice si hay que tensar o aflojar.
(Además tiene la pestaña «Por dentro», con el espectro y la función de YIN de cada trama, el generador de tonos y las medidas con exportación a CSV.)
'@

# ---------------------------------------------------------------- 3. problema
$s = Diapo 3 'El problema' 'Afinar es medir f0 en cents' 'Error de pocos cents, sin equivocarse de octava, en tiempo real' 'Mario'
Formula $s 40 122 440 96 "n = round(69 + 12·log₂(f₀/440))`rf_ref = 440 · 2^((n − 69)/12)`rc = 1200 · log₂(f₀ / f_ref)     100 c = 1 semitono" 15 | Out-Null
Cifra $s 40 230 140 104 '1 c' '0,05 Hz en Mi2 · 1,36 Hz en Re7' $acc 26
Cifra $s 190 230 140 104 '±5 c' 'umbral de «afinada»: lo que distingue el oído' $ok 26
Cifra $s 340 230 140 104 '23 /s' 'estimaciones, una cada 43 ms' $acc 26
Nota $s 40 346 440 74 $red 'Error de octava = 1200 c' 'Decir Mi3 cuando suena Mi2: el peor fallo de un afinador.'
# rangos de frecuencia en escala logarítmica
Tarjeta $s 500 122 420 300 | Out-Null
Caja $s 520 136 380 20 'Rango de frecuencias (escala logarítmica)' 13 $ink -semi | Out-Null
$x0 = 610; $wb = 290; $lmin = [Math]::Log10(50); $lmax = [Math]::Log10(3000)
function Xf($f){ return $x0 + $wb * ([Math]::Log10($f) - $lmin) / ($lmax - $lmin) }
$rangos = @(@('Guitarra',82,330,(RGB 148 163 184)), @('Ukelele',262,440,(RGB 148 163 184)), @('Voz',80,1000,(RGB 148 163 184)), @('Flauta dulce',523,2349,$amber), @('La app',60,2600,$acc))
foreach($fq in 100,300,1000,3000){ $lx = Xf $fq; $ln = $s.Shapes.AddLine($lx, 170, $lx, 386); $ln.Line.ForeColor.RGB = $line; $ln.Line.DashStyle = 4
  Caja $s ($lx-30) 390 60 14 $(if($fq -ge 1000){ "$($fq/1000) kHz" } else { "$fq Hz" }) 9.5 $mut -centro | Out-Null }
for($i=0;$i -lt $rangos.Count;$i++){
  $y = 176 + $i*42; $rg = $rangos[$i]
  Caja $s 520 ($y+2) 88 16 $rg[0] 11.5 $ink | Out-Null
  $a = Xf $rg[1]; $b = Xf $rg[2]
  Forma $s $a $y ($b-$a) 20 $rg[3] 0.5 | Out-Null
}
Caja $s 500 436 420 40 'Sólo tenemos flautas dulces: por eso el rango llega a 2,6 kHz.' 13 $amber -semi | Out-Null
Notas $s @'
MARIO · 2:30–3:45
Para afinar hay que medir la frecuencia fundamental f0 y compararla con la nota temperada más cercana. Con la numeración MIDI, La4 es la 69 y cada semitono suma uno: n = round(69 + 12 log2(f0/440)). La desviación se mide en cents: 1200 log2(f0/fref). Cien cents son un semitono.
El cent es una medida relativa: un cent en un Mi2 son 5 centésimas de hercio y en un Re7 más de un hercio. Por eso no basta con una resolución fija en hercios.
Queremos un error de pocos cents; el oído distingue unos 5. Y sobre todo no queremos equivocarnos de octava, porque eso es decir una nota completamente distinta.
El rango va de 60 a 2600 Hz. Llega tan arriba porque no tenemos guitarra, sólo flautas dulces, y la soprano llega a 2349 Hz.
'@

# ---------------------------------------------------------------- 4. diagrama
$s = Diapo 4 'Arquitectura' 'Diagrama de bloques' 'Frecuencia de muestreo, formato y tamaño de bloque en cada punto' 'Mario'
Figura $s 'fig_diagrama.png' 40 116 880 334
Chip $s 40 462 300 32 '1 · Adquisición y diezmado: 48 → 12/24 kHz' (RGB 224 234 252) $acc 11 | Out-Null
Chip $s 350 462 320 32 '2 · Estimación: YIN → interpolación → mediana → cents' (RGB 220 245 234) $ok 11 | Out-Null
Chip $s 680 462 240 32 '★ Programado a mano y validado' (RGB 254 239 214) $amber 11 | Out-Null
Notas $s @'
MARIO · 3:45–5:15
Este es el recorrido de la señal. Arriba, la adquisición: el micrófono da muestras a 48 kHz en bloques de 2048. Guardamos el último segundo en un búfer circular y cogemos las últimas 4155 muestras. Las filtramos con un FIR paso bajo y diezmamos por 4: quedan 1024 muestras a 12 kHz, 85 milisegundos.
Abajo, la estimación: YIN busca el periodo de la señal, la interpolación parabólica lo afina por debajo de una muestra, descartamos silencios y tramas dudosas, suavizamos con una mediana y calculamos la nota y los cents.
Los cuatro bloques con estrella están programados por nosotros, sin librerías, y los hemos comparado con MATLAB. Cada bloque de 2048 muestras produce una estimación: 23 por segundo.
'@

# ---------------------------------------------------------------- 5. adquisición
$s = Diapo 5 'Adquisición' 'El micrófono del móvil como ADC' 'Web Audio API en el navegador' 'Mario'
Flujo $s 40 122 880 54 @('Micrófono · 48 kHz, float32', 'Bloques de 2048 · 43 ms', 'Búfer circular de 1 s', 'Trama: 4155 muestras, solape 50 %') @($navy2, $acc, (RGB 79 70 229), $ok) 12
Formula $s 40 196 400 132 "getUserMedia({ audio: {`r    echoCancellation: false,`r    noiseSuppression: false,`r    autoGainControl:  false } })" 13 | Out-Null
Caja $s 40 342 400 60 'Todo se calcula con la fs real del dispositivo: a 44,1 kHz el FIR se rediseña solo.' 12.5 $mut | Out-Null
Nota $s 460 196 460 92 $amber 'Sin control de ganancia, supresión de ruido ni cancelación de eco' 'Están pensados para llamadas y atenúan un tono sostenido.' 13
Nota $s 460 298 460 92 $acc 'Sólo en HTTPS (o localhost)' 'El navegador no da el micrófono en http → la publicamos en GitHub Pages.' 13
Nota $s 460 400 460 92 $red 'El micrófono del móvil es un paso alto en ~150 Hz' 'Atenúa la fundamental de las notas graves: será clave más adelante.' 13
Notas $s @'
MARIO · 5:15–6:15
El navegador nos da el micrófono con la Web Audio API: muestras en coma flotante a 48 kHz, en bloques de 2048, unos 43 ms. Cada vez que llega un bloque, lo metemos en un búfer de un segundo y analizamos las últimas 4155 muestras. Como el bloque mide la mitad que la trama, las tramas se solapan un 50 %.
Dos detalles prácticos. Primero, el navegador procesa el micrófono para videollamadas: control de ganancia, supresión de ruido y cancelación de eco. Con un tono sostenido, la supresión de ruido lo trata como ruido y lo atenúa, así que lo desactivamos. Segundo, sólo da acceso al micrófono en páginas HTTPS; por eso la publicamos en GitHub Pages.
Además, el micrófono del móvil casi no capta por debajo de 150 Hz. Esto va a ser importante con las notas graves.
'@

# ---------------------------------------------------------------- 6. FIR
$s = Diapo 6 'Filtro antialiasing' 'FIR por el método de ventanas' 'Antes de diezmar hay que quitar todo lo que hay por encima de fs/(2D) = 6 kHz' 'Mario'
Formula $s 40 122 420 96 "h[n] = w[n] · (2f_c/f_s) · sinc(2f_c/f_s · (n − M))`rw[n] = 0,54 − 0,46·cos(2πn/(L − 1))    Hamming`rM = (L − 1)/2,    Σ h[n] = 1" 13.5 | Out-Null
Cifra $s 40 230 133 98 '63' 'coeficientes (L)' $acc 28
Cifra $s 183 230 134 98 '4,25 kHz' 'frecuencia de corte' $acc 22
Cifra $s 327 230 133 98 '≥ 55 dB' 'de atenuación por encima de 6 kHz' $ok 22
Nota $s 40 340 420 74 $acc 'Fase lineal' 'Retardo constante de 31 muestras (0,65 ms): no deforma la onda.'
Nota $s 40 422 420 72 $amber '¿Por qué Hamming?' 'Lóbulos a −53 dB; con la rectangular, −21 dB, y el aliasing pasaría.'
Figura $s 'fig_fir.png' 476 122 444 372
Notas $s @'
MARIO · 6:15–7:45
Al diezmar por 4 nos quedamos con una de cada cuatro muestras, así que la nueva frecuencia de Nyquist es 6 kHz. Todo lo que haya por encima se replegaría sobre la banda útil. Por eso antes filtramos con un paso bajo.
Lo diseñamos por el método de ventanas: la respuesta ideal de un paso bajo es una sinc; la truncamos a 63 coeficientes centrados en M = 31 y la multiplicamos por una ventana de Hamming para que los lóbulos secundarios bajen a unos −53 dB. Con una ventana rectangular se quedarían en −21 dB.
Con 63 coeficientes la transición mide unos 2,5 kHz: dejamos pasar hasta 3 kHz, que cubre la nota más aguda, y a partir de 6 kHz atenuamos más de 55 dB, como se ve en la gráfica.
Como es simétrico, tiene fase lineal: retrasa todo 31 muestras, menos de un milisegundo, y no deforma la onda. Para medir un periodo un retardo constante no importa.
'@

# ---------------------------------------------------------------- 7. diezmado
$s = Diapo 7 'Diezmado' 'Diezmar ×4 para calcular menos' 'Sólo se calculan las muestras que se conservan' 'Mario'
Tarjeta $s 40 122 420 118 | Out-Null
Caja $s 58 130 160 70 '11,5×' 46 $acc -bold | Out-Null
Caja $s 222 142 222 80 "menos cálculo por trama:`r229 000 frente a 2,6 millones de multiplicaciones" 12.5 $mut | Out-Null
Formula $s 40 252 420 70 "y[m] = Σₖ h[k] · x[(L − 1) + mD − k]`rY(e^jω) = (1/D) · Σₖ X_f(e^j(ω − 2πk)/D)" 13 | Out-Null
Nota $s 40 334 420 78 $amber 'Precio: la resolución' 'A 12 kHz, 1 muestra de error = 1731/τ cents (47 c en Mi4) → hay que interpolar.'
Nota $s 40 420 420 74 $amber 'Flauta (2,3 kHz)' 'El periodo se queda en 5 muestras → modo ×2 (24 kHz).'
Figura $s 'fig_diezmado.png' 476 122 444 372
Notas $s @'
MARIO · 7:45–9:15
Diezmar es quedarse con una de cada D muestras. En frecuencia, el espectro se estira D veces y aparecen D copias; si la señal tenía algo por encima de π/D, las copias se solapan y eso es el aliasing. En la gráfica se ve: una interferencia de 7 kHz, sin filtro, aparece en 5 kHz; con el FIR desaparece.
No calculamos el filtrado completo para luego tirar tres de cada cuatro muestras: evaluamos la convolución sólo en las 1024 salidas que nos quedamos. Son 64 000 productos, cuatro veces menos. Es la misma idea que la estructura polifase.
¿Para qué diezmar? El coste de YIN es proporcional a la longitud de la trama por el retardo máximo, y los dos se dividen por 4. Pasamos de 2,6 millones de multiplicaciones por trama a 229 000.
El precio es la resolución: a 12 kHz un periodo tiene menos muestras y una muestra de error en el periodo son muchos cents. Lo arreglamos con la interpolación, y en las notas de la flauta diezmamos sólo por 2.
'@

# ---------------------------------------------------------------- 8. validación
$s = Diapo 8 'Validación' 'Validación frente a MATLAB' 'Las mismas muestras de entrada en JavaScript y en MATLAB' 'Mario'
Flujo $s 40 122 880 50 @('Mismo ruido (Park-Miller) en los dos lenguajes', 'La web exporta h, y[m], d''(τ) y f0 en JSON', 'validar_bloques.m los compara') @($navy2, $acc, $ok) 12
Tabla $s 40 190 @(
  @('Comparación','Diferencia máx.'),
  @('FIR propio frente a fir1','5,6·10⁻¹⁷'),
  @('Diezmado frente a filter','1,1·10⁻¹⁵'),
  @('FIR: JS frente a MATLAB','8,7·10⁻¹⁹'),
  @('Diezmado: JS frente a MATLAB','4,4·10⁻¹⁶'),
  @('d''(τ): JS frente a MATLAB','2,9·10⁻¹⁵'),
  @('f0: JS frente a MATLAB','idéntica'),
  @('|H| a 7 kHz','−59 dB')) @(260,170) 12 @() 25 | Out-Null
Tarjeta $s 500 190 420 138 | Out-Null
Caja $s 520 200 380 64 '≈ 10⁻¹⁵' 44 $ok -bold | Out-Null
Caja $s 520 268 380 50 'Diferencias del orden de la precisión de la coma flotante (2,2·10⁻¹⁶): las dos implementaciones calculan lo mismo.' 12 $mut | Out-Null
Cifra $s 500 340 205 100 '−59 dB' 'la interferencia de 7 kHz tras el FIR' $acc 24
Cifra $s 715 340 205 100 '109,99898' 'Hz: la misma f0 en JS y en MATLAB' $acc 22
Caja $s 500 458 420 24 '→ Sergio: cómo encontramos la nota' 14 $acc -semi | Out-Null
Notas $s @'
MARIO · 9:15–10:15
El enunciado pide validar el bloque programado frente a MATLAB con las mismas muestras. Lo hicimos en dos niveles.
Primero, nuestras funciones de MATLAB frente a las de la toolbox: nuestro diseño de FIR da los mismos coeficientes que fir1 con ventana de Hamming, y nuestro diezmado lo mismo que filter seguido de submuestreo.
Segundo, JavaScript frente a MATLAB. Para que las muestras sean idénticas generamos el ruido con el mismo generador congruencial en los dos lenguajes. La web exporta los coeficientes, la salida del diezmador, la función de YIN y la frecuencia, y MATLAB los compara. Las diferencias son de 10 a la −15, que es la precisión de la coma flotante: calculan exactamente lo mismo. Y el filtro deja la interferencia de 7 kHz a −59 dB.
Le paso la palabra a Sergio.
'@

# =============================================================== SERGIO (9–16)
# ---------------------------------------------------------------- 9. YIN
$s = Diapo 9 'Estimación de f0' 'YIN: buscar el periodo' 'El retardo τ en que la señal se parece a sí misma · de Cheveigné y Kawahara (2002)' 'Sergio'
Formula $s 40 122 410 124 "d(τ) = Σⱼ (x[j] − x[j + τ])²`rd'(τ) = d(τ) / [ (1/τ)·Σ d(k) ],   d'(0) = 1`rτ = primer retardo con d'(τ) < 0,15`rf₀ = f_s' / τ*,    confianza = 1 − d'(τ)" 14 | Out-Null
Puntos $s 40 266 410 230 @(
  @($acc, 'd(τ) es la autocorrelación «al revés»: un mínimo en el periodo'),
  @($acc, 'Normalizar: d''(0) = 1 y vale un umbral fijo de 0,15'),
  @($ok,  'El PRIMER mínimo bajo el umbral, no el global: así no baja una octava'),
  @($acc, 'τ ∈ [4, 200] a 12 kHz → de 60 Hz a 3 kHz')) 14 | Out-Null
Figura $s 'fig_yin.png' 466 122 454 372
Notas $s @'
SERGIO · 10:15–12:15
Para saber la nota necesitamos el periodo. La idea de YIN es muy intuitiva: comparamos la señal con una copia retrasada τ muestras. Arriba veis que con un retraso de un periodo, 108 muestras, las dos curvas casi coinciden; con medio periodo no se parecen nada.
Lo medimos con la función diferencia: la suma de los cuadrados de la resta. Se anula en el periodo y en sus múltiplos. Si desarrolláis el cuadrado sale la autocorrelación: es lo mismo que buscar el máximo de la autocorrelación, pero buscando un mínimo.
El problema es que d vale cero en τ = 0 y es pequeña para retardos pequeños. Por eso se divide por su media acumulada: d' empieza en 1 y sólo cae cerca de cero en el periodo. Así podemos usar un umbral fijo de 0,15.
Y cogemos el primer retardo que baja del umbral, no el mínimo global: en 2P o 3P la señal también se parece a sí misma y, con ruido, cualquiera podría ser el mínimo; quedarnos con el primero evita equivocarnos una octava por debajo. Aquí sale τ = 107,98, es decir, 111,13 Hz. La ventana es de W = 824 muestras, al menos 4 periodos a 60 Hz.
'@

# ---------------------------------------------------------------- 10. octava
$s = Diapo 10 'Por qué YIN' '¿Por qué no basta con el pico de la FFT?' 'Con el micrófono del móvil, el armónico más fuerte no siempre es la fundamental' 'Sergio'
Figura $s 'fig_octava.png' 40 122 560 300
Caja $s 40 436 560 56 'Como la «fundamental ausente»: el oído (y YIN) reconocen la nota por la periodicidad de los armónicos, aunque la fundamental sea débil.' 12.5 $mut | Out-Null
Tarjeta $s 620 122 300 150 | Out-Null
Caja $s 640 132 260 64 '40 %' 48 $red -bold | Out-Null
Caja $s 640 200 260 60 'errores de octava con el pico de la FFT (100 % en Mi2 y La2)' 12 $mut | Out-Null
Tarjeta $s 620 284 300 150 | Out-Null
Caja $s 640 294 260 64 '0 %' 48 $ok -bold | Out-Null
Caja $s 640 362 260 60 'con YIN: usa la forma de onda completa, no un pico' 12 $mut | Out-Null
Caja $s 620 446 300 50 'En Mi2 el 2.º armónico (164 Hz) llega 6 dB por encima de la fundamental.' 11.5 $mut | Out-Null
Notas $s @'
SERGIO · 12:15–13:15
Lo primero que se le ocurre a cualquiera es hacer la FFT y buscar el pico más alto. Con el micrófono del móvil eso falla. Aquí tenéis un Mi2 de guitarra: el micrófono atenúa los graves y el segundo armónico, a 164 Hz, sale 6 dB por encima de la fundamental. El pico más alto está una octava por encima y el afinador diría Mi3.
En nuestras medidas, el pico de la FFT se equivoca de octava en el 40 % de los casos, siempre en las cuerdas graves.
YIN no tiene ese problema porque no busca un pico del espectro sino la periodicidad de la forma de onda entera: aunque la fundamental sea débil, la señal sigue repitiéndose cada 1/82 segundos. Es lo mismo que hace nuestro oído con la fundamental ausente.
'@

# ---------------------------------------------------------------- 11. interpolación
$s = Diapo 11 'Interpolación' 'Resolución por debajo de una muestra' 'Una parábola por los tres puntos alrededor del mínimo de d(τ)' 'Sergio'
Formula $s 40 122 420 84 "τ* = τ + [d(τ−1) − d(τ+1)] / [2·(d(τ−1) − 2d(τ) + d(τ+1))]`r1 muestra de error:  Δc ≈ 1731/τ cents" 13 | Out-Null
Tarjeta $s 40 218 420 108 | Out-Null
Caja $s 58 228 390 50 '47 c  →  1,4 c' 34 $ok -bold | Out-Null
Caja $s 58 280 390 40 'error máximo de 60 a 1000 Hz, sin y con interpolar (50 veces mejor)' 12 $mut | Out-Null
Nota $s 40 338 420 76 $amber 'Sobre d(τ), no sobre d''(τ)' 'La normalización deforma la parábola: 6,3 c → 1,4 c.'
Nota $s 40 422 420 72 $acc 'Es lo que permite diezmar' 'Recupera la resolución que se pierde al bajar a 12 kHz.'
Figura $s 'fig_interpolacion.png' 476 122 444 372
Notas $s @'
SERGIO · 13:15–14:30
YIN da el periodo en un número entero de muestras, y a 12 kHz eso es muy grueso: un error de una muestra son unos 1731/τ cents, 47 cents en un Mi4. Inaceptable para un afinador.
La solución es pasar una parábola por el mínimo y sus dos vecinos y quedarnos con el vértice: la fórmula de arriba. En la gráfica, la curva naranja es el error sin interpolar, que crece con la frecuencia, y la azul con interpolación: menos de 1,4 cents en todo el rango.
Un detalle que nos costó encontrar: al principio interpolábamos sobre d', la normalizada, y el error llegaba a 6 cents. La normalización depende de τ y deforma la parábola; interpolando sobre d, como dice el artículo, baja a 1,4.
'@

# ---------------------------------------------------------------- 12. resultados guitarra
$s = Diapo 12 'Resultados' 'Comparación de configuraciones' 'Guitarra sintética con micrófono de móvil · 120 notas · ±50 c · SNR = 20 dB' 'Sergio'
Tabla $s 40 122 @(
  @('Configuración','|err| med.','> 50 c','mult./trama'),
  @('C1 · YIN ×4, 85 ms (app)','1,9 c','0 %','229 k'),
  @('C2 · YIN ×4, 171 ms','2,5 c','0 %','499 k'),
  @('C3 · YIN 48 kHz, 85 ms','2,0 c','0 %','2 637 k'),
  @('C4 · pico de la FFT','0,9 c *','40 %','≈ 25 k')) @(220,90,70,135) 11.5 @(2) 25 | Out-Null
Caja $s 40 252 515 14 '* sólo cuando acierta la octava' 9.5 $mut | Out-Null
Nota $s 40 274 515 70 $acc '1 · Diezmar ×4 no empeora' '1,9 frente a 2,0 c, con 11,5 veces menos cálculo.'
Nota $s 40 350 515 70 $acc '2 · Los ~2 c son un sesgo, no ruido' 'Inarmonicidad de la cuerda: con B = 0 baja a 0,03 c.'
Nota $s 40 426 515 70 $ok '3 · Robusto frente al ruido' '0 % de errores desde 5 dB; el FIR quita el 82 % de la banda de ruido.'
Figura $s 'fig_errores_snr.png' 572 122 348 374
Notas $s @'
SERGIO · 14:30–16:00
Para comparar configuraciones usamos cuerdas sintéticas con frecuencia conocida: síntesis de armónicos con el modelo del micrófono del móvil y ruido. 120 notas desafinadas al azar.
Primera conclusión: diezmando por 4 el error es el mismo que sin diezmar, 1,9 frente a 2 cents, con once veces menos cálculo (en JavaScript, 0,25 ms frente a 1,93 ms por trama).
Segunda: con la trama el doble de larga no mejora; empeora un poco. Eso nos dijo que el error que queda no es ruido sino un sesgo: en una cuerda real los armónicos están un poco por encima de k·f0, la inarmonicidad. Lo comprobamos repitiendo la medida sin inarmonicidad: el error baja a 0,03 cents.
Tercera, el ruido: en la gráfica, YIN a 12 kHz no se equivoca nunca con 5 dB de SNR o más. Sin diezmar necesita 10 dB, porque el filtro del diezmador también quita ruido. Y el pico de la FFT se queda en el 40 % haga el ruido que haga.
'@

# ---------------------------------------------------------------- 13. flauta
$s = Diapo 13 'Rango agudo' 'La flauta dulce: hasta 2,35 kHz' 'A 12 kHz una nota de 2,35 kHz tiene un periodo de sólo 5,1 muestras' 'Sergio'
Figura $s 'fig_rango_flauta.png' 40 122 460 266
Tabla $s 520 122 @(
  @('Flauta Do5–Re7','|err| máx.','errores','mult.'),
  @('×4, fmax 1500 Hz','4,5 c','20 %','229 k'),
  @('×4, fmax 2600 Hz','8,4 c','0 %','229 k'),
  @('×2 (24 kHz)','1,1 c','0 %','788 k'),
  @('sin diezmar','1,0 c','0 %','2 637 k'),
  @('automático (app)','1,3 c','0 %','229 + 788 k')) @(140,75,65,120) 11 @(6) 25 | Out-Null
Caja $s 520 286 400 90 'Trampa: la 1.ª etapa busca hasta 3 kHz. Si sólo llegara a 1,5 kHz, un Sol6 (1568 Hz) saldría como 784 Hz y no pasaría a la 2.ª.' 12 $mut | Out-Null
Nota $s 40 400 286 94 $amber 'Pocas muestras por periodo' 'd(τ) ya no es parabólica: hasta 11 c de error.' 13
Nota $s 337 400 286 94 $ok 'Modo automático' 'Analiza a 12 kHz y, si f0 > 1 kHz, repite a 24 kHz.' 13
Nota $s 634 400 286 94 $acc 'Coste' '×2 es 3,4× más caro que ×4, pero 3,3× más barato que no diezmar.' 13
Notas $s @'
SERGIO · 16:00–17:30
Como sólo tenemos flautas, comprobamos el rango agudo. La flauta dulce soprano llega a Re7, 2349 Hz. A 12 kHz su periodo es de 5 muestras: si dejamos el rango hasta 1500 Hz, el Re7 ni se busca y falla siempre; si lo ampliamos, la parábola ya no describe bien el mínimo y el error llega a 8 u 11 cents. En la gráfica, la curva naranja oscila: el error se anula cuando el periodo es un número entero de muestras y crece entre medias.
Diezmando sólo por 2 hay el doble de muestras por periodo y el error se queda en poco más de 1 cent.
La app lo hace sola: primero analiza a 12 kHz, que es barato, y si la nota sale por encima de 1 kHz repite a 24 kHz. Hay una trampa: si la primera etapa sólo buscara hasta 1500 Hz, un Sol6 de 1568 Hz saldría una octava por debajo, a 784, y no pasaría a la segunda etapa. Por eso la primera etapa busca hasta 3 kHz.
'@

# ---------------------------------------------------------------- 14. real, coste y latencia
$s = Diapo 14 'Pruebas reales' 'Pruebas reales, coste y latencia' 'App publicada en un iPhone · tonos de un generador en otro dispositivo, por el altavoz' 'Sergio'
Tabla $s 40 122 @(
  @('Nota','generada (Hz)','detectada (Hz)','error','conf.'),
  @('Mi2','82,41','82,40','−0,1 c','0,98'),
  @('La2','110,00','110,00','+0,1 c','1,00'),
  @('Re3','146,83','146,79','−0,6 c','0,98'),
  @('Sol3','196,00','196,08','+0,7 c','0,98'),
  @('Si3','246,94','246,83','−0,8 c','0,96'),
  @('La4','440,00','440,16','+0,6 c','0,96'),
  @('La5','880,00','879,78','−0,4 c','0,99')) @(62,105,110,82,66) 11.5 @() 25 | Out-Null
Caja $s 40 330 425 90 'Alcance: una lectura por frecuencia con tonos electrónicos de 82 a 880 Hz. Sin pruebas con instrumentos ni series largas (sin desviación típica).' 11 $mut | Out-Null
Cifra $s 485 122 210 104 '7 / 7' 'notas correctas, de Mi2 a La5' $ok 32
Cifra $s 710 122 210 104 '≤ 0,8 c' 'de error · 0,47 c de media (tolerancia: 5 c)' $ok 32
# latencia: barra apilada
Tarjeta $s 485 238 435 148 | Out-Null
Caja $s 503 250 400 22 'Latencia ≈ 170 ms' 15 $ink -semi | Out-Null
$lx = 503; $lw = 399
$seg = @(@(43,'bloque 43 ms',$navy2), @(43,'½ trama 43 ms',$acc), @(85,'mediana de 5 ≈ 85 ms',$amber))
foreach($sg in $seg){ $w = $lw * $sg[0] / 171; $b = Forma $s $lx 282 ($w-3) 34 $sg[2] 0.15
  $r = $b.TextFrame.TextRange; $r.Text = $sg[1]; $r.Font.Name = $FuenteS; $r.Font.Size = 10; $r.Font.Color.RGB = $white
  $b.TextFrame.MarginLeft = 2; $b.TextFrame.MarginRight = 2; $lx += $w }
Caja $s 503 328 399 50 'Para afinar sobra; para seguir una melodía habría que acortar la trama y quitar la mediana.' 11.5 $mut | Out-Null
Cifra $s 485 398 435 96 '0,25 ms' 'de proceso por trama (×4): menos del 2 % de la CPU; el móvil marca 0–1 ms' $acc 26
Notas $s @'
SERGIO · 17:30–18:30
Para probarlo de verdad abrimos la app publicada en un iPhone y pusimos un generador de tonos en otro dispositivo, con el sonido saliendo por el altavoz. Probamos siete frecuencias, de Mi2 a La5. En las siete la nota fue la correcta y el error estuvo entre −0,8 y +0,7 cents, menos de medio cent de media: muy por debajo de los 5 cents que el oído distingue. Las capturas están en el anexo A de la memoria.
Hay que decir el alcance: es una lectura por frecuencia y con tonos electrónicos; no lo hemos probado con instrumentos ni hemos hecho series largas, así que no tenemos desviación típica. Además, una onda cuadrada no reproduce el segundo armónico dominante de una cuerda grave.
El cálculo no es un problema: un cuarto de milisegundo por trama, menos del 2 % del tiempo disponible; el móvil marca 0 o 1 ms. La latencia viene de la forma de procesar: el bloque del navegador, que la estimación representa el centro de la trama, y la mediana. En total unos 170 ms, suficiente para afinar.
'@

# ---------------------------------------------------------------- 15. IA
$s = Diapo 15 'Uso de la IA' 'Uso de la IA y lecciones aprendidas' 'Claude (Anthropic) como asistente de código y documentación · MATLAB como referencia independiente' 'Sergio'
Tarjeta $s 40 122 430 252 | Out-Null
Forma $s 40 122 430 6 $ok 0 1 | Out-Null
Caja $s 60 140 390 22 '✔  Lo que hizo bien' 15 $ok -semi | Out-Null
Puntos $s 60 176 390 190 @(
  @($ok, 'Web Audio API, interfaz, MATLAB, figuras y documentos'),
  @($ok, 'Propuso diezmar + YIN y justificó los parámetros con números'),
  @($ok, 'Diseñó experimentos para separar causas (B = 0 → inarmonicidad)')) 15 | Out-Null
Tarjeta $s 490 122 430 252 | Out-Null
Forma $s 490 122 430 6 $red 0 1 | Out-Null
Caja $s 510 140 390 22 '!  Dónde falló y cómo lo vimos' 15 $red -semi | Out-Null
Puntos $s 510 176 390 190 @(
  @($red, 'Supuso una guitarra → rango hasta 1,5 kHz'),
  @($red, 'Interpoló sobre d'' (6,3 c) → barrido de tonos'),
  @($red, 'Una cifra sin medida detrás → revisar texto contra salida'),
  @($red, 'Modo automático: Sol6 una octava abajo → caso límite'),
  @($red, 'No la probó en un móvil → la vimos cortada al abrirla')) 14.5 | Out-Null
$b = Forma $s 40 388 880 106 $navy 0.07
$b.TextFrame.MarginLeft = 22; $b.TextFrame.MarginRight = 22; $b.TextFrame.WordWrap = -1
$r = $b.TextFrame.TextRange
$r.Text = "LECCIÓN`rLos fallos fueron de supuestos y de detalle numérico, y se detectaron midiendo frente a una referencia independiente (MATLAB, tonos de frecuencia conocida) o usando la app. Nosotros decidimos el tema, el instrumento y el rango, el alcance y las pruebas reales."
$r.Font.Name = $FuenteN; $r.Font.Size = 13.5; $r.Font.Color.RGB = $ice; $r.ParagraphFormat.Alignment = 1
$r.Paragraphs(1,1).Font.Name = $FuenteS; $r.Paragraphs(1,1).Font.Size = 11; $r.Paragraphs(1,1).Font.Color.RGB = $okL
Notas $s @'
SERGIO · 18:30–19:30
Hemos usado Claude como asistente para escribir el código, los scripts de MATLAB y la documentación, y MATLAB como referencia para comprobarlo todo.
Lo hizo bien en lo que es oficio: la API de audio del navegador, la interfaz, las figuras. También propuso desde el principio diezmar y usar YIN, y diseñó experimentos útiles, como repetir la medida sin inarmonicidad.
Pero se equivocó, y lo interesante es dónde: dio por hecho que el instrumento era una guitarra; interpoló sobre la función equivocada; escribió una cifra en un texto que no había medido; su primer modo automático fallaba con el Sol6; y dio la app por terminada sin probarla en un móvil, donde salía cortada. Ninguno era un error de programación: el código funcionaba. Los detectamos midiendo frente a una referencia independiente o usando la app.
Lo que decidimos nosotros fue el tema, con qué instrumento probar, el alcance y cómo hacer las pruebas reales.
'@

# ---------------------------------------------------------------- 16. conclusiones
$s = Diapo 16 'Conclusiones' 'Conclusiones' '' 'Sergio'
$concl = @(
  @('MVP + ampliaciones', 'Nota y cents en tiempo real; cuerda a cuerda, estroboscopio, modo automático y medidas'),
  @('YIN frente al pico de la FFT', '0 % frente a 40 % de errores de octava'),
  @('Diezmar ×4', '11,5 veces menos cálculo sin perder precisión, interpolando sobre d(τ)'),
  @('Notas agudas: modo ×2', 'En simulación: 2 c en guitarra (inarmonicidad) y 0,3 c en flauta'))
for($i=0;$i -lt 4;$i++){
  $x = 40 + ($i % 2)*445; $y = 96 + [Math]::Floor($i/2)*86
  Tarjeta $s $x $y 435 76 | Out-Null
  $c = Forma $s ($x+16) ($y+22) 32 32 $ok 0 9
  $r = $c.TextFrame.TextRange; $r.Text = '✓'; $r.Font.Name = $FuenteS; $r.Font.Size = 14; $r.Font.Color.RGB = $white
  $c.TextFrame.MarginLeft = 0; $c.TextFrame.MarginRight = 0
  Caja $s ($x+62) ($y+12) 360 20 $concl[$i][0] 14 $ink -semi | Out-Null
  Caja $s ($x+62) ($y+34) 360 38 $concl[$i][1] 11.5 $mut | Out-Null
}
Tarjeta $s 40 268 880 62 (RGB 220 245 234) | Out-Null
Caja $s 62 278 840 22 'Pruebas reales en un iPhone' 14 (RGB 4 108 78) -semi | Out-Null
Caja $s 62 300 840 22 'Nota correcta en las 7 frecuencias probadas (82–880 Hz), con |error| ≤ 0,8 c' 12 (RGB 4 108 78) | Out-Null
Caja $s 40 348 100 20 'Mejoras' 12 $amber -semi | Out-Null
$mej = @(@('Monofónico (no acordes)',170), @('Compensar la inarmonicidad',190), @('Latencia → AudioWorklet',175), @('d(τ) con FFT: O(N log N)',175))
$mx = 112; foreach($m in $mej){ Chip $s $mx 344 $m[1] 26 $m[0] (RGB 254 239 214) $amber 10.5 | Out-Null; $mx += $m[1] + 8 }
Caja $s 40 392 880 56 '¿Preguntas?' 38 $navy -semi -centro | Out-Null
Caja $s 40 456 880 20 'App: marioguiraomartinez119-rgb.github.io/afinador-tdsa    ·    Código: github.com/marioguiraomartinez119-rgb/afinador-tdsa' 11.5 $acc -centro | Out-Null
Notas $s @'
SERGIO · 19:30–20:00
Resumiendo: el afinador funciona en tiempo real en el móvil y tiene las ampliaciones de afinación cuerda a cuerda y estroboscopio. Lo hemos probado en un iPhone con un generador: acierta la nota en las siete frecuencias con menos de un cent de error. Lo más importante que hemos aprendido es por qué cada bloque está ahí: el filtro para poder diezmar, el diezmado para ahorrar cálculo, YIN para no equivocarse de octava y la interpolación para recuperar la precisión que se pierde al diezmar.
Como mejoras: compensar la inarmonicidad, bajar la latencia y calcular la función de YIN con la FFT. Muchas gracias. ¿Preguntas?
'@

$pres.SaveAs("$base.pptx")
$pres.SaveAs("$base.pdf", 32)
New-Item -ItemType Directory -Force (Join-Path $env:TEMP 'expo_png') | Out-Null
foreach($sl in $pres.Slides){ $sl.Export((Join-Path $env:TEMP ("expo_png\s{0:D2}.png" -f $sl.SlideIndex)), 'PNG', 1280, 720) }
$pres.Close(); $pp.Quit()
Write-Host "OK -> $base.pptx / .pdf"
