# Genera las diapositivas de la exposición final (20 min, 2 personas) con PowerPoint por COM:
#   ENTREGAS\Exposicion_A1_Afinador_Guirao_Medina.pptx y .pdf
# Mario: diapositivas 1–8 (≈10 min) · Sergio: 9–16 (≈10 min). El guion está en las notas del orador.
param([string]$Raiz = (Join-Path $PSScriptRoot '..'))
$Raiz = [IO.Path]::GetFullPath($Raiz)
$fig = Join-Path $Raiz 'figuras'
$base = Join-Path $Raiz 'ENTREGAS\Exposicion_A1_Afinador_Guirao_Medina'
Add-Type -AssemblyName System.Drawing
function RGB($r,$g,$b){ return [int]($r + 256*$g + 65536*$b) }
$navy = RGB 28 43 34; $acc = RGB 31 95 191; $ink = RGB 27 31 36; $mut = RGB 93 102 114
$ok = RGB 29 127 70; $warn = RGB 179 38 30; $orange = RGB 214 120 0; $yellow = RGB 255 242 150
$TOTAL = 16

$pp = New-Object -ComObject PowerPoint.Application
$pres = $pp.Presentations.Add(0)
$pres.PageSetup.SlideWidth = 960; $pres.PageSetup.SlideHeight = 540

function Caja($sl,$x,$y,$w,$h,$txt,$size,$color=$ink,[switch]$bold,[switch]$centro){
  $t = $sl.Shapes.AddTextbox(1,$x,$y,$w,$h); $t.TextFrame.WordWrap = -1
  $r = $t.TextFrame.TextRange
  $r.Text = $txt; $r.Font.Name = 'Segoe UI'; $r.Font.Size = [single]$size; $r.Font.Color.RGB = $color
  if($bold){ $r.Font.Bold = -1 }
  if($centro){ $r.ParagraphFormat.Alignment = 2 }
  return $t
}
function Diapo($n,$titulo,$sub,$quien){
  $sl = $pres.Slides.Add($n, 12)
  $bar = $sl.Shapes.AddShape(1, 0, 0, 960, 6); $bar.Fill.ForeColor.RGB = $ok; $bar.Line.Visible = 0
  Caja $sl 36 16 880 40 $titulo 25 $navy -bold | Out-Null
  if($sub){ Caja $sl 38 54 880 24 $sub 13 $mut | Out-Null }
  Caja $sl 36 512 760 20 "Afinador de instrumentos · Tema A1 · TDSA 2026-27 · M. Guirao Martínez y S. A. Medina Campillo" 9 $mut | Out-Null
  Caja $sl 800 512 130 20 "$quien   $n / $TOTAL" 9 $mut | Out-Null
  return $sl
}
function Lista($sl,$x,$y,$w,$h,$items,$size){
  $t = $sl.Shapes.AddTextbox(1,$x,$y,$w,$h); $t.TextFrame.WordWrap = -1
  $r = $t.TextFrame.TextRange
  $r.Text = (($items | ForEach-Object { $_[0] + '  ' + $_[2] }) -join "`r")
  $r.Font.Name = 'Segoe UI'; $r.Font.Size = [single]$size; $r.Font.Color.RGB = $ink
  $r.ParagraphFormat.SpaceAfter = 5
  for($i=1; $i -le $items.Count; $i++){
    $m = $r.Paragraphs($i,1).Characters(1, $items[$i-1][0].Length)
    $m.Font.Color.RGB = $items[$i-1][1]; $m.Font.Bold = -1
  }
  return $t
}
function Formula($sl,$x,$y,$w,$h,$txt,$size=15){
  $b = $sl.Shapes.AddShape(5,$x,$y,$w,$h); $b.Adjustments.Item(1) = 0.1
  $b.Fill.ForeColor.RGB = (RGB 238 243 250); $b.Line.ForeColor.RGB = (RGB 180 198 225)
  $r = $b.TextFrame.TextRange; $r.Text = $txt; $r.Font.Name = 'Cambria Math'; $r.Font.Size = [single]$size; $r.Font.Color.RGB = $ink
  $b.TextFrame.MarginLeft = 8; $b.TextFrame.MarginRight = 8; $b.TextFrame.WordWrap = -1
  return $b
}
function Notas($sl,$txt){ $sl.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = $txt }
# Imagen ajustada dentro de la caja (x, y, w, h) sin deformar, centrada en horizontal
function Imagen($sl,$archivo,$x,$y,$w,$h){
  $ruta = Join-Path $fig $archivo
  $im = [System.Drawing.Image]::FromFile($ruta); $ar = $im.Width / $im.Height; $im.Dispose()
  $ww = $w; $hh = $w / $ar; if($hh -gt $h){ $hh = $h; $ww = $h * $ar }
  $p = $sl.Shapes.AddPicture($ruta, 0, -1, $x + ($w-$ww)/2, $y, $ww, $hh); return $p
}
function Tabla($sl,$x,$y,$filas,$anchos,$size=11,$resaltar=@()){
  $nf = $filas.Count; $nc = $filas[0].Count
  $tb = $sl.Shapes.AddTable($nf, $nc, $x, $y, ($anchos | Measure-Object -Sum).Sum, 20*$nf)
  for($c=1;$c -le $nc;$c++){ $tb.Table.Columns($c).Width = $anchos[$c-1] }
  for($r=1;$r -le $nf;$r++){ for($c=1;$c -le $nc;$c++){
    $cell = $tb.Table.Cell($r,$c); $tr = $cell.Shape.TextFrame.TextRange
    $tr.Text = $filas[$r-1][$c-1]; $tr.Font.Size = [single]$size; $tr.Font.Name = 'Segoe UI'
    $cell.Shape.TextFrame.MarginTop = 2; $cell.Shape.TextFrame.MarginBottom = 2
    if($r -eq 1){ $tr.Font.Bold = -1 }
    if($resaltar -contains $r){ $tr.Font.Bold = -1 }
  }}
  return $tb
}

# =============================================================== MARIO (1–8)
# ---------------------------------------------------------------- 1. portada
$s = Diapo 1 'Afinador de instrumentos en el móvil' 'Detección de la nota y de su desviación en cents en tiempo real con FIR, diezmado y YIN' 'Mario'
Caja $s 38 120 470 30 'Trabajo del 2.º parcial · Tratamiento Digital de Señal Aplicado' 15 | Out-Null
Caja $s 38 150 470 30 'Tema A1 del catálogo · curso 2026-27' 15 $mut | Out-Null
Caja $s 38 215 470 30 'Mario Guirao Martínez' 20 $navy -bold | Out-Null
Caja $s 38 248 470 30 'Sergio Antonio Medina Campillo' 20 $navy -bold | Out-Null
Caja $s 38 320 470 60 "Pruébalo en tu móvil:`rhttps://marioguiraomartinez119-rgb.github.io/afinador-tdsa/" 14 $acc | Out-Null
Lista $s 38 395 470 100 @(
  @('▸',$ok,'Una página web: sin instalar nada, en cualquier móvil'),
  @('▸',$ok,'Todo el procesado de señal programado a mano y validado frente a MATLAB')
) 13 | Out-Null
Imagen $s 'captura_afinador.jpg' 530 92 400 410 | Out-Null
Notas $s @'
MARIO · 0:00–0:30
Buenas tardes. Somos Mario y Sergio y hemos hecho el tema A1: un afinador de instrumentos que funciona en el navegador del móvil.
Os lo enseñamos funcionando y después os explicamos qué hay por dentro: cómo pasamos del sonido del micrófono a una nota y a un número de cents. Yo os cuento la adquisición, el filtro y el diezmado, y Sergio el algoritmo que encuentra la nota y los resultados.
'@

# ---------------------------------------------------------------- 2. demo
$s = Diapo 2 'Qué hace: demostración' 'Tocas una nota → la app dice cuál es y cuántos cents se desvía' 'Mario'
Lista $s 38 92 470 230 @(
  @('▸',$acc,'Nota detectada (Do–Si y C–B) y desviación en cents con aguja de ±50 c'),
  @('▸',$acc,'Estroboscopio: las franjas se mueven a la frecuencia de batido f0 − fref y se paran al afinar'),
  @('▸',$acc,'Cromático (flauta, voz) o cuerda a cuerda (guitarra, ukelele): «tensa» / «afloja»'),
  @('▸',$acc,'Generador de tonos y medidas reales con exportación a CSV'),
  @('▸',$acc,'«Por dentro»: espectro y función de YIN de cada trama')
) 14 | Out-Null
$b = $s.Shapes.AddShape(5, 38, 330, 470, 165); $b.Fill.ForeColor.RGB = (RGB 255 244 226); $b.Line.ForeColor.RGB = $orange; $b.Line.Weight = 2
$r = $b.TextFrame.TextRange
$r.Text = "DEMO EN DIRECTO`r1. Generador en el portátil: La4 = 440 Hz → el móvil marca La4, 0 c`r2. Generador a +20 c → la aguja va a +20 y el estroboscopio gira`r3. Flauta dulce: Do5, La5, Re6 (el modo automático pasa a ×2)`r4. Instrumento «Guitarra»: aparecen las cuerdas y el consejo"
$r.Font.Name = 'Segoe UI'; $r.Font.Size = 13; $r.Font.Color.RGB = $ink; $r.ParagraphFormat.Alignment = 1
$r.Paragraphs(1,1).Font.Bold = -1; $r.Paragraphs(1,1).Font.Color.RGB = $orange
Imagen $s 'captura_afinador.jpg' 530 92 400 410 | Out-Null
Notas $s @'
MARIO · 0:30–2:30 (demo)
Preparación: el portátil con la app abierta en «Generador de tonos» y el volumen a la mitad; el móvil con la app en GitHub Pages y el micrófono ya activado. Si algo falla, poned el vídeo.
1) En el portátil toco La4, 440 Hz. El móvil marca La4 y unos 0 cents: el generador da una frecuencia exacta, así que lo que veis es el error del afinador.
2) Subo el generador 20 cents: la aguja se va a +20 y el estroboscopio empieza a girar hacia la derecha. Gira a f0 − fref, unos 5 Hz, que es la frecuencia de batido entre la nota y la referencia.
3) Ahora la flauta: Do5, La5 y una nota aguda. Por encima de 1 kHz la app cambia sola de modo; Sergio contará por qué.
4) Si cambio a «Guitarra», se compara con la cuerda más cercana y dice si hay que tensar o aflojar.
'@

# ---------------------------------------------------------------- 3. problema
$s = Diapo 3 'Afinar es medir f0 en cents' 'El objetivo: error de pocos cents, sin equivocarse de octava, en tiempo real' 'Mario'
Formula $s 38 92 500 92 "n = round(69 + 12·log₂(f₀/440))     (nota MIDI, La4 = 69)`rfref = 440 · 2^((n−69)/12)`rc = 1200·log₂(f₀/fref)     (100 c = 1 semitono)" 16 | Out-Null
Lista $s 38 200 500 290 @(
  @('▸',$acc,'El cent es logarítmico: 1 c son 0,05 Hz en Mi2 (82 Hz) y 1,36 Hz en Re7 (2349 Hz)'),
  @('▸',$acc,'Un oído entrenado distingue ~5 c → damos la nota por afinada si |c| ≤ 5'),
  @('▸',$acc,'Error de octava: decir Mi3 cuando suena Mi2 (1200 c). Es el fallo más grave de un afinador'),
  @('▸',$acc,'Tiempo real: una estimación cada 43 ms (23 por segundo)')
) 15 | Out-Null
Tabla $s 560 100 @(
  @('Instrumento','Notas','f0 (Hz)'),
  @('Guitarra (al aire)','Mi2 – Mi4','82 – 330'),
  @('Ukelele','Do4 – La4','262 – 440'),
  @('Voz','—','80 – 1000'),
  @('Flauta dulce soprano','Do5 – Re7','523 – 2349'),
  @('Rango de la app','Si1 – Mi7','60 – 2600')) @(160,90,110) 12 @(6) | Out-Null
Caja $s 560 290 360 60 'Nosotros sólo tenemos flautas dulces: por eso el rango llega hasta 2,6 kHz.' 13 $orange -bold | Out-Null
Notas $s @'
MARIO · 2:30–3:45
Para afinar hay que medir la frecuencia fundamental f0 y compararla con la nota temperada más cercana. Con la numeración MIDI, La4 es la 69 y cada semitono suma uno: n = round(69 + 12 log2(f0/440)). La desviación se mide en cents: 1200 log2(f0/fref). Cien cents son un semitono.
El cent es una medida relativa: un cent en un Mi2 son 5 centésimas de hercio y en un Re7 más de un hercio. Por eso no basta con una resolución fija en hercios.
Queremos un error de pocos cents; el oído distingue unos 5. Y sobre todo no queremos equivocarnos de octava, porque eso es decir una nota completamente distinta.
El rango va de 60 a 2600 Hz. Llega tan arriba porque no tenemos guitarra, sólo flautas dulces, y la soprano llega a 2349 Hz.
'@

# ---------------------------------------------------------------- 4. diagrama
$s = Diapo 4 'Diagrama de bloques' 'Frecuencia de muestreo, formato y tamaño de bloque en cada punto · ★ programado a mano y validado' 'Mario'
Imagen $s 'fig_diagrama.png' 30 84 900 320 | Out-Null
Lista $s 40 405 880 100 @(
  @('1',$acc,'Adquisición y diezmado (azul): 48 kHz → FIR → 12 kHz (×4) o 24 kHz (×2), trama de 85 ms'),
  @('2',$ok,'Estimación y presentación (verde): YIN → interpolación → puerta y mediana → nota y cents → pantalla'),
  @('★',$orange,'FIR, diezmado, YIN e interpolación: sin librerías, en webapp/dsp.js, y comparados con MATLAB')
) 13.5 | Out-Null
Notas $s @'
MARIO · 3:45–5:15
Este es el recorrido de la señal. Arriba, la adquisición: el micrófono da muestras a 48 kHz en bloques de 2048. Guardamos el último segundo en un búfer circular y cogemos las últimas 4155 muestras. Las filtramos con un FIR paso bajo y diezmamos por 4: quedan 1024 muestras a 12 kHz, 85 milisegundos.
Abajo, la estimación: YIN busca el periodo de la señal, la interpolación parabólica lo afina por debajo de una muestra, descartamos silencios y tramas dudosas, suavizamos con una mediana y calculamos la nota y los cents.
Los cuatro bloques con estrella están programados por nosotros, sin librerías, y los hemos comparado con MATLAB. Cada bloque de 2048 muestras produce una estimación: 23 por segundo.
'@

# ---------------------------------------------------------------- 5. adquisición
$s = Diapo 5 'Adquisición en el navegador' 'Web Audio API: el micrófono del móvil como ADC' 'Mario'
Lista $s 38 92 520 400 @(
  @('▸',$acc,'getUserMedia → 48 kHz (44,1 en algunos móviles), float32 en [−1, 1], mono'),
  @('▸',$acc,'Bloques de 2048 muestras = 42,7 ms → una estimación por bloque'),
  @('▸',$acc,'Búfer circular de 1 s: cada trama usa las últimas (N−1)·D + L = 4155 muestras (86,6 ms), solapadas un 50 %'),
  @('!',$warn,'Hay que desactivar el control automático de ganancia, la supresión de ruido y la cancelación de eco: están pensados para llamadas y atenúan un tono sostenido'),
  @('!',$warn,'El navegador sólo da el micrófono en HTTPS (o localhost) → GitHub Pages'),
  @('▸',$acc,'El micrófono del móvil es un paso alto en ~150 Hz: atenúa la fundamental de las notas graves')
) 16 | Out-Null
Formula $s 580 100 350 120 "audio: {`r  echoCancellation: false,`r  noiseSuppression: false,`r  autoGainControl: false }" 13 | Out-Null
Caja $s 580 235 350 120 'Todo se calcula a partir de la fs real del dispositivo: el FIR se diseña para esa fs, así que la app también funciona a 44,1 kHz.' 13 $mut | Out-Null
Notas $s @'
MARIO · 5:15–6:15
El navegador nos da el micrófono con la Web Audio API: muestras en coma flotante a 48 kHz, en bloques de 2048, unos 43 ms. Cada vez que llega un bloque, lo metemos en un búfer de un segundo y analizamos las últimas 4155 muestras. Como el bloque mide la mitad que la trama, las tramas se solapan un 50 %.
Dos detalles prácticos. Primero, el navegador procesa el micrófono para videollamadas: control de ganancia, supresión de ruido y cancelación de eco. Con un tono sostenido, la supresión de ruido lo trata como ruido y lo atenúa, así que lo desactivamos. Segundo, sólo da acceso al micrófono en páginas HTTPS; por eso la publicamos en GitHub Pages.
Además, el micrófono del móvil casi no capta por debajo de 150 Hz. Esto va a ser importante con las notas graves.
'@

# ---------------------------------------------------------------- 6. FIR
$s = Diapo 6 'Filtro antialiasing FIR por ventanas' 'Antes de diezmar hay que quitar todo lo que está por encima de fs/(2D) = 6 kHz' 'Mario'
Formula $s 38 88 420 78 "h[n] = w[n] · (2fc/fs) · sinc(2fc/fs · (n − M)),  M = (L−1)/2`rw[n] = 0,54 − 0,46·cos(2πn/(L−1))   (Hamming)`rΣ h[n] = 1  (ganancia 1 en continua)" 13 | Out-Null
Lista $s 38 180 420 320 @(
  @('▸',$acc,'L = 63, fc = 4,25 kHz: transición Δf ≈ 3,3·fs/L ≈ 2,5 kHz, de 3 kHz (paso) a 6 kHz'),
  @('▸',$acc,'Hamming: lóbulos secundarios ≤ −53 dB → ≥ 55 dB por encima de 6 kHz'),
  @('▸',$acc,'Fase lineal: retardo constante de M = 31 muestras (0,65 ms), no deforma la onda'),
  @('▸',$acc,'¿Por qué no rectangular? Sus lóbulos sólo bajan a −21 dB: el aliasing pasaría')
) 15.5 | Out-Null
Imagen $s 'fig_fir.png' 470 92 470 410 | Out-Null
Notas $s @'
MARIO · 6:15–7:45
Al diezmar por 4 nos quedamos con una de cada cuatro muestras, así que la nueva frecuencia de Nyquist es 6 kHz. Todo lo que haya por encima se replegaría sobre la banda útil. Por eso antes filtramos con un paso bajo.
Lo diseñamos por el método de ventanas: la respuesta ideal de un paso bajo es una sinc; la truncamos a 63 coeficientes centrados en M = 31 y la multiplicamos por una ventana de Hamming para que los lóbulos secundarios bajen a unos −53 dB. Con una ventana rectangular se quedarían en −21 dB.
Con 63 coeficientes la transición mide unos 2,5 kHz: dejamos pasar hasta 3 kHz, que cubre la nota más aguda, y a partir de 6 kHz atenuamos más de 55 dB, como se ve en la gráfica.
Como es simétrico, tiene fase lineal: retrasa todo 31 muestras, menos de un milisegundo, y no deforma la onda. Para medir un periodo un retardo constante no importa.
'@

# ---------------------------------------------------------------- 7. diezmado
$s = Diapo 7 'Diezmado ×4: 11,5 veces menos cálculo' 'Sólo se calculan las muestras que se conservan' 'Mario'
Formula $s 38 88 430 70 "y[m] = Σₖ h[k] · x[(L−1) + mD − k]   (k = 0…L−1, m = 0…N−1)`rY(e^jω) = (1/D) · Σₖ X_f(e^j(ω−2πk)/D)   (k = 0…D−1)" 13 | Out-Null
Lista $s 38 170 430 330 @(
  @('▸',$acc,'Coste del filtro: N·L = 1024·63 = 64 512 productos (filtrar todo y descartar: 4 veces más)'),
  @('▸',$acc,'YIN cuesta ~ N·τmax: a 12 kHz N y τmax son 4 veces menores → 229 000 frente a 2,6 millones de multiplicaciones por trama'),
  @('!',$warn,'Precio: a 12 kHz una muestra de retardo son 1731/τ cents (47 c en Mi4) → hay que interpolar'),
  @('!',$warn,'En la flauta (2,3 kHz) el periodo se queda en 5 muestras → modo ×2 (24 kHz)')
) 14 | Out-Null
Imagen $s 'fig_diezmado.png' 480 86 460 420 | Out-Null
Notas $s @'
MARIO · 7:45–9:15
Diezmar es quedarse con una de cada D muestras. En frecuencia, el espectro se estira D veces y aparecen D copias; si la señal tenía algo por encima de π/D, las copias se solapan y eso es el aliasing. En la gráfica se ve: una interferencia de 7 kHz, sin filtro, aparece en 5 kHz; con el FIR desaparece.
No calculamos el filtrado completo para luego tirar tres de cada cuatro muestras: evaluamos la convolución sólo en las 1024 salidas que nos quedamos. Son 64 000 productos, cuatro veces menos. Es la misma idea que la estructura polifase.
¿Para qué diezmar? El coste de YIN es proporcional a la longitud de la trama por el retardo máximo, y los dos se dividen por 4. Pasamos de 2,6 millones de multiplicaciones por trama a 229 000.
El precio es la resolución: a 12 kHz un periodo tiene menos muestras y una muestra de error en el periodo son muchos cents. Lo arreglamos con la interpolación, y en las notas de la flauta diezmamos sólo por 2.
'@

# ---------------------------------------------------------------- 8. validación
$s = Diapo 8 'Validación frente a MATLAB' 'Mismas muestras de entrada en JavaScript y en MATLAB' 'Mario'
Lista $s 38 90 450 300 @(
  @('1',$acc,'Bloques de MATLAB frente a la toolbox: disenar_fir frente a fir1(…, hamming), diezmar frente a filter + submuestreo'),
  @('2',$acc,'JavaScript frente a MATLAB: vector de prueba 110 + 220 Hz + 7 kHz + ruido'),
  @('▸',$acc,'El ruido sale de un generador de Park-Miller (s ← 16807·s mod 2³¹−1) idéntico en los dos lenguajes → mismas muestras bit a bit'),
  @('▸',$acc,'La web exporta h, y[m], d''(τ), τ* y f0 en JSON y validar_bloques.m los compara')
) 15.5 | Out-Null
Tabla $s 500 96 @(
  @('Comparación','Diferencia máx.'),
  @('FIR propio frente a fir1','5,6·10⁻¹⁷'),
  @('Diezmado frente a filter','1,1·10⁻¹⁵'),
  @('FIR: JS frente a MATLAB','8,7·10⁻¹⁹'),
  @('Diezmado: JS frente a MATLAB','4,4·10⁻¹⁶'),
  @('d''(τ): JS frente a MATLAB','2,9·10⁻¹⁵'),
  @('f0: JS frente a MATLAB','idéntica (109,99898 Hz)'),
  @('|H| a 7 kHz','−59 dB')) @(230,190) 12 | Out-Null
Caja $s 500 330 420 60 'Diferencias del orden de la precisión de la coma flotante (2,2·10⁻¹⁶): las dos implementaciones calculan lo mismo.' 13 $ok -bold | Out-Null
Caja $s 38 420 880 40 'Y ahora Sergio os cuenta cómo encontramos la nota.' 14 $mut | Out-Null
Notas $s @'
MARIO · 9:15–10:15
El enunciado pide validar el bloque programado frente a MATLAB con las mismas muestras. Lo hicimos en dos niveles.
Primero, nuestras funciones de MATLAB frente a las de la toolbox: nuestro diseño de FIR da los mismos coeficientes que fir1 con ventana de Hamming, y nuestro diezmado lo mismo que filter seguido de submuestreo.
Segundo, JavaScript frente a MATLAB. Para que las muestras sean idénticas generamos el ruido con el mismo generador congruencial en los dos lenguajes. La web exporta los coeficientes, la salida del diezmador, la función de YIN y la frecuencia, y MATLAB los compara. Las diferencias son de 10 a la −15, que es la precisión de la coma flotante: calculan exactamente lo mismo. Y el filtro deja la interferencia de 7 kHz a −59 dB.
Le paso la palabra a Sergio.
'@

# =============================================================== SERGIO (9–16)
# ---------------------------------------------------------------- 9. YIN
$s = Diapo 9 'YIN: buscar el periodo' 'de Cheveigné y Kawahara (2002) · el retardo τ en que la señal se parece a sí misma' 'Sergio'
Formula $s 38 88 400 118 "d(τ) = Σⱼ (x[j] − x[j+τ])²   (j = 0…W−1)`rd'(τ) = d(τ) / [ (d(1) + … + d(τ)) / τ ],  d'(0) = 1`rτ = primer retardo con d'(τ) < 0,15`rf₀ = fs' / τ*,   confianza = 1 − d'(τ)" 14 | Out-Null
Lista $s 38 220 400 280 @(
  @('▸',$acc,'d(τ) = r(0) + rτ(0) − 2r(τ): es la autocorrelación «al revés» (mínimo en vez de máximo)'),
  @('▸',$acc,'Normalizar evita elegir τ ≈ 0 y permite un umbral absoluto'),
  @('▸',$acc,'El PRIMER τ bajo el umbral, no el mínimo global: 2P, 3P… también son mínimos'),
  @('▸',$acc,'τ ∈ [4, 200] a 12 kHz → 60 Hz – 3 kHz; W = 824 muestras ≥ 4 periodos a 60 Hz')
) 15 | Out-Null
Imagen $s 'fig_yin.png' 440 84 510 430 | Out-Null
Notas $s @'
SERGIO · 10:15–12:15
Para saber la nota necesitamos el periodo. La idea de YIN es muy intuitiva: comparamos la señal con una copia retrasada τ muestras. Arriba veis que con un retraso de un periodo, 108 muestras, las dos curvas casi coinciden; con medio periodo no se parecen nada.
Lo medimos con la función diferencia: la suma de los cuadrados de la resta. Se anula en el periodo y en sus múltiplos. Si desarrolláis el cuadrado sale la autocorrelación: es lo mismo que buscar el máximo de la autocorrelación, pero buscando un mínimo.
El problema es que d vale cero en τ = 0 y es pequeña para retardos pequeños. Por eso se divide por su media acumulada: d' empieza en 1 y sólo cae cerca de cero en el periodo. Así podemos usar un umbral fijo de 0,15.
Y cogemos el primer retardo que baja del umbral, no el mínimo global: en 2P o 3P la señal también se parece a sí misma y, con ruido, cualquiera podría ser el mínimo; quedarnos con el primero evita equivocarnos una octava por debajo. Aquí sale τ = 107,98, es decir, 111,13 Hz.
'@

# ---------------------------------------------------------------- 10. octava
$s = Diapo 10 '¿Por qué no basta con el pico de la FFT?' 'Errores de octava con el micrófono del móvil' 'Sergio'
Imagen $s 'fig_octava.png' 30 84 560 260 | Out-Null
Lista $s 610 92 320 400 @(
  @('!',$warn,'El micrófono atenúa < 150 Hz: en Mi2 el 2.º armónico (164 Hz) está 6 dB por encima de la fundamental'),
  @('!',$warn,'El pico de la FFT dice Mi3: 1200 c de error'),
  @('▸',$acc,'Medido: 40 % de errores de octava (100 % en Mi2 y La2)'),
  @('✔',$ok,'YIN usa la forma de onda completa: el periodo sigue siendo 1/82 Hz aunque falte la fundamental → 0 % de errores')
) 16 | Out-Null
Caja $s 40 360 550 130 'Es el mismo efecto que el de la «fundamental ausente»: el oído (y YIN) oyen la nota por la periodicidad de los armónicos, aunque la fundamental sea débil o no esté.' 14 $mut | Out-Null
Notas $s @'
SERGIO · 12:15–13:15
Lo primero que se le ocurre a cualquiera es hacer la FFT y buscar el pico más alto. Con el micrófono del móvil eso falla. Aquí tenéis un Mi2 de guitarra: el micrófono atenúa los graves y el segundo armónico, a 164 Hz, sale 6 dB por encima de la fundamental. El pico más alto está una octava por encima y el afinador diría Mi3.
En nuestras medidas, el pico de la FFT se equivoca de octava en el 40 % de los casos, siempre en las cuerdas graves.
YIN no tiene ese problema porque no busca un pico del espectro sino la periodicidad de la forma de onda entera: aunque la fundamental sea débil, la señal sigue repitiéndose cada 1/82 segundos. Es lo mismo que hace nuestro oído con la fundamental ausente.
'@

# ---------------------------------------------------------------- 11. interpolación
$s = Diapo 11 'Interpolación parabólica: resolución por debajo de una muestra' 'Una parábola por los tres puntos alrededor del mínimo de d(τ)' 'Sergio'
Formula $s 38 88 420 80 "τ* = τ + [d(τ−1) − d(τ+1)] / [2·(d(τ−1) − 2d(τ) + d(τ+1))]`rerror de 1 muestra:  Δc = 1200·log₂(τ/(τ−1)) ≈ 1731/τ cents" 13.5 | Out-Null
Lista $s 38 185 420 310 @(
  @('▸',$acc,'Sin interpolar: 16 c en La2 (τ = 109), 47 c en Mi4 (τ = 36), 65 c a 1 kHz'),
  @('✔',$ok,'Interpolando: error máximo de 1,4 c de 60 a 1000 Hz → 50 veces mejor'),
  @('!',$warn,'Sobre d(τ), no sobre d''(τ): la normalización deforma la parábola (6,3 c → 1,4 c)'),
  @('▸',$acc,'Es lo que permite diezmar sin perder precisión')
) 14 | Out-Null
Imagen $s 'fig_interpolacion.png' 470 88 470 410 | Out-Null
Notas $s @'
SERGIO · 13:15–14:30
YIN da el periodo en un número entero de muestras, y a 12 kHz eso es muy grueso: un error de una muestra son unos 1731/τ cents, 47 cents en un Mi4. Inaceptable para un afinador.
La solución es pasar una parábola por el mínimo y sus dos vecinos y quedarnos con el vértice: la fórmula de arriba. En la gráfica, la curva naranja es el error sin interpolar, que crece con la frecuencia, y la azul con interpolación: menos de 1,4 cents en todo el rango.
Un detalle que nos costó encontrar: al principio interpolábamos sobre d', la normalizada, y el error llegaba a 6 cents. La normalización depende de τ y deforma la parábola; interpolando sobre d, como dice el artículo, baja a 1,4.
'@

# ---------------------------------------------------------------- 12. resultados guitarra
$s = Diapo 12 'Resultados: comparación de configuraciones' 'Guitarra sintética con micrófono de móvil · 6 cuerdas × 20 pulsaciones · ±50 c · SNR = 20 dB' 'Sergio'
Tabla $s 30 88 @(
  @('Configuración','|error| mediano','errores > 50 c','mult. / trama','t JS'),
  @('C1 YIN ×4, N = 1024 (85 ms) · app','1,9 c','0 %','229 312','0,25 ms'),
  @('C2 YIN ×4, N = 2048 (171 ms)','2,5 c','0 %','498 624','0,47 ms'),
  @('C3 YIN 48 kHz, N = 4096 (85 ms)','2,0 c','0 %','2 636 800','1,93 ms'),
  @('C4 pico de la FFT, N = 4096','0,9 c *','40 %','≈ 24 600','—')) @(205,85,85,85,60) 11 @(2) | Out-Null
Caja $s 30 215 520 20 '* sólo cuando acierta la octava' 10 $mut | Out-Null
Lista $s 30 245 520 260 @(
  @('1',$acc,'Diezmar ×4 no empeora la precisión (1,9 frente a 2,0 c) y es 11,5 veces más barato'),
  @('2',$acc,'Una trama más larga no ayuda: los ~2 c son un sesgo por la inarmonicidad de la cuerda (con B = 0: 0,03 c), no ruido'),
  @('3',$acc,'Frente al ruido: 0 % de errores desde 5 dB; el FIR quita el 82 % de la banda de ruido (≈ +7 dB)')
) 13.5 | Out-Null
Imagen $s 'fig_errores_snr.png' 565 120 380 380 | Out-Null
Notas $s @'
SERGIO · 14:30–16:00
Para comparar configuraciones usamos cuerdas sintéticas con frecuencia conocida: síntesis de armónicos con el modelo del micrófono del móvil y ruido. 120 notas desafinadas al azar.
Primera conclusión: diezmando por 4 el error es el mismo que sin diezmar, 1,9 frente a 2 cents, con once veces menos cálculo.
Segunda: con la trama el doble de larga no mejora; empeora un poco. Eso nos dijo que el error que queda no es ruido sino un sesgo: en una cuerda real los armónicos están un poco por encima de k·f0, la inarmonicidad. Lo comprobamos repitiendo la medida sin inarmonicidad: el error baja a 0,03 cents.
Tercera, el ruido: en la gráfica, YIN a 12 kHz no se equivoca nunca con 5 dB de SNR o más. Sin diezmar necesita 10 dB, porque el filtro del diezmador también quita ruido. Y el pico de la FFT se queda en el 40 % haga el ruido que haga.
'@

# ---------------------------------------------------------------- 13. flauta
$s = Diapo 13 'Rango agudo: la flauta dulce' 'A 12 kHz una nota de 2,35 kHz tiene un periodo de sólo 5,1 muestras' 'Sergio'
Imagen $s 'fig_rango_flauta.png' 30 84 470 280 | Out-Null
Tabla $s 520 90 @(
  @('Flauta Do5–Re7','|err| máx.','errores','mult.'),
  @('×4, fmax 1500 Hz','4,5 c','20 %','229 k'),
  @('×4, fmax 2600 Hz','8,4 c','0 %','229 k'),
  @('×2 (24 kHz) · modo flauta','1,1 c','0 %','788 k'),
  @('sin diezmar','1,0 c','0 %','2 637 k'),
  @('automático · app','1,3 c','0 %','229 k + 788 k')) @(170,70,60,110) 11.5 @(6) | Out-Null
Lista $s 30 375 900 130 @(
  @('▸',$acc,'Con pocas muestras por periodo, d(τ) ya no es parabólica: el error oscila con la parte fraccionaria de τ y crece hasta 11 c'),
  @('✔',$ok,'Modo automático: analiza a 12 kHz y, si f0 > 1 kHz, repite a 24 kHz. La 1.ª etapa busca hasta 3 kHz: si no, Sol6 (1568 Hz) saldría como 784 Hz'),
  @('▸',$acc,'Coste: ×2 es 3,4 veces más caro que ×4, pero 3,3 veces más barato que no diezmar')
) 13.5 | Out-Null
Notas $s @'
SERGIO · 16:00–17:30
Como sólo tenemos flautas, comprobamos el rango agudo. La flauta dulce soprano llega a Re7, 2349 Hz. A 12 kHz su periodo es de 5 muestras: si dejamos el rango hasta 1500 Hz, el Re7 ni se busca y falla siempre; si lo ampliamos, la parábola ya no describe bien el mínimo y el error llega a 8 u 11 cents. En la gráfica, la curva naranja oscila: el error se anula cuando el periodo es un número entero de muestras y crece entre medias.
Diezmando sólo por 2 hay el doble de muestras por periodo y el error se queda en poco más de 1 cent.
La app lo hace sola: primero analiza a 12 kHz, que es barato, y si la nota sale por encima de 1 kHz repite a 24 kHz. Hay una trampa: si la primera etapa sólo buscara hasta 1500 Hz, un Sol6 de 1568 Hz saldría una octava por debajo, a 784, y no pasaría a la segunda etapa. Por eso la primera etapa busca hasta 3 kHz.
'@

# ---------------------------------------------------------------- 14. real, coste y latencia
$s = Diapo 14 'Pruebas reales, coste y latencia' 'App publicada en un iPhone · tonos de un generador en otro dispositivo, por el altavoz' 'Sergio'
$tb = Tabla $s 30 88 @(
  @('Nota','generada (Hz)','detectada (Hz)','error (c)','confianza'),
  @('Mi2','82,41','82,40','−0,1','0,98'),
  @('La2','110,00','110,00','+0,1','1,00'),
  @('Re3','146,83','146,79','−0,6','0,98'),
  @('Sol3','196,00','196,08','+0,7','0,98'),
  @('Si3','246,94','246,83','−0,8','0,96'),
  @('La4','440,00','440,16','+0,6','0,96'),
  @('La5','880,00','879,78','−0,4','0,99')) @(80,105,110,85,85) 11.5
Caja $s 30 285 480 60 'Nota correcta en las 7 pruebas · |error| ≤ 0,8 c (0,47 c de media) · muy por debajo de los 5 c de tolerancia. Capturas en el Anexo A de la memoria.' 12.5 $ok -bold | Out-Null
Caja $s 30 350 480 80 'Alcance: una lectura por frecuencia con tonos electrónicos de 82 a 880 Hz. Sin pruebas con flauta, guitarra o voz, ni series con «Medidas reales» (sin desviación típica). Una onda cuadrada no reproduce el 2.º armónico dominante de una cuerda grave.' 11 $mut | Out-Null
Lista $s 560 92 370 400 @(
  @('▸',$acc,'Proceso: 0,25 ms por trama (×4) y ~0,6 ms con la 2.ª etapa → < 2 % de la CPU (el móvil muestra 0–1 ms)'),
  @('▸',$acc,'Latencia ≈ 170 ms:'),
  @('',$acc,'   bloque del navegador 43 ms'),
  @('',$acc,'   + media trama 43 ms'),
  @('',$acc,'   + mediana de 5 ≈ 85 ms'),
  @('▸',$acc,'Para afinar sobra; para seguir una melodía habría que acortar la trama y quitar la mediana')
) 14 | Out-Null
Notas $s @'
SERGIO · 17:30–18:30
Para probarlo de verdad abrimos la app publicada en un iPhone y pusimos un generador de tonos en otro dispositivo, con el sonido saliendo por el altavoz. Probamos siete frecuencias, de Mi2 a La5. En las siete la nota fue la correcta y el error estuvo entre −0,8 y +0,7 cents, menos de medio cent de media: muy por debajo de los 5 cents que el oído distingue. Las capturas están en el anexo A de la memoria.
Hay que decir el alcance: es una lectura por frecuencia y con tonos electrónicos; no lo hemos probado con instrumentos ni hemos hecho series largas, así que no tenemos desviación típica.
El cálculo no es un problema: un cuarto de milisegundo por trama, menos del 2 % del tiempo disponible; el móvil marca 0 o 1 ms. La latencia viene de la forma de procesar: el bloque del navegador, que la estimación representa el centro de la trama, y la mediana. En total unos 170 ms, suficiente para afinar.
'@

# ---------------------------------------------------------------- 15. IA
$s = Diapo 15 'Uso de la IA y lecciones aprendidas' 'Claude (Anthropic) como asistente de código y documentación · MATLAB como referencia independiente' 'Sergio'
Caja $s 38 88 430 26 'Lo que hizo bien' 16 $ok -bold | Out-Null
Lista $s 38 118 430 180 @(
  @('✔',$ok,'Web Audio API, interfaz, scripts de MATLAB, figuras y documentos'),
  @('✔',$ok,'Propuso la arquitectura (diezmar + YIN) y justificó los parámetros con números'),
  @('✔',$ok,'Diseñó experimentos para separar causas (B = 0 → la inarmonicidad)')
) 13.5 | Out-Null
Caja $s 490 88 440 26 'Dónde falló (y cómo lo detectamos)' 16 $warn -bold | Out-Null
Lista $s 490 118 440 250 @(
  @('!',$warn,'Supuso que el instrumento era una guitarra → rango 60–1500 Hz (lo cambiamos al decirle que sólo había flautas)'),
  @('!',$warn,'Interpolación sobre d'' sesgada (6,3 c) → barrido de tonos'),
  @('!',$warn,'Una cifra en un texto que no salía de ninguna medida → revisar texto contra salida'),
  @('!',$warn,'Primer modo automático: Sol6 una octava abajo → caso límite'),
  @('!',$warn,'No probó la app en un móvil: salía cortada → lo vimos al abrirla nosotros')
) 13.5 | Out-Null
$b = $s.Shapes.AddShape(5, 38, 390, 892, 100); $b.Fill.ForeColor.RGB = (RGB 232 242 235); $b.Line.ForeColor.RGB = $ok
$r = $b.TextFrame.TextRange
$r.Text = "Lección: casi todos los fallos fueron de supuestos y de detalle numérico, y se detectaron MIDIENDO frente a una referencia independiente (MATLAB, tonos de frecuencia conocida) o USANDO la app, no leyendo el código. Decidimos nosotros el tema, el instrumento y el rango, el alcance y las pruebas reales."
$r.Font.Name = 'Segoe UI'; $r.Font.Size = 13.5; $r.Font.Color.RGB = $ink
Notas $s @'
SERGIO · 18:30–19:30
Hemos usado Claude como asistente para escribir el código, los scripts de MATLAB y la documentación, y MATLAB como referencia para comprobarlo todo.
Lo hizo bien en lo que es oficio: la API de audio del navegador, la interfaz, las figuras. También propuso desde el principio diezmar y usar YIN, y diseñó experimentos útiles, como repetir la medida sin inarmonicidad.
Pero se equivocó, y lo interesante es dónde: dio por hecho que el instrumento era una guitarra; interpoló sobre la función equivocada; escribió una cifra en un texto que no había medido; y su primer modo automático fallaba con el Sol6. Ninguno era un error de programación: el código funcionaba. Los detectamos midiendo frente a una referencia independiente.
Lo que decidimos nosotros fue el tema, con qué instrumento probar, el alcance y cómo hacer las pruebas reales.
'@

# ---------------------------------------------------------------- 16. conclusiones
$s = Diapo 16 'Conclusiones' '' 'Sergio'
Lista $s 38 80 560 300 @(
  @('✔',$ok,'Nota y cents en tiempo real en el navegador del móvil (MVP) + cuerda a cuerda, estroboscopio, modo automático y medidas'),
  @('✔',$ok,'YIN elimina los errores de octava del pico de la FFT (0 % frente a 40 %)'),
  @('✔',$ok,'Diezmar ×4 cuesta 11,5 veces menos sin perder precisión, gracias a interpolar sobre d(τ)'),
  @('✔',$ok,'Notas agudas: ×2. Error de 2 c en guitarra (inarmonicidad) y 0,3 c en flauta, en simulación'),
  @('✔',$ok,'Pruebas reales en un iPhone con un generador: nota correcta en las 7 frecuencias (82–880 Hz), |error| ≤ 0,8 c')
) 14.5 | Out-Null
Caja $s 620 80 310 26 'Limitaciones y mejoras' 16 $orange -bold | Out-Null
Lista $s 620 110 310 300 @(
  @('○',$orange,'Monofónico (no acordes)'),
  @('○',$orange,'Sesgo por inarmonicidad → estimar B y compensarlo'),
  @('○',$orange,'Latencia 170 ms → AudioWorklet y trama más corta'),
  @('○',$orange,'d(τ) con FFT: O(N log N)')
) 14 | Out-Null
Caja $s 38 400 892 60 '¿Preguntas?' 34 $navy -bold -centro | Out-Null
Caja $s 38 455 892 30 'App: https://marioguiraomartinez119-rgb.github.io/afinador-tdsa/ · Código: https://github.com/marioguiraomartinez119-rgb/afinador-tdsa' 12 $acc -centro | Out-Null
Notas $s @'
SERGIO · 19:30–20:00
Resumiendo: el afinador funciona en tiempo real en el móvil y tiene las ampliaciones de afinación cuerda a cuerda y estroboscopio. Lo más importante que hemos aprendido es por qué cada bloque está ahí: el filtro para poder diezmar, el diezmado para ahorrar cálculo, YIN para no equivocarse de octava y la interpolación para recuperar la precisión que se pierde al diezmar.
Como mejoras: compensar la inarmonicidad, bajar la latencia y calcular la función de YIN con la FFT. Muchas gracias. ¿Preguntas?
'@

$pres.SaveAs("$base.pptx")
$pres.SaveAs("$base.pdf", 32)
New-Item -ItemType Directory -Force (Join-Path $env:TEMP 'expo_png') | Out-Null
foreach($sl in $pres.Slides){ $sl.Export((Join-Path $env:TEMP ("expo_png\s{0:D2}.png" -f $sl.SlideIndex)), 'PNG', 1280, 720) }
$pres.Close(); $pp.Quit()
Write-Host "OK -> $base.pptx / .pdf"
