# Genera las diapositivas del punto de control del afinador (.pptx y .pdf) con PowerPoint por COM.
param([string]$Raiz = (Join-Path $PSScriptRoot '..'))
$Raiz = [IO.Path]::GetFullPath($Raiz)
$fig = Join-Path $Raiz 'figuras'
New-Item -ItemType Directory -Force (Join-Path $Raiz 'ENTREGAS') | Out-Null
$base = Join-Path $Raiz 'ENTREGAS\Punto_Control_A1_Afinador_Guirao_Medina'
function RGB($r,$g,$b){ return [int]($r + 256*$g + 65536*$b) }
$navy = RGB 28 43 34; $acc = RGB 31 95 191; $ink = RGB 27 31 36; $mut = RGB 93 102 114
$ok = RGB 29 127 70; $warn = RGB 179 38 30; $orange = RGB 214 120 0

$pp = New-Object -ComObject PowerPoint.Application
$pres = $pp.Presentations.Add(0)
$pres.PageSetup.SlideWidth = 960; $pres.PageSetup.SlideHeight = 540

function Caja($sl,$x,$y,$w,$h,$txt,$size,$color=$ink,[switch]$bold){
  $t = $sl.Shapes.AddTextbox(1,$x,$y,$w,$h); $t.TextFrame.WordWrap = -1
  $r = $t.TextFrame.TextRange
  $r.Text = $txt; $r.Font.Name = 'Segoe UI'; $r.Font.Size = [single]$size; $r.Font.Color.RGB = $color
  if($bold){ $r.Font.Bold = -1 }
  return $t
}
function Diapo($n,$titulo,$sub){
  $sl = $pres.Slides.Add($n, 12)
  $bar = $sl.Shapes.AddShape(1, 0, 0, 960, 6); $bar.Fill.ForeColor.RGB = $ok; $bar.Line.Visible = 0
  Caja $sl 36 20 880 40 $titulo 26 $navy -bold | Out-Null
  if($sub){ Caja $sl 38 60 880 24 $sub 13 $mut | Out-Null }
  Caja $sl 36 510 888 20 "Afinador de instrumentos · Tema A1 · Punto de control 10/12/2026 · M. Guirao Martínez y S. A. Medina Campillo        $n / 4" 9 $mut | Out-Null
  return $sl
}
function Lista($sl,$x,$y,$w,$h,$items,$size){
  $t = $sl.Shapes.AddTextbox(1,$x,$y,$w,$h); $t.TextFrame.WordWrap = -1
  $r = $t.TextFrame.TextRange
  $r.Text = (($items | ForEach-Object { $_[0] + '  ' + $_[2] }) -join "`r")
  $r.Font.Name = 'Segoe UI'; $r.Font.Size = [single]$size; $r.Font.Color.RGB = $ink
  $r.ParagraphFormat.SpaceAfter = 6
  for($i=1; $i -le $items.Count; $i++){
    $m = $r.Paragraphs($i,1).Characters(1, $items[$i-1][0].Length)
    $m.Font.Color.RGB = $items[$i-1][1]; $m.Font.Bold = -1
  }
  return $t
}
function Notas($sl,$txt){ $sl.NotesPage.Shapes.Placeholders(2).TextFrame.TextRange.Text = $txt }
function Imagen($sl,$ruta,$x,$y,$w){
  $p = $sl.Shapes.AddPicture($ruta, 0, -1, $x, $y); $p.LockAspectRatio = -1; $p.Width = $w; return $p
}

# ---------------------------------------------------------------- 1. estado
$s1 = Diapo 1 'Afinador de instrumentos en el móvil' 'Tema A1 · aplicación web: micrófono → nota detectada y desviación en cents en tiempo real'
Caja $s1 38 98 880 50 'Se toca una nota y la app muestra cuál es y cuántos cents se desvía de la afinación temperada (La4 = 440 Hz). Funciona en el navegador del móvil, sin instalar nada.' 15 | Out-Null
Caja $s1 38 160 420 26 'Qué funciona ya' 17 $ok -bold | Out-Null
Lista $s1 38 192 580 300 @(
  @('✔',$ok,'Cadena completa en MATLAB y en la app web: FIR antialiasing + diezmado (×4 graves, ×2 flauta) → YIN → nota y cents, cada 43 ms'),
  @('✔',$ok,'Interfaz: nota (Do–Si / C–B), aguja de ±50 cents, frecuencia, cuerdas de guitarra y espectro en vivo'),
  @('✔',$ok,'Bloques explícitos validados frente a MATLAB con las mismas muestras: error ≤ 3·10⁻¹⁵ (FIR, diezmado, YIN)'),
  @('✔',$ok,'Simulación: 6 cuerdas de guitarra con micrófono de móvil (0 % de errores de octava, 1,9 c) y flauta dulce Do5–Re7 en modo flauta ×2 (0 %, máx. 1,1 c)')
) 16 | Out-Null
Caja $s1 640 160 290 26 'Pendiente' 17 $orange -bold | Out-Null
Lista $s1 640 192 290 300 @(
  @('○',$orange,'Pruebas reales con flauta dulce y con un generador de tonos en otro móvil (frecuencia exacta conocida)'),
  @('○',$orange,'Publicar en GitHub Pages (HTTPS, para el micrófono del móvil)'),
  @('○',$orange,'Comparar con una app de afinador comercial; ampliación: compensación de la inarmonicidad')
) 16 | Out-Null
Notas $s1 @'
(MARIO, ~40 s) Hemos hecho el A1, un afinador: tocas una nota y te dice cuál es y cuántos cents te desvías. Es una página web, así que funciona en cualquier móvil.
Ya funciona la cadena completa: el micrófono, un filtro antialiasing y un diezmado por 4, el algoritmo YIN para encontrar el periodo y el cálculo de la nota y los cents.
Lo tenemos en MATLAB y en JavaScript, y hemos comprobado que el JavaScript da exactamente los mismos números que MATLAB.
Con cuerdas de guitarra simuladas acierta siempre la nota y se equivoca menos de 2 cents. Falta probarlo de verdad: no tenemos guitarra, así que lo probaremos con flauta dulce y con un generador de tonos en otro móvil, que da la frecuencia exacta. Y publicarlo por HTTPS.
'@

# ---------------------------------------------------------------- 2. diagrama
$s2 = Diapo 2 'Diagrama de bloques' 'Recorrido de la señal con frecuencia de muestreo, formato y tamaño de bloque'
Imagen $s2 (Join-Path $fig 'fig_diagrama.png') 40 92 880 | Out-Null
Lista $s2 40 400 880 100 @(
  @('▸',$acc,'Diezmar ×4: la cuerda más aguda (Mi4, 330 Hz) y sus armónicos útiles caben de sobra en 0–6 kHz, y YIN pasa a costar 11 veces menos (229 000 frente a 2,6 millones de multiplicaciones por trama)'),
  @('▸',$acc,'Precio: a 12 kHz una muestra de retardo equivale a 47 cents a 330 Hz → hay que interpolar el mínimo de d(τ)'),
  @('▸',$acc,'Trama de 85 ms: W = N − τmax = 824 muestras ≥ 5 periodos de la cuerda más grave (Mi2, 82 Hz)')
) 12.5 | Out-Null
Notas $s2 @'
(SERGIO, ~50 s) El micrófono da muestras a 48 kHz en bloques de 2048. Nos quedamos con las últimas 4155 muestras, las filtramos con un FIR de 63 coeficientes con ventana de Hamming y diezmamos por 4: la señal queda a 12 kHz, 1024 muestras, 85 ms.
El filtro hace falta porque, al diezmar, todo lo que esté por encima de 6 kHz se replegaría sobre la banda útil. Y sólo calculamos las muestras que nos quedamos, que es la idea de la estructura polifásica.
Después YIN busca el retardo τ en el que la señal se parece más a sí misma, entre 8 y 200 muestras, es decir entre 1500 y 60 Hz. Con la interpolación parabólica afinamos ese τ por debajo de una muestra, y con f0 = fs/τ sacamos la nota y los cents.
Diezmamos para ahorrar cálculo: YIN cuesta 11 veces menos. A cambio, la resolución en τ empeora, y eso se arregla interpolando.
'@

# ---------------------------------------------------------------- 3. resultados
$s3 = Diapo 3 'Resultados preliminares (simulación)' 'Cuerda La2 desafinada +15 cents con micrófono de móvil y comparación de configuraciones'
Imagen $s3 (Join-Path $fig 'fig_por_dentro.png') 28 88 455 | Out-Null
$tb = $s3.Shapes.AddTable(5, 4, 500, 92, 430, 130)
$filas = @(
  @('Configuración','|error| mediano','errores > 50 c','t JS / trama'),
  @('YIN ×4, N = 1024 (85 ms)','1,9 c','0 %','0,25 ms'),
  @('YIN ×4, N = 2048 (171 ms)','2,5 c','0 %','0,47 ms'),
  @('YIN 48 kHz, N = 4096 (85 ms)','2,0 c','0 %','1,93 ms'),
  @('Pico de la FFT, N = 4096','0,9 c *','40 %','—'))
for($r=1;$r -le 5;$r++){ for($c=1;$c -le 4;$c++){
  $cell = $tb.Table.Cell($r,$c).Shape.TextFrame.TextRange
  $cell.Text = $filas[$r-1][$c-1]; $cell.Font.Size = 10.5; $cell.Font.Name = 'Segoe UI'
  if($r -eq 1){ $cell.Font.Bold = -1 }
}}
$tb.Table.Columns(1).Width = 170; $tb.Table.Columns(2).Width = 90; $tb.Table.Columns(3).Width = 85; $tb.Table.Columns(4).Width = 85
Caja $s3 500 222 430 20 '6 cuerdas × 20 pulsaciones, ±50 c, SNR = 20 dB. * cuando acierta la octava; falla en el 100 % de Mi2 y La2' 9.5 $mut | Out-Null
Caja $s3 500 250 430 20 'Flauta dulce (Do5–Re7, sintética): ×4 falla en el 20 % (notas > 1,5 kHz); modo flauta ×2 (24 kHz): 0 % y error máx. 1,1 c' 9.5 $ok -bold | Out-Null
Imagen $s3 (Join-Path $fig 'fig_errores_snr.png') 510 285 395 | Out-Null
Notas $s3 @'
(MARIO, ~45 s) A la izquierda, lo que pasa por dentro con un La2 desafinado 15 cents. En el espectro se ve que la fundamental de 110 Hz es más débil que el segundo armónico: el micrófono del móvil atenúa los graves. Abajo, la función d'(τ) de YIN: el primer mínimo por debajo del umbral está en τ = 108 muestras, que son 111,1 Hz. Y la salida del afinador se queda estable en unos +16,6 cents; el cent y medio de más se debe a la inarmonicidad de la cuerda.
En la tabla comparamos configuraciones: con diezmado y 85 ms tenemos el mismo error que sin diezmar, pero 8 veces más rápido en JavaScript. Buscar el pico de la FFT se equivoca de octava en el 40 % de los casos, siempre en las cuerdas graves.
La gráfica muestra que YIN no comete ningún error grosero con 5 dB de SNR o más; con una trama más larga aguanta mejor a 0 dB, a costa de más latencia.
'@

# ---------------------------------------------------------------- 4. problemas
$s4 = Diapo 4 'Problemas encontrados y próximos pasos' ''
Caja $s4 38 80 450 26 'Problemas (y cómo los resolvimos)' 17 $warn -bold | Out-Null
Lista $s4 38 112 450 390 @(
  @('!',$warn,'El micrófono del móvil atenúa la fundamental de las cuerdas graves → el pico de la FFT da la octava de arriba. Por eso usamos YIN, que busca el periodo.'),
  @('!',$warn,'Interpolar sobre d''(τ) sesgaba hasta 6,3 cents a 1 kHz; interpolando sobre d(τ) baja a 1,35 c (0,08 c por debajo de 400 Hz).'),
  @('!',$warn,'La cuerda es inarmónica (los armónicos van un poco por encima de k·f0): sesgo de +1,5 a +2,5 cents.'),
  @('!',$warn,'La flauta dulce llega a ~2,3 kHz: con ×4 el periodo es de 5 muestras y falla. Añadimos un modo flauta con ×2 (24 kHz): ≤ 1,4 c hasta 2,6 kHz.'),
  @('!',$warn,'El navegador aplica AGC y supresión de ruido pensados para la voz: hay que desactivarlos en getUserMedia.')
) 13.5 | Out-Null
Caja $s4 520 80 410 26 'Próximos pasos (hasta el 21/12)' 17 $acc -bold | Out-Null
Lista $s4 520 112 410 390 @(
  @('1',$acc,'Publicar en GitHub Pages y probar con flauta dulce real, voz/silbido y un generador de tonos en otro móvil.'),
  @('2',$acc,'Medidas reales: error en cents frente al generador (referencia exacta) y frente a una app de afinador; latencia y CPU en el móvil.'),
  @('3',$acc,'Ampliaciones: elegir el modo automáticamente según la nota, compensación de la inarmonicidad y d(τ) con FFT.'),
  @('4',$acc,'Memoria, vídeo de la demo, diapositivas y preguntas tipo test.')
) 13.5 | Out-Null
Notas $s4 @'
(SERGIO, ~40 s) El primer problema fue que el micrófono del móvil casi no capta la fundamental de las cuerdas graves, y buscar el pico del espectro daba la octava de arriba. YIN lo evita porque busca el periodo de la señal entera, no el armónico más fuerte.
El segundo: al principio interpolábamos sobre la función normalizada d', y con notas agudas nos desviábamos hasta 6 cents; interpolando sobre d, como en el artículo original de YIN, el error baja a algo más de 1 cent.
También hemos visto que la cuerda real no es perfectamente armónica, y eso añade unos 2 cents; compensarlo es una de las ampliaciones.
Y como no tenemos guitarra sino flautas, comprobamos el rango alto: la flauta dulce llega a unos 2300 Hz y con el diezmado por 4 el periodo es de sólo 5 muestras, así que fallaba. Hemos añadido un modo flauta que diezma por 2 y ahí el error es de poco más de 1 cent. Ahora toca publicarlo y probarlo con la flauta y con un generador de tonos en otro móvil, que nos da la frecuencia exacta para medir el error.
'@

$pres.SaveAs("$base.pptx")
$pres.SaveAs("$base.pdf", 32)
$pres.Close(); $pp.Quit()
Write-Host "OK -> $base.pptx / .pdf"
