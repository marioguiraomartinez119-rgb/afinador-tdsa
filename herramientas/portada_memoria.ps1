# portada_memoria.ps1 — dibuja la portada de la memoria (A4) con PowerPoint por COM y la guarda en
# figuras\portada_memoria.png (se coloca en la página 1 del .docx a sangre). Mismo estilo que la app y las diapositivas.
$raiz = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '..'))
$fig = Join-Path $raiz 'figuras'
Add-Type -AssemblyName System.Drawing
function RGB($r,$g,$b){ return [int]($r + 256*$g + 65536*$b) }
$navy = RGB 11 18 32; $navy2 = RGB 26 44 82; $white = RGB 255 255 255; $ice = RGB 232 238 247
$mutD = RGB 148 163 184; $okL = RGB 52 211 153
$FuenteN = 'Segoe UI'; $FuenteS = 'Segoe UI Semibold'

$pp = New-Object -ComObject PowerPoint.Application
$pres = $pp.Presentations.Add(0)
$pres.PageSetup.SlideWidth = 595.3; $pres.PageSetup.SlideHeight = 841.9
$s = $pres.Slides.Add(1, 12)
$s.FollowMasterBackground = 0; $s.Background.Fill.TwoColorGradient(1, 1)
$s.Background.Fill.ForeColor.RGB = $navy2; $s.Background.Fill.BackColor.RGB = $navy

function Caja($x,$y,$w,$h,$txt,$size,$color,[switch]$semi){
  $t = $s.Shapes.AddTextbox(1,$x,$y,$w,$h); $t.TextFrame.WordWrap = -1
  $t.TextFrame.MarginLeft = 0; $t.TextFrame.MarginRight = 0; $t.TextFrame.MarginTop = 0; $t.TextFrame.MarginBottom = 0
  $r = $t.TextFrame.TextRange; $r.Text = $txt; $r.Font.Name = $(if($semi){ $FuenteS } else { $FuenteN }); $r.Font.Size = [single]$size; $r.Font.Color.RGB = $color
  return $t
}
function Etiqueta($x,$y,$txt){ $t = Caja $x $y 240 12 $txt.ToUpper() 8.5 $okL; $t.TextFrame.TextRange.Font.Bold = -1; $t.TextFrame2.TextRange.Font.Spacing = 1.4 }

# halo verde y móvil con la app
$h = $s.Shapes.AddShape(9, 290, 330, 300, 420); $h.Fill.Solid(); $h.Fill.ForeColor.RGB = $okL; $h.Fill.Transparency = 0.84; $h.Line.Visible = 0; $h.SoftEdge.Radius = 60
$ruta = Join-Path $fig 'portada_app_rec.png'
$im = [System.Drawing.Image]::FromFile($ruta); $ar = $im.Width / $im.Height; $im.Dispose()
$alto = 420; $ancho = ($alto - 14) * $ar + 14; $x = 545 - $ancho; $y = 330
$m = $s.Shapes.AddShape(5, $x, $y, $ancho, $alto); $m.Adjustments.Item(1) = 0.08; $m.Fill.Solid(); $m.Fill.ForeColor.RGB = (RGB 20 26 40); $m.Line.Visible = 0
$m.Shadow.Visible = -1; $m.Shadow.ForeColor.RGB = 0; $m.Shadow.Transparency = 0.6; $m.Shadow.Blur = 30; $m.Shadow.OffsetX = 0; $m.Shadow.OffsetY = 10
$s.Shapes.AddPicture($ruta, 0, -1, $x + 7, $y + 7, $ancho - 14, $alto - 14) | Out-Null

# cabecera
$s.Shapes.AddPicture((Join-Path $raiz 'webapp\icon-512.png'), 0, -1, 50, 64, 58, 58) | Out-Null
Etiqueta 122 76 'Tratamiento Digital de Señal Aplicado'
Caja 122 92 300 16 'Curso 2026-27 · Trabajo del 2.º parcial · Tema A1' 10.5 $mutD | Out-Null
Caja 48 170 500 100 "Afinador de`rinstrumentos" 42 $white -semi | Out-Null
Caja 50 290 480 50 'Detección de la nota y de su desviación en cents, en tiempo real, con FIR, diezmado y YIN' 14.5 $ice | Out-Null

# datos
Etiqueta 50 400 'Autores'
Caja 50 418 220 20 'Mario Guirao Martínez' 14 $white -semi | Out-Null
Caja 50 438 220 20 'Sergio Antonio Medina Campillo' 14 $white -semi | Out-Null
Etiqueta 50 486 'Profesor'
Caja 50 504 220 20 'Rafael Berenguer Vidal' 13 $ice | Out-Null
Etiqueta 50 552 'Fecha'
Caja 50 570 220 20 'Diciembre de 2026' 13 $ice | Out-Null
Etiqueta 50 618 'Memoria del trabajo'
Caja 50 636 220 40 'Aplicación web para el móvil: sin instalar nada' 11.5 $mutD | Out-Null

# pie
$l = $s.Shapes.AddLine(50, 770, 545, 770); $l.Line.ForeColor.RGB = (RGB 45 60 92); $l.Line.Weight = 0.75
Caja 50 780 495 14 'Aplicación:  marioguiraomartinez119-rgb.github.io/afinador-tdsa' 9.5 $mutD | Out-Null
Caja 50 795 495 14 'Código:  github.com/marioguiraomartinez119-rgb/afinador-tdsa' 9.5 $mutD | Out-Null

$png = Join-Path $fig 'portada_memoria.png'
$s.Export($png, 'PNG', 1654, 2339)
$pres.Close(); $pp.Quit()
"OK -> $png"
