# iconos.ps1 — dibuja el icono de la app (webapp\icon-180/192/512.png) con System.Drawing:
# fondo azul oscuro, arco de afinador con la zona de ±5 cents en verde y la aguja centrada.
Add-Type -AssemblyName System.Drawing
$web = Join-Path (Split-Path $PSScriptRoot -Parent) 'webapp'

function Icono($size, $ruta) {
  $S = 1024
  $bmp = New-Object Drawing.Bitmap $S, $S; $g = [Drawing.Graphics]::FromImage($bmp)
  $g.SmoothingMode = 'AntiAlias'
  $rect = New-Object Drawing.Rectangle 0, 0, $S, $S
  $fondo = New-Object Drawing.Drawing2D.LinearGradientBrush $rect, ([Drawing.Color]::FromArgb(255, 30, 52, 96)), ([Drawing.Color]::FromArgb(255, 8, 13, 26)), 90
  $g.FillRectangle($fondo, $rect)
  # halo verde detrás de la aguja
  $path = New-Object Drawing.Drawing2D.GraphicsPath; $path.AddEllipse(162, 300, 700, 700)
  $pg = New-Object Drawing.Drawing2D.PathGradientBrush $path
  $pg.CenterColor = [Drawing.Color]::FromArgb(110, 52, 211, 153); $pg.SurroundColors = @([Drawing.Color]::FromArgb(0, 52, 211, 153))
  $g.FillPath($pg, $path)
  $cx = 512; $cy = 690; $R = 350
  # arco de fondo (−50…+50 c) y zona afinada
  $p = New-Object Drawing.Pen ([Drawing.Color]::FromArgb(50, 255, 255, 255)), 58; $p.StartCap = 'Round'; $p.EndCap = 'Round'
  $g.DrawArc($p, $cx - $R, $cy - $R, 2 * $R, 2 * $R, 200, 140)
  $p2 = New-Object Drawing.Pen ([Drawing.Color]::FromArgb(255, 52, 211, 153)), 58; $p2.StartCap = 'Round'; $p2.EndCap = 'Round'
  $g.DrawArc($p2, $cx - $R, $cy - $R, 2 * $R, 2 * $R, 260, 20)
  # marcas cada 10 cents
  $pt = New-Object Drawing.Pen ([Drawing.Color]::FromArgb(160, 232, 238, 247)), 14; $pt.StartCap = 'Round'; $pt.EndCap = 'Round'
  for ($c = -50; $c -le 50; $c += 10) {
    $a = ($c / 50) * 70 * [Math]::PI / 180
    $r1 = $R - 64
    if ($c % 50 -eq 0) { $r2 = $R - 125 } else { $r2 = $R - 98 }
    $g.DrawLine($pt, [float]($cx + $r1 * [Math]::Sin($a)), [float]($cy - $r1 * [Math]::Cos($a)), [float]($cx + $r2 * [Math]::Sin($a)), [float]($cy - $r2 * [Math]::Cos($a)))
  }
  # aguja en el centro (nota afinada)
  $pa = New-Object Drawing.Pen ([Drawing.Color]::FromArgb(255, 52, 211, 153)), 36; $pa.StartCap = 'Round'; $pa.EndCap = 'Round'
  $g.DrawLine($pa, $cx, $cy, $cx, $cy - $R + 70)
  $g.FillEllipse((New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(255, 52, 211, 153))), $cx - 64, $cy - 64, 128, 128)
  $g.FillEllipse((New-Object Drawing.SolidBrush ([Drawing.Color]::FromArgb(255, 11, 18, 32))), $cx - 28, $cy - 28, 56, 56)
  # reescalado de calidad al tamaño final
  $out = New-Object Drawing.Bitmap $size, $size; $g2 = [Drawing.Graphics]::FromImage($out)
  $g2.InterpolationMode = 'HighQualityBicubic'; $g2.SmoothingMode = 'AntiAlias'; $g2.PixelOffsetMode = 'HighQuality'
  $g2.DrawImage($bmp, 0, 0, $size, $size); $out.Save($ruta, [Drawing.Imaging.ImageFormat]::Png)
  $g2.Dispose(); $out.Dispose(); $g.Dispose(); $bmp.Dispose()
}

foreach ($n in 180, 192, 512) { Icono $n (Join-Path $web "icon-$n.png") }
"OK -> $web\icon-180.png, icon-192.png, icon-512.png"
