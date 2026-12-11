# memoria.ps1 — genera ENTREGAS\Memoria_A1_Afinador_Guirao_Medina.docx y .pdf
# a partir de herramientas\memoria_fuente.html, con Word por COM:
#   {{FIG:archivo|ancho_cm|pie}}            figura centrada con pie
#   {{FIG2:arch1|arch2|ancho_cm|pie}}       dos figuras lado a lado
#   <p class="eq">…</p>                    ecuación en formato lineal de Word (UnicodeMath)
#   @@TOC@@                                índice automático
# Las figuras se incrustan en el .docx (no quedan enlazadas).
# AVISO: desde el 11-12-2026 la memoria se edita a mano en Word (versión de Sergio con las pruebas reales
# y el Anexo A). Este script la sobrescribiría con la versión antigua: sólo se ejecuta con -Forzar.
param([switch]$Forzar)
if (-not $Forzar) { Write-Host "La memoria se edita ya en Word: este script la sobrescribiría. Usa -Forzar si de verdad quieres regenerarla desde memoria_fuente.html."; exit 1 }
$ErrorActionPreference = 'Stop'
$raiz = Split-Path $PSScriptRoot -Parent
$fig  = Join-Path $raiz 'figuras'
$out  = Join-Path $raiz 'ENTREGAS'
$base = Join-Path $out 'Memoria_A1_Afinador_Guirao_Medina'
Add-Type -AssemblyName System.Drawing

function Img($archivo, $cm) {
  $ruta = Join-Path $fig $archivo
  $im = [System.Drawing.Image]::FromFile($ruta); $w = $im.Width; $h = $im.Height; $im.Dispose()
  $px = [int]($cm * 37.795); $py = [int]($px * $h / $w)
  $uri = ([Uri]$ruta).AbsoluteUri
  return "<img src=""$uri"" width=$px height=$py>"
}

$html = [IO.File]::ReadAllText((Join-Path $PSScriptRoot 'memoria_fuente.html'), [Text.Encoding]::UTF8)
$html = [regex]::Replace($html, '\{\{FIG:([^|]+)\|([\d.]+)\|(.+?)\}\}', {
  param($m) "<p class=fig>$(Img $m.Groups[1].Value ([double]$m.Groups[2].Value))</p><p class=pie>$($m.Groups[3].Value)</p>" })
$html = [regex]::Replace($html, '\{\{FIG2:([^|]+)\|([^|]+)\|([\d.]+)\|(.+?)\}\}', {
  param($m) $c = [double]$m.Groups[3].Value
  "<table class=dos><tr><td>$(Img $m.Groups[1].Value $c)</td><td>$(Img $m.Groups[2].Value $c)</td></tr></table><p class=pie>$($m.Groups[4].Value)</p>" })
$html = [regex]::Replace($html, '<p class="eq">(.+?)</p>', '<p class=eq>@@EQ@@$1</p>')

$css = @'
<style>
 body { font-family: Calibri, sans-serif; font-size: 11pt; }
 p, li { text-align: justify; line-height: 108%; margin: 0 0 4pt 0; }
 h1 { font-family: Calibri, sans-serif; font-size: 15pt; color: #1c5c38; margin: 16pt 0 6pt 0; }
 h2 { font-family: Calibri, sans-serif; font-size: 12pt; color: #1f4f8c; margin: 10pt 0 4pt 0; }
 table.t { border-collapse: collapse; margin: 2pt auto 8pt auto; width: 100%; }
 table.t th { background: #e3eee6; border: 1px solid #9aa5b1; padding: 2pt 4pt; font-size: 9.5pt; text-align: left; }
 table.t td { border: 1px solid #9aa5b1; padding: 2pt 4pt; font-size: 9.5pt; text-align: left; vertical-align: top; }
 table.dos { border-collapse: collapse; margin: 0 auto; }
 table.dos td { border: none; padding: 0 3pt; }
 p.fig { text-align: center; margin: 6pt 0 2pt 0; }
 p.pie { text-align: center; font-size: 9.5pt; font-style: italic; color: #333; margin: 2pt 0 8pt 0; }
 p.nota { font-size: 9.5pt; color: #444; }
 p.eq { text-align: center; margin: 4pt 0 6pt 0; }
 p.codigo { font-family: Consolas, monospace; font-size: 8.5pt; text-align: left; background: #f2f3f5; border: 1px solid #d0d4da; padding: 4pt; line-height: 110%; }
 .pend { background: yellow; }
 p.portada1 { font-size: 26pt; font-weight: bold; color: #1c5c38; text-align: center; margin-top: 150pt; }
 p.portada2 { font-size: 14pt; color: #1f4f8c; text-align: center; margin-bottom: 40pt; }
 p.portada3 { font-size: 12pt; text-align: center; margin-bottom: 14pt; }
 p.portada4 { font-size: 10pt; color: #555; text-align: center; margin-top: 60pt; }
 p.indice { font-size: 15pt; font-weight: bold; color: #1c5c38; }
 p.salto { page-break-before: always; margin: 0; font-size: 2pt; }
 p.preg { margin: 8pt 0 2pt 0; }
 p.op { margin: 0 0 4pt 18pt; text-align: left; }
 p.ref { margin-left: 18pt; text-indent: -18pt; text-align: left; }
</style>
'@
$html = $html.Replace('</head>', "$css</head>")
$tmp = Join-Path $env:TEMP 'memoria_afinador_tmp.html'
[IO.File]::WriteAllText($tmp, $html, (New-Object Text.UTF8Encoding $true))

$word = New-Object -ComObject Word.Application
$word.Visible = $false
try {
  $doc = $word.Documents.Open($tmp, $false, $false, $false)
  $doc.ActiveWindow.View.Type = 3                     # vista de impresión
  $ps = $doc.PageSetup
  $ps.PageWidth = 595.3; $ps.PageHeight = 841.9
  $ps.TopMargin = 70.9; $ps.BottomMargin = 70.9; $ps.LeftMargin = 70.9; $ps.RightMargin = 70.9

  # Figuras incrustadas
  foreach ($s in @($doc.InlineShapes)) { if ($s.LinkFormat) { $s.LinkFormat.SavePictureWithDocument = $true; $s.LinkFormat.BreakLink() } }

  # Ecuaciones
  $n = 0
  while ($true) {
    $r = $doc.Content; $f = $r.Find; $f.ClearFormatting(); $f.Text = '@@EQ@@'; $f.MatchWildcards = $false
    if (-not $f.Execute()) { break }
    $par = $r.Paragraphs.Item(1)
    $r.Delete() | Out-Null
    $re = $par.Range; $re.MoveEnd(1, -1) | Out-Null
    $om = $doc.OMaths.Add($re)
    $om.OMaths.Item(1).BuildUp()
    $om.OMaths.Item(1).Justification = 1            # centrada
    $n++
  }
  Write-Host "Ecuaciones: $n"

  # Índice (estilos TDC 1 y TDC 2 compactos)
  foreach ($k in -20, -21) { $st = $doc.Styles.Item($k); $st.Font.Name = 'Calibri'; $st.Font.Size = 10.5; $st.ParagraphFormat.SpaceAfter = 1; $st.ParagraphFormat.SpaceBefore = 0; $st.ParagraphFormat.LineSpacingRule = 0 }
  $r = $doc.Content; $f = $r.Find; $f.Text = '@@TOC@@'
  if ($f.Execute()) { $r.Text = ''; $doc.TablesOfContents.Add($r, $true, 1, 2) | Out-Null }

  # Número de página en el pie (salvo en la portada)
  $sec = $doc.Sections.Item(1)
  $sec.PageSetup.DifferentFirstPageHeaderFooter = -1
  $sec.Footers.Item(1).PageNumbers.Add(1, $false) | Out-Null
  $doc.TablesOfContents.Item(1).Update()
  # Que no queden títulos, figuras o cabeceras de tabla sueltos al final de una página
  foreach ($p in @($doc.Paragraphs)) { $st = $p.Range.Style.NameLocal; if ($st -match '^(Título|Heading) [12]$') { $p.KeepWithNext = -1 } }
  foreach ($s in @($doc.InlineShapes)) { $s.Range.ParagraphFormat.KeepWithNext = -1 }
  foreach ($t in @($doc.Tables)) {
    if ($t.Rows.Count -gt 1) { $t.Rows.Item(1).Range.ParagraphFormat.KeepWithNext = -1; $t.Rows.Item(1).HeadingFormat = -1 }
    $prev = $t.Range.Previous(4, 1); if ($prev -and $prev.Text -match '^Tabla') { $prev.ParagraphFormat.KeepWithNext = -1 }
  }
  $doc.TablesOfContents.Item(1).Update()
  $doc.Fields.Update() | Out-Null

  $doc.SaveAs2("$base.docx", 16)
  $doc.SaveAs2("$base.pdf", 17)
  $pag = $doc.ComputeStatistics(2)
  Write-Host "OK -> $base.docx / .pdf ($pag páginas)"
  $doc.Close($false)
} finally { $word.Quit() }
