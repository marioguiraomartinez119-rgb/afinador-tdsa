# Crea el .zip de la entrega final en ENTREGAS\:
#   Memoria (.docx y .pdf), diapositivas (.pptx y .pdf), código + README, figuras, validación,
#   y el vídeo (si existe ENTREGAS\video_demo.mp4) o un enlace (ENTREGAS\enlace_video.txt).
# Uso:  powershell -ExecutionPolicy Bypass -File herramientas\empaquetar.ps1
param([string]$Raiz = (Join-Path $PSScriptRoot '..'))
$Raiz = [IO.Path]::GetFullPath($Raiz)
$ent  = Join-Path $Raiz 'ENTREGAS'
$nombre = 'A1_Afinador_Guirao_Medina'
$tmp  = Join-Path $env:TEMP "zip_$nombre"
$zip  = Join-Path $ent "$nombre.zip"
if (Test-Path $tmp) { Remove-Item -Recurse -Force $tmp }
New-Item -ItemType Directory -Force $tmp | Out-Null

# Documentos
foreach ($f in "Memoria_$nombre.docx", "Memoria_$nombre.pdf", "Exposicion_$nombre.pptx", "Exposicion_$nombre.pdf") {
  $p = Join-Path $ent $f
  if (Test-Path $p) { Copy-Item $p $tmp } else { Write-Warning "Falta $f" }
}
# Vídeo o enlace
$video = Get-ChildItem $ent -Filter 'video_demo.*' -ErrorAction SilentlyContinue | Select-Object -First 1
if ($video) { Copy-Item $video.FullName $tmp }
elseif (Test-Path (Join-Path $ent 'enlace_video.txt')) { Copy-Item (Join-Path $ent 'enlace_video.txt') $tmp }
else { Write-Warning 'Falta el vídeo: guarda ENTREGAS\video_demo.mp4 o ENTREGAS\enlace_video.txt' }

# Código
$cod = Join-Path $tmp 'codigo'; New-Item -ItemType Directory -Force $cod | Out-Null
foreach ($d in 'webapp', 'matlab', 'validacion', 'figuras', 'herramientas') { Copy-Item (Join-Path $Raiz $d) $cod -Recurse }
foreach ($f in 'README.md', 'index.html', 'servidor_local.ps1', '.gitignore') { Copy-Item (Join-Path $Raiz $f) $cod }
Get-ChildItem $cod -Recurse -Include '*.asv', '~$*' | Remove-Item -Force
# La memoria se edita ya en Word: su fuente HTML antigua no se entrega para que no confunda
Remove-Item (Join-Path $cod 'herramientas\memoria_fuente.html') -Force -ErrorAction SilentlyContinue

if (Test-Path $zip) { Remove-Item $zip -Force }
# Con ZipFile y separadores «/» (Compress-Archive de PowerShell 5.1 usa «\» y en Mac/Linux salen mal las carpetas)
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
$z = [IO.Compression.ZipFile]::Open($zip, 'Create')
foreach ($fi in Get-ChildItem $tmp -Recurse -File -Force) {
  $rel = $fi.FullName.Substring($tmp.Length + 1).Replace('\', '/')
  [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($z, $fi.FullName, $rel, 'Optimal') | Out-Null
}
$z.Dispose()
Remove-Item -Recurse -Force $tmp
$mb = [Math]::Round((Get-Item $zip).Length / 1MB, 1)
Write-Host "OK -> $zip ($mb MB)"
