# servidor_local.ps1 — sirve la carpeta webapp en http://localhost:8081
# (localhost es "contexto seguro": el navegador del PC permite usar el micrófono).
# Uso:  powershell -ExecutionPolicy Bypass -File servidor_local.ps1
param([int]$Puerto = 8081)
$raiz = Join-Path $PSScriptRoot 'webapp'
$tipos = @{ '.html'='text/html; charset=utf-8'; '.js'='text/javascript; charset=utf-8'; '.css'='text/css';
            '.wav'='audio/wav'; '.json'='application/json'; '.png'='image/png' }
$l = New-Object System.Net.HttpListener
$l.Prefixes.Add("http://localhost:$Puerto/")
$l.Start()
Write-Host "Afinador en http://localhost:$Puerto/  (Ctrl+C para parar)"
try {
  while ($l.IsListening) {
    $c = $l.GetContext()
    $ruta = [Uri]::UnescapeDataString($c.Request.Url.AbsolutePath.TrimStart('/'))
    if ($ruta -eq '') { $ruta = 'index.html' }
    $f = [IO.Path]::GetFullPath((Join-Path $raiz $ruta))
    if ($f.StartsWith($raiz) -and (Test-Path $f -PathType Leaf)) {
      $b = [IO.File]::ReadAllBytes($f)
      $ext = [IO.Path]::GetExtension($f).ToLower()
      $c.Response.ContentType = if ($tipos[$ext]) { $tipos[$ext] } else { 'application/octet-stream' }
      $c.Response.ContentLength64 = $b.Length
      # una petición HEAD no lleva cuerpo; un cliente que corta la conexión no debe parar el servidor
      if ($c.Request.HttpMethod -ne 'HEAD') { try { $c.Response.OutputStream.Write($b, 0, $b.Length) } catch {} }
    } else { $c.Response.StatusCode = 404 }
    try { $c.Response.Close() } catch {}
  }
} finally { $l.Stop() }
