# publicar_github.ps1 — sube el proyecto a GitHub y publica la app en GitHub Pages (HTTPS)
#
#   powershell -ExecutionPolicy Bypass -File herramientas\publicar_github.ps1
#
# La primera vez pide iniciar sesión en GitHub: se abre el navegador, se pega el
# código que aparece en la consola y se autoriza. Después:
#   1) crea (si no existe) el repositorio público afinador-tdsa en tu cuenta,
#   2) hace commit de todo salvo ENTREGAS/ y lo sube,
#   3) activa GitHub Pages y escribe la dirección de la app para el móvil.
# Se puede volver a ejecutar cada vez que cambie el código: sólo sube los cambios.
param([string]$Repo = 'afinador-tdsa', [string]$Mensaje = 'Actualización del afinador')
# (sin 'Stop': en PowerShell 5.1 los mensajes de gh por stderr lo cortarían)
$ErrorActionPreference = 'Continue'
$env:Path = [Environment]::GetEnvironmentVariable('Path','Machine') + ';' + [Environment]::GetEnvironmentVariable('Path','User')
$raiz = Split-Path $PSScriptRoot -Parent
Set-Location $raiz

gh auth status 2>$null | Out-Null
if ($LASTEXITCODE -ne 0) { gh auth login --hostname github.com --git-protocol https --web }
gh auth setup-git | Out-Null
$usuario = gh api user --jq .login
$id      = gh api user --jq .id
Write-Host "Cuenta de GitHub: $usuario"
if (-not $usuario) { Write-Host 'No se ha podido iniciar sesión en GitHub.'; exit 1 }

# Poner la dirección real de la app en el README, la memoria y las diapositivas
$cambiado = $false
foreach ($f in 'README.md', 'herramientas\memoria_fuente.html', 'herramientas\exposicion.ps1') {
  $t = [IO.File]::ReadAllText((Join-Path $raiz $f), [Text.Encoding]::UTF8)
  $n = $t.Replace('<usuario>', $usuario.ToLower()).Replace('&lt;usuario&gt;', $usuario.ToLower())
  if ($n -ne $t) {
    $bom = $f -like '*.ps1'
    [IO.File]::WriteAllText((Join-Path $raiz $f), $n, (New-Object Text.UTF8Encoding $bom)); $cambiado = $true
  }
}
if ($cambiado) {
  Write-Host 'Regenerando la memoria y las diapositivas con la dirección de la app...'
  powershell -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'memoria.ps1')
  powershell -ExecutionPolicy Bypass -File (Join-Path $PSScriptRoot 'exposicion.ps1')
}

if (-not (Test-Path .git)) { git init -b main | Out-Null }
# Correo «noreply» de GitHub: no se publica el correo personal en los commits
git config user.name  'Mario Guirao Martínez'
git config user.email "$id+$usuario@users.noreply.github.com"
git add -A
git diff --cached --quiet
if ($LASTEXITCODE -ne 0) { git commit -m $Mensaje | Out-Null }

gh repo view "$usuario/$Repo" 2>$null | Out-Null
if ($LASTEXITCODE -ne 0) {
  gh repo create $Repo --public --source . --remote origin --push `
     --description 'Afinador de instrumentos en el navegador: FIR + diezmado + YIN (TDSA 2026-27)'
} else {
  if (-not (git remote 2>$null | Select-String -Quiet origin)) { git remote add origin "https://github.com/$usuario/$Repo.git" }
  git push -u origin main
}

# GitHub Pages desde la rama main, carpeta raíz (index.html redirige a webapp/)
gh api "repos/$usuario/$Repo/pages" 2>$null | Out-Null
if ($LASTEXITCODE -ne 0) {
  gh api -X POST "repos/$usuario/$Repo/pages" -f 'source[branch]=main' -f 'source[path]=/' | Out-Null
}
$url = "https://$($usuario.ToLower()).github.io/$Repo/"
Write-Host ''
Write-Host "Repositorio: https://github.com/$usuario/$Repo"
Write-Host "App (ábrela en el móvil; tarda 1-2 minutos en estar lista la primera vez): $url"
