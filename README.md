# Afinador de instrumentos (Trabajo TDSA 2026-27, tema A1)

Mario Guirao Martínez · Sergio Antonio Medina Campillo

Es una aplicación web que usa el micrófono del móvil para detectar en tiempo real la nota que suena (guitarra, ukelele, flauta, voz…) y su desviación en cents. No hay que instalar nada: se abre en el navegador.

**App en línea:** `https://marioguiraomartinez119-rgb.github.io/afinador-tdsa/` (ver «Publicar en GitHub Pages»).

## Cadena de procesado

```
micrófono (48 kHz, float32, bloques de 2048 = 43 ms)
  → FIR paso bajo L = 63, Hamming, fc = 4,25 kHz          ★ programado a mano
  → diezmado ×4 (12 kHz, N = 1024) o ×2 (24 kHz, N = 2048) ★ programado a mano
  → YIN: d(τ), d'(τ), umbral 0,15                          ★ programado a mano
  → interpolación parabólica sobre d(τ) → f0 = fs'/τ*      ★ programado a mano
  → puerta (silencio, confianza < 0,5) y mediana de 5
  → nota temperada o cuerda elegida, cents = 1200·log2(f0/fref)
  → aguja, estroboscopio, espectro (FFT propia) y d'(τ) en pantalla
```

Los bloques con ★ están validados frente a MATLAB con las mismas muestras de entrada. El error máximo es ≤ 3·10⁻¹⁵ (ver `validacion/salida_validacion.txt`).

## Estructura

| Carpeta | Contenido |
|---|---|
| `webapp/` | `index.html` (interfaz), `app.js` (micrófono con Web Audio API, presentación, generador de tonos, medidas, banco de pruebas) y `dsp.js` (todo el procesado: FIR, diezmado, YIN, nota y cents, FFT, señales de prueba) |
| `matlab/` | Mismo procesado en MATLAB (`afin_params`, `disenar_fir`, `diezmar`, `yin_f0`, `nota_cents`, `fft_pico_f0`), señales sintéticas (`senal_guitarra`, `senal_flauta`) y scripts de demostración, medidas y validación |
| `validacion/` | Salida de la web (`js_resultados.json`) y resultado de la validación |
| `figuras/` | Figuras de la memoria, resultados de las medidas (`salida_*.txt`, `*.mat`), WAV de ejemplo y diagrama de bloques editable |
| `herramientas/` | Scripts de PowerShell que regeneran el diagrama y las diapositivas y publican el proyecto en GitHub |

## Uso de la aplicación

1. **Activar micrófono** y tocar una nota. Aparecen:
   - la nota (Do–Si y C–B);
   - la desviación en cents con la aguja;
   - el estroboscopio: las franjas se mueven a la frecuencia de batido f0 − fref y se paran cuando la nota está afinada.
2. **Instrumento**:
   - *Cromático* compara con la nota más cercana. Sirve para la flauta o la voz.
   - *Guitarra* y *Ukelele* afinan cuerda a cuerda, con la cuerda más cercana o una elegida, e indican si hay que tensar o aflojar.
3. **Ajustes de procesado**:
   - modo automático (por defecto), graves ×4, flauta ×2 o sin diezmar;
   - trama de 85 o 171 ms;
   - frecuencia de La4.
4. **Por dentro**: muestra el espectro de la trama y la función d'(τ) de YIN con el τ elegido. Es para explicar el algoritmo.
5. **Generador de tonos**: toca una frecuencia exacta. Ábrelo en otro dispositivo y úsalo como referencia para medir el error real.
6. **Medidas reales**: durante 3, 5 o 10 s calcula el error medio, la desviación típica, el error máximo, el porcentaje de errores gruesos y el tiempo de proceso. Los datos se descargan en CSV, que se abre en Excel.
7. **Banco de pruebas**: usa señales sintéticas de guitarra y flauta, con «Comparar configuraciones».
8. **Validación**: calcula el vector de prueba que compara `validar_bloques.m`.

## Ejecutar

**En el PC** (localhost permite usar el micrófono):

```powershell
powershell -ExecutionPolicy Bypass -File servidor_local.ps1
```

y abrir http://localhost:8081 .

**En el móvil** hace falta HTTPS, por ejemplo con GitHub Pages:

```powershell
powershell -ExecutionPolicy Bypass -File herramientas\publicar_github.ps1
```

La primera vez pide iniciar sesión en GitHub. Después crea el repositorio público `afinador-tdsa`, sube el código y activa GitHub Pages. La app queda en `https://marioguiraomartinez119-rgb.github.io/afinador-tdsa/`.

## MATLAB (R2026a, Signal Processing Toolbox)

```matlab
cd matlab
demo_afinador     % recorrido de una nota por toda la cadena (fig_por_dentro.png)
medidas_afinador  % guitarra: configuraciones, interpolación y errores frente a SNR
medidas_flauta    % flauta: ×4 frente a ×2 frente a 48 kHz y modo automático (fig_rango_flauta.png)
validar_bloques   % FIR, diezmado y YIN propios frente a MATLAB y frente a JavaScript
```

## Parámetros

- Entrada a fs = 48 kHz (o 44,1 kHz). Una estimación cada 2048 muestras (43 ms).
- FIR antialiasing de L = 63 coeficientes, ventana de Hamming, fc = 4,25 kHz, Σh = 1.
- **Modo graves**: D = 4, fs' = 12 kHz, N = 1024 (85 ms), τ ∈ [8, 200] (1500–60 Hz). Cuesta unas 229 000 multiplicaciones por trama.
- **Modo flauta**: D = 2, fs' = 24 kHz, N = 2048 (85 ms), τ ∈ [9, 400] (2600–60 Hz). Cuesta unas 788 000 multiplicaciones por trama.
- **Modo automático** (por defecto): ×4 con τ ≥ 4. Si sale f0 > 1 kHz o la confianza es baja, se repite con ×2.
- YIN con umbral 0,15 e interpolación parabólica sobre d(τ). Se descartan las tramas con silencio (rms < 10⁻³) o con confianza < 0,5. Se muestra la mediana de las 5 últimas f0.
- Nota: n = round(69 + 12·log2(f0/440)). Desviación: c = 1200·log2(f0/fref).

## Uso de IA

El código y la documentación se desarrollaron con Claude (Anthropic) como asistente. Cada bloque se verificó frente a MATLAB y con señales de prueba. El detalle está en el apartado «Uso de la inteligencia artificial» de la memoria.
