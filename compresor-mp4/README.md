# Compresor MP4 sin pérdida visible de calidad

Reduce el tamaño de tus vídeos MP4 sin que se note la diferencia en la imagen y
**sin tocar el audio**.

## Cómo consigue no perder calidad

| Parte | Qué hace | Resultado |
|---|---|---|
| **Audio** | Se copia tal cual, sin recodificar | Idéntico **bit a bit** al original (el programa lo comprueba) |
| **Vídeo** | Se recodifica a H.265/HEVC con un nivel de calidad (CRF) calibrado | Visualmente igual al original, con mucho menos peso |
| Resolución, fps, 8/10 bits, color y HDR | Se conservan | Sin cambios |
| Subtítulos, capítulos, fecha, GPS, rotación | Se conservan | Sin cambios |

Al terminar, el programa **mide la calidad** comparando fotograma a fotograma con
el original (SSIM y PSNR). Un SSIM de 0,98 o más significa que el vídeo es
indistinguible a simple vista.

Si el vídeo comprimido no pesa al menos un 3 % menos que el original, se
descarta y **el original no se toca**: ese vídeo ya estaba bien comprimido.
El original nunca se borra ni se modifica; el resultado se guarda como
`nombre_comprimido.mp4`.

> Nota honesta: comprimir un MP4 de forma *matemáticamente* sin pérdidas no
> reduce su tamaño (normalmente lo aumenta), porque el MP4 ya viene comprimido.
> Lo que sí se puede, y es lo que hace este programa, es quitar el "exceso" de
> datos que los móviles y cámaras guardan, sin cambio perceptible.

## Programa para Windows: instalador con icono en el escritorio

No hace falta instalar Python ni FFmpeg: van incluidos.

1. Entra en la pestaña **Actions** del repositorio, abre la última ejecución
   correcta de **"Compresor MP4 - .exe para Windows"** y, en **Artifacts**,
   descarga **CompresorMP4-Instalador** (hay que haber iniciado sesión en GitHub).
2. Descomprime el .zip y haz doble clic en **`Instalar-CompresorMP4.exe`**.
   No pide permisos de administrador.
3. Se crea el icono **Compresor MP4** en el escritorio y en el menú Inicio.
   Opcionalmente también aparece en **clic derecho → Enviar a → Compresor MP4**
   sobre tus vídeos.
4. Se desinstala como cualquier programa: *Configuración → Aplicaciones*.

Si aparece "Windows protegió su PC", pulsa **Más información** y luego
**Ejecutar de todas formas** (sale porque el programa no está firmado
digitalmente, no porque tenga nada malo).

¿Prefieres no instalar nada? Descarga **CompresorMP4-Portable**: un único
`CompresorMP4.exe` que funciona con doble clic desde cualquier carpeta (tarda
algo más en abrirse).

En ambas versiones se pueden **arrastrar los vídeos directamente a la ventana**.

Todo se genera automáticamente en los servidores Windows de GitHub
(`.github/workflows/compresor-windows.yml` e `instalador.iss`) cada vez que
cambia esta carpeta. Antes de publicarlo se instala, se comprueba que se crean
los accesos directos, el programa instalado comprime un vídeo de prueba en
HEVC, AV1 y H.264 verificando que el audio queda idéntico y la imagen
indistinguible, y se desinstala.

FFmpeg se distribuye bajo licencia GPL (ver `FFmpeg-LICENSE.txt` en la descarga).

## Qué ahorro esperar

- Vídeos de móvil o cámara (H.264): normalmente entre un **40 % y un 80 %** menos.
- Grabaciones de pantalla: a menudo más del 80 %.
- Vídeos ya descargados de internet o ya comprimidos: poco o nada (y entonces no se tocan).

## Instalación (una sola vez)

1. **Python 3.8 o superior**: <https://www.python.org/downloads/>
   (en Windows marca la casilla *"Add Python to PATH"* al instalar). La
   ventana usa Tkinter, que ya viene con Python en Windows y macOS. En Linux:
   `sudo apt install python3-tk`. Con Python de Homebrew en macOS:
   `brew install python-tk`.
2. **FFmpeg**:
   - Windows: abre una terminal y ejecuta `winget install Gyan.FFmpeg`
   - macOS: `brew install ffmpeg`
   - Linux: `sudo apt install ffmpeg`

## Uso

### Con ventana (interfaz gráfica)

![Compresor MP4](capturas/interfaz.png)

- **Windows:** doble clic en **`Compresor MP4.pyw`**.
- **macOS:** doble clic en **`Abrir Compresor (Mac).command`**. La primera vez:
  clic derecho, *Abrir*, para que macOS lo permita.
- **Linux:** `python3 "Compresor MP4.pyw"`

En la ventana:

1. Pulsa **Añadir vídeos…** o **Añadir carpeta…**.
2. Elige la calidad (la recomendada ya es indistinguible del original) y, si
   quieres, el formato y dónde guardar los resultados.
3. Pulsa **Comprimir**. Verás el avance de cada vídeo y del total, con el
   tiempo restante. Puedes **cancelar** en cualquier momento: no quedan
   archivos a medias.
4. Al terminar, la tabla muestra cuánto ha bajado cada vídeo y la calidad de
   imagen medida. **Abrir carpeta de resultados** te lleva a los archivos, y
   **Ver detalles** muestra el informe completo (incluida la verificación del
   audio).

Opcional: si instalas `pip install tkinterdnd2`, también podrás **arrastrar
vídeos directamente a la ventana**.

### Windows: arrastrar sobre el lanzador
Arrastra uno o varios vídeos (o una carpeta entera) sobre
**`Comprimir (arrastra aqui).bat`**. Los vídeos comprimidos aparecerán junto a
los originales.

### Desde la terminal (Windows, macOS, Linux)

Comprimir un vídeo:

```bash
python compresor_mp4.py "mi video.mp4"
```

Comprimir todos los vídeos de una carpeta y guardarlos en otra:

```bash
python compresor_mp4.py "C:\Videos\Vacaciones" -o "C:\Videos\Comprimidos"
```

Máxima calidad posible:

```bash
python compresor_mp4.py video.mp4 --calidad maxima
```

Máximo ahorro de espacio (AV1, para dispositivos recientes):

```bash
python compresor_mp4.py video.mp4 --codec av1
```

### Opciones

| Opción | Valores | Para qué sirve |
|---|---|---|
| `-c`, `--calidad` | `maxima`, **`alta`**, `equilibrada` | Más calidad o más ahorro. `alta` ya es indistinguible del original |
| `--codec` | **`hevc`**, `av1`, `h264` | `hevc`: gran ahorro y compatible con móviles/TV. `av1`: el que más ahorra. `h264`: compatible con todo, ahorra menos |
| `--grano` | | Conserva el grano o ruido de la imagen (cine, escenas con poca luz) |
| `-o`, `--salida` | carpeta | Dónde guardar los comprimidos (por defecto, junto al original) |
| `--preset` | `medium`, `slow`, `veryslow`… | Más lento = algo más de ahorro con la misma calidad |
| `--sin-verificar` | | No medir la calidad al final (termina antes) |
| `--sobrescribir` | | Rehacer un vídeo que ya se había comprimido |
| `--forzar` | | Guardar el resultado aunque no reduzca el tamaño |

## Tiempo de proceso

La compresión de alta calidad es lenta: según el ordenador, un vídeo de 1080p
puede tardar varias veces su duración (4K bastante más). La barra de progreso muestra
el tiempo restante. Para ir más rápido usa `--preset medium` (archivo algo
mayor, misma calidad).

## Compatibilidad del resultado

- **HEVC (por defecto)**: iPhone, Android, macOS, Smart TV, VLC. En Windows
  puede hacer falta la "Extensión de vídeo HEVC" de Microsoft Store para verlo
  en la app Fotos/Películas (VLC lo reproduce sin nada extra).
- **AV1**: navegadores modernos, Android reciente, iPhone 15 Pro o posterior, VLC.
- **H.264**: cualquier dispositivo.
