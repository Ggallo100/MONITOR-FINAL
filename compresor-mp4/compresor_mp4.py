#!/usr/bin/env python3
"""
Compresor MP4 sin pérdida visible de calidad.

- Vídeo: se recodifica a H.265/HEVC (o AV1 / H.264) con un CRF calibrado para
  que la diferencia con el original no sea perceptible ("visualmente sin
  pérdida"). Se conservan resolución, fps, profundidad de color (8/10/12 bits),
  submuestreo de croma y metadatos de color (HDR incluido).
- Audio: se copia tal cual, bit a bit. No se recodifica, así que no pierde
  absolutamente nada de calidad.
- Subtítulos, capítulos y metadatos (fecha, GPS, etc.) se conservan.
- Si el resultado no es al menos un 3 % más pequeño, se descarta y se deja el
  original intacto (el vídeo ya estaba bien comprimido).
- Al terminar mide la similitud con el original (SSIM y PSNR) para que puedas
  comprobar con números que la calidad se mantiene.

Requisitos: Python 3.8+ y FFmpeg (ffmpeg y ffprobe en el PATH).

Uso rápido:
    python compresor_mp4.py video.mp4
    python compresor_mp4.py carpeta_con_videos/ -o comprimidos/
    python compresor_mp4.py video.mp4 --calidad maxima --codec av1
"""

from __future__ import annotations

import argparse
import json
import os
import re
import shutil
import subprocess
import sys
import time
from pathlib import Path

EXTENSIONES = {".mp4", ".m4v", ".mov"}

# Si el programa va empaquetado como .exe (PyInstaller) con FFmpeg dentro, o hay
# una carpeta "ffmpeg" junto al programa, se usa esa copia antes que la del sistema.
for _base in (getattr(sys, "_MEIPASS", None), Path(sys.argv[0]).resolve().parent):
    if _base and (Path(_base) / "ffmpeg").is_dir():
        os.environ["PATH"] = str(Path(_base) / "ffmpeg") + os.pathsep + os.environ.get("PATH", "")
        break

# En Windows, evita que cada llamada a ffmpeg abra una ventana negra de consola
# (importante cuando se usa desde la interfaz gráfica).
SIN_VENTANA = {"creationflags": 0x08000000} if os.name == "nt" else {}


class Cancelado(Exception):
    """El usuario ha cancelado la compresión."""
SUFIJO = "_comprimido"

# CRF por códec y nivel de calidad (menor = más calidad y más peso).
# "alta" es el punto en el que la diferencia ya no se aprecia a simple vista.
CRF = {
    "hevc": {"maxima": 18, "alta": 20, "equilibrada": 23},
    "av1":  {"maxima": 24, "alta": 28, "equilibrada": 32},
    "h264": {"maxima": 16, "alta": 18, "equilibrada": 21},
}
ENCODER = {"hevc": "libx265", "av1": "libsvtav1", "h264": "libx264"}

# Formatos de píxel que cada codificador acepta (para no perder bits ni croma).
PIX_FMTS = {
    "libx265": {
        "yuv420p", "yuvj420p", "yuv422p", "yuvj422p", "yuv444p", "yuvj444p",
        "yuv420p10le", "yuv422p10le", "yuv444p10le",
        "yuv420p12le", "yuv422p12le", "yuv444p12le", "gray", "gray10le",
    },
    "libsvtav1": {"yuv420p", "yuv420p10le"},
    "libx264": {
        "yuv420p", "yuvj420p", "yuv422p", "yuvj422p", "yuv444p", "yuvj444p",
        "yuv420p10le", "yuv422p10le", "yuv444p10le",
    },
}


# --------------------------------------------------------------------------- #
# Utilidades
# --------------------------------------------------------------------------- #
def tam_legible(n: float) -> str:
    for unidad in ("B", "KB", "MB", "GB"):
        if n < 1024 or unidad == "GB":
            return f"{n:.1f} {unidad}" if unidad != "B" else f"{int(n)} B"
        n /= 1024
    return f"{n:.1f} GB"


def tiempo_legible(seg: float) -> str:
    seg = int(seg)
    h, r = divmod(seg, 3600)
    m, s = divmod(r, 60)
    return f"{h}h {m:02d}m {s:02d}s" if h else f"{m}m {s:02d}s"


def comprobar_ffmpeg() -> None:
    faltan = [b for b in ("ffmpeg", "ffprobe") if shutil.which(b) is None]
    if faltan:
        sys.exit(
            "ERROR: no se encontró " + " ni ".join(faltan) + ".\n"
            "Instala FFmpeg:\n"
            "  Windows: winget install Gyan.FFmpeg\n"
            "  macOS:   brew install ffmpeg\n"
            "  Linux:   sudo apt install ffmpeg"
        )


def ffmpeg_instalado() -> bool:
    return all(shutil.which(b) for b in ("ffmpeg", "ffprobe"))


def encoder_disponible(nombre: str) -> bool:
    r = subprocess.run(
        ["ffmpeg", "-hide_banner", "-encoders"],
        capture_output=True, text=True, **SIN_VENTANA,
    )
    return re.search(rf"\s{re.escape(nombre)}\s", r.stdout) is not None


def analizar(ruta: Path) -> dict:
    r = subprocess.run(
        ["ffprobe", "-v", "error", "-print_format", "json",
         "-show_format", "-show_streams", str(ruta)],
        capture_output=True, text=True, encoding="utf-8", errors="replace", **SIN_VENTANA,
    )
    if r.returncode != 0:
        raise RuntimeError(r.stderr.strip() or "ffprobe no pudo leer el archivo")
    return json.loads(r.stdout)


def stream_video(info: dict) -> dict | None:
    for s in info.get("streams", []):
        if s.get("codec_type") == "video" and not s.get("disposition", {}).get("attached_pic"):
            return s
    return None


def elegir_pix_fmt(origen: str, encoder: str) -> str:
    soportados = PIX_FMTS[encoder]
    if origen in soportados:
        return origen
    # Conservar la profundidad de bits si no se puede conservar el formato exacto.
    m = re.search(r"p(10|12)", origen or "")
    if m and "yuv420p10le" in soportados:
        return "yuv420p10le"
    return "yuv420p"


def recoger_videos(entradas: list[str]) -> list[Path]:
    videos: list[Path] = []
    for e in entradas:
        p = Path(e).expanduser()
        if p.is_dir():
            for f in sorted(p.rglob("*")):
                if f.suffix.lower() in EXTENSIONES and SUFIJO not in f.stem:
                    videos.append(f)
        elif p.is_file():
            videos.append(p)
        else:
            print(f"AVISO: no existe '{e}', se omite.")
    return videos


# --------------------------------------------------------------------------- #
# Construcción del comando
# --------------------------------------------------------------------------- #
def construir_comando(origen: Path, destino: Path, v: dict, codec: str,
                      calidad: str, preset: str | None, grano: bool = False) -> list[str]:
    encoder = ENCODER[codec]
    crf = CRF[codec][calidad]
    pix_fmt = elegir_pix_fmt(v.get("pix_fmt", "yuv420p"), encoder)

    cmd = [
        "ffmpeg", "-hide_banner", "-nostdin", "-y",
        "-i", str(origen),
        # Vídeo principal (V mayúscula = sin carátulas), todo el audio,
        # subtítulos, y capítulos/metadatos globales.
        "-map", "0:V", "-map", "0:a?", "-map", "0:s?",
        "-map_metadata", "0", "-map_chapters", "0",
        # Audio: copia exacta, cero pérdida.
        "-c:a", "copy",
        # Subtítulos: formato compatible con MP4.
        "-c:s", "mov_text",
        # Mismos instantes de fotograma que el original (respeta VFR de móviles).
        "-fps_mode", "passthrough",
        "-c:v", encoder, "-crf", str(crf), "-pix_fmt", pix_fmt,
    ]

    # Conservar la información de color (imprescindible para HDR / vídeo de móvil).
    for clave, opcion in (("color_primaries", "-color_primaries"),
                          ("color_transfer", "-color_trc"),
                          ("color_space", "-colorspace"),
                          ("color_range", "-color_range")):
        valor = v.get(clave)
        if valor and valor not in ("unknown", "reserved"):
            cmd += [opcion, valor]

    if codec == "hevc":
        cmd += ["-preset", preset or "slow", "-tag:v", "hvc1",  # hvc1 = compatible con Apple
                "-x265-params", "log-level=error:aq-mode=3"]
        if grano:
            cmd += ["-tune", "grain"]
    elif codec == "av1":
        svt = "tune=0:enable-overlays=1"
        if grano:
            svt += ":film-grain=8:film-grain-denoise=0"
        cmd += ["-preset", preset or "5", "-svtav1-params", svt]
    else:  # h264
        cmd += ["-preset", preset or "slow"]
        if grano:
            cmd += ["-tune", "grain"]

    cmd += [
        "-movflags", "+faststart+use_metadata_tags",  # reproducción web inmediata
        "-progress", "pipe:1", "-nostats", "-loglevel", "error",
        str(destino),
    ]
    return cmd


# --------------------------------------------------------------------------- #
# Ejecución con barra de progreso
# --------------------------------------------------------------------------- #
def ejecutar_con_progreso(cmd: list[str], duracion: float, etiqueta: str,
                          progreso=None, cancelar=None) -> None:
    """Ejecuta ffmpeg mostrando el avance.

    progreso(pct, segundos_restantes): si se indica, recibe el avance en lugar
    de imprimirlo. cancelar: threading.Event que detiene ffmpeg al activarse.
    """
    proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                            text=True, bufsize=1, encoding="utf-8", errors="replace",
                            **SIN_VENTANA)
    inicio = time.time()
    ultimo = -1.0
    en_terminal = progreso is None and sys.stdout is not None and sys.stdout.isatty()
    paso = 0.5 if (progreso or en_terminal) else 10.0  # sin terminal, menos líneas
    assert proc.stdout is not None
    for linea in proc.stdout:
        if cancelar is not None and cancelar.is_set():
            proc.kill()
            proc.wait()
            raise Cancelado()
        if linea.startswith("out_time_us=") and duracion > 0:
            try:
                t = int(linea.split("=", 1)[1]) / 1_000_000
            except ValueError:
                continue
            pct = max(0.0, min(100.0, t / duracion * 100))
            if pct - ultimo >= paso:
                ultimo = pct
                transcurrido = time.time() - inicio
                resto = transcurrido / pct * (100 - pct) if pct > 1 else 0
                if progreso:
                    progreso(pct, resto)
                    continue
                barra = "█" * int(pct // 4) + "░" * (25 - int(pct // 4))
                extra = f"  quedan ~{tiempo_legible(resto)}" if resto else ""
                print(f"\r  {etiqueta} {barra} {pct:5.1f}%{extra}   ", end="", flush=True)
    err = proc.stderr.read() if proc.stderr else ""
    proc.wait()
    if cancelar is not None and cancelar.is_set():
        raise Cancelado()
    if progreso:
        progreso(100.0, 0)
    else:
        print()
    if proc.returncode != 0:
        raise RuntimeError(err.strip() or f"ffmpeg terminó con código {proc.returncode}")


def medir_calidad(original: Path, comprimido: Path) -> tuple[float | None, float | None]:
    """Devuelve (SSIM, PSNR) del vídeo comprimido respecto al original."""
    cmd = [
        "ffmpeg", "-hide_banner", "-nostdin",
        "-i", str(comprimido), "-i", str(original),
        "-lavfi",
        "[0:V:0]settb=AVTB,setpts=PTS-STARTPTS,split[a1][a2];"
        "[1:V:0]settb=AVTB,setpts=PTS-STARTPTS,split[b1][b2];"
        "[a1][b1]ssim;[a2][b2]psnr",
        "-f", "null", "-",
    ]
    r = subprocess.run(cmd, capture_output=True, text=True, encoding="utf-8",
                       errors="replace", **SIN_VENTANA)
    ssim = re.search(r"SSIM .*All:([\d.]+)", r.stderr)
    psnr = re.search(r"PSNR .*average:([\d.]+|inf)", r.stderr)
    return (float(ssim.group(1)) if ssim else None,
            float(psnr.group(1)) if psnr else None)


def huella_audio(ruta: Path) -> str | None:
    """MD5 de los paquetes de audio tal cual están en el archivo."""
    r = subprocess.run(
        ["ffmpeg", "-hide_banner", "-nostdin", "-loglevel", "error", "-i", str(ruta),
         "-map", "0:a?", "-c", "copy", "-f", "md5", "-"],
        capture_output=True, text=True, **SIN_VENTANA,
    )
    m = re.search(r"MD5=([0-9a-f]+)", r.stdout)
    return m.group(1) if m else None


def veredicto(ssim: float | None) -> str:
    if ssim is None:
        return "no se pudo medir"
    if ssim >= 0.98:
        return "indistinguible del original"
    if ssim >= 0.95:
        return "diferencias mínimas, difíciles de notar"
    return ("el códec ha suavizado detalle fino o ruido; si se nota, "
            "prueba la calidad máxima y/o conservar el grano")


# --------------------------------------------------------------------------- #
# Proceso de un archivo
# --------------------------------------------------------------------------- #
def procesar(origen: Path, args, log=print, progreso=None, cancelar=None) -> dict:
    """Comprime un vídeo. Devuelve un dict con 'estado' y los detalles.

    estado: 'ok', 'sin_ahorro', 'omitido' o 'error'.
    log(texto): dónde escribir los mensajes (por defecto, la terminal).
    """
    log(f"\n▶ {origen.name}")
    try:
        info = analizar(origen)
    except RuntimeError as e:
        log(f"  ✗ No se pudo leer: {e}")
        return {"estado": "error", "mensaje": "No se pudo leer"}

    v = stream_video(info)
    if v is None:
        log("  ✗ El archivo no contiene vídeo, se omite.")
        return {"estado": "error", "mensaje": "Sin vídeo"}

    duracion = float(info.get("format", {}).get("duration") or 0)
    tam_orig = origen.stat().st_size
    audios = [s for s in info["streams"] if s.get("codec_type") == "audio"]
    log(f"  Original: {tam_legible(tam_orig)} · {v.get('codec_name')} "
        f"{v.get('width')}x{v.get('height')} · {v.get('pix_fmt')} · "
        f"{len(audios)} pista(s) de audio · {tiempo_legible(duracion)}")

    carpeta = Path(args.salida) if args.salida else origen.parent
    carpeta.mkdir(parents=True, exist_ok=True)
    destino = carpeta / f"{origen.stem}{SUFIJO}.mp4"
    if destino.exists() and not args.sobrescribir:
        log(f"  ↷ Ya existe {destino.name} (usa --sobrescribir para rehacerlo).")
        return {"estado": "omitido", "mensaje": "Ya comprimido", "destino": destino}
    temporal = destino.with_name(destino.stem + ".parcial.mp4")

    cmd = construir_comando(origen, temporal, v, args.codec, args.calidad, args.preset,
                             args.grano)
    inicio = time.time()
    try:
        ejecutar_con_progreso(cmd, duracion, "Comprimiendo", progreso, cancelar)
    except (RuntimeError, KeyboardInterrupt, Cancelado) as e:
        temporal.unlink(missing_ok=True)
        if isinstance(e, (KeyboardInterrupt, Cancelado)):
            raise
        log(f"  ✗ Error de FFmpeg: {e}")
        return {"estado": "error", "mensaje": "Error de FFmpeg"}

    tam_nuevo = temporal.stat().st_size
    ahorro = 1 - tam_nuevo / tam_orig if tam_orig else 0
    res = {"estado": "ok", "orig": tam_orig, "nuevo": tam_nuevo, "ahorro": ahorro,
           "destino": destino, "ssim": None, "psnr": None, "audio_ok": None}

    if ahorro < 0.03 and not args.forzar:
        temporal.unlink(missing_ok=True)
        log(f"  = No compensa: el resultado pesaría {tam_legible(tam_nuevo)} "
            f"({-ahorro:+.0%}). El original ya está bien comprimido; no se toca.")
        res.update(estado="sin_ahorro", mensaje="Ya estaba optimizado")
        return res

    os.replace(temporal, destino)
    log(f"  ✓ {destino.name}: {tam_legible(tam_orig)} → {tam_legible(tam_nuevo)} "
        f"(−{ahorro:.0%}) en {tiempo_legible(time.time() - inicio)}")
    if audios:
        if args.sin_verificar:
            log("    Audio copiado sin recodificar (calidad idéntica al original).")
        else:
            res["audio_ok"] = huella_audio(origen) == huella_audio(destino)
            log("    Audio verificado: idéntico bit a bit al original." if res["audio_ok"]
                else "    AVISO: el audio no coincide bit a bit con el original.")

    if not args.sin_verificar:
        if cancelar is not None and cancelar.is_set():
            raise Cancelado()
        log("    Verificando calidad de imagen…")
        ssim, psnr = medir_calidad(origen, destino)
        res.update(ssim=ssim, psnr=psnr)
        psnr_txt = "∞" if psnr == float("inf") else (f"{psnr:.1f} dB" if psnr else "?")
        ssim_txt = f"{ssim:.4f}" if ssim is not None else "?"
        log(f"    SSIM {ssim_txt} · PSNR {psnr_txt} → {veredicto(ssim)}")

    return res


# --------------------------------------------------------------------------- #
def main() -> None:
    p = argparse.ArgumentParser(
        description="Comprime vídeos MP4 sin pérdida visible de calidad y sin tocar el audio.",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=(
            "Calidades:\n"
            "  maxima       archivo algo mayor, calidad prácticamente idéntica\n"
            "  alta         (por defecto) sin diferencias visibles, gran ahorro\n"
            "  equilibrada  más ahorro, diferencias mínimas en escenas difíciles\n\n"
            "Códecs:\n"
            "  hevc  (por defecto) H.265, gran compresión, compatible con móviles y TV\n"
            "  av1   el más eficiente, requiere dispositivos recientes\n"
            "  h264  máxima compatibilidad, menos ahorro\n"
        ),
    )
    p.add_argument("entradas", nargs="+", help="archivos de vídeo o carpetas")
    p.add_argument("-o", "--salida", help="carpeta de destino (por defecto, junto al original)")
    p.add_argument("-c", "--calidad", choices=["maxima", "alta", "equilibrada"], default="alta")
    p.add_argument("--codec", choices=["hevc", "av1", "h264"], default="hevc")
    p.add_argument("--preset", help="velocidad del codificador (p. ej. medium, slow, veryslow; en av1 de 0 a 12)")
    p.add_argument("--grano", action="store_true",
                   help="conservar el grano/ruido de la imagen (cine, poca luz); pesa más")
    p.add_argument("--sin-verificar", action="store_true", help="no medir SSIM/PSNR al terminar")
    p.add_argument("--sobrescribir", action="store_true", help="rehacer si ya existe el comprimido")
    p.add_argument("--forzar", action="store_true", help="guardar el resultado aunque no reduzca tamaño")
    args = p.parse_args()

    comprobar_ffmpeg()
    if not encoder_disponible(ENCODER[args.codec]):
        sys.exit(f"ERROR: tu FFmpeg no incluye el codificador {ENCODER[args.codec]}. "
                 "Instala una versión completa de FFmpeg o usa otro --codec.")

    videos = recoger_videos(args.entradas)
    if not videos:
        sys.exit("No se encontraron vídeos (.mp4, .m4v, .mov).")

    print(f"{len(videos)} vídeo(s) · códec {args.codec} · calidad {args.calidad}")
    total_orig = total_nuevo = 0
    try:
        for video in videos:
            r = procesar(video, args)
            if r["estado"] == "ok":
                total_orig += r["orig"]
                total_nuevo += r["nuevo"]
    except KeyboardInterrupt:
        print("\nCancelado por el usuario.")
        sys.exit(130)

    if total_orig:
        print(f"\nTotal: {tam_legible(total_orig)} → {tam_legible(total_nuevo)} "
              f"· ahorrado {tam_legible(total_orig - total_nuevo)} "
              f"(−{1 - total_nuevo / total_orig:.0%})")


if __name__ == "__main__":
    main()
