#!/usr/bin/env python3
"""
Compresor MP4 — interfaz gráfica.

Abre una ventana para elegir vídeos, ajustar la calidad y comprimirlos sin
pérdida visible de imagen y con el audio intacto. Usa el mismo motor que
compresor_mp4.py (que debe estar en la misma carpeta).

Doble clic sobre este archivo para abrirlo (Windows), o:
    python "Compresor MP4.pyw"
"""

from __future__ import annotations

import os
import queue
import subprocess
import sys
import threading
import time
from pathlib import Path
from types import SimpleNamespace

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

sys.path.insert(0, str(Path(__file__).resolve().parent))
import compresor_mp4 as motor  # noqa: E402

# Arrastrar y soltar archivos en la ventana: opcional (pip install tkinterdnd2).
try:
    from tkinterdnd2 import DND_FILES, TkinterDnD  # type: ignore
except Exception:  # pragma: no cover
    TkinterDnD = None
DND_ACTIVO = False  # se activa si la ventana se crea con soporte de arrastrar

CALIDADES = [
    ("maxima", "Máxima", "Prácticamente idéntico al original. Ahorra algo menos."),
    ("alta", "Alta (recomendada)", "Sin diferencias visibles. Gran ahorro de espacio."),
    ("equilibrada", "Equilibrada", "Más ahorro. Diferencias mínimas en escenas difíciles."),
]
FORMATOS = [
    ("hevc", "H.265 / HEVC — gran ahorro, compatible con móviles y TV"),
    ("av1", "AV1 — el que más ahorra, dispositivos recientes"),
    ("h264", "H.264 — compatible con todo, ahorra menos"),
]
VELOCIDADES = [
    ("slow", "Normal (mejor compresión)"),
    ("medium", "Rápida (archivo algo mayor)"),
]
PRESET_AV1 = {"slow": "5", "medium": "7"}

ESTADO_TXT = {
    "pendiente": "En espera",
    "proceso": "Comprimiendo…",
    "verificando": "Verificando…",
    "ok": "✓ Hecho",
    "sin_ahorro": "= Ya optimizado",
    "omitido": "↷ Omitido",
    "error": "✗ Error",
    "cancelado": "Cancelado",
}


def abrir_en_explorador(ruta: Path) -> None:
    if sys.platform.startswith("win"):
        os.startfile(ruta)  # type: ignore[attr-defined]
    elif sys.platform == "darwin":
        subprocess.Popen(["open", str(ruta)])
    else:
        subprocess.Popen(["xdg-open", str(ruta)])


class App:
    def __init__(self, root: tk.Tk, iniciales: list[str]):
        self.root = root
        self.cola: queue.Queue = queue.Queue()
        self.cancelar = threading.Event()
        self.hilo: threading.Thread | None = None
        self.items: dict[str, dict] = {}  # id de fila -> datos del vídeo
        self.ultima_salida: Path | None = None

        root.title("Compresor MP4 — sin pérdida visible de calidad")
        root.minsize(780, 640)
        root.geometry("940x720")
        self._estilos()
        self._construir()
        self._activar_arrastrar()

        if iniciales:
            self.anadir_rutas(iniciales)
        self.root.after(100, self._leer_cola)
        self.root.after(200, self._comprobar_ffmpeg)

    # ------------------------------------------------------------------ UI --
    def _estilos(self) -> None:
        st = ttk.Style()
        if "vista" in st.theme_names():
            st.theme_use("vista")
        elif "aqua" in st.theme_names():
            st.theme_use("aqua")
        else:
            st.theme_use("clam")
        st.configure("Titulo.TLabel", font=("TkDefaultFont", 15, "bold"))
        st.configure("Sub.TLabel", foreground="#555")
        st.configure("Ayuda.TLabel", foreground="#666")
        st.configure("Accion.TButton", font=("TkDefaultFont", 11, "bold"), padding=(18, 8))
        st.configure("Treeview", rowheight=26)

    def _construir(self) -> None:
        pad = {"padx": 14}
        raiz = ttk.Frame(self.root, padding=(0, 12, 0, 12))
        raiz.pack(fill="both", expand=True)

        # Cabecera
        ttk.Label(raiz, text="Compresor MP4", style="Titulo.TLabel").pack(anchor="w", **pad)
        ttk.Label(raiz, style="Sub.TLabel",
                  text="Reduce el tamaño de tus vídeos sin que se note en la imagen. "
                       "El audio se conserva intacto.").pack(anchor="w", pady=(0, 10), **pad)

        # Se colocan primero los elementos de abajo para que siempre queden
        # visibles; la lista de vídeos ocupa el espacio que sobre.
        # Botones de acción
        self.marco_bt = marco_bt = ttk.Frame(raiz)
        marco_bt.pack(side="bottom", fill="x", pady=(12, 0), **pad)
        self.btn_detalles = ttk.Button(marco_bt, text="Ver detalles", command=self._alternar_log)
        self.btn_detalles.pack(side="left")
        self.btn_abrir = ttk.Button(marco_bt, text="Abrir carpeta de resultados",
                                    command=self.abrir_resultados, state="disabled")
        self.btn_abrir.pack(side="left", padx=8)
        self.btn_comprimir = ttk.Button(marco_bt, text="Comprimir", style="Accion.TButton",
                                        command=self.iniciar)
        self.btn_comprimir.pack(side="right")
        self.btn_cancelar = ttk.Button(marco_bt, text="Cancelar", command=self.cancelar_trabajo,
                                       state="disabled")
        self.btn_cancelar.pack(side="right", padx=8)

        # Progreso
        marco_pr = ttk.Frame(raiz)
        marco_pr.pack(side="bottom", fill="x", **pad)
        self.lbl_actual = ttk.Label(marco_pr, text="Listo.")
        self.lbl_actual.pack(anchor="w")
        self.pb_actual = ttk.Progressbar(marco_pr, maximum=100)
        self.pb_actual.pack(fill="x", pady=(3, 6))
        self.lbl_total = ttk.Label(marco_pr, style="Ayuda.TLabel", text="")
        self.lbl_total.pack(anchor="w")
        self.pb_total = ttk.Progressbar(marco_pr, maximum=100)
        self.pb_total.pack(fill="x", pady=(3, 0))

        # Opciones
        marco_op = ttk.LabelFrame(raiz, text=" Opciones ", padding=10)
        marco_op.pack(side="bottom", fill="x", pady=10, **pad)
        marco_op.columnconfigure(1, weight=1)

        ttk.Label(marco_op, text="Calidad:").grid(row=0, column=0, sticky="nw", pady=2)
        self.var_calidad = tk.StringVar(value="alta")
        fila_cal = ttk.Frame(marco_op)
        fila_cal.grid(row=0, column=1, sticky="w")
        for clave, texto, _ in CALIDADES:
            ttk.Radiobutton(fila_cal, text=texto, value=clave, variable=self.var_calidad,
                            command=self._ayuda_calidad).pack(side="left", padx=(0, 14))
        self.lbl_ayuda_cal = ttk.Label(marco_op, style="Ayuda.TLabel")
        self.lbl_ayuda_cal.grid(row=1, column=1, sticky="w", pady=(0, 6))
        self._ayuda_calidad()

        ttk.Label(marco_op, text="Formato:").grid(row=2, column=0, sticky="w", pady=3)
        self.var_formato = tk.StringVar(value=FORMATOS[0][1])
        ttk.Combobox(marco_op, textvariable=self.var_formato, state="readonly", width=58,
                     values=[t for _, t in FORMATOS]).grid(row=2, column=1, sticky="w")

        ttk.Label(marco_op, text="Velocidad:").grid(row=3, column=0, sticky="w", pady=3)
        self.var_vel = tk.StringVar(value=VELOCIDADES[0][1])
        ttk.Combobox(marco_op, textvariable=self.var_vel, state="readonly", width=30,
                     values=[t for _, t in VELOCIDADES]).grid(row=3, column=1, sticky="w")

        ttk.Label(marco_op, text="Guardar en:").grid(row=4, column=0, sticky="w", pady=3)
        fila_sal = ttk.Frame(marco_op)
        fila_sal.grid(row=4, column=1, sticky="we")
        self.var_salida = tk.StringVar(value="")
        self.lbl_salida = ttk.Label(fila_sal, text="La misma carpeta que cada vídeo original")
        self.lbl_salida.pack(side="left")
        ttk.Button(fila_sal, text="Cambiar…", command=self.elegir_salida).pack(side="left", padx=8)
        self.btn_salida_def = ttk.Button(fila_sal, text="Restablecer", command=self.salida_defecto)

        fila_chk = ttk.Frame(marco_op)
        fila_chk.grid(row=5, column=1, sticky="w", pady=(6, 0))
        self.var_grano = tk.BooleanVar(value=False)
        self.var_verificar = tk.BooleanVar(value=True)
        ttk.Checkbutton(fila_chk, text="Conservar el grano de la imagen (cine, poca luz)",
                        variable=self.var_grano).pack(side="left", padx=(0, 18))
        ttk.Checkbutton(fila_chk, text="Verificar calidad e integridad del audio al terminar",
                        variable=self.var_verificar).pack(side="left")

        # Lista de vídeos
        marco_lista = ttk.LabelFrame(raiz, text=" Vídeos ", padding=8)
        marco_lista.pack(fill="both", expand=True, **pad)

        barra = ttk.Frame(marco_lista)
        barra.pack(fill="x", pady=(0, 6))
        self.btn_anadir = ttk.Button(barra, text="Añadir vídeos…", command=self.elegir_archivos)
        self.btn_anadir.pack(side="left")
        self.btn_carpeta = ttk.Button(barra, text="Añadir carpeta…", command=self.elegir_carpeta)
        self.btn_carpeta.pack(side="left", padx=6)
        self.btn_quitar = ttk.Button(barra, text="Quitar", command=self.quitar_seleccion)
        self.btn_quitar.pack(side="left")
        self.btn_vaciar = ttk.Button(barra, text="Vaciar lista", command=self.vaciar)
        self.btn_vaciar.pack(side="left", padx=6)
        self.lbl_resumen_lista = ttk.Label(barra, style="Ayuda.TLabel")
        self.lbl_resumen_lista.pack(side="right")

        cont = ttk.Frame(marco_lista)
        cont.pack(fill="both", expand=True)
        columnas = ("tam", "estado", "resultado", "calidad")
        self.tabla = ttk.Treeview(cont, columns=columnas, show="tree headings",
                                  selectmode="extended", height=5)
        self.tabla.heading("#0", text="Archivo")
        self.tabla.heading("tam", text="Tamaño")
        self.tabla.heading("estado", text="Estado")
        self.tabla.heading("resultado", text="Resultado")
        self.tabla.heading("calidad", text="Calidad de imagen")
        self.tabla.column("#0", width=270, stretch=True)
        self.tabla.column("tam", width=80, anchor="e", stretch=False)
        self.tabla.column("estado", width=150, stretch=False)
        self.tabla.column("resultado", width=150, stretch=False)
        self.tabla.column("calidad", width=150, stretch=False)
        self.tabla.tag_configure("ok", foreground="#1a7f37")
        self.tabla.tag_configure("error", foreground="#c62828")
        self.tabla.tag_configure("aviso", foreground="#9a6700")
        self.tabla.tag_configure("activo", background="#e8f1fd")
        sb = ttk.Scrollbar(cont, orient="vertical", command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=sb.set)
        self.tabla.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.tabla.bind("<Double-1>", self._doble_clic)
        self.tabla.bind("<Delete>", lambda e: self.quitar_seleccion())

        self.lbl_vacio = ttk.Label(
            self.tabla, style="Ayuda.TLabel", justify="center",
            text="Añade tus vídeos con los botones de arriba"
                 + (" o arrástralos aquí" if DND_ACTIVO else "") + ".\n"
                 "Formatos: MP4, M4V, MOV.")
        self.lbl_vacio.place(relx=0.5, rely=0.55, anchor="center")

        # Registro detallado, en una ventana aparte (oculta por defecto)
        self.ventana_log = tk.Toplevel(self.root)
        self.ventana_log.title("Detalles — Compresor MP4")
        self.ventana_log.geometry("720x360")
        self.ventana_log.withdraw()
        self.ventana_log.protocol("WM_DELETE_WINDOW", self._alternar_log)
        marco_log = ttk.Frame(self.ventana_log, padding=8)
        marco_log.pack(fill="both", expand=True)
        self.txt_log = tk.Text(marco_log, wrap="word", font=("TkFixedFont", 9),
                               state="disabled", relief="flat", background="#f6f8fa")
        sbl = ttk.Scrollbar(marco_log, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=sbl.set)
        self.txt_log.pack(side="left", fill="both", expand=True)
        sbl.pack(side="right", fill="y")
        self.log_visible = False

    def _ayuda_calidad(self) -> None:
        texto = next(a for c, _, a in CALIDADES if c == self.var_calidad.get())
        self.lbl_ayuda_cal.configure(text=texto)

    def _alternar_log(self) -> None:
        if self.log_visible:
            self.ventana_log.withdraw()
            self.btn_detalles.configure(text="Ver detalles")
        else:
            self.ventana_log.deiconify()
            self.ventana_log.lift()
            self.btn_detalles.configure(text="Ocultar detalles")
        self.log_visible = not self.log_visible

    def _activar_arrastrar(self) -> None:
        if not DND_ACTIVO:
            return
        try:
            for w in (self.tabla, self.lbl_vacio):
                w.drop_target_register(DND_FILES)
                w.dnd_bind("<<Drop>>",
                           lambda e: self.anadir_rutas(list(self.root.tk.splitlist(e.data))))
        except Exception:
            pass

    def _comprobar_ffmpeg(self) -> None:
        if not motor.ffmpeg_instalado():
            messagebox.showerror(
                "Falta FFmpeg",
                "Este programa necesita FFmpeg para funcionar y no se ha encontrado.\n\n"
                "Instálalo y vuelve a abrir el compresor:\n\n"
                "• Windows: abre «Terminal» y escribe\n    winget install Gyan.FFmpeg\n"
                "• macOS: brew install ffmpeg\n"
                "• Linux: sudo apt install ffmpeg")
            self.btn_comprimir.configure(state="disabled")

    # ------------------------------------------------------------ Lista ----
    def elegir_archivos(self) -> None:
        rutas = filedialog.askopenfilenames(
            title="Elige los vídeos a comprimir",
            filetypes=[("Vídeos", "*.mp4 *.m4v *.mov *.MP4 *.M4V *.MOV"), ("Todos", "*.*")])
        if rutas:
            self.anadir_rutas(list(rutas))

    def elegir_carpeta(self) -> None:
        carpeta = filedialog.askdirectory(title="Elige una carpeta con vídeos")
        if carpeta:
            self.anadir_rutas([carpeta])

    def anadir_rutas(self, rutas: list[str]) -> None:
        if self.trabajando():
            return
        existentes = {d["ruta"] for d in self.items.values()}
        for ruta in motor.recoger_videos(rutas):
            ruta = ruta.resolve()
            if ruta in existentes or ruta.suffix.lower() not in motor.EXTENSIONES:
                continue
            existentes.add(ruta)
            tam = ruta.stat().st_size
            iid = self.tabla.insert("", "end", text=ruta.name,
                                    values=(motor.tam_legible(tam), ESTADO_TXT["pendiente"], "", ""))
            self.items[iid] = {"ruta": ruta, "tam": tam, "estado": "pendiente", "destino": None}
        self._actualizar_resumen()

    def quitar_seleccion(self) -> None:
        if self.trabajando():
            return
        for iid in self.tabla.selection():
            self.tabla.delete(iid)
            self.items.pop(iid, None)
        self._actualizar_resumen()

    def vaciar(self) -> None:
        if self.trabajando():
            return
        self.tabla.delete(*self.tabla.get_children())
        self.items.clear()
        self._actualizar_resumen()

    def _actualizar_resumen(self) -> None:
        n = len(self.items)
        total = sum(d["tam"] for d in self.items.values())
        self.lbl_resumen_lista.configure(
            text=f"{n} vídeo{'s' if n != 1 else ''} · {motor.tam_legible(total)}" if n else "")
        if n:
            self.lbl_vacio.place_forget()
        else:
            self.lbl_vacio.place(relx=0.5, rely=0.55, anchor="center")

    def _doble_clic(self, _evento) -> None:
        iid = self.tabla.focus()
        datos = self.items.get(iid)
        if datos and datos.get("destino") and Path(datos["destino"]).exists():
            abrir_en_explorador(Path(datos["destino"]).parent)

    # ----------------------------------------------------------- Salida ----
    def elegir_salida(self) -> None:
        carpeta = filedialog.askdirectory(title="¿Dónde guardar los vídeos comprimidos?")
        if carpeta:
            self.var_salida.set(carpeta)
            self.lbl_salida.configure(text=carpeta)
            self.btn_salida_def.pack(side="left")

    def salida_defecto(self) -> None:
        self.var_salida.set("")
        self.lbl_salida.configure(text="La misma carpeta que cada vídeo original")
        self.btn_salida_def.pack_forget()

    def abrir_resultados(self) -> None:
        if self.ultima_salida and self.ultima_salida.exists():
            abrir_en_explorador(self.ultima_salida)

    # ----------------------------------------------------------- Trabajo ---
    def trabajando(self) -> bool:
        return self.hilo is not None and self.hilo.is_alive()

    def _opciones(self) -> SimpleNamespace:
        codec = next(c for c, t in FORMATOS if t == self.var_formato.get())
        vel = next(c for c, t in VELOCIDADES if t == self.var_vel.get())
        return SimpleNamespace(
            codec=codec,
            calidad=self.var_calidad.get(),
            preset=PRESET_AV1[vel] if codec == "av1" else vel,
            grano=self.var_grano.get(),
            sin_verificar=not self.var_verificar.get(),
            salida=self.var_salida.get() or None,
            sobrescribir=True,
            forzar=False,
        )

    def iniciar(self) -> None:
        pendientes = [iid for iid, d in self.items.items()
                      if d["estado"] in ("pendiente", "error", "cancelado")]
        if not pendientes:
            if self.items:
                messagebox.showinfo("Nada que hacer",
                                    "Todos los vídeos de la lista ya se han procesado.")
            else:
                messagebox.showinfo("Sin vídeos", "Añade primero algún vídeo a la lista.")
            return
        opciones = self._opciones()
        encoder = motor.ENCODER[opciones.codec]
        if not motor.encoder_disponible(encoder):
            messagebox.showerror("Formato no disponible",
                                 f"Tu instalación de FFmpeg no incluye el codificador {encoder}.\n"
                                 "Elige otro formato o instala una versión completa de FFmpeg.")
            return

        for iid in pendientes:
            self._fila(iid, "pendiente", resultado="", calidad="")
        self.cancelar.clear()
        self._bloquear(True)
        self._log(f"Inicio: {len(pendientes)} vídeo(s) · formato {opciones.codec} · "
                  f"calidad {opciones.calidad}")
        self.hilo = threading.Thread(target=self._trabajador, args=(pendientes, opciones),
                                     daemon=True)
        self.hilo.start()

    def cancelar_trabajo(self) -> None:
        if self.trabajando():
            self.cancelar.set()
            self.btn_cancelar.configure(state="disabled")
            self.lbl_actual.configure(text="Cancelando…")

    def _bloquear(self, ocupado: bool) -> None:
        estado = "disabled" if ocupado else "normal"
        for b in (self.btn_anadir, self.btn_carpeta, self.btn_quitar, self.btn_vaciar,
                  self.btn_comprimir):
            b.configure(state=estado)
        self.btn_cancelar.configure(state="normal" if ocupado else "disabled")

    def _trabajador(self, ids: list[str], opciones: SimpleNamespace) -> None:
        """Hilo en segundo plano: comprime los vídeos y avisa a la ventana por la cola."""
        enviar = self.cola.put
        total_bytes = sum(self.items[i]["tam"] for i in ids) or 1
        hechos_bytes = 0
        inicio_total = time.time()
        suma_orig = suma_nuevo = 0
        resumen = {"ok": 0, "sin_ahorro": 0, "error": 0, "omitido": 0}

        for n, iid in enumerate(ids, 1):
            datos = self.items[iid]
            tam = datos["tam"]
            enviar(("inicio", iid, n, len(ids), datos["ruta"].name))

            def progreso(pct, resto, _tam=tam, _hechos=hechos_bytes):
                global_pct = (_hechos + _tam * pct / 100) / total_bytes * 100
                transcurrido = time.time() - inicio_total
                resto_total = transcurrido / global_pct * (100 - global_pct) if global_pct > 1 else 0
                enviar(("progreso", iid, pct, resto, global_pct, resto_total))

            def log(texto, _iid=iid):
                enviar(("log", texto))
                if "Verificando" in texto:
                    enviar(("verificando", _iid))

            try:
                res = motor.procesar(datos["ruta"], opciones, log=log, progreso=progreso,
                                     cancelar=self.cancelar)
            except motor.Cancelado:
                enviar(("cancelado", iid))
                break
            except Exception as e:  # cualquier fallo inesperado no debe colgar la ventana
                res = {"estado": "error", "mensaje": str(e)}
                enviar(("log", f"  ✗ {e}"))

            resumen[res["estado"]] = resumen.get(res["estado"], 0) + 1
            if res["estado"] == "ok":
                suma_orig += res["orig"]
                suma_nuevo += res["nuevo"]
            hechos_bytes += tam
            enviar(("fin_video", iid, res))

        enviar(("fin", resumen, suma_orig, suma_nuevo, time.time() - inicio_total,
                self.cancelar.is_set()))

    # --------------------------------------------- Mensajes desde el hilo --
    def _leer_cola(self) -> None:
        try:
            while True:
                self._atender(self.cola.get_nowait())
        except queue.Empty:
            pass
        self.root.after(100, self._leer_cola)

    def _atender(self, m: tuple) -> None:
        tipo = m[0]
        if tipo == "log":
            self._log(m[1])
        elif tipo == "inicio":
            _, iid, n, total, nombre = m
            self._fila(iid, "proceso")
            self.tabla.see(iid)
            self.lbl_actual.configure(text=f"Comprimiendo {nombre}  ({n} de {total})")
            self.pb_actual["value"] = 0
        elif tipo == "progreso":
            _, iid, pct, resto, gpct, gresto = m
            self.pb_actual["value"] = pct
            self.pb_total["value"] = gpct
            self.tabla.set(iid, "estado", f"Comprimiendo… {pct:.0f}%")
            txt = f"Progreso total: {gpct:.0f}%"
            if gresto:
                txt += f" · tiempo restante aprox. {motor.tiempo_legible(gresto)}"
            self.lbl_total.configure(text=txt)
        elif tipo == "verificando":
            self._fila(m[1], "verificando")
            self.lbl_actual.configure(text=self.lbl_actual.cget("text").replace(
                "Comprimiendo", "Verificando calidad de"))
        elif tipo == "fin_video":
            self._resultado(m[1], m[2])
        elif tipo == "cancelado":
            self._fila(m[1], "cancelado")
        elif tipo == "fin":
            self._terminar(*m[1:])

    def _fila(self, iid: str, estado: str, **campos) -> None:
        if iid not in self.items:
            return
        self.items[iid]["estado"] = estado
        self.tabla.set(iid, "estado", ESTADO_TXT.get(estado, estado))
        for k, v in campos.items():
            self.tabla.set(iid, k, v)
        tags = {"ok": ("ok",), "error": ("error",), "sin_ahorro": ("aviso",),
                "cancelado": ("aviso",), "proceso": ("activo",),
                "verificando": ("activo",)}.get(estado, ())
        self.tabla.item(iid, tags=tags)

    def _resultado(self, iid: str, res: dict) -> None:
        estado = res["estado"]
        if res.get("destino"):
            self.items[iid]["destino"] = res["destino"]
            self.ultima_salida = Path(res["destino"]).parent
            self.btn_abrir.configure(state="normal")
        if estado == "ok":
            resultado = f"{motor.tam_legible(res['nuevo'])} (−{res['ahorro']:.0%})"
            ssim = res.get("ssim")
            if ssim is None:
                calidad = "—" if res.get("audio_ok") is None else ""
            elif ssim >= 0.98:
                calidad = f"Idéntica ({ssim:.3f})"
            elif ssim >= 0.95:
                calidad = f"Muy alta ({ssim:.3f})"
            else:
                calidad = f"Revisar ({ssim:.3f})"
            if res.get("audio_ok") is False:
                calidad += " · audio ≠"
            self._fila(iid, "ok", resultado=resultado, calidad=calidad)
            if ssim is not None and ssim < 0.95:
                self.tabla.item(iid, tags=("aviso",))
        elif estado == "sin_ahorro":
            self._fila(iid, "sin_ahorro", resultado="Original sin cambios")
        else:
            self._fila(iid, estado, resultado=res.get("mensaje", ""))

    def _terminar(self, resumen, orig, nuevo, segundos, cancelado) -> None:
        self._bloquear(False)
        valor = 0 if cancelado else 100
        self.pb_actual["value"] = valor
        self.pb_total["value"] = valor
        partes = []
        if resumen.get("ok"):
            partes.append(f"{resumen['ok']} comprimido(s)")
        if resumen.get("sin_ahorro"):
            partes.append(f"{resumen['sin_ahorro']} ya optimizado(s)")
        if resumen.get("error"):
            partes.append(f"{resumen['error']} con error")
        texto = ", ".join(partes) or "Ningún vídeo procesado"
        if orig:
            texto += (f" · {motor.tam_legible(orig)} → {motor.tam_legible(nuevo)}, "
                      f"ahorrados {motor.tam_legible(orig - nuevo)} (−{1 - nuevo / orig:.0%})")
        self.lbl_actual.configure(text=("Cancelado. " if cancelado else "Terminado. ") + texto)
        self.lbl_total.configure(text=f"Tiempo total: {motor.tiempo_legible(segundos)}")
        self._log(("\nCancelado. " if cancelado else "\nTerminado. ") + texto)
        if not cancelado:
            self.root.bell()

    def _log(self, texto: str) -> None:
        self.txt_log.configure(state="normal")
        self.txt_log.insert("end", texto + "\n")
        self.txt_log.see("end")
        self.txt_log.configure(state="disabled")

    def al_cerrar(self) -> None:
        if self.trabajando():
            if not messagebox.askyesno("Compresión en curso",
                                       "Hay una compresión en marcha. ¿Cancelarla y salir?"):
                return
            self.cancelar.set()
            self.hilo.join(timeout=5)
        self.root.destroy()


def recurso(nombre: str) -> Path:
    """Ruta de un archivo incluido junto al programa (también dentro del .exe)."""
    base = Path(getattr(sys, "_MEIPASS", Path(__file__).resolve().parent))
    return base / nombre


def autoprueba(ruta_informe: str) -> int:
    """Comprobación automática sin ventana (la usa la compilación del .exe).

    Genera un vídeo de prueba, lo comprime con los tres formatos y verifica
    que el audio quede idéntico y la imagen indistinguible. Devuelve 0 si todo va bien.
    """
    import shutil
    import tempfile

    lineas: list[str] = []
    correcto = True
    try:
        lineas.append(f"ffmpeg: {shutil.which('ffmpeg')}")
        lineas.append(f"ffprobe: {shutil.which('ffprobe')}")
        if TkinterDnD:
            try:
                prueba_dnd = TkinterDnD.Tk()
                prueba_dnd.destroy()
                lineas.append("arrastrar y soltar: disponible")
            except Exception as e:  # noqa: BLE001
                lineas.append(f"arrastrar y soltar: no disponible ({e})")
        else:
            lineas.append("arrastrar y soltar: librería no incluida")
        tmp = Path(tempfile.mkdtemp(prefix="compresor_prueba_"))
        clip = tmp / "prueba.mp4"
        subprocess.run(
            ["ffmpeg", "-hide_banner", "-loglevel", "error", "-y",
             "-f", "lavfi", "-i", "testsrc2=size=640x360:rate=25",
             "-f", "lavfi", "-i", "sine=frequency=440:sample_rate=48000",
             "-t", "3", "-c:v", "libx264", "-crf", "10", "-c:a", "aac", str(clip)],
            check=True, capture_output=True, **motor.SIN_VENTANA)
        for codec in ("hevc", "av1", "h264"):
            opciones = SimpleNamespace(codec=codec, calidad="alta", preset=None, grano=False,
                                       sin_verificar=False, salida=str(tmp / codec),
                                       sobrescribir=True, forzar=True)
            r = motor.procesar(clip, opciones, log=lineas.append, progreso=lambda *a: None)
            bien = (r["estado"] == "ok" and r.get("audio_ok") is True
                    and (r.get("ssim") or 0) >= 0.98)
            lineas.append(f"[{codec}] {'OK' if bien else 'FALLO'}: {r}")
            correcto &= bien
        shutil.rmtree(tmp, ignore_errors=True)
    except Exception as e:  # noqa: BLE001
        lineas.append(f"ERROR: {e!r}")
        correcto = False
    lineas.append("RESULTADO: " + ("CORRECTO" if correcto else "FALLO"))
    Path(ruta_informe).write_text("\n".join(str(x) for x in lineas), encoding="utf-8")
    return 0 if correcto else 1


def main() -> None:
    if len(sys.argv) >= 3 and sys.argv[1] == "--autoprueba":
        sys.exit(autoprueba(sys.argv[2]))
    if sys.platform.startswith("win"):
        try:  # texto nítido en pantallas con escalado
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    global DND_ACTIVO
    root = None
    if TkinterDnD:
        try:
            root = TkinterDnD.Tk()
            DND_ACTIVO = True
        except Exception:  # la librería de arrastrar no cargó: seguimos sin ella
            root = None
    if root is None:
        root = tk.Tk()
    icono = recurso("icono.ico")
    if sys.platform.startswith("win") and icono.exists():
        try:
            root.iconbitmap(default=str(icono))
        except tk.TclError:
            pass
    app = App(root, sys.argv[1:])
    root.protocol("WM_DELETE_WINDOW", app.al_cerrar)
    root.mainloop()


if __name__ == "__main__":
    main()
