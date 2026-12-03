"""Pestaña «Mensajes» de AutoDial PRO: una sola pantalla para Telegram y WhatsApp.

  1. Eliges por dónde enviar (Telegram o WhatsApp) y, si es WhatsApp, tus celulares.
  2. Escribes y numeras tus mensajes (1, 2, 3…); cada persona recibirá uno distinto.
  3. Dices cuáles usar («del 1 al 5») y si se reparten uno tras otro o al azar.
  4. Eliges a quiénes y envías.
Telegram -> telegram_web.py (pestaña web.telegram.org del Chrome (CDP)) · WhatsApp -> wabot/wabot.py (celulares).
"""
import csv
import datetime
import json
import os
import random
import re
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)
NO_CONTESTARON = ("Buzon", "No disponible", "Sin respuesta", "Silencio", "Rechazada", "Omitido", "Ocupado")
ETIQUETAS_FACILES = [("NOMBRE", "{NOMBRE}"), ("Nombre", "{nombre}"), ("Primer nombre", "{primer_nombre}"), ("Monto", "{monto}"), ("Monto MXN", "{monto_mxn}"),
                     ("Retraso", "{retraso}"), ("Pedido", "{pedido}"), ("App / Producto", "{app}"), ("Hora límite", "{hora}"), ("Saludo variable", "{Hola|Buenas|Qué tal}"),
                     ("Link total", "{link_total}"), ("Link abono", "{link_abono}")]
MENSAJES_DEFECTO = [
    "{Hola|Buenas|Que tal} {primer_nombre}, te escribimos sobre tu pedido {pedido}: tienes un saldo de {monto} "
    "con {retraso} de atraso ...",
    "{Hola|Buen dia} {primer_nombre}, queremos recordarte tu saldo de {monto} (pedido {pedido}) ..."]
def hora_limite(ahora=None, buffer_min=45):
    """Hora límite dinámica: ahora + ~45 min, redondeada hacia arriba al próximo :00 o :30 (ej. 10:43 -> '11:30 a.m.')."""
    t = (ahora or datetime.datetime.now()) + datetime.timedelta(minutes=buffer_min)
    t = t.replace(second=0, microsecond=0)
    resto = t.minute % 30
    if resto:
        t += datetime.timedelta(minutes=30 - resto)
    h = t.hour % 12 or 12
    return f"{h}:{t.minute:02d} {'a.m.' if t.hour < 12 else 'p.m.'}"


EJEMPLO = {"NOMBRE": "ANA MARÍA", "monto_mxn": "4,000 MXN", "nombre": "Ana María", "primer_nombre": "Ana", "monto": "$4,000", "retraso": "42 días", "pedido": "21229511",
           "deuda": "$4,000", "dias": "42", "app": "Préstamo Redhez", "producto": "Préstamo Redhez",
           "link_total": "https://bappay.cc/XXXXXXX", "link_abono": "https://bappay.cc/YYYYYYY"}
ESTADOS = {  # estado técnico -> (texto sencillo, categoría)
    "enviado": ("✔ Enviado", "ok"), "simulado": ("✔ Simulado", "ok"), "ya_enviado": ("Ya se le había escrito", "ya"),
    "sin_telegram": ("No tiene Telegram", "sin"), "rechazado": ("Telegram no deja escribirle (se descartó)", "sin"), "error_resolver": ("Telegram no respondió (se reintenta)", "mal"), "chat_equivocado": ("Chat equivocado (no se escribió nada)", "mal"), "error_telegram": ("Telegram no lo envió (rechazado)", "mal"), "no_confirmado": ("Sin confirmar", "mal"), "sin_link": ("Sin link de pago (no se envió)", "sin"), "sin_whatsapp": ("No tiene WhatsApp", "sin"),
    "sin_texto": ("No se pudo escribir el mensaje", "mal"), "no_confirmado": ("No se confirmó el envío", "mal"),
    "texto_distinto": ("El mensaje no quedó bien escrito", "mal"), "caja_no_vacia": ("El chat tenía texto escrito", "mal"),
    "sin_caja": ("No se abrió el chat", "mal"), "error": ("No se pudo enviar", "mal")}


def _titulo(t):
    chicas = {"de", "del", "la", "las", "los", "y", "e"}
    return " ".join(w.lower() if (i and w.lower() in chicas) else w.capitalize() for i, w in enumerate(str(t or "").split()))


def _datos(c):
    """Datos de un contacto de AutoDial con las etiquetas fáciles."""
    ex = {k.lower().replace("í", "i").replace(" ", "_"): v for k, v in (c.get("extra") or {}).items()}
    monto = str(ex.get("monto") or ex.get("deuda") or "")
    if re.fullmatch(r"\d{1,3}(\.\d{3})+", monto):
        monto = f"${int(monto.replace('.', '')):,}"
    elif re.fullmatch(r"\d+(\.\d+)?", monto.replace(",", "")):
        v = float(monto.replace(",", ""))
        monto = f"${v:,.0f}" if v == int(v) else f"${v:,.2f}"
    elif monto and not monto.startswith("$"):
        monto = "$" + monto
    d = str(ex.get("dias_vencimiento") or ex.get("dias_de_vencimiento") or "")
    nombre = c.get("name", "")
    return {"NOMBRE": nombre.upper(), "monto_mxn": (monto.lstrip("$") + " MXN") if monto else "",
            "nombre": _titulo(nombre), "primer_nombre": _titulo(nombre.split()[0]) if nombre else "", "monto": monto,
            "deuda": monto, "dias": d, "retraso": f"{d} día{'s' if d != '1' else ''}" if d else "",
            "pedido": str(ex.get("id_pedido") or ex.get("id_de_pedido") or ""),
            "app": str(ex.get("producto") or "").strip(), "producto": str(ex.get("producto") or "").strip(),
            "link_total": str(ex.get("link_total") or ""), "link_abono": str(ex.get("link_abono") or "")}


def _render(plantilla, datos):
    def sub(m_):
        inner = m_.group(1)
        if "|" in inner:
            return random.choice(inner.split("|"))
        if inner in ("hora", "hora_limite"):
            return hora_limite()
        return str(datos.get(inner, m_.group(0)))
    return re.sub(r"\{([^{}]+)\}", sub, plantilla).strip()


def _adb(*args, timeout=25):
    try:
        r = subprocess.run(["adb"] + list(args), capture_output=True, text=True, timeout=timeout,
                           creationflags=NO_WINDOW, encoding="utf-8", errors="replace")
        return (r.stdout + r.stderr).strip()
    except Exception as e:
        return f"ERROR {e}"


class _Scroll(ttk.Frame):
    """Columna con barra de desplazamiento (la rueda del ratón funciona) para que nada quede cortado."""

    def __init__(self, parent, bg):
        super().__init__(parent, style="Panel.TFrame")
        self.cv = tk.Canvas(self, bg=bg, highlightthickness=0)
        self.sb = ttk.Scrollbar(self, orient="vertical", command=self.cv.yview)
        self.inner = tk.Frame(self.cv, bg=bg)
        self.win = self.cv.create_window((0, 0), window=self.inner, anchor="nw")
        self.cv.configure(yscrollcommand=self.sb.set)
        self.cv.pack(side="left", fill="both", expand=True)
        self.sb.pack(side="right", fill="y")
        self.inner.bind("<Configure>", lambda e: self.cv.configure(scrollregion=self.cv.bbox("all")))
        self.cv.bind("<Configure>", lambda e: self.cv.itemconfigure(self.win, width=e.width))
        for w in (self.cv, self.inner):
            w.bind("<Enter>", lambda e: self.cv.bind_all("<MouseWheel>", self._rueda))
            w.bind("<Leave>", lambda e: self.cv.unbind_all("<MouseWheel>"))

    def _rueda(self, e):
        if self.inner.winfo_height() > self.cv.winfo_height():
            self.cv.yview_scroll(int(-e.delta / 120), "units")


class MensajesTab:
    def __init__(self, app, parent, app_dir, colors):
        self.app, self.parent, self.dir, self.c = app, parent, app_dir, colors
        self.proc = None
        self.archivo_alterno = None
        self.cuenta = {"ok": 0, "sin": 0, "mal": 0, "ya": 0}
        self.mensajes = []
        self.sel = 0
        self._cargando = False
        self._build()
        self._leer_todo()
        self._cambio_canal()

    # ------------------------------------------------------------------ canal y archivos de cada enviador
    @property
    def canal(self):
        return self.v_canal.get()

    @property
    def nombre_canal(self):
        return {"telegram": "Telegram", "telegram_cel": "Telegram (celular)"}.get(self.canal, "WhatsApp")

    @property
    def por_celular(self):
        """Los canales que salen por ADB desde los celulares (wabot): WhatsApp y Telegram del celular."""
        return self.canal in ("whatsapp", "telegram_cel")

    @property
    def canal_wabot(self):
        return "telegram" if self.canal == "telegram_cel" else "whatsapp"

    def _rutas(self, canal=None):
        canal = canal or self.canal
        if canal == "telegram":
            return (os.path.join(self.dir, "telegram.json"), os.path.join(self.dir, "telegram_web.py"),
                    self.app.cfg.get("py_extrae") or sys.executable)          # Python con 'websockets'
        return os.path.join(self.dir, "wabot", "wabot.json"), os.path.join(self.dir, "wabot", "wabot.py"), sys.executable

    def _leer_cfg(self, canal=None):
        try:
            with open(self._rutas(canal)[0], encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}

    def _guardar_cfg(self, cfg, canal=None):
        ruta = self._rutas(canal)[0]
        os.makedirs(os.path.dirname(ruta), exist_ok=True)
        with open(ruta, "w", encoding="utf-8") as f:
            json.dump(cfg, f, ensure_ascii=False, indent=2)

    # ------------------------------------------------------------------ mis mensajes (mensajes.json)
    def _ruta_msgs(self):
        return os.path.join(self.dir, "mensajes.json")

    def _leer_todo(self):
        try:
            with open(self._ruta_msgs(), encoding="utf-8") as f:
                d = json.load(f)
        except Exception:
            d = {}
        self.mensajes = [m for m in d.get("mensajes", []) if str(m).strip()] or list(MENSAJES_DEFECTO)
        self._cargando = True
        self.v_desde.set(str(d.get("desde", 1)))
        self.v_hasta.set(str(d.get("hasta", min(5, len(self.mensajes)))))
        self.v_orden.set(d.get("orden", "rotar"))
        self.v_min.set(str(d.get("pause_min", 20)))
        self.v_max.set(str(d.get("pause_max", 60)))
        self.v_lim.set(str(d.get("daily_limit", 40)))
        self.v_prueba.set(d.get("destino_prueba", ""))
        self.v_canal.set(d.get("canal", "telegram"))
        self._cargando = False
        self._pintar_lista()
        self._seleccionar(0)

    def _guardar_msgs(self):
        d = dict(mensajes=self.mensajes, desde=self._int(self.v_desde, 1), hasta=self._int(self.v_hasta, 5),
                 orden=self.v_orden.get(), pause_min=self._num(self.v_min, 20), pause_max=self._num(self.v_max, 60),
                 daily_limit=self._int(self.v_lim, 40), destino_prueba=self.v_prueba.get().strip(), canal=self.canal)
        with open(self._ruta_msgs(), "w", encoding="utf-8") as f:
            json.dump(d, f, ensure_ascii=False, indent=2)

    @staticmethod
    def _int(v, defecto):
        try:
            return int(float(v.get()))
        except ValueError:
            return defecto

    @staticmethod
    def _num(v, defecto):
        try:
            return float(v.get())
        except ValueError:
            return defecto

    def _elegidos(self):
        """Mensajes que se usarán: del N al M."""
        n = len(self.mensajes)
        desde = max(1, min(self._int(self.v_desde, 1), n))
        hasta = max(desde, min(self._int(self.v_hasta, n), n))
        return self.mensajes[desde - 1:hasta], desde, hasta

    # ------------------------------------------------------------------ interfaz
    def _tarjeta(self, parent, numero, titulo, ayuda=""):
        c = self.c
        caja = tk.Frame(parent, bg=c["panel2"], padx=18, pady=14)
        caja.pack(fill="x", pady=(0, 12))
        fila = tk.Frame(caja, bg=c["panel2"])
        fila.pack(fill="x")
        if numero:
            tk.Label(fila, text=str(numero), bg=c["acc"], fg=c["bg"], font=("Segoe UI", 11, "bold"), width=3).pack(side="left")
        tk.Label(fila, text=titulo, bg=c["panel2"], fg=c["text"], font=("Segoe UI", 13, "bold")).pack(side="left", padx=10)
        if ayuda:
            tk.Label(caja, text=ayuda, bg=c["panel2"], fg=c["muted"], font=("Segoe UI", 10), anchor="w",
                     justify="left", wraplength=660).pack(fill="x", pady=(6, 0))
        cuerpo = tk.Frame(caja, bg=c["panel2"])
        cuerpo.pack(fill="x", pady=(10, 0))
        return cuerpo

    def _build(self):
        c, f = self.c, self.parent
        st = ttk.Style()
        st.configure("Card.TRadiobutton", background=c["panel2"], foreground=c["text"], font=("Segoe UI", 11))
        st.map("Card.TRadiobutton", background=[("active", c["panel2"])])
        st.configure("Card.TCheckbutton", background=c["panel2"], foreground=c["text"], font=("Segoe UI", 11))
        st.map("Card.TCheckbutton", background=[("active", c["panel2"])])
        st.configure("Big.TButton", font=("Segoe UI", 11), padding=(14, 9))
        st.configure("Go.Big.TButton", font=("Segoe UI", 12, "bold"), padding=(14, 12), background="#1f8f62", foreground="white")
        st.map("Go.Big.TButton", background=[("active", "#27ad78"), ("disabled", c["panel"])])
        st.configure("Stop.Big.TButton", font=("Segoe UI", 11, "bold"), padding=(14, 9), background="#a83a3a", foreground="white")
        st.map("Stop.Big.TButton", background=[("active", "#c94a4a"), ("disabled", c["panel"])])
        f.columnconfigure(0, weight=6, minsize=720)
        f.columnconfigure(1, weight=2, minsize=360)
        f.rowconfigure(0, weight=1)

        scroll = _Scroll(f, c["bg"])
        scroll.grid(row=0, column=0, sticky="nsew", padx=(0, 12), pady=(8, 0))
        col = scroll.inner
        self.v_canal, self.v_filtro, self.v_orden = tk.StringVar(value="telegram"), tk.StringVar(value="todos"), tk.StringVar(value="rotar")
        self.v_desde, self.v_hasta, self.v_n = tk.StringVar(value="1"), tk.StringVar(value="5"), tk.StringVar(value="0")
        self.v_min, self.v_max, self.v_lim, self.v_prueba = (tk.StringVar() for _ in range(4))

        cab = tk.Frame(col, bg=c["bg"])
        cab.pack(fill="x", pady=(2, 10))
        tk.Label(cab, text="Mensajes", bg=c["bg"], fg=c["text"], font=("Segoe UI", 17, "bold")).pack(side="left")
        self.lbl_estado = tk.Label(cab, text="", bg=c["bg"], fg=c["muted"], font=("Segoe UI", 10), anchor="e")
        self.lbl_estado.pack(side="right")

        # ---- 1 ¿Por dónde?
        cuerpo = self._tarjeta(col, 1, "¿Por dónde los envío?")
        fila = tk.Frame(cuerpo, bg=c["panel2"])
        fila.pack(fill="x")
        for val, txt in (("telegram", "Telegram Web"), ("telegram_cel", "Telegram (celular)"), ("whatsapp", "WhatsApp")):
            ttk.Radiobutton(fila, text=txt, value=val, variable=self.v_canal, style="Card.TRadiobutton",
                            command=self._cambio_canal).pack(side="left", padx=(0, 24))
        self.caja_cel = tk.Frame(cuerpo, bg=c["panel2"])             # celulares (solo WhatsApp)
        self.lbl_canal = tk.Label(cuerpo, text="", bg=c["panel2"], fg=c["muted"], font=("Segoe UI", 10), anchor="w",
                                  justify="left", wraplength=660)
        self.lbl_canal.pack(fill="x", pady=(8, 0))
        self.caja_cel_lista = tk.Frame(self.caja_cel, bg=c["panel2"])
        self.caja_cel_lista.pack(fill="x")
        fb = tk.Frame(self.caja_cel, bg=c["panel2"])
        fb.pack(fill="x", pady=(8, 0))
        ttk.Button(fb, text="＋  Conectar un celular", style="Big.TButton", command=lambda: _AsistenteCelular(self)).pack(side="left")
        ttk.Button(fb, text="Actualizar", command=lambda: self.refrescar_celulares(True)).pack(side="left", padx=8)

        # ---- 2 Mis mensajes
        cuerpo = self._tarjeta(col, 2, "Mis mensajes",
                               "Escribe tus mensajes y numéralos. A cada persona le llegará uno distinto. "
                               "Toca un botón para poner su nombre, su deuda, etc.")
        fl = tk.Frame(cuerpo, bg=c["panel2"])
        fl.pack(fill="x")
        self.lst = tk.Listbox(fl, height=5, bg=c["panel"], fg=c["text"], selectbackground="#2c4a6e", selectforeground="#ffffff",
                              relief="flat", font=("Segoe UI", 10), activestyle="none", exportselection=False, highlightthickness=0)
        self.lst.pack(side="left", fill="x", expand=True)
        self.lst.bind("<<ListboxSelect>>", lambda e: self._al_elegir())
        fbm = tk.Frame(fl, bg=c["panel2"])
        fbm.pack(side="left", padx=(8, 0), anchor="n")
        ttk.Button(fbm, text="＋ Nuevo", command=self.nuevo_msg).pack(fill="x")
        ttk.Button(fbm, text="Duplicar", command=self.duplicar_msg).pack(fill="x", pady=3)
        ttk.Button(fbm, text="Borrar", command=self.borrar_msg).pack(fill="x")
        self.lbl_ed = tk.Label(cuerpo, text="", bg=c["panel2"], fg=c["muted"], font=("Segoe UI", 10), anchor="w")
        self.lbl_ed.pack(fill="x", pady=(10, 2))
        self.txt = tk.Text(cuerpo, height=4, wrap="word", bg=c["panel"], fg=c["text"], insertbackground=c["text"],
                           relief="flat", font=("Segoe UI", 11), padx=10, pady=8)
        self.txt.pack(fill="x")
        self.txt.bind("<KeyRelease>", lambda e: self._al_escribir())
        tk.Label(cuerpo, text="Poner el dato de la persona:", bg=c["panel2"], fg=c["muted"], font=("Segoe UI", 10)).pack(anchor="w", pady=(8, 0))
        for grupo in (ETIQUETAS_FACILES[:4], ETIQUETAS_FACILES[4:8], ETIQUETAS_FACILES[8:]):
            fbt = tk.Frame(cuerpo, bg=c["panel2"])
            fbt.pack(fill="x", pady=(4, 0))
            for txt, tag in grupo:
                ttk.Button(fbt, text=txt, padding=(8, 4), command=lambda t=tag: self._insertar(t)).pack(side="left", padx=(0, 5))
        self.lbl_muestra = tk.Label(cuerpo, text="", bg=c["panel2"], fg=c["acc"], font=("Segoe UI", 10, "italic"),
                                    anchor="w", justify="left", wraplength=660)
        self.lbl_muestra.pack(fill="x", pady=(10, 0))

        # ---- 3 ¿Cuáles uso?
        cuerpo = self._tarjeta(col, 3, "¿Cuáles uso y cómo los reparto?")
        fila = tk.Frame(cuerpo, bg=c["panel2"])
        fila.pack(fill="x")
        tk.Label(fila, text="Usar los mensajes del", bg=c["panel2"], fg=c["text"], font=("Segoe UI", 11)).pack(side="left")
        ttk.Spinbox(fila, from_=1, to=99, width=4, textvariable=self.v_desde, command=self._cambio_rango).pack(side="left", padx=6)
        tk.Label(fila, text="al", bg=c["panel2"], fg=c["text"], font=("Segoe UI", 11)).pack(side="left")
        ttk.Spinbox(fila, from_=1, to=99, width=4, textvariable=self.v_hasta, command=self._cambio_rango).pack(side="left", padx=6)
        self.lbl_rango = tk.Label(cuerpo, text="", bg=c["panel2"], fg=c["muted"], font=("Segoe UI", 10), anchor="w")
        self.lbl_rango.pack(fill="x", pady=(6, 0))
        for v in (self.v_desde, self.v_hasta):
            v.trace_add("write", lambda *a: self._cambio_rango())
        ttk.Radiobutton(cuerpo, text="Uno tras otro: 1, 2, 3, 4, 5, 1, 2…", value="rotar", variable=self.v_orden,
                        style="Card.TRadiobutton").pack(anchor="w", pady=(10, 0))
        ttk.Radiobutton(cuerpo, text="Al azar", value="azar", variable=self.v_orden, style="Card.TRadiobutton").pack(anchor="w")

        # ---- 4 ¿A quiénes?
        cuerpo = self._tarjeta(col, 4, "¿A quiénes les escribo?")
        self.rb = {}
        for clave in ("todos", "no", "si", "pend"):
            rb = ttk.Radiobutton(cuerpo, text="", value=clave, variable=self.v_filtro, style="Card.TRadiobutton",
                                 command=self._resumen)
            rb.pack(anchor="w", pady=2)
            self.rb[clave] = rb
        self.lbl_base = tk.Label(cuerpo, text="", bg=c["panel2"], fg=c["muted"], font=("Segoe UI", 10), anchor="w")
        self.lbl_base.pack(fill="x", pady=(6, 0))
        ttk.Button(cuerpo, text="Usar otro archivo (Excel o CSV)…", command=self.elegir_archivo).pack(anchor="w", pady=(6, 0))

        # ---- 5 Enviar
        cuerpo = self._tarjeta(col, 5, "Enviar")
        self.lbl_resumen = tk.Label(cuerpo, text="", bg=c["panel2"], fg=c["text"], font=("Segoe UI", 11), anchor="w",
                                    justify="left", wraplength=660)
        self.lbl_resumen.pack(fill="x", pady=(0, 10))
        self.btn_enviar = ttk.Button(cuerpo, text="▶  Enviar los mensajes", style="Go.Big.TButton", command=self.enviar)
        self.btn_enviar.pack(fill="x")
        fs = tk.Frame(cuerpo, bg=c["panel2"])
        fs.pack(fill="x", pady=(8, 0))
        ttk.Button(fs, text="Ver cómo quedan", command=self.vista_previa).pack(side="left")
        ttk.Button(fs, text="Mandar solo una prueba…", command=self.enviar_prueba).pack(side="left", padx=6)
        self.btn_parar = ttk.Button(fs, text="■  Detener", style="Stop.Big.TButton", command=self.detener, state="disabled")
        self.btn_parar.pack(side="right")
        self.adv_abierto = False
        self.btn_adv = ttk.Button(cuerpo, text="▸ Opciones", command=self._alternar_opciones)
        self.btn_adv.pack(anchor="w", pady=(10, 0))
        self.adv = tk.Frame(cuerpo, bg=c["panel2"])
        tk.Label(self.adv, text="Esperar entre mensajes (segundos), de", bg=c["panel2"], fg=c["muted"], font=("Segoe UI", 10)).grid(row=0, column=0, sticky="w")
        ttk.Entry(self.adv, textvariable=self.v_min, width=5).grid(row=0, column=1, padx=4)
        tk.Label(self.adv, text="a", bg=c["panel2"], fg=c["muted"], font=("Segoe UI", 10)).grid(row=0, column=2)
        ttk.Entry(self.adv, textvariable=self.v_max, width=5).grid(row=0, column=3, padx=4)
        tk.Label(self.adv, text="Máximo de mensajes por día", bg=c["panel2"], fg=c["muted"], font=("Segoe UI", 10)).grid(row=1, column=0, sticky="w", pady=4)
        ttk.Entry(self.adv, textvariable=self.v_lim, width=5).grid(row=1, column=1, padx=4)
        tk.Label(self.adv, text="Solo los primeros (0 = todos)", bg=c["panel2"], fg=c["muted"], font=("Segoe UI", 10)).grid(row=2, column=0, sticky="w")
        ttk.Entry(self.adv, textvariable=self.v_n, width=5).grid(row=2, column=1, padx=4)
        for v in (self.v_min, self.v_max, self.v_n):
            v.trace_add("write", lambda *a: self._resumen())

        # ---- derecha: avance
        right = tk.Frame(f, bg=c["panel2"], padx=18, pady=14)
        right.grid(row=0, column=1, sticky="nsew", pady=(8, 0))
        tk.Label(right, text="Avance", bg=c["panel2"], fg=c["text"], font=("Segoe UI", 13, "bold")).pack(anchor="w")
        self.lbl_avance = tk.Label(right, text="Todavía no se ha enviado nada.", bg=c["panel2"], fg=c["muted"],
                                   font=("Segoe UI", 11), anchor="w")
        self.lbl_avance.pack(fill="x", pady=(6, 4))
        self.barra = ttk.Progressbar(right, maximum=100)
        self.barra.pack(fill="x")
        cont = tk.Frame(right, bg=c["panel2"])
        cont.pack(fill="x", pady=10)
        self.lbl_cont = {}
        for clave, txt, color in (("ok", "Enviados", c["ok"]), ("sin", "Sin la app", c["warn"]), ("mal", "Con error", c["bad"])):
            caja = tk.Frame(cont, bg=c["panel"], padx=12, pady=8)
            caja.pack(side="left", expand=True, fill="x", padx=3)
            n = tk.Label(caja, text="0", bg=c["panel"], fg=color, font=("Segoe UI", 18, "bold"))
            n.pack()
            tk.Label(caja, text=txt, bg=c["panel"], fg=c["muted"], font=("Segoe UI", 9)).pack()
            self.lbl_cont[clave] = n
        self.txt_log = tk.Text(right, wrap="word", bg=c["panel"], fg=c["text"], relief="flat", font=("Segoe UI", 10),
                               state="disabled", padx=10, pady=8)
        sb = ttk.Scrollbar(right, command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.txt_log.pack(fill="both", expand=True)
        self.txt_log.tag_configure("ok", foreground=c["ok"])
        self.txt_log.tag_configure("mal", foreground=c["bad"])
        self.txt_log.tag_configure("aviso", foreground=c["warn"])
        self.txt_log.tag_configure("suave", foreground=c["muted"])

    def _alternar_opciones(self):
        self.adv_abierto = not self.adv_abierto
        if self.adv_abierto:
            self.adv.pack(fill="x", pady=(6, 0))
            self.btn_adv.config(text="▾ Opciones")
        else:
            self.adv.pack_forget()
            self.btn_adv.config(text="▸ Opciones")

    # ------------------------------------------------------------------ mensajes: lista y edición
    def _pintar_lista(self):
        self.lst.delete(0, "end")
        for i, m in enumerate(self.mensajes, 1):
            una = re.sub(r"\s+", " ", m)
            self.lst.insert("end", f"{i} · {una[:78]}{'…' if len(una) > 78 else ''}")
        self._cambio_rango()

    def _seleccionar(self, i):
        i = max(0, min(i, len(self.mensajes) - 1))
        self.sel = i
        self.lst.selection_clear(0, "end")
        self.lst.selection_set(i)
        self.lst.see(i)
        self.txt.delete("1.0", "end")
        self.txt.insert("1.0", self.mensajes[i])
        self.lbl_ed.config(text=f"Mensaje {i + 1}:")
        self._muestra()

    def _al_elegir(self):
        s = self.lst.curselection()
        if s:
            self._seleccionar(s[0])

    def _al_escribir(self):
        if self._cargando or not self.mensajes:
            return
        self.mensajes[self.sel] = self.txt.get("1.0", "end").strip("\n")
        una = re.sub(r"\s+", " ", self.mensajes[self.sel])
        self.lst.delete(self.sel)
        self.lst.insert(self.sel, f"{self.sel + 1} · {una[:78]}{'…' if len(una) > 78 else ''}")
        self.lst.selection_set(self.sel)
        self._muestra()
        self._guardar_msgs()

    def nuevo_msg(self):
        self.mensajes.append("{Hola|Buenas} {primer_nombre}, ")
        self._pintar_lista()
        self._seleccionar(len(self.mensajes) - 1)
        self.txt.focus_set()
        self._guardar_msgs()

    def duplicar_msg(self):
        self.mensajes.insert(self.sel + 1, self.mensajes[self.sel])
        self._pintar_lista()
        self._seleccionar(self.sel + 1)
        self._guardar_msgs()

    def borrar_msg(self):
        if len(self.mensajes) <= 1:
            messagebox.showinfo("Mensajes", "Debe quedar al menos un mensaje.", parent=self.parent)
            return
        del self.mensajes[self.sel]
        self._pintar_lista()
        self._seleccionar(self.sel)
        self._guardar_msgs()

    def _insertar(self, tag):
        self.txt.insert("insert", tag)
        self.txt.focus_set()
        self._al_escribir()

    def _muestra(self):
        contactos = self.app.all_contacts
        datos = _datos(contactos[0]) if contactos else EJEMPLO
        quien = datos["primer_nombre"] or "la persona"
        plant = self.mensajes[self.sel] if self.mensajes else ""
        self.lbl_muestra.config(text=(f"Así le llegará a {quien}:  «{_render(plant, datos)}»") if plant.strip() else "")

    def _cambio_rango(self):
        n = len(self.mensajes)
        _, d, h = self._elegidos()
        self.lbl_rango.config(text=f"(tienes {n}; se usarán {h - d + 1}: del {d} al {h})")
        self._resumen()

    # ------------------------------------------------------------------ canal: Telegram / WhatsApp
    def _cambio_canal(self):
        if self.por_celular:
            self.caja_cel.pack(fill="x", pady=(10, 0), before=self.lbl_canal)
            self.lbl_canal.config(text=("Los mensajes salen desde la app de Telegram de tus celulares. "
                                        if self.canal == "telegram_cel" else
                                        "Los mensajes salen desde tus celulares (WhatsApp y WhatsApp Business). ")
                                       + "Si pones varios, se reparten entre ellos.")
            self.refrescar_celulares(True)
        else:
            self.caja_cel.pack_forget()
            self.lbl_canal.config(text="Los mensajes salen desde tu Telegram Web, abierto en el Chrome (CDP).")
            self.comprobar_sesion()
        self._resumen()
        if not self._cargando:
            self._guardar_msgs()

    def comprobar_sesion(self):
        def lectura():
            _, script, py = self._rutas("telegram")
            try:
                r = subprocess.run([py, script, "estado"], capture_output=True, text=True, timeout=25,
                                   creationflags=NO_WINDOW, encoding="utf-8", errors="replace")
                txt = (r.stdout + r.stderr).strip()
            except Exception as e:
                txt = f"ERROR: {e}"
            if "SESION_OK" in txt:
                msg, col = "● Telegram conectado", self.c["ok"]
            elif "SIN_SESION" in txt:
                msg, col = "● Abre Telegram Web en Chrome e inicia sesión", self.c["bad"]
            else:
                msg, col = "● No encuentro Telegram Web en Chrome", self.c["bad"]
            self.app.q.put(lambda: self._estado(msg, col, "telegram"))
        threading.Thread(target=lectura, daemon=True).start()

    def _estado(self, msg, col, canal):
        if self.canal == canal:
            self.lbl_estado.config(text=msg, fg=col)

    def refrescar_celulares(self, reconectar=False):
        def hilo():
            _, script, py = self._rutas("whatsapp")
            if reconectar:
                _adb("start-server")
                try:
                    subprocess.run([py, script, "reconnect"], capture_output=True, timeout=40, creationflags=NO_WINDOW)
                except Exception:
                    pass
            lista = _adb("devices", "-l")
            try:
                apps = subprocess.run([py, script, "devices"], capture_output=True, text=True, timeout=60,
                                      creationflags=NO_WINDOW, encoding="utf-8", errors="replace").stdout
            except Exception:
                apps = ""
            self.app.q.put(lambda: self._pintar_celulares(lista, apps))
        threading.Thread(target=hilo, daemon=True).start()

    def _pintar_celulares(self, lista, apps):
        c = self.c
        for w in self.caja_cel_lista.winfo_children():
            w.destroy()
        modelos = {}
        for l in lista.splitlines()[1:]:
            partes = l.split()
            if len(partes) >= 2 and partes[1] == "device":
                m = re.search(r"model:(\S+)", l)
                modelos[partes[0]] = (m.group(1).replace("_", " ") if m else partes[0])
        por_cel = {}
        for l in apps.splitlines():
            p = l.split("\t")
            if len(p) == 3:
                por_cel.setdefault(p[0], []).append(p[1])
        cfg = self._leer_cfg("whatsapp")
        activos = cfg.setdefault("senders", {})
        nombres = ({"telegram": "Telegram"} if self.canal == "telegram_cel"
                   else {"normal": "WhatsApp", "business": "WhatsApp Business"})
        for serie, kinds in por_cel.items():
            fila = tk.Frame(self.caja_cel_lista, bg=c["panel"], padx=12, pady=8)
            fila.pack(fill="x", pady=3)
            tk.Label(fila, text="📱  " + modelos.get(serie, serie), bg=c["panel"], fg=c["text"],
                     font=("Segoe UI", 11, "bold")).pack(side="left")
            for kind in kinds:
                if kind not in nombres:
                    continue
                var = tk.BooleanVar(value=activos.get(f"{serie}|{kind}", True))

                def cambiar(s=serie, k=kind, v=var):
                    cfg2 = self._leer_cfg("whatsapp")
                    cfg2.setdefault("senders", {})[f"{s}|{k}"] = bool(v.get())
                    self._guardar_cfg(cfg2, "whatsapp")
                ttk.Checkbutton(fila, text=nombres[kind], variable=var, style="Card.TCheckbutton", command=cambiar).pack(side="right", padx=8)
        n_cel = len(por_cel)
        if n_cel:
            msg, col = f"● {n_cel} celular{'es' if n_cel != 1 else ''} listo{'s' if n_cel != 1 else ''}", c["ok"]
        else:
            tk.Label(self.caja_cel_lista, text="Todavía no hay ningún celular conectado.\nToca «Conectar un celular» y sigue los pasos.",
                     bg=c["panel2"], fg=c["muted"], font=("Segoe UI", 11), justify="left", anchor="w").pack(fill="x", pady=6)
            msg, col = "● Falta conectar un celular", c["bad"]
        self._estado(msg, col, self.canal)

    # ------------------------------------------------------------------ a quiénes
    def _linea(self, texto, tag=None):
        self.txt_log.config(state="normal")
        self.txt_log.insert("end", f"{time.strftime('%H:%M')}  {texto}\n", tag or ())
        self.txt_log.see("end")
        self.txt_log.config(state="disabled")

    def _contactos_filtrados(self, filtro=None):
        app = self.app
        filtro = filtro or self.v_filtro.get()
        out = []
        for c in app.all_contacts:
            if c["number"] in app.dnc:
                continue
            st = app.progress.get(c["number"])
            if filtro == "pend" and st:
                continue
            if filtro == "no" and st not in NO_CONTESTARON:
                continue
            if filtro == "si" and (not st or st in NO_CONTESTARON):
                continue
            out.append(c)
        return out

    def _actualizar_conteo(self):
        self._muestra()
        etiquetas = {"todos": "Todos los de la lista", "no": "Solo los que NO contestaron la llamada",
                     "si": "Solo los que contestaron", "pend": "Solo los que todavía no he llamado"}
        for clave, rb in self.rb.items():
            rb.config(text=f"{etiquetas[clave]}   ({len(self._contactos_filtrados(clave))})")
        if self.archivo_alterno:
            self.lbl_base.config(text=f"Usando el archivo «{os.path.basename(self.archivo_alterno)}» en lugar de la lista cargada.")
        elif not self.app.all_contacts:
            self.lbl_base.config(text="Todavía no hay una lista cargada en la pestaña Llamadas.")
        else:
            self.lbl_base.config(text="")
        self._resumen()

    def _cantidad(self):
        if self.archivo_alterno:
            return None
        try:
            tope = int(self.v_n.get() or 0)
        except ValueError:
            tope = 0
        n = len(self._contactos_filtrados())
        return min(n, tope) if tope else n

    def _resumen(self):
        if not hasattr(self, "lbl_resumen"):
            return
        n = self._cantidad()
        _, d, h = self._elegidos()
        usos = f"Se usarán los mensajes del {d} al {h} " + ("repartidos uno tras otro." if self.v_orden.get() == "rotar" else "repartidos al azar.")
        if n is None:
            self.lbl_resumen.config(text=f"Se enviarán los mensajes a las personas del archivo elegido por {self.nombre_canal}.\n{usos}")
            return
        try:
            pausa = (float(self.v_min.get() or 0) + float(self.v_max.get() or 0)) / 2
        except ValueError:
            pausa = 30
        minutos = int(n * (pausa + 4) / 60)
        tiempo = f"unos {minutos} minutos" if minutos >= 1 else "menos de un minuto"
        if not n:
            self.lbl_resumen.config(text="No hay a quién escribirle con esa selección.")
        else:
            donde = "tus celulares" if self.por_celular else "Telegram"
            self.lbl_resumen.config(text=f"Se enviarán {n} mensajes por {donde}, con una pausa entre cada uno (tardará {tiempo}).\n{usos}")

    def elegir_archivo(self):
        if self.archivo_alterno:
            self.archivo_alterno = None
            self._actualizar_conteo()
            return
        p = filedialog.askopenfilename(parent=self.parent, filetypes=[("Base", "*.xlsx *.xlsm *.csv"), ("Todos", "*.*")])
        if p:
            self.archivo_alterno = p
            self._actualizar_conteo()
            self._linea(f"Se usará el archivo «{os.path.basename(p)}». Para volver a la lista cargada, vuelve a tocar el botón.", "suave")

    def _preparar_csv(self, n):
        carpeta = os.path.join(self.dir, "registros")
        os.makedirs(carpeta, exist_ok=True)
        ruta = os.path.join(carpeta, f"base_envio_{self.canal}.csv")
        if self.archivo_alterno:
            if self.archivo_alterno.lower().endswith(".csv"):
                with open(self.archivo_alterno, encoding="utf-8-sig", newline="") as f:
                    filas = list(csv.reader(f))
            else:
                import openpyxl
                ws = openpyxl.load_workbook(self.archivo_alterno, read_only=True, data_only=True).active
                filas = [["" if v is None else str(v) for v in r] for r in ws.iter_rows(values_only=True)]
            cab, datos = (filas[0], filas[1:]) if filas else ([], [])
        else:
            cab = ["nombre", "telefono", "deuda", "dias", "pedido", "producto", "link_total", "link_abono"]
            datos = []
            for c in self._contactos_filtrados():
                ex = {k.lower().replace("í", "i").replace(" ", "_"): v for k, v in (c.get("extra") or {}).items()}
                datos.append([c["name"], c["number"], ex.get("monto") or ex.get("deuda") or "",
                              ex.get("dias_vencimiento") or ex.get("dias_de_vencimiento") or "",
                              ex.get("id_pedido") or ex.get("id_de_pedido") or "",
                              ex.get("producto") or "",
                              ex.get("link_total") or "", ex.get("link_abono") or ""])
        if n:
            datos = datos[:n]
        if not datos:
            return None, 0
        with open(ruta, "w", encoding="utf-8-sig", newline="") as f:
            w = csv.writer(f)
            w.writerow(cab)
            w.writerows(datos)
        return ruta, len(datos)

    # ------------------------------------------------------------------ ejecución
    def _aplicar_a_enviador(self):
        """Escribe en la configuración del enviador los mensajes elegidos (del N al M) y las opciones."""
        elegidos, _, _ = self._elegidos()
        elegidos = [m.strip() for m in elegidos if m.strip()]
        if not elegidos:
            messagebox.showwarning("Mensajes", "Los mensajes elegidos están vacíos.", parent=self.parent)
            return False
        cfg = self._leer_cfg()
        mn, mx = self._num(self.v_min, 20), self._num(self.v_max, 60)
        cfg.update(templates=elegidos, orden=self.v_orden.get(), pause_min=mn, pause_max=max(mn, mx),
                   daily_limit=self._int(self.v_lim, 40))
        self._guardar_cfg(cfg)
        self._guardar_msgs()
        return True

    def _ejecutando(self):
        return self.proc is not None and self.proc.poll() is None

    def _lanzar(self, args):
        _, script, py = self._rutas()
        extra = ["--canal", self.canal_wabot] if (self.por_celular and args and args[0] in ("send", "preview")) else []
        cmd = [py, "-u", script] + args + extra
        entorno = dict(os.environ, PYTHONIOENCODING="utf-8")

        def hilo():
            try:
                self.proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
                                             encoding="utf-8", errors="replace", creationflags=NO_WINDOW, env=entorno)
                for linea in self.proc.stdout:
                    linea = linea.rstrip()
                    if linea:
                        self.app.q.put(lambda l=linea: self._interpretar(l))
                rc = self.proc.wait()
            except Exception as e:
                rc = 1
                self.app.q.put(lambda e=e: self._linea(f"No se pudo iniciar el envío: {e}", "mal"))
            self.app.q.put(lambda: self._fin(rc))
        threading.Thread(target=hilo, daemon=True).start()

    def _interpretar(self, l):
        """Convierte la salida técnica de los enviadores en frases sencillas."""
        m = re.match(r"PROGRESO (\d+) (\d+)", l)
        if m:
            h, t = int(m.group(1)), int(m.group(2))
            self.barra["value"] = h / t * 100 if t else 0
            self.lbl_avance.config(text=f"Enviando… {h} de {t}", fg=self.c["text"])
            return
        m = re.match(r"RESULTADO (\S+) (\S+)", l) or re.match(r"\[(.+?)\] (\S+) -> (\S+)", l)
        if m:
            estado = m.group(m.lastindex)
            ultimos = l.split()[1] if l.startswith("RESULTADO") else m.group(2)
            txt, cat = ESTADOS.get(estado, (estado, "mal"))
            self.cuenta[cat] = self.cuenta.get(cat, 0) + 1
            for k in ("ok", "sin", "mal"):
                self.lbl_cont[k].config(text=str(self.cuenta.get(k, 0)))
            self._linea(f"Número que termina en {ultimos}: {txt}", {"ok": "ok", "sin": "aviso", "mal": "mal", "ya": "suave"}[cat])
            return
        if l.startswith("ERROR"):
            self._linea(l.replace("ERROR: ", ""), "mal")
        elif l.startswith("AVISO"):
            self._linea(l.replace("AVISO: ", ""), "aviso")
        elif "Traceback" in l:
            self._linea("Ocurrió un error inesperado (los detalles están en el registro).", "mal")
        elif l.strip().startswith("...") or l.startswith("=="):
            self._linea(l.strip(), "suave")

    def _fin(self, rc):
        self.btn_enviar.config(state="normal")
        self.btn_parar.config(state="disabled")
        c = self.cuenta
        if c["ok"] or c["sin"] or c["mal"]:
            self.lbl_avance.config(text=f"Terminado: {c['ok']} enviados, {c['sin']} sin la app, {c['mal']} con error.",
                                   fg=self.c["ok"] if not c["mal"] else self.c["warn"])

    def _bloquear(self):
        self.btn_enviar.config(state="disabled")
        self.btn_parar.config(state="normal")
        self.cuenta = {"ok": 0, "sin": 0, "mal": 0, "ya": 0}
        for k in ("ok", "sin", "mal"):
            self.lbl_cont[k].config(text="0")
        self.barra["value"] = 0

    def detener(self):
        if self._ejecutando():
            self.proc.terminate()
            self._linea("Envío detenido.", "aviso")

    def vista_previa(self):
        if not self._aplicar_a_enviador():
            return
        ruta, n = self._preparar_csv(6)
        if not ruta:
            messagebox.showinfo("Ver cómo quedan", "No hay a quién escribirle con esa selección.", parent=self.parent)
            return
        self._linea("Así quedarían los primeros mensajes:", "suave")
        self._lanzar(["preview", ruta])

    def enviar(self):
        if self._ejecutando() or not self._aplicar_a_enviador():
            return
        if self.por_celular and "falta" in self.lbl_estado.cget("text").lower():
            messagebox.showinfo(self.nombre_canal, "Primero conecta un celular con el botón «＋ Conectar un celular».", parent=self.parent)
            return
        ruta, cant = self._preparar_csv(self._int(self.v_n, 0))
        if not ruta:
            messagebox.showinfo("Enviar", "No hay a quién escribirle con esa selección.", parent=self.parent)
            return
        _, d, h = self._elegidos()
        if not messagebox.askyesno("Enviar", f"Voy a escribirle a {cant} personas por {self.nombre_canal}, "
                                              f"usando los mensajes del {d} al {h}.\n\n¿Empiezo?", parent=self.parent):
            return
        self._bloquear()
        self.lbl_avance.config(text="Empezando…", fg=self.c["text"])
        self._linea(f"Empiezo a enviar a {cant} personas por {self.nombre_canal}.", "suave")
        self._lanzar(["enviar" if self.canal == "telegram" else "send", ruta])

    def enviar_prueba(self):
        if self._ejecutando() or not self._aplicar_a_enviador():
            return
        if self.canal == "telegram":
            destino = simpledialog.askstring("Mandar una prueba", "¿A qué chat de Telegram le mando una prueba?\n(escribe su nombre tal como aparece)",
                                             parent=self.parent, initialvalue=self.v_prueba.get())
            if not destino:
                return
            self.v_prueba.set(destino.strip())
            self._guardar_msgs()
            self._bloquear()
            self._linea(f"Mando una prueba al chat «{destino.strip()}».", "suave")
            self._lanzar(["probar", "--chat", destino.strip(), "--texto", "Prueba de AutoDial PRO"])
        else:
            destino = simpledialog.askstring("Mandar una prueba", "¿A qué número le mando una prueba?\n(con código de país, por ejemplo 52…)",
                                             parent=self.parent, initialvalue=self.v_prueba.get())
            num = re.sub(r"\D", "", destino or "")
            if len(num) < 8:
                return
            self.v_prueba.set(num)
            self._guardar_msgs()
            ruta = os.path.join(self.dir, "registros", "base_envio_prueba.csv")
            os.makedirs(os.path.dirname(ruta), exist_ok=True)
            with open(ruta, "w", encoding="utf-8-sig", newline="") as f:
                w = csv.writer(f)
                w.writerow(["nombre", "telefono", "deuda", "dias", "pedido"])
                w.writerow(["Prueba", num, "$0", "0", "0"])
            self._bloquear()
            self._linea(f"Mando una prueba al número que termina en {num[-4:]}.", "suave")
            self._lanzar(["send", ruta])


class _AsistenteCelular:
    """Conectar un celular en tres pasos: solo se escribe el código de 6 dígitos; la dirección se detecta sola."""

    def __init__(self, tab):
        self.tab, self.c = tab, tab.c
        c = self.c
        self.win = tk.Toplevel(tab.parent)
        self.win.title("Conectar un celular")
        self.win.configure(bg=c["panel2"])
        self.win.geometry("560x580")
        self.win.transient(tab.parent.winfo_toplevel())
        self.win.grab_set()
        tk.Label(self.win, text="Conectar un celular", bg=c["panel2"], fg=c["text"], font=("Segoe UI", 16, "bold")).pack(anchor="w", padx=24, pady=(20, 4))
        tk.Label(self.win, text="Hazlo una vez por cada celular. El celular y esta PC deben estar en el mismo Wi-Fi.",
                 bg=c["panel2"], fg=c["muted"], font=("Segoe UI", 10), wraplength=500, justify="left").pack(anchor="w", padx=24)
        pasos = [
            ("1", "En el celular: Ajustes → Opciones de desarrollador → activa «Depuración inalámbrica».\n"
                  "(Si no ves «Opciones de desarrollador»: Ajustes → Acerca del teléfono → toca 7 veces «Número de compilación».)"),
            ("2", "Dentro de «Depuración inalámbrica» toca «Vincular dispositivo con código de vinculación»."),
            ("3", "Escribe aquí el código de 6 números que te muestra el celular:")]
        for n, txt in pasos:
            fila = tk.Frame(self.win, bg=c["panel2"])
            fila.pack(fill="x", padx=24, pady=(14, 0))
            tk.Label(fila, text=n, bg=c["acc"], fg=c["bg"], font=("Segoe UI", 11, "bold"), width=3).pack(side="left", anchor="n")
            tk.Label(fila, text=txt, bg=c["panel2"], fg=c["text"], font=("Segoe UI", 11), wraplength=440, justify="left").pack(side="left", padx=10)
        self.v_cod = tk.StringVar()
        self.ent = ttk.Entry(self.win, textvariable=self.v_cod, font=("Consolas", 20), width=8, justify="center")
        self.ent.pack(pady=(12, 6))
        self.ent.focus_set()
        self.lbl = tk.Label(self.win, text="Buscando tu celular…", bg=c["panel2"], fg=c["muted"], font=("Segoe UI", 11),
                            wraplength=500, justify="center")
        self.lbl.pack(pady=(4, 8))
        self.btn = ttk.Button(self.win, text="Conectar", style="Go.Big.TButton", command=self.conectar, state="disabled")
        self.btn.pack(fill="x", padx=24, pady=(4, 0))
        ttk.Button(self.win, text="Cerrar", command=self.win.destroy).pack(pady=10)
        self.par = None
        self.ocupado = False
        self.v_cod.trace_add("write", lambda *a: self._habilitar())
        self._buscar()

    @staticmethod
    def _servicios():
        out = _adb("mdns", "services", timeout=15)
        pair, conn = [], []
        for l in out.splitlines():
            m = re.search(r"(\S+)\s+_adb-tls-(pairing|connect)\._tcp\.?\s+(\S+:\d+)", l)
            if m:
                (pair if m.group(2) == "pairing" else conn).append(m.group(3))
        return pair, conn

    def _habilitar(self):
        ok = self.par and len(re.sub(r"\D", "", self.v_cod.get())) == 6 and not self.ocupado
        self.btn.config(state="normal" if ok else "disabled")

    def _buscar(self):
        if not self.win.winfo_exists() or self.ocupado:
            return

        def hilo():
            pair, _ = self._servicios()
            self.tab.app.q.put(lambda: self._mostrar(pair))
        threading.Thread(target=hilo, daemon=True).start()

    def _mostrar(self, pair):
        if not self.win.winfo_exists():
            return
        self.par = pair[0] if pair else None
        if self.par:
            self.lbl.config(text=f"✔ Encontré tu celular ({self.par.split(':')[0]}). Escribe el código y toca Conectar.", fg=self.c["ok"])
        else:
            self.lbl.config(text="Buscando tu celular… (deja abierta la pantalla del paso 2 en el celular)", fg=self.c["muted"])
        self._habilitar()
        self.win.after(2500, self._buscar)

    def conectar(self):
        cod = re.sub(r"\D", "", self.v_cod.get())
        self.ocupado = True
        self.btn.config(state="disabled")
        self.lbl.config(text="Conectando…", fg=self.c["text"])

        def hilo():
            out = _adb("pair", self.par, cod, timeout=40)
            if "successfully" not in out.lower():
                self.tab.app.q.put(lambda: self._error("No se pudo vincular. Revisa que el código sea el que muestra el celular ahora "
                                                       "(cambia cada vez) y vuelve a intentarlo."))
                return
            direccion = None
            for _ in range(12):                                    # espera a que el celular anuncie su puerto de conexión
                time.sleep(1)
                _, conn = self._servicios()
                if conn:
                    direccion = conn[0]
                    break
            if not direccion:
                self.tab.app.q.put(lambda: self._error("El celular se vinculó, pero no logré conectarlo. Cierra y abre «Depuración inalámbrica» "
                                                       "en el celular y toca «Actualizar»."))
                return
            out = _adb("connect", direccion, timeout=30)
            if "connected" in out.lower():
                modelo = _adb("-s", direccion, "shell", "getprop", "ro.product.model").strip() or direccion
                cfg = self.tab._leer_cfg("whatsapp")
                cfg.setdefault("dispositivos", {})[modelo] = direccion
                self.tab._guardar_cfg(cfg, "whatsapp")
                self.tab.app.q.put(lambda: self._listo(modelo))
            else:
                self.tab.app.q.put(lambda: self._error("No logré conectar el celular. " + out[:120]))
        threading.Thread(target=hilo, daemon=True).start()

    def _error(self, txt):
        self.ocupado = False
        self.lbl.config(text="✖ " + txt, fg=self.c["bad"])
        self._habilitar()

    def _listo(self, modelo):
        self.lbl.config(text=f"✔ ¡Listo! {modelo} quedó conectado.", fg=self.c["ok"])
        self.tab.refrescar_celulares()
        self.win.after(1500, self.win.destroy)
