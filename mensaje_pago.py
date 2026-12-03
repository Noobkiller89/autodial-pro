"""Ventana "Link de pago": arma el mensaje de pago del cliente actual con TU plantilla y lo copia o lo envía.

- La plantilla la escribes tú (se guarda en pago.json). Etiquetas disponibles:
  {nombre} {NOMBRE} {primer_nombre} {monto} {monto_mxn} {abono_mxn} {link_total} {link_abono}
  {codigo_total} {codigo_abono}
  {hora_limite} {pedido} {retraso} {fecha}  y opciones al azar {Hola|Buenas}.
- Los códigos de pago (total y abono) se pegan: el botón "Pegar" toma los dígitos del portapapeles.
- "Enviar por Telegram" usa telegram_web.py (pestaña de Telegram Web del Chrome (CDP)).
- Cada mensaje copiado o enviado queda en registros\\pagos.csv.
"""
import csv, datetime, json, os, random, re, subprocess, sys, threading
import tkinter as tk
from tkinter import ttk, messagebox

ETIQUETAS = ["nombre", "NOMBRE", "primer_nombre", "monto_mxn", "abono_mxn", "link_total", "link_abono",
             "codigo_total", "codigo_abono", "hora_limite", "pedido", "retraso", "fecha"]

PLANTILLA_INICIAL = (
    "NOMBRE CLIENTE: {NOMBRE}\n\n"
    "Pago total: {monto_mxn}\n"
    "Código de pago OXXO: {codigo_total}\n\n"
    "Abono: {abono_mxn}\n"
    "Código de pago OXXO: {codigo_abono}\n\n"
    "Fecha límite: hoy antes de las {hora_limite}"
)
CFG_INICIAL = {"plantilla": PLANTILLA_INICIAL, "hora_limite": "8:00 a.m.", "porcentaje_abono": 50}


def _cfg_path(app_dir):
    return os.path.join(app_dir, "pago.json")


def leer_cfg(app_dir):
    cfg = dict(CFG_INICIAL)
    try:
        cfg.update(json.load(open(_cfg_path(app_dir), encoding="utf-8")))
    except (OSError, ValueError):
        pass
    return cfg


def guardar_cfg(app_dir, cfg):
    with open(_cfg_path(app_dir), "w", encoding="utf-8") as f:
        json.dump(cfg, f, indent=2, ensure_ascii=False)


def monto_num(v):
    """'19.000' (punto de miles de la consola), '19,000', '$4,000.50' -> float o None."""
    t = re.sub(r"[^\d.,]", "", str(v or ""))
    if not t:
        return None
    if re.fullmatch(r"\d{1,3}(\.\d{3})+", t):
        t = t.replace(".", "")
    t = t.replace(",", "")
    try:
        return float(t)
    except ValueError:
        return None


def mxn(x):
    if x is None:
        return ""
    return (f"{x:,.0f}" if abs(x - round(x)) < 0.005 else f"{x:,.2f}") + " MXN"


def _titulo(t):
    chicas = {"de", "del", "la", "las", "los", "y", "e"}
    return " ".join(w.lower() if (i and w.lower() in chicas) else w.capitalize()
                    for i, w in enumerate(str(t or "").split()))


def datos_contacto(c, cfg, cod_total="", cod_abono=""):
    ex = {re.sub(r"[^a-z0-9]+", "_", k.lower().replace("í", "i")): v for k, v in (c.get("extra") or {}).items()}
    nombre = str(c.get("name", "")).strip()
    total = monto_num(ex.get("monto") or ex.get("deuda") or ex.get("monto_pendiente"))
    pct = float(cfg.get("porcentaje_abono") or 50)
    dias = str(ex.get("dias_vencimiento") or ex.get("dias_de_vencimiento") or ex.get("dias") or "").strip()
    return {
        "nombre": _titulo(nombre), "NOMBRE": nombre.upper(),
        "primer_nombre": _titulo(nombre.split()[0]) if nombre else "",
        "monto": mxn(total).replace(" MXN", ""), "monto_mxn": mxn(total),
        "abono_mxn": mxn(None if total is None else total * pct / 100),
        "codigo_total": cod_total, "codigo_abono": cod_abono,
        "hora_limite": cfg.get("hora_limite", ""),
        "pedido": str(ex.get("id_pedido") or ex.get("id_de_pedido") or ex.get("pedido") or ""),
        "retraso": (f"{dias} día{'s' if dias != '1' else ''}" if dias else ""),
        "fecha": datetime.date.today().strftime("%d/%m/%Y"),
        "link_total": str(ex.get("link_total") or ""), "link_abono": str(ex.get("link_abono") or ""),
    }


def render(plantilla, datos):
    def sub(m):
        inner = m.group(1)
        if "|" in inner:
            return random.choice(inner.split("|"))
        return str(datos.get(inner, m.group(0)))
    return re.sub(r"\{([^{}\n]+)\}", sub, plantilla).strip()


class VentanaPago:
    def __init__(self, app, contacto):
        self.app, self.c = app, contacto
        self.dir = app_dir = app.APP_DIR
        self.cfg = leer_cfg(app_dir)
        C = app.COLORS
        w = self.win = tk.Toplevel(app.root)
        w.title(f"Link de pago — {contacto.get('name', '')}")
        w.configure(bg=C["bg"])
        w.geometry("900x640")
        w.transient(app.root)

        top = ttk.Frame(w, style="Panel.TFrame", padding=10)
        top.pack(fill="x")
        d = datos_contacto(contacto, self.cfg)
        tk.Label(top, text=d["NOMBRE"] or "(sin nombre)", bg=C["panel"], fg=C["text"],
                 font=("Segoe UI", 14, "bold"), anchor="w").pack(fill="x")
        tk.Label(top, text=f"{contacto.get('number', '')}   ·   Total {d['monto_mxn'] or '—'}   ·   "
                           f"Abono {d['abono_mxn'] or '—'}", bg=C["panel"], fg=C["muted"],
                 font=("Segoe UI", 10), anchor="w").pack(fill="x")

        body = ttk.Frame(w, style="Panel.TFrame", padding=10)
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=1)
        body.columnconfigure(1, weight=1)
        body.rowconfigure(1, weight=1)

        # ---- izquierda: códigos + plantilla ----
        izq = ttk.Frame(body, style="Panel.TFrame")
        izq.grid(row=0, column=0, rowspan=2, sticky="nsew", padx=(0, 8))
        self.v_total, self.v_abono = tk.StringVar(), tk.StringVar()
        self.v_hora = tk.StringVar(value=self.cfg.get("hora_limite", ""))
        self.v_pct = tk.StringVar(value=str(self.cfg.get("porcentaje_abono", 50)))
        for txt, var in (("Código pago total", self.v_total), ("Código abono", self.v_abono)):
            fila = ttk.Frame(izq, style="Panel.TFrame")
            fila.pack(fill="x", pady=2)
            ttk.Label(fila, text=txt, width=18, style="Muted.TLabel").pack(side="left")
            ttk.Entry(fila, textvariable=var, width=26).pack(side="left", fill="x", expand=True)
            ttk.Button(fila, text="Pegar", command=lambda v=var: self._pegar(v)).pack(side="left", padx=(4, 0))
        fila = ttk.Frame(izq, style="Panel.TFrame")
        fila.pack(fill="x", pady=2)
        ttk.Label(fila, text="Hora límite", width=18, style="Muted.TLabel").pack(side="left")
        ttk.Entry(fila, textvariable=self.v_hora, width=12).pack(side="left")
        ttk.Label(fila, text="  Abono %", style="Muted.TLabel").pack(side="left")
        ttk.Entry(fila, textvariable=self.v_pct, width=5).pack(side="left")

        ttk.Label(izq, text="Tu plantilla (se guarda para todos):", style="Muted.TLabel").pack(anchor="w", pady=(8, 2))
        tags = ttk.Frame(izq, style="Panel.TFrame")
        tags.pack(fill="x")
        for i, t in enumerate(ETIQUETAS):
            ttk.Button(tags, text=t, command=lambda t=t: self._insertar(t)).grid(row=i // 4, column=i % 4,
                                                                                 sticky="ew", padx=1, pady=1)
        self.txt = tk.Text(izq, height=14, wrap="word", bg=C["panel2"], fg=C["text"], insertbackground=C["text"],
                           font=("Segoe UI", 10), relief="flat")
        self.txt.pack(fill="both", expand=True, pady=(4, 0))
        self.txt.insert("1.0", self.cfg.get("plantilla", PLANTILLA_INICIAL))

        # ---- derecha: vista previa ----
        ttk.Label(body, text="Así le llega:", style="Muted.TLabel").grid(row=0, column=1, sticky="w")
        self.prev = tk.Text(body, wrap="word", bg=C["panel2"], fg=C["text"], font=("Segoe UI", 10), relief="flat",
                            state="disabled")
        self.prev.grid(row=1, column=1, sticky="nsew")

        pie = ttk.Frame(w, style="Panel.TFrame", padding=10)
        pie.pack(fill="x")
        ttk.Button(pie, text="Guardar plantilla", command=self.guardar).pack(side="left")
        ttk.Button(pie, text="📋  Copiar mensaje", command=self.copiar).pack(side="left", padx=6)
        self.btn_tg = ttk.Button(pie, text="✈  Enviar por Telegram", style="Go.TButton", command=self.enviar_tg)
        self.btn_tg.pack(side="left", padx=6)
        self.lbl = ttk.Label(pie, text="", style="Muted.TLabel")
        self.lbl.pack(side="left", padx=8)
        ttk.Button(pie, text="Cerrar", command=w.destroy).pack(side="right")

        for v in (self.v_total, self.v_abono, self.v_hora, self.v_pct):
            v.trace_add("write", lambda *a: self._vista())
        self.txt.bind("<<Modified>>", self._modificado)
        self._vista()

    # ---------------------------------------------------------------
    def _pegar(self, var):
        try:
            t = self.win.clipboard_get()
        except tk.TclError:
            t = ""
        nums = re.findall(r"\d[\d \-]{9,30}\d", t)
        var.set(re.sub(r"\D", "", nums[0]) if nums else t.strip())

    def _insertar(self, tag):
        self.txt.insert("insert", "{" + tag + "}")
        self.txt.focus_set()

    def _modificado(self, _e=None):
        if self.txt.edit_modified():
            self.txt.edit_modified(False)
            self._vista()

    def _cfg_actual(self):
        cfg = dict(self.cfg)
        cfg["plantilla"] = self.txt.get("1.0", "end-1c")
        cfg["hora_limite"] = self.v_hora.get().strip()
        try:
            cfg["porcentaje_abono"] = float(self.v_pct.get().replace(",", "."))
        except ValueError:
            pass
        return cfg

    def mensaje(self):
        cfg = self._cfg_actual()
        d = datos_contacto(self.c, cfg, self.v_total.get().strip(), self.v_abono.get().strip())
        return render(cfg["plantilla"], d)

    def _vista(self):
        self.prev.configure(state="normal")
        self.prev.delete("1.0", "end")
        self.prev.insert("1.0", self.mensaje())
        self.prev.configure(state="disabled")

    def guardar(self):
        self.cfg = self._cfg_actual()
        guardar_cfg(self.dir, self.cfg)
        self.lbl.configure(text="Plantilla guardada.")

    def _faltan(self):
        plant = self.txt.get("1.0", "end-1c")
        falta = [n for t, n in (("codigo_total", "código total"), ("codigo_abono", "código de abono"))
                 if "{" + t + "}" in plant and not (self.v_total if t == "codigo_total" else self.v_abono).get().strip()]
        if falta:
            return not messagebox.askyesno("Faltan códigos", f"Falta el {' y el '.join(falta)}. ¿Seguir igual?",
                                           parent=self.win)
        return False

    def _registrar(self, via, estado, texto):
        carpeta = os.path.join(self.dir, "registros")
        os.makedirs(carpeta, exist_ok=True)
        ruta = os.path.join(carpeta, "pagos.csv")
        nuevo = not os.path.isfile(ruta)
        with open(ruta, "a", encoding="utf-8-sig", newline="") as f:
            wr = csv.writer(f)
            if nuevo:
                wr.writerow(["fecha_hora", "numero", "nombre", "codigo_total", "codigo_abono", "via", "estado", "mensaje"])
            wr.writerow([datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), self.c.get("number", ""),
                         self.c.get("name", ""), self.v_total.get().strip(), self.v_abono.get().strip(), via, estado,
                         texto])

    def copiar(self):
        if self._faltan():
            return
        texto = self.mensaje()
        self.win.clipboard_clear()
        self.win.clipboard_append(texto)
        self._registrar("copiado", "copiado", texto)
        self.lbl.configure(text="Mensaje copiado. Pégalo en el chat.")

    def enviar_tg(self):
        if self._faltan():
            return
        texto = self.mensaje()
        numero = re.sub(r"\D", "", self.c.get("number", ""))
        if not messagebox.askyesno("Enviar por Telegram", f"¿Enviar este mensaje a {numero} por Telegram?",
                                   parent=self.win):
            return
        self.btn_tg.configure(state="disabled")
        self.lbl.configure(text="Enviando por Telegram…")
        py = self.app.cfg.get("py_extrae") or sys.executable
        script = os.path.join(self.dir, "telegram_web.py")

        def hilo():
            try:
                p = subprocess.run([py, script, "uno", numero, "--texto", texto, "--nombre", self.c.get("name", "")], capture_output=True, text=True,
                                   encoding="utf-8", errors="replace", timeout=90,
                                   creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
                salida = (p.stdout + p.stderr).strip().splitlines()
                linea = next((l for l in reversed(salida) if l.startswith(("RESULTADO", "ERROR"))),
                             salida[-1] if salida else "sin respuesta")
            except Exception as e:  # noqa: BLE001
                linea = f"ERROR: {e}"
            estado = linea.split()[-1] if linea.startswith("RESULTADO") else linea
            self._registrar("telegram", estado, texto)
            textos = {"enviado": "✔ Enviado por Telegram.", "sin_telegram": "Ese número no tiene Telegram."}
            self.win.after(0, lambda: (self.btn_tg.configure(state="normal"),
                                       self.lbl.configure(text=textos.get(estado, estado))))

        threading.Thread(target=hilo, daemon=True).start()
