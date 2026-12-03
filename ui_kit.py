"""Componentes de interfaz de AutoDial PRO — misma familia que la app del celular (Companion bot).

Fuente de verdad: D:\\Companion bot\\mobile\\ESTILO.md (Material 3, tema oscuro): neutros #141218 / #211F26 / #2B2930,
acento turquesa #5EEAD4 (texto encima #003731), botones en pastilla completa, tarjetas de radio 18 sin borde,
campos de radio 24–28, etiquetas de estado en pastilla con el color al 20 %, burbujas de radio 20.
Todo se dibuja en Canvas de Tk y mantiene la API de ttk que usa la app (config(state=, text=), ["value"], …).
"""
import tkinter as tk
from tkinter import font as tkfont

P = dict(
    # Tema claro de la app del celular (D:\Companion bot\mobile\ESTILO.md)
    bg="#FEF7FF", card="#F3EDF7", elev="#ECE6F0", linea="#CAC4D0", linea2="#E0D9E6",
    texto="#1D1B20", suave="#49454F", tenue="#7A757F",
    prim="#0F766E", prim_h="#115E59", prim_t="#FFFFFF", prim_c="#CCE9E5",
    bot="#6D28D9", bot_b="#7C3AED", yo="#0284C7", neutro="#64748B",
    ok="#16A34A", ok_t="#15803D", warn="#CA8A04", warn_t="#A16207", warn_b="#D97706", warn_bg="#F59E0B",
    mal="#DC2626", mal_h="#B91C1C", mal_t="#B91C1C",
    llamada="#0B1F1D", llamada_t="#B7C7C5", llamada_a="#5EEAD4",
    off="#E6E0EA", off_t="#A39DA9",
)
SEMI, NORMAL, MONO = "Segoe UI Semibold", "Segoe UI", "Consolas"


def fuente(tam=10, negrita=False, mono=False):
    return (MONO if mono else (SEMI if negrita else NORMAL), tam)


def mezcla(c1, c2, a):
    """Mezcla c1 sobre c2 con opacidad a (0..1): el «color al 20 %» de la ficha."""
    p1 = [int(c1[i:i + 2], 16) for i in (1, 3, 5)]
    p2 = [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
    return "#%02x%02x%02x" % tuple(round(x * a + y * (1 - a)) for x, y in zip(p1, p2))


def rr(cv, x1, y1, x2, y2, r, **kw):
    """Rectángulo con las cuatro esquinas redondeadas."""
    return rr4(cv, x1, y1, x2, y2, r, r, r, r, **kw)


def rr4(cv, x1, y1, x2, y2, tl, tr, br, bl, **kw):
    """Rectángulo con radio distinto por esquina (burbujas de chat)."""
    m = (x2 - x1) / 2
    n = (y2 - y1) / 2
    tl, tr, br, bl = (max(0, min(v, m, n)) for v in (tl, tr, br, bl))
    pts = [x1 + tl, y1, x2 - tr, y1, x2, y1, x2, y1 + tr, x2, y2 - br, x2, y2, x2 - br, y2, x1 + bl, y2, x1, y2,
           x1, y2 - bl, x1, y1 + tl, x1, y1]
    return cv.create_polygon(pts, smooth=True, splinesteps=16, **kw)


def _bg(parent, defecto=None):
    try:
        return parent.cget("bg")
    except Exception:
        return defecto or P["card"]


# ----------------------------------------------------------------------------------------------- botón
def _estilos():
    return {
        "primario": dict(fondo=P["prim"], hover=P["prim_h"], texto=P["prim_t"], borde=None),
        "exito": dict(fondo=P["ok"], hover="#15803D", texto="#FFFFFF", borde=None),
        "peligro": dict(fondo=P["mal"], hover=P["mal_h"], texto="#FFFFFF", borde=None),
        "sec": dict(fondo=P["elev"], hover="#E0D9E6", texto=P["texto"], borde=None),
        "contorno": dict(fondo=None, hover=mezcla(P["prim"], P["card"], .10), texto=P["prim"], borde=P["linea"]),
        "contorno_rojo": dict(fondo=None, hover=mezcla(P["mal"], P["card"], .10), texto=P["mal_t"], borde=mezcla(P["mal"], P["card"], .40)),
        "suave": dict(fondo=None, hover=mezcla(P["prim"], P["card"], .10), texto=P["prim"], borde=None),
    }


ESTILOS = _estilos()


class Boton(tk.Canvas):
    """Botón en pastilla completa (radio = mitad del alto)."""

    def __init__(self, parent, text="", command=None, estilo="sec", alto=44, padx=22, ancho=None,
                 fuente_=None, state="normal", bg=None, **kw):
        super().__init__(parent, height=alto, highlightthickness=0, bd=0, bg=bg or _bg(parent), cursor="hand2", **kw)
        self._text, self._cmd, self._estilo = text, command, estilo
        self._estado, self._hover, self._press = state, False, False
        self._fuente = fuente_ or fuente(11 if alto >= 50 else 10, True)
        w = ancho or (tkfont.Font(font=self._fuente).measure(text) + 2 * padx)
        self.configure(width=w)
        self.bind("<Configure>", lambda e: self._dibujar())
        self.bind("<Enter>", lambda e: self._set(hover=True))
        self.bind("<Leave>", lambda e: self._set(hover=False, press=False))
        self.bind("<ButtonPress-1>", lambda e: self._set(press=True))
        self.bind("<ButtonRelease-1>", self._soltar)

    def _set(self, hover=None, press=None):
        if hover is not None:
            self._hover = hover
        if press is not None:
            self._press = press
        self._dibujar()

    def _soltar(self, e):
        dentro = 0 <= e.x <= self.winfo_width() and 0 <= e.y <= self.winfo_height()
        self._press = False
        self._dibujar()
        if dentro and self._estado != "disabled" and self._cmd:
            self._cmd()

    def _dibujar(self):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if w < 4 or h < 4:
            return
        e = ESTILOS.get(self._estilo, ESTILOS["sec"])
        if self._estado == "disabled":
            fondo, texto, borde = (P["off"] if e["fondo"] else None), P["off_t"], (P["linea2"] if e["borde"] else None)
        else:
            fondo = e["hover"] if ((self._hover or self._press) and (e["fondo"] or e["hover"])) else e["fondo"]
            texto, borde = e["texto"], e["borde"]
        if fondo or borde:
            rr(self, 1, 1, w - 1, h - 1, h / 2, fill=fondo or "", outline=borde or fondo or "", width=1)
        self.create_text(w / 2, h / 2 + (1 if self._press else 0), text=self._text, fill=texto, font=self._fuente)

    def config(self, **kw):
        if "text" in kw:
            self._text = kw.pop("text")
        if "state" in kw:
            self._estado = kw.pop("state")
            self.configure(cursor="arrow" if self._estado == "disabled" else "hand2")
        if "command" in kw:
            self._cmd = kw.pop("command")
        if "style" in kw:
            self._estilo = kw.pop("style")
        if "estilo" in kw:
            self._estilo = kw.pop("estilo")
        if kw:
            super().configure(**kw)
        self._dibujar()

    def cget(self, k):
        return self._text if k == "text" else (self._estado if k == "state" else super().cget(k))

    def invoke(self):
        if self._estado != "disabled" and self._cmd:
            self._cmd()


# ----------------------------------------------------------------------------------------------- píldora de estado
COLORES_ESTADO = {"ok": P["ok_t"], "mal": P["mal_t"], "aviso": P["warn_t"], "info": P["prim"], "neutro": P["suave"],
                  "bot": P["bot"], "yo": P["yo"]}
FONDOS_ESTADO = {"ok": P["ok"], "mal": P["mal"], "aviso": P["warn_bg"], "info": P["prim"], "neutro": P["neutro"],
                 "bot": P["bot"], "yo": P["yo"]}


class Pastilla(tk.Canvas):
    """Etiqueta / estado: pastilla de 26 px, color al 20 % de opacidad y texto del color pleno en negrita."""

    def __init__(self, parent, text="", kind="neutro", bg=None, fuente_=None, alto=26):
        super().__init__(parent, height=alto, highlightthickness=0, bd=0, bg=bg or _bg(parent))
        self._fuente = fuente_ or fuente(9, True)
        self._kind = kind
        self.set(text, kind)

    def set(self, text, kind=None):
        self._text = text
        if kind:
            self._kind = kind
        fondo = mezcla(FONDOS_ESTADO.get(self._kind, P["neutro"]), _bg(self.master, P["card"]), .20)
        color = COLORES_ESTADO.get(self._kind, P["suave"])
        w = tkfont.Font(font=self._fuente).measure(text) + 24
        h = int(self.cget("height"))
        self.configure(width=w)
        self.delete("all")
        rr(self, 0, 0, w, h, h / 2, fill=fondo, outline="")
        self.create_text(w / 2, h / 2, text=text, fill=color, font=self._fuente)


# ----------------------------------------------------------------------------------------------- tarjeta
class Tarjeta(tk.Frame):
    """Capa de tono más claro que el fondo, radio 18, sin borde. El contenido va en `.cuerpo`."""

    def __init__(self, parent, fondo=None, pad=18, radio=18, bg=None, relleno=False):
        super().__init__(parent, bg=bg or _bg(parent, P["bg"]))
        self._fondo, self._pad, self._radio, self._relleno = fondo or P["card"], pad, radio, relleno
        self.cv = tk.Canvas(self, bg=self.cget("bg"), highlightthickness=0, bd=0, height=60)
        self.cv.pack(fill="both", expand=True)
        self.cuerpo = tk.Frame(self.cv, bg=self._fondo)
        self.win = self.cv.create_window(pad, pad, window=self.cuerpo, anchor="nw")
        self.cuerpo.bind("<Configure>", self._ajustar)
        self.cv.bind("<Configure>", self._dibujar)
        self.bind("<Map>", lambda e: self.after_idle(self._ajustar))
        self.after(30, self._ajustar)

    def _ajustar(self, e=None):
        if self._relleno:
            return
        h = self.cuerpo.winfo_reqheight() + 2 * self._pad
        if int(self.cv.cget("height")) != h:
            self.cv.configure(height=h)

    def _dibujar(self, e=None):
        w, h = self.cv.winfo_width(), self.cv.winfo_height()
        if w < 4:
            return
        self._ajustar()
        self.cv.delete("fondo")
        rr(self.cv, 0, 0, w, h, self._radio, fill=self._fondo, outline="", tags="fondo")
        self.cv.tag_lower("fondo")
        self.cv.coords(self.win, self._pad, self._pad)
        self.cv.itemconfigure(self.win, width=max(10, w - 2 * self._pad))
        if self._relleno:
            self.cv.itemconfigure(self.win, height=max(10, h - 2 * self._pad))


# ----------------------------------------------------------------------------------------------- campo de texto
class Campo(tk.Frame):
    """Campo de texto en pastilla (radio ~ mitad del alto), sin subrayado. .var es el StringVar; .entry el Entry."""

    def __init__(self, parent, textvariable=None, ancho=None, alto=44, placeholder="", bg=None, fondo=None, justify="left",
                 fuente_=None):
        super().__init__(parent, bg=bg or _bg(parent))
        self._fondo = fondo or P["elev"]
        self._alto, self._ph = alto, placeholder
        self.cv = tk.Canvas(self, height=alto, highlightthickness=0, bd=0, bg=self.cget("bg"))
        if ancho:
            self.cv.configure(width=ancho)
            self.cv.pack()
        else:
            self.cv.pack(fill="x", expand=True)
        self.var = textvariable or tk.StringVar()
        self.entry = tk.Entry(self.cv, textvariable=self.var, bd=0, highlightthickness=0, relief="flat", bg=self._fondo,
                              fg=P["texto"], insertbackground=P["prim"], font=fuente_ or fuente(11), justify=justify,
                              disabledbackground=self._fondo, readonlybackground=self._fondo)
        self.win = self.cv.create_window(alto // 2, alto // 2, window=self.entry, anchor="w")
        self.cv.bind("<Configure>", self._dibujar)
        self.entry.bind("<FocusIn>", lambda e: self._dibujar())
        self.entry.bind("<FocusOut>", lambda e: self._dibujar())

    def _dibujar(self, e=None):
        w, h = self.cv.winfo_width(), self._alto
        if w < 4:
            return
        self.cv.delete("fondo")
        foco = self.focus_get() is self.entry
        rr(self.cv, 1, 1, w - 1, h - 1, h / 2, fill=self._fondo, outline=P["prim"] if foco else self._fondo, width=2, tags="fondo")
        self.cv.tag_lower("fondo")
        self.cv.itemconfigure(self.win, width=max(20, w - h))


# ----------------------------------------------------------------------------------------------- segmentado
class Segmentado(tk.Canvas):
    """Selector de pastilla: la opción activa va rellena con el acento (variable: StringVar)."""

    def __init__(self, parent, opciones, variable, command=None, bg=None, alto=44, fuente_=None, pad=22, ancho_min=0,
                 pista=None):
        super().__init__(parent, height=alto, highlightthickness=0, bd=0, bg=bg or _bg(parent))
        self.opciones, self.var, self._cmd, self._alto = list(opciones), variable, command, alto
        self._pista = pista or P["elev"]
        self._fuente = fuente_ or fuente(10, True)
        f = tkfont.Font(font=self._fuente)
        self._anchos = [max(ancho_min, f.measure(t) + 2 * pad) for _, t in self.opciones]
        self.configure(width=sum(self._anchos) + 8)
        self._hover = None
        self.bind("<ButtonRelease-1>", self._clic)
        self.bind("<Motion>", lambda e: self._poner_hover(self._indice(e.x)))
        self.bind("<Leave>", lambda e: self._poner_hover(None))
        self.var.trace_add("write", lambda *a: self._dibujar())
        self._dibujar()

    def _indice(self, x):
        x0 = 4
        for i, w in enumerate(self._anchos):
            if x0 <= x <= x0 + w:
                return i
            x0 += w
        return None

    def _poner_hover(self, i):
        if i != self._hover:
            self._hover = i
            self._dibujar()

    def _clic(self, e):
        i = self._indice(e.x)
        if i is not None:
            self.var.set(self.opciones[i][0])
            if self._cmd:
                self._cmd()

    def _dibujar(self):
        self.delete("all")
        h = self._alto
        rr(self, 0, 0, sum(self._anchos) + 8, h, h / 2, fill=self._pista, outline="")
        x0 = 4
        for i, ((val, txt), w) in enumerate(zip(self.opciones, self._anchos)):
            activo = self.var.get() == val
            if activo:
                rr(self, x0, 4, x0 + w, h - 4, (h - 8) / 2, fill=P["prim"], outline="")
            elif self._hover == i:
                rr(self, x0, 4, x0 + w, h - 4, (h - 8) / 2, fill=mezcla(P["prim"], self._pista, .12), outline="")
            self.create_text(x0 + w / 2, h / 2, text=txt, fill=P["prim_t"] if activo else P["suave"], font=self._fuente)
            x0 += w


# ----------------------------------------------------------------------------------------------- interruptor
class Interruptor(tk.Canvas):
    """Interruptor tipo Material 3: encendido = pista turquesa y pulgar oscuro."""

    def __init__(self, parent, variable, command=None, bg=None):
        super().__init__(parent, width=52, height=32, highlightthickness=0, bd=0, bg=bg or _bg(parent), cursor="hand2")
        self.var, self._cmd = variable, command
        self.bind("<ButtonRelease-1>", self._clic)
        self.var.trace_add("write", lambda *a: self._dibujar())
        self._dibujar()

    def _clic(self, e):
        self.var.set(not self.var.get())
        if self._cmd:
            self._cmd()

    def _dibujar(self):
        self.delete("all")
        on = bool(self.var.get())
        if on:
            rr(self, 1, 3, 51, 29, 13, fill=P["prim"], outline="")
            self.create_oval(28, 6, 48, 26, fill="#FFFFFF", outline="")
        else:
            rr(self, 1, 3, 51, 29, 13, fill=P["elev"], outline=P["tenue"], width=2)
            self.create_oval(7, 10, 21, 24, fill=P["tenue"], outline="")


# ----------------------------------------------------------------------------------------------- progreso
class BarraProgreso(tk.Canvas):
    """Barra redondeada (verde como el medidor de la app). API de ttk.Progressbar: bar['value'] = x."""

    def __init__(self, parent, maximum=100, bg=None, alto=8, color=None):
        super().__init__(parent, height=alto, highlightthickness=0, bd=0, bg=bg or _bg(parent))
        self._max, self._valor, self._color = maximum, 0.0, color or P["ok"]
        self.bind("<Configure>", lambda e: self._dibujar())

    def __setitem__(self, k, v):
        if k == "value":
            self._valor = float(v)
            self._dibujar()
        elif k == "maximum":
            self._max = float(v)

    def __getitem__(self, k):
        return self._valor if k == "value" else (self._max if k == "maximum" else super().__getitem__(k))

    def configure(self, cnf=None, **kw):
        if "value" in kw:
            self["value"] = kw.pop("value")
        if "maximum" in kw:
            self["maximum"] = kw.pop("maximum")
        if kw or cnf:
            super().configure(cnf or {}, **kw)
    config = configure

    def _dibujar(self):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if w < 6:
            return
        rr(self, 0, 0, w, h, h / 2, fill=P["elev"], outline="")
        frac = 0 if not self._max else max(0.0, min(1.0, self._valor / self._max))
        if frac > 0:
            rr(self, 0, 0, max(h, w * frac), h, h / 2, fill=self._color, outline="")


# ----------------------------------------------------------------------------------------------- banda de conexión
class Banda(tk.Frame):
    """Franja tintada como la «ConnectionBar» de la app: «● texto» con el color del estado al 15 %."""

    def __init__(self, parent, bg=None):
        super().__init__(parent, bg=bg or P["bg"])
        self.lbl = tk.Label(self, text="", font=fuente(10, True), anchor="w", padx=16, pady=7)
        self.lbl.pack(fill="x")

    def set(self, texto, kind="ok"):
        color = {"ok": P["ok_t"], "aviso": P["warn_t"], "mal": P["mal_t"], "info": P["prim"]}.get(kind, P["suave"])
        base = {"ok": P["ok"], "aviso": P["warn_b"], "mal": P["mal"], "info": P["prim"]}.get(kind, P["neutro"])
        self.lbl.config(text="● " + texto, fg=color, bg=mezcla(base, P["bg"], .14))


# ----------------------------------------------------------------------------------------------- burbujas de chat
def burbuja(parent, texto, lado="izq", color=None, hora="", quien="", ancho_max=420, bg=None):
    """Burbuja de mensaje (radio 20, esquina de quien habla casi recta). lado: 'izq' (cliente/reunión) o 'der' (yo/bot)."""
    bg = bg or _bg(parent, P["bg"])
    fila = tk.Frame(parent, bg=bg)
    color = color or (P["elev"] if lado == "izq" else P["yo"])
    texto_color = P["texto"] if lado == "izq" else "#FFFFFF"
    f = fuente(11)
    ft = tkfont.Font(font=f)
    lineas = []
    for parr in str(texto).split("\n"):
        pal, act = parr.split(" "), ""
        for p_ in pal:
            if act and ft.measure(act + " " + p_) > ancho_max:
                lineas.append(act)
                act = p_
            else:
                act = (act + " " + p_).strip()
        lineas.append(act)
    ancho = min(ancho_max, max(ft.measure(l) for l in lineas)) + 32
    alto = ft.metrics("linespace") * len(lineas) + 24
    cv = tk.Canvas(fila, width=ancho, height=alto, bg=bg, highlightthickness=0, bd=0)
    if lado == "izq":
        rr4(cv, 0, 0, ancho, alto, 20, 20, 20, 6, fill=color, outline="")
    else:
        rr4(cv, 0, 0, ancho, alto, 20, 20, 6, 20, fill=color, outline="")
    cv.create_text(16, alto / 2, text="\n".join(lineas), anchor="w", fill=texto_color, font=f)
    caja = tk.Frame(fila, bg=bg)
    if quien or hora:
        tk.Label(caja, text=("  ".join(x for x in (quien, hora) if x)), bg=bg, fg=P["tenue"], font=fuente(9)).pack(anchor="w" if lado == "izq" else "e")
    cv.pack(in_=caja, anchor="w" if lado == "izq" else "e")
    caja.pack(side="left" if lado == "izq" else "right")
    return fila


# ----------------------------------------------------------------------------------------------- pestañas
class Pestanas(tk.Frame):
    """Sustituye a ttk.Notebook: barra segmentada arriba (zona `derecha` para insignias) y páginas."""

    def __init__(self, parent, bg=None):
        super().__init__(parent, bg=bg or P["bg"])
        self.columnconfigure(0, weight=1)
        self.rowconfigure(2, weight=1)
        self.barra = tk.Frame(self, bg=self.cget("bg"))
        self.barra.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        self.derecha = tk.Frame(self.barra, bg=self.cget("bg"))
        self.derecha.pack(side="right")
        self.banda = Banda(self, bg=self.cget("bg"))
        self.banda.grid(row=1, column=0, sticky="ew", pady=(0, 10))
        self.var = tk.StringVar()
        self._paginas, self._textos = {}, []
        self.seg = None

    def add(self, frame, text=""):
        clave = str(len(self._textos))
        self._textos.append((clave, text))
        self._paginas[clave] = frame
        frame.grid(row=2, column=0, sticky="nsew")
        frame.grid_remove()
        if self.seg is not None:
            self.seg.destroy()
        self.seg = Segmentado(self.barra, self._textos, self.var, command=self._cambio, bg=self.cget("bg"), alto=46, pad=24)
        self.seg.pack(side="left")
        if not self.var.get():
            self.var.set(clave)
            self._mostrar(clave)

    def _mostrar(self, clave):
        for k, fr in self._paginas.items():
            if k == clave:
                fr.grid()
                fr.tkraise()
            else:
                fr.grid_remove()

    def _cambio(self):
        self._mostrar(self.var.get())
        self.event_generate("<<NotebookTabChanged>>")

    def select(self, frame):
        for k, fr in self._paginas.items():
            if fr is frame:
                self.var.set(k)
                self._cambio()
