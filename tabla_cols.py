"""Manejo de columnas de la tabla de AutoDial PRO.

- Arrastra un encabezado sobre otro para reordenar (un clic sigue ordenando).
- Clic derecho en un encabezado: ocultar, ordenar, abrir «Columnas…» o restablecer.
- «Columnas…»: mostrar/ocultar, subir/bajar y vistas rápidas (Compacta, Llamadas, Cobranza, Referencias, Todo).
- Clic derecho en una fila: copiar número, nombre, referencias o la fila completa.
- Se recuerda el orden, lo oculto y los anchos entre sesiones.
"""
import tkinter as tk
from tkinter import ttk

VISTAS = {
    "Compacta": ["n", "nombre", "numero", "estado", "deuda"],
    "Llamadas": ["n", "nombre", "numero", "estado", "deuda", "dias", "timbre", "hablado", "hora"],
    "Cobranza": ["n", "nombre", "numero", "estado", "deuda", "dias", "pedido", "producto", "link", "pagado"],
    "Referencias": ["n", "nombre", "numero", "estado", "r1n", "r1t", "r1r", "r2n", "r2t", "r2r"],
    "Todo": None,
}


class GestorColumnas:
    def __init__(self, app, tree, defs, colores):
        """defs: lista [(id, ancho, titulo, stretch)] en el orden de fábrica."""
        self.app, self.tree, self.c = app, tree, colores
        self.defs = {c: {"w": w, "t": t, "st": st} for c, w, t, st in defs}
        self.fabrica = [c for c, *_ in defs]
        self.orden, self.ocultas, self.anchos = list(self.fabrica), set(), {}
        self._arr_col = None
        self._arrastrando = False
        self._x0 = 0
        self._flota = None
        self._sep = False
        self._cargar()
        self.aplicar()
        t = self.tree
        t.bind("<ButtonPress-1>", self._press, add="+")
        t.bind("<B1-Motion>", self._motion, add="+")
        t.bind("<ButtonRelease-1>", self._release, add="+")
        t.bind("<Button-3>", self._menu, add="+")

    # ------------------------------------------------------------------ guardado
    def _cargar(self):
        d = self.app.cfg.get("tabla") or {}
        orden = [c for c in d.get("orden", []) if c in self.defs]
        self.orden = orden + [c for c in self.fabrica if c not in orden]          # columnas nuevas al final
        self.ocultas = {c for c in d.get("ocultas", []) if c in self.defs}
        self.anchos = {c: int(w) for c, w in (d.get("anchos") or {}).items() if c in self.defs}

    def _guardar(self):
        self.app.cfg["tabla"] = {"orden": self.orden, "ocultas": sorted(self.ocultas), "anchos": self.anchos}
        try:
            self.app.guardar_cfg()
        except Exception:
            pass

    def _guardar_anchos(self):
        self.anchos = {c: int(self.tree.column(c, "width")) for c in self.fabrica}
        self._guardar()

    def aplicar(self):
        visibles = [c for c in self.orden if c not in self.ocultas] or [self.orden[0]]
        for c in self.fabrica:
            self.tree.column(c, width=self.anchos.get(c, self.defs[c]["w"]), minwidth=30, stretch=False)
        self.tree["displaycolumns"] = visibles

    # ------------------------------------------------------------------ arrastrar encabezados
    def _col_en(self, x):
        k = self.tree.identify_column(x)                       # '#1', '#2'... en columnas mostradas
        vis = [c for c in self.orden if c not in self.ocultas] or [self.orden[0]]
        try:
            i = int(k.lstrip("#")) - 1
            return vis[i] if 0 <= i < len(vis) else None
        except ValueError:
            return None

    def _press(self, e):
        region = self.tree.identify_region(e.x, e.y)
        self._sep = region == "separator"
        self._arrastrando = False
        self._arr_col = self._col_en(e.x) if region == "heading" else None
        self._x0 = e.x

    def _motion(self, e):
        if not self._arr_col:
            return
        if not self._arrastrando and abs(e.x - self._x0) > 8:
            self._arrastrando = True
            self.tree.configure(cursor="hand2")
            self._flota = tk.Toplevel(self.tree)
            self._flota.overrideredirect(True)
            self._flota.attributes("-topmost", True)
            tk.Label(self._flota, text=" " + self.defs[self._arr_col]["t"] + " ", bg=self.c["acc"], fg=self.c["bg"],
                     font=("Segoe UI", 10, "bold")).pack()
        if self._arrastrando and self._flota:
            px, py = self.tree.winfo_pointerxy()
            self._flota.geometry(f"+{px + 12}+{py + 10}")

    def _release(self, e):
        if self._sep:                                              # se arrastró el borde de una columna: guardar anchos
            self._sep = False
            self.tree.after(60, self._guardar_anchos)
            return
        if not self._arrastrando:
            self._arr_col = None
            return
        origen, self._arr_col, self._arrastrando = self._arr_col, None, False
        self.tree.configure(cursor="")
        if self._flota:
            self._flota.destroy()
            self._flota = None
        destino = self._col_en(e.x) if self.tree.identify_region(e.x, e.y) in ("heading", "cell") else None
        if destino and destino != origen:
            self.orden.remove(origen)
            self.orden.insert(self.orden.index(destino), origen)
            self.aplicar()
            self._guardar()
        return "break"                                             # no ordenar al soltar un arrastre

    # ------------------------------------------------------------------ menús
    def _menu(self, e):
        region = self.tree.identify_region(e.x, e.y)
        m = tk.Menu(self.tree, tearoff=0, bg=self.c["panel2"], fg=self.c["text"], activebackground=self.c.get("sel", "#CCE9E5"),
                    activeforeground=self.c["text"], bd=0)
        if region == "heading":
            col = self._col_en(e.x)
            if col:
                t = self.defs[col]["t"]
                m.add_command(label=f"Ordenar por «{t}»  ▲▼", command=lambda: self.app._sort_col(col))
                m.add_command(label=f"Ocultar «{t}»", command=lambda: self.ocultar(col))
                m.add_separator()
            m.add_command(label="Columnas…", command=self.dialogo)
            m.add_command(label="Restablecer columnas", command=self.restablecer)
        elif region == "cell":
            iid = self.tree.identify_row(e.y)
            if not iid:
                return
            self.tree.selection_set(iid)
            vals = dict(zip(self.tree["columns"], self.tree.item(iid, "values")))
            for etq, clave in (("Copiar número", "numero"), ("Copiar nombre", "nombre"), ("Copiar ID de pedido", "pedido"),
                               ("Copiar Ref 1 teléfono", "r1t"), ("Copiar Ref 2 teléfono", "r2t")):
                if vals.get(clave):
                    m.add_command(label=f"{etq}  ({vals[clave]})", command=lambda v=vals[clave]: self._copiar(v))
            m.add_command(label="Copiar toda la fila", command=lambda: self._copiar(
                "\t".join(str(vals.get(c, "")) for c in self.orden if c not in self.ocultas)))
            m.add_separator()
            m.add_command(label="Columnas…", command=self.dialogo)
        else:
            return
        try:
            m.tk_popup(e.x_root, e.y_root)
        finally:
            m.grab_release()

    def _copiar(self, txt):
        self.app.root.clipboard_clear()
        self.app.root.clipboard_append(str(txt))

    # ------------------------------------------------------------------ acciones
    def ocultar(self, col):
        if len([c for c in self.orden if c not in self.ocultas]) <= 1:
            return
        self.ocultas.add(col)
        self.aplicar()
        self._guardar()

    def restablecer(self):
        self.orden, self.ocultas, self.anchos = list(self.fabrica), set(), {}
        self.aplicar()
        self._guardar()

    def vista(self, nombre):
        cols = VISTAS.get(nombre)
        if cols is None:
            self.ocultas = set()
            return
        self.orden = cols + [c for c in self.orden if c not in cols]
        self.ocultas = {c for c in self.fabrica if c not in cols}

    # ------------------------------------------------------------------ ventana «Columnas…»
    def dialogo(self):
        c = self.c
        win = tk.Toplevel(self.tree)
        win.title("Columnas de la tabla")
        win.configure(bg=c["panel2"])
        win.geometry("430x560")
        win.transient(self.tree.winfo_toplevel())
        tk.Label(win, text="Columnas de la tabla", bg=c["panel2"], fg=c["text"], font=("Segoe UI", 14, "bold")).pack(anchor="w", padx=18, pady=(16, 2))
        tk.Label(win, text="Doble clic para mostrar u ocultar. También puedes arrastrar los encabezados de la tabla.",
                 bg=c["panel2"], fg=c["muted"], font=("Segoe UI", 9), wraplength=390, justify="left").pack(anchor="w", padx=18)
        fila = tk.Frame(win, bg=c["panel2"])
        fila.pack(fill="both", expand=True, padx=18, pady=10)
        lb = tk.Listbox(fila, bg=c["panel"], fg=c["text"], selectbackground=c.get("sel", "#CCE9E5"), selectforeground=c["text"],
                        font=("Segoe UI", 11), relief="flat", activestyle="none", exportselection=False, highlightthickness=0)
        lb.pack(side="left", fill="both", expand=True)
        lateral = tk.Frame(fila, bg=c["panel2"])
        lateral.pack(side="left", padx=(10, 0), anchor="n")

        def pintar(sel=None):
            lb.delete(0, "end")
            for col in self.orden:
                lb.insert("end", ("☑  " if col not in self.ocultas else "☐  ") + self.defs[col]["t"])
            if sel is not None:
                lb.selection_set(sel)
                lb.see(sel)

        def cambiar():
            self.aplicar()
            self._guardar()

        def idx():
            s = lb.curselection()
            return s[0] if s else None

        def alternar(_=None):
            i = idx()
            if i is None:
                return
            col = self.orden[i]
            if col in self.ocultas:
                self.ocultas.discard(col)
            elif len([x for x in self.orden if x not in self.ocultas]) > 1:
                self.ocultas.add(col)
            cambiar()
            pintar(i)

        def mover(d):
            i = idx()
            if i is None or not (0 <= i + d < len(self.orden)):
                return
            self.orden[i], self.orden[i + d] = self.orden[i + d], self.orden[i]
            cambiar()
            pintar(i + d)

        lb.bind("<Double-1>", alternar)
        ttk.Button(lateral, text="▲  Subir", command=lambda: mover(-1)).pack(fill="x", pady=2)
        ttk.Button(lateral, text="▼  Bajar", command=lambda: mover(1)).pack(fill="x", pady=2)
        ttk.Button(lateral, text="Mostrar / ocultar", command=alternar).pack(fill="x", pady=(10, 2))
        tk.Label(win, text="Vistas rápidas", bg=c["panel2"], fg=c["muted"], font=("Segoe UI", 10)).pack(anchor="w", padx=18)
        vf = tk.Frame(win, bg=c["panel2"])
        vf.pack(fill="x", padx=18, pady=(4, 10))
        for nombre in VISTAS:
            ttk.Button(vf, text=nombre, command=lambda n=nombre: (self.vista(n), cambiar(), pintar())).pack(side="left", padx=(0, 5))
        pie = tk.Frame(win, bg=c["panel2"])
        pie.pack(fill="x", padx=18, pady=(0, 16))
        ttk.Button(pie, text="Restablecer todo", command=lambda: (self.restablecer(), pintar())).pack(side="left")
        ttk.Button(pie, text="Cerrar", command=win.destroy).pack(side="right")
        pintar(0)
