"""Boceto del panel de registro manual (se abre al terminar de hablar con alguien que contesto).

Uso desde AutoDial:   PanelRegistro(root, numero, nombre, on_guardado=callback)
Prueba suelta:        python panel_registro.py
"""
import tkinter as tk
from tkinter import ttk, messagebox

import registro


class PanelRegistro(tk.Toplevel):
    def __init__(self, master, numero, nombre="", firma=registro.FIRMA_DEFECTO, on_guardado=None):
        super().__init__(master)
        self.title("Registro de gestión")
        self.resizable(False, False)
        self.numero, self.nombre, self.on_guardado = numero, nombre, on_guardado
        self.cats = [c for c in registro.load_categorias() if c.get("origen") == "agente"]
        self.cat_sel = tk.StringVar()
        self.firma = tk.StringVar(value=firma)
        self.hora = tk.StringVar()
        self.monto = tk.StringVar()

        pad = {"padx": 12, "pady": 4}
        ttk.Label(self, text=f"{nombre or 'Sin nombre'}  ·  {numero}", font=("Segoe UI", 12, "bold")).pack(anchor="w", **pad)

        ttk.Label(self, text="Resultado (F1, F2, ...)").pack(anchor="w", **pad)
        fr = ttk.Frame(self)
        fr.pack(fill="x", **pad)
        for i, c in enumerate(self.cats, 1):
            ttk.Radiobutton(fr, text=f"F{i}  {c['nombre']}", value=c["nombre"], variable=self.cat_sel,
                            command=self._cambio_cat).grid(row=(i - 1) // 2, column=(i - 1) % 2, sticky="w", padx=6, pady=2)
            self.bind(f"<F{i}>", lambda e, n=c["nombre"]: (self.cat_sel.set(n), self._cambio_cat()))

        self.extra = ttk.Frame(self)           # campos extra segun la categoria (hora / monto)
        self.extra.pack(fill="x", **pad)
        ttk.Label(self, text="Nota (opcional)").pack(anchor="w", **pad)
        self.nota = tk.Text(self, width=52, height=4, wrap="word")
        self.nota.pack(**pad)

        self.preview = ttk.Label(self, text="", foreground="#555", wraplength=420, justify="left")
        self.preview.pack(anchor="w", **pad)

        bar = ttk.Frame(self)
        bar.pack(fill="x", **pad)
        ttk.Label(bar, text="Firma").pack(side="left")
        ttk.Entry(bar, textvariable=self.firma, width=6).pack(side="left", padx=(4, 12))
        ttk.Button(bar, text="Corregir texto", command=self._corregir).pack(side="left")
        ttk.Button(bar, text="Guardar (Ctrl+Enter)", command=self.guardar).pack(side="right")

        for v in (self.firma, self.hora, self.monto):
            v.trace_add("write", lambda *a: self._preview())
        self.nota.bind("<KeyRelease>", lambda e: self._preview())
        self.bind("<Control-Return>", lambda e: self.guardar())
        if self.cats:
            self.cat_sel.set(self.cats[0]["nombre"])
            self._cambio_cat()

    # --------------------------------------------------------------
    def _cat(self):
        return next((c for c in self.cats if c["nombre"] == self.cat_sel.get()), None)

    def _cambio_cat(self):
        for w in self.extra.winfo_children():
            w.destroy()
        c = self._cat() or {}
        if "hora" in c.get("campos", []):
            ttk.Label(self.extra, text="Hora (hoy)").pack(side="left")
            ttk.Entry(self.extra, textvariable=self.hora, width=8).pack(side="left", padx=(4, 12))
            ttk.Label(self.extra, text="Monto (opcional)").pack(side="left")
            ttk.Entry(self.extra, textvariable=self.monto, width=10).pack(side="left", padx=4)
        self._preview()

    def _detalle(self):
        d = {}
        if self.hora.get().strip():
            d["hora"] = self.hora.get().strip()
        if self.monto.get().strip():
            d["monto"] = self.monto.get().strip()
        return d

    def _texto_final(self):
        c = self._cat()
        if not c:
            return ""
        nota = self.nota.get("1.0", "end").strip()
        base = registro.nota_automatica(c["nombre"], self._detalle())
        texto = (base + ". " + nota) if (nota and c.get("campos")) else (nota or base)
        return registro.formatear_nota(texto, self.firma.get() or registro.FIRMA_DEFECTO)

    def _preview(self):
        self.preview.config(text="Se guardará:  " + self._texto_final())

    def _corregir(self):
        # Boceto: aqui ira la correccion ortografica (diccionario local o IA, con vista previa).
        messagebox.showinfo("Corregir texto", "Pendiente: corrección ortográfica (se define mañana).", parent=self)

    def guardar(self):
        c = self._cat()
        if not c:
            return
        try:
            r = registro.registrar(self.numero, c["nombre"], self.nombre, "agente",
                                   self.nota.get("1.0", "end").strip(), self.firma.get() or registro.FIRMA_DEFECTO,
                                   self._detalle())
        except ValueError as e:
            messagebox.showwarning("Falta un dato", str(e), parent=self)
            return
        if self.on_guardado:
            self.on_guardado(r)
        self.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    root.withdraw()
    p = PanelRegistro(root, "5551230001", "Ana", on_guardado=lambda r: print(r))
    p.protocol("WM_DELETE_WINDOW", root.destroy)
    p.bind("<Destroy>", lambda e: root.after(100, root.destroy) if e.widget is p else None)
    root.mainloop()
