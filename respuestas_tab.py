"""Pestaña "Respuestas": los clientes que contestan por Telegram, la conversación y tu respuesta.

- Cada 20 s mira la lista de chats de Telegram Web (telegram_web.py bandeja). Solo aparecen los chats a los
  que AutoDial escribió (envío masivo, link de pago o prueba), nunca tus grupos ni chats personales.
- Si llega algo nuevo: la fila se pinta, suena un aviso y se avisa a Companion bot (POST /api/chat/event), que lo
  manda como notificación a la app del celular. Desde el celular se puede contestar (Companion usa responder).
- Al elegir un chat se carga la conversación (telegram_web.py leer) y se responde desde abajo.
"""
import json, os, re, subprocess, sys, threading, time, urllib.request
import tkinter as tk
from tkinter import ttk

INTERVALO = 20  # segundos entre revisiones de la bandeja


class RespuestasTab:
    def __init__(self, app, parent, app_dir, colors):
        self.app, self.dir, self.C = app, app_dir, colors
        self.script = os.path.join(app_dir, "telegram_web.py")
        self.firmas = {}            # peer -> "ultimo|hora|sin_leer" ya visto (para detectar lo nuevo)
        self.chats = {}             # peer -> datos de la bandeja
        self.nuevos = set()
        self.ocupado = threading.Lock()
        self.peer_abierto = None
        self.primera = True
        self._build(parent)
        self.app.root.after(3000, self._ciclo)

    # ------------------------------------------------------------------ interfaz
    def _build(self, parent):
        C = self.C
        f = ttk.Frame(parent, style="Panel.TFrame", padding=10)
        f.pack(fill="both", expand=True)
        f.columnconfigure(0, weight=2)
        f.columnconfigure(1, weight=3)
        f.rowconfigure(1, weight=1)

        cab = ttk.Frame(f, style="Panel.TFrame")
        cab.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 6))
        ttk.Label(cab, text="Clientes que respondieron por Telegram", style="Muted.TLabel").pack(side="left")
        ttk.Button(cab, text="⟳ Revisar ahora", command=self.revisar).pack(side="right")
        self.lbl_estado = ttk.Label(cab, text="", style="Muted.TLabel")
        self.lbl_estado.pack(side="right", padx=10)

        cols = ("nombre", "numero", "sin", "ultimo", "hora")
        self.tree = ttk.Treeview(f, columns=cols, show="headings", selectmode="browse")
        for c, t, w in (("nombre", "Cliente", 150), ("numero", "Número", 110), ("sin", "Nuevos", 55),
                        ("ultimo", "Último mensaje", 220), ("hora", "Hora", 55)):
            self.tree.heading(c, text=t)
            self.tree.column(c, width=w, anchor="w", stretch=(c == "ultimo"))
        self.tree.tag_configure("nuevo", foreground=C["ok"], font=("Segoe UI", 9, "bold"))
        self.tree.grid(row=1, column=0, sticky="nsew", padx=(0, 8))
        self.tree.bind("<<TreeviewSelect>>", lambda e: self._abrir_sel())

        der = ttk.Frame(f, style="Panel.TFrame")
        der.grid(row=1, column=1, sticky="nsew")
        der.rowconfigure(1, weight=1)
        der.columnconfigure(0, weight=1)
        self.lbl_chat = tk.Label(der, text="Elige un cliente de la lista", bg=C["panel"], fg=C["text"],
                                 font=("Segoe UI", 12, "bold"), anchor="w")
        self.lbl_chat.grid(row=0, column=0, sticky="ew")
        self.conv = tk.Text(der, wrap="word", bg=C["panel2"], fg=C["text"], font=("Segoe UI", 10), relief="flat",
                            state="disabled", padx=8, pady=6)
        self.conv.grid(row=1, column=0, sticky="nsew", pady=(4, 4))
        self.conv.tag_configure("in", foreground=C["text"], lmargin1=4, lmargin2=4)
        self.conv.tag_configure("out", foreground=C["acc"], justify="right", rmargin=4)
        self.conv.tag_configure("meta", foreground=C["muted"], font=("Segoe UI", 8))
        self.txt = tk.Text(der, height=4, wrap="word", bg=C["panel2"], fg=C["text"], insertbackground=C["text"],
                           font=("Segoe UI", 10), relief="flat")
        self.txt.grid(row=2, column=0, sticky="ew")
        self.txt.bind("<Control-Return>", lambda e: (self.responder(), "break")[1])
        pie = ttk.Frame(der, style="Panel.TFrame")
        pie.grid(row=3, column=0, sticky="ew", pady=(4, 0))
        self.btn_env = ttk.Button(pie, text="✈  Responder (Ctrl+Enter)", style="Go.TButton", command=self.responder)
        self.btn_env.pack(side="left")
        ttk.Button(pie, text="⟳ Recargar chat", command=self._abrir_sel).pack(side="left", padx=6)
        self.lbl_env = ttk.Label(pie, text="", style="Muted.TLabel")
        self.lbl_env.pack(side="left", padx=6)

    # ------------------------------------------------------------------ procesos
    def _py(self):
        return self.app.cfg.get("py_extrae") or sys.executable

    def _correr(self, *args, timeout=100):
        p = subprocess.run([self._py(), self.script, *args], capture_output=True, text=True, encoding="utf-8",
                           errors="replace", timeout=timeout, cwd=self.dir,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        return (p.stdout or "") + (p.stderr or "")

    @staticmethod
    def _json_de(salida, prefijo):
        for l in salida.splitlines():
            if l.startswith(prefijo + " "):
                return json.loads(l[len(prefijo) + 1:])
        err = next((l for l in salida.splitlines() if l.startswith("ERROR")), salida.strip()[-200:])
        raise RuntimeError(err or "sin respuesta")

    def _envio_masivo_activo(self):
        m = getattr(self.app, "m_msg", None)
        return bool(m and m._ejecutando())

    def _ui(self, fn):
        self.app.root.after(0, fn)

    # ------------------------------------------------------------------ bandeja
    def _ciclo(self):
        self.revisar()
        self.app.root.after(INTERVALO * 1000, self._ciclo)

    def revisar(self):
        if self._envio_masivo_activo() or not self.ocupado.acquire(blocking=False):
            return

        def hilo():
            try:
                lista = self._json_de(self._correr("bandeja", timeout=40), "BANDEJA")
                self._ui(lambda: self._pintar(lista))
            except Exception as e:  # noqa: BLE001
                self._ui(lambda: self.lbl_estado.configure(text=f"Sin revisar: {str(e)[:70]}"))
            finally:
                self.ocupado.release()

        threading.Thread(target=hilo, daemon=True).start()

    def _pintar(self, lista):
        nuevos_ahora = []
        for c in lista:
            peer = c["peer"]
            firma = f"{c.get('ultimo')}|{c.get('hora')}|{c.get('sin_leer')}"
            if c.get("sin_leer") and self.firmas.get(peer) != firma:
                if not self.primera:
                    nuevos_ahora.append(c)
                self.nuevos.add(peer)
            self.firmas[peer] = firma
            self.chats[peer] = c
        sel = self.tree.selection()
        self.tree.delete(*self.tree.get_children())
        orden = sorted(lista, key=lambda c: (not c.get("sin_leer"), ))
        for c in orden:
            self.tree.insert("", "end", iid=c["peer"], tags=("nuevo",) if c["peer"] in self.nuevos else (),
                             values=(c.get("nombre") or c.get("titulo"), c.get("numero"), c.get("sin_leer") or "",
                                     c.get("ultimo"), c.get("hora")))
        if sel and self.tree.exists(sel[0]):
            self.tree.selection_set(sel[0])
        self.lbl_estado.configure(text=f"{len(lista)} chats · revisado {time.strftime('%H:%M:%S')}")
        self.primera = False
        for c in nuevos_ahora:
            self._avisar(c)

    def _avisar(self, c):
        try:
            self.app.root.bell()
        except tk.TclError:
            pass
        if hasattr(self.app, "_info"):
            self.app._info(f"💬 Respondió {c.get('nombre') or c.get('titulo')}: {c.get('ultimo', '')[:60]}")
        cfg = self.app.cfg
        if not cfg.get("notify_companion", False):
            return
        body = json.dumps({"canal": "telegram", "peer": c["peer"], "numero": c.get("numero", ""),
                           "nombre": c.get("nombre") or c.get("titulo", ""), "texto": c.get("ultimo", ""),
                           "sin_leer": c.get("sin_leer", "")}).encode("utf-8")

        def enviar():
            try:
                req = urllib.request.Request(cfg.get("companion_url", "http://127.0.0.1:8000").rstrip("/") +
                                             "/api/chat/event", data=body,
                                             headers={"Content-Type": "application/json"})
                urllib.request.urlopen(req, timeout=3).read()
            except Exception:
                pass

        threading.Thread(target=enviar, daemon=True).start()

    # ------------------------------------------------------------------ conversación
    def _abrir_sel(self):
        sel = self.tree.selection()
        if not sel:
            return
        peer = sel[0]
        c = self.chats.get(peer, {})
        self.peer_abierto = peer
        self.lbl_chat.configure(text=f"{c.get('nombre') or c.get('titulo', '')}   ·   {c.get('numero', '')}")
        self._mostrar([{"dir": "meta", "txt": "Cargando conversación…"}])

        def hilo():
            with self.ocupado:
                try:
                    msgs = self._json_de(self._correr("leer", peer), "CHAT")
                except Exception as e:  # noqa: BLE001
                    msgs = [{"dir": "meta", "txt": f"No se pudo leer: {e}"}]
            if self.peer_abierto == peer:
                self.nuevos.discard(peer)
                self._ui(lambda: (self._mostrar(msgs), self.tree.exists(peer) and self.tree.item(peer, tags=())))

        threading.Thread(target=hilo, daemon=True).start()

    def _mostrar(self, msgs):
        self.conv.configure(state="normal")
        self.conv.delete("1.0", "end")
        for m in msgs:
            d = m.get("dir")
            if d == "meta":
                self.conv.insert("end", m["txt"] + "\n", "meta")
                continue
            hora = time.strftime("%d/%m %H:%M", time.localtime(m["ts"])) if m.get("ts") else ""
            self.conv.insert("end", ("Tú · " if d == "out" else "Cliente · ") + hora + "\n", ("meta", d))
            self.conv.insert("end", (m.get("txt") or "(adjunto)") + "\n\n", d)
        self.conv.configure(state="disabled")
        self.conv.see("end")

    def responder(self):
        peer, texto = self.peer_abierto, self.txt.get("1.0", "end-1c").strip()
        if not peer or not texto:
            return
        if self._envio_masivo_activo():
            self.lbl_env.configure(text="Hay un envío masivo en curso; espera a que termine.")
            return
        self.btn_env.configure(state="disabled")
        self.lbl_env.configure(text="Enviando…")

        def hilo():
            with self.ocupado:
                salida = self._correr("responder", peer, "--texto", texto)
            ok = re.search(r"RESULTADO \S+ enviado", salida)
            err = next((l for l in salida.splitlines() if l.startswith(("ERROR", "RESULTADO"))), salida[-120:])

            def fin():
                self.btn_env.configure(state="normal")
                if ok:
                    self.txt.delete("1.0", "end")
                    self.lbl_env.configure(text="✔ Enviado")
                    self._abrir_sel()
                else:
                    self.lbl_env.configure(text=err[:90])
            self._ui(fin)

        threading.Thread(target=hilo, daemon=True).start()
