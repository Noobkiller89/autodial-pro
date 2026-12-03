"""AutoDial PRO - marcador automatico con deteccion de voz.

Portable: toda la configuracion, registros y plantillas se guardan junto al .exe.
"""
import csv
import datetime
import glob
import json
import os
import queue
import random
import re
import shutil
import socket
import subprocess
import sys
import threading
import time
import tkinter as tk
from tkinter import filedialog, messagebox, simpledialog, ttk

import keyboard
import numpy as np
import openpyxl
import pyautogui
import sounddevice as sd

from mensajeria_tabs import MensajesTab
from ui_kit import (Segmentado, Boton, Tarjeta, Campo, Pestanas, BarraProgreso, Interruptor, Pastilla, fuente, mezcla, rr, P)
from tabla_cols import GestorColumnas
from mensaje_pago import VentanaPago
from respuestas_tab import RespuestasTab
import links_pago
from vad import VoiceDetector

try:
    import winsound
except ImportError:  # no Windows
    winsound = None

APP_NAME = "AutoDial PRO"
APP_VERSION = "5.1"
EVENT_PORT = 47831
AUDIO_PORT = 47834     # Companion bot manda aquí el audio de los parlantes (PCM 16 bits, 16 kHz, mono)
COMMAND_PORT = 47832   # órdenes que llegan desde el celular (vía Companion bot): release, next, stop, pause
EVENT_NAMES = ("ring", "answer", "busy", "end", "start")
APP_DIR = os.path.dirname(sys.executable if getattr(sys, "frozen", False) else os.path.abspath(__file__))
CONFIG_PATH = os.path.join(APP_DIR, "autodialpro.json")
DNC_PATH = os.path.join(APP_DIR, "no_llamar.txt")
PROGRESS_PATH = os.path.join(APP_DIR, "progreso.json")
LOG_DIR = os.path.join(APP_DIR, "registros")
TEMPLATE_DIR = os.path.join(APP_DIR, "plantillas")

pyautogui.FAILSAFE = False
pyautogui.PAUSE = 0.05

DEFAULTS = {
    "backend": "MicroSIP (comando)",
    "zoiper_path": "",
    "microsip_path": "",
    "audio_device": "",
    "vad_enabled": True,
    "buzon_escucha": True,       # transcribe el audio de Zoiper y cuelga al oir frases de buzon/operadora
    "py_extrae": "python",   # con 'websockets'
    "companion_espera": 6,           # segundos tras 'contesto' antes de avisar a Companion (confirma que no es buzon)
    "buzon_espera": 2.5,         # segundos que espera tras 'conectada' por si es un buzon antes de avisarte
    "buzon_ventana": 15,         # tras 'contesto' sigue escuchando estos segundos por si era un buzon
    "buzon_modelo": "small",
    "py_tap": "python",
    "py_escucha": r"D:\Companion bot\.venv\Scripts\python.exe",
    "zoiper_max_ring": 90,       # tope de seguridad por llamada con Zoiper (segundos)
    "record_calls": True,        # guarda audio+linea de tiempo de cada llamada hasta decidir (calibrar buzones)
    "sensitivity": 5,
    "ring_timeout": 35,
    "fixed_time": 29,
    "min_ring": 2.0,
    "on_voice": "Pausar y esperar (atiendo yo)",
    "max_talk": 0,
    "gap": 0.6,
    "jitter": 0.4,
    "retries": 0,
    "prefix": "",
    "skip_answered": True,
    "topmost": False,
    "beep": True,
    "use_events": True,
    "marcar_referencias": False,                # si está activo, también marca a las referencias de cada caso
    "notify_companion": False,                      # avisa a Companion bot cuando contestan para que suene en el celular
    "companion_url": "http://127.0.0.1:8000",
    "voice_confirm": 6,
    "points": {},
    "last_file": "",
    "auto_base": False,          # descarga sola la base de la consola cada día a la hora indicada y la carga
    "auto_base_hora": "08:00",
    "auto_base_casos": 150,
    "auto_base_ultima": "",      # fecha (AAAA-MM-DD) de la última descarga automática
}

BACKENDS = ["MicroSIP (comando)", "Zoiper (comando)", "Automatico (MicroSIP > Zoiper > pantalla)", "Coordenadas (cualquier softphone)", "Imagenes (capturas de botones)"]
ON_VOICE = ["Pausar y esperar (atiendo yo)", "Dejar hablar N seg. y colgar"]

# Paleta CLARA del APK de Companion bot (Material 3): D:\Companion bot\mobile\ESTILO.md
C_BG, C_PANEL, C_PANEL2 = "#FEF7FF", "#F3EDF7", "#ECE6F0"
C_TEXT, C_MUTED = "#1D1B20", "#49454F"
C_OK, C_WARN, C_BAD, C_ACC = "#15803D", "#A16207", "#B91C1C", "#0F766E"


# --------------------------------------------------------------------------
# Utilidades de datos
# --------------------------------------------------------------------------
def load_json(path, default):
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if isinstance(default, dict):
            merged = dict(default)
            merged.update(data)
            return merged
        return data
    except Exception:
        return default() if callable(default) else (dict(default) if isinstance(default, dict) else default)


def save_json(path, data):
    try:
        with open(path, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception:
        pass


def normalize_number(raw, prefix=""):
    if raw is None:
        return ""
    if isinstance(raw, float) and raw.is_integer():
        raw = int(raw)
    s = str(raw).strip()
    plus = s.startswith("+")
    digits = re.sub(r"\D", "", s)
    if not 6 <= len(digits) <= 15:
        return ""
    if plus:
        return "+" + digits
    if prefix and not digits.startswith(prefix.lstrip("+")):
        return prefix + digits
    return digits


def _looks_like_phone(v):
    if v is None:
        return False
    s = re.sub(r"[\s\-\(\)\+\.]", "", str(v))
    if s.endswith(".0"):
        s = s[:-2]
    return s.isdigit() and 6 <= len(s) <= 15


def read_rows(path):
    ext = os.path.splitext(path)[1].lower()
    if ext in (".xlsx", ".xlsm"):
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        ws = wb.active
        rows = [list(r) for r in ws.iter_rows(values_only=True)]
        wb.close()
        return rows
    with open(path, "r", encoding="utf-8-sig", errors="replace") as f:
        text = f.read()
    if ext == ".csv":
        try:
            dialect = csv.Sniffer().sniff(text[:2048], delimiters=",;\t|")
        except csv.Error:
            dialect = csv.excel
        return [r for r in csv.reader(text.splitlines(), dialect)]
    return [[ln.strip()] for ln in text.splitlines() if ln.strip()]


def load_contacts(path, prefix=""):
    """Devuelve (contactos, descartados). Detecta columna de numero y de nombre."""
    rows = [r for r in read_rows(path) if r and any(c not in (None, "") for c in r)]
    if not rows:
        return [], 0
    ncols = max(len(r) for r in rows)
    sample = rows[: min(len(rows), 50)]
    best, best_score = 0, -1
    for c in range(ncols):
        score = sum(1 for r in sample if c < len(r) and _looks_like_phone(r[c]))
        if score > best_score:
            best, best_score = c, score
    name_col = None
    for c in range(ncols):
        if c == best:
            continue
        txt = sum(1 for r in sample if c < len(r) and isinstance(r[c], str) and r[c].strip()
                  and not _looks_like_phone(r[c]))
        if txt >= max(1, len(sample) // 2):
            name_col = c
            break
    first = rows[0]
    headers = None
    if not (best < len(first) and _looks_like_phone(first[best])):       # la primera fila es el encabezado
        headers = [str(x).strip().lower() if x is not None else "" for x in first]
    contacts, dropped, seen = [], 0, set()
    for i, r in enumerate(rows, start=1):
        raw = r[best] if best < len(r) else None
        num = normalize_number(raw, prefix)
        if not num:
            if i > 1 or _looks_like_phone(raw):   # fila 1 sin numero = encabezado
                dropped += 1
            continue
        if num in seen:
            dropped += 1
            continue
        seen.add(num)
        name = ""
        if name_col is not None and name_col < len(r) and r[name_col]:
            name = str(r[name_col]).strip()
        extra = {}
        if headers:
            for j, h in enumerate(headers):
                if h and j not in (best, name_col) and j < len(r) and r[j] not in (None, ""):
                    extra[h] = str(r[j]).strip()
        contacts.append({"number": num, "name": name, "row": i, "extra": extra})
    return contacts, dropped


def get_referencias_de_contacto(c, prefix=""):
    """Devuelve la lista de contactos de referencia de un caso con datos completos para el marcador y Companionbot."""
    extra = c.get("extra") or {}
    clean_extra = {k.lower().translate(str.maketrans("áéíóúÁÉÍÓÚ", "aeiouaeiou")).replace(" ", "_"): v for k, v in extra.items()}
    refs = []

    # Ref 1
    t1 = clean_extra.get("ref_1_telefono") or clean_extra.get("ref_1_tel") or clean_extra.get("ref1_tel") or clean_extra.get("ref1_telefono")
    num1 = normalize_number(t1, prefix)
    if num1:
        nom1 = clean_extra.get("ref_1_nombre") or clean_extra.get("ref1_nombre") or "Referencia 1"
        rel1 = clean_extra.get("ref_1_relacion") or clean_extra.get("ref_1_rel") or clean_extra.get("ref1_rel") or ""
        titular = c.get("name", "")
        refs.append({
            "number": num1,
            "name": f"{nom1} ({rel1}) [Ref de {titular}]" if rel1 else f"{nom1} [Ref de {titular}]",
            "row": c.get("row", 0),
            "is_ref": True,
            "ref_nombre": nom1,
            "ref_relacion": rel1,
            "titular": titular,
            "extra": {
                **extra,
                "titular": titular,
                "ref_nombre": nom1,
                "ref_relacion": rel1,
                "es_referencia": "1"
            }
        })

    # Ref 2
    t2 = clean_extra.get("ref_2_telefono") or clean_extra.get("ref_2_tel") or clean_extra.get("ref2_tel") or clean_extra.get("ref2_telefono")
    num2 = normalize_number(t2, prefix)
    if num2:
        nom2 = clean_extra.get("ref_2_nombre") or clean_extra.get("ref2_nombre") or "Referencia 2"
        rel2 = clean_extra.get("ref_2_relacion") or clean_extra.get("ref_2_rel") or clean_extra.get("ref2_rel") or ""
        titular = c.get("name", "")
        refs.append({
            "number": num2,
            "name": f"{nom2} ({rel2}) [Ref de {titular}]" if rel2 else f"{nom2} [Ref de {titular}]",
            "row": c.get("row", 0),
            "is_ref": True,
            "ref_nombre": nom2,
            "ref_relacion": rel2,
            "titular": titular,
            "extra": {
                **extra,
                "titular": titular,
                "ref_nombre": nom2,
                "ref_relacion": rel2,
                "es_referencia": "1"
            }
        })

    return refs


def caso_campos(c):
    """Todos los campos del caso para la lista, leídos de 'extra' sin importar acentos/espacios."""
    extra = c.get("extra") or {}
    norm = {k.lower().translate(str.maketrans("áéíóú", "aeiou")).replace(" ", "").replace(".", ""): v
            for k, v in extra.items()}
    g = lambda *ks: next((str(norm[k]) for k in ks if norm.get(k) not in (None, "")), "")
    link = g("linktotal") or g("linkabono")
    return {
        "deuda": g("deuda", "monto"),
        "pagado": g("pagado"),
        "dias": g("diasdevencimiento", "diasvencimiento", "dias"),
        "pedido": g("iddepedido", "idpedido", "pedido"),
        "producto": g("producto", "app"),
        "tipo": g("tipodecliente", "tipocliente", "tipo"),
        "sistema": g("sistema"),
        "cuenta": g("cuenta"),
        "asesor": g("asesor"),
        "link": "✓" if str(link).strip() else "",
    }


def caso_resumen(c):
    """Compat: (deuda, dias, hay_link)."""
    d = caso_campos(c)
    return d["deuda"], d["dias"], d["link"]


def _sin_acentos(t):
    import unicodedata
    return "".join(c for c in unicodedata.normalize("NFD", str(t).lower()) if unicodedata.category(c) != "Mn")


def completar_refs(contacts):
    """Si la lista no trae referencias, las toma de base_casos.db por ID de pedido. Devuelve cuántos casos se completaron."""
    import sqlite3
    ruta = os.path.join(APP_DIR, "base_casos.db")
    if not os.path.isfile(ruta):
        return 0
    try:
        con = sqlite3.connect(ruta)
        filas = con.execute("SELECT id_pedido, ref1_nombre, ref1_tel, ref1_rel, ref2_nombre, ref2_tel, ref2_rel FROM casos").fetchall()
        con.close()
    except Exception:
        return 0
    mapa = {str(f[0]): f for f in filas}
    quitar = str.maketrans("áéíóúÁÉÍÓÚ", "aeiouaeiou")
    n = 0
    for c in contacts:
        ex = c.setdefault("extra", {})
        claves = {k.lower().translate(quitar).replace(" ", "_"): v for k, v in ex.items()}
        if any(k.startswith(("ref_1", "ref1", "ref_2", "ref2")) and v for k, v in claves.items()):
            continue
        f = mapa.get(str(claves.get("id_pedido") or claves.get("id_de_pedido") or ""))
        if f and any(f[1:]):
            for j, nombre in enumerate(("Ref 1 Nombre", "Ref 1 Teléfono", "Ref 1 Relación",
                                        "Ref 2 Nombre", "Ref 2 Teléfono", "Ref 2 Relación"), 1):
                ex[nombre] = f[j] or ""
            n += 1
    return n


def caso_refs_cols(c, prefix=""):
    """Referencias del caso en 6 columnas: (nom1, tel1, rel1, nom2, tel2, rel2). Vacío si es una referencia."""
    if c.get("is_ref"):
        return ("",) * 6
    extra = c.get("extra") or {}
    ex = {k.lower().translate(str.maketrans("áéíóúÁÉÍÓÚ", "aeiouaeiou")).replace(" ", "_"): str(v).strip()
          for k, v in extra.items() if v not in (None, "")}
    out = []
    for n in ("1", "2"):
        nom = ex.get(f"ref_{n}_nombre") or ex.get(f"ref{n}_nombre") or ""
        tel = (ex.get(f"ref_{n}_telefono") or ex.get(f"ref_{n}_tel") or ex.get(f"ref{n}_tel")
               or ex.get(f"ref{n}_telefono") or "")
        rel = ex.get(f"ref_{n}_relacion") or ex.get(f"ref_{n}_rel") or ex.get(f"ref{n}_rel") or ""
        tel = normalize_number(tel, prefix) or tel
        out += [nom, tel, rel]
    return tuple(out)


def caso_refs_texto(c, prefix=""):
    """Resumen de referencias del caso para la lista: 'Ana (madre) · Luis (hermano)'. Vacío si es una referencia."""
    if c.get("is_ref"):
        return ""
    partes = []
    for r in get_referencias_de_contacto(c, prefix):
        nom = (r.get("ref_nombre") or "").strip()
        rel = (r.get("ref_relacion") or "").strip()
        partes.append(f"{nom} ({rel})" if rel else nom)
    return " · ".join(p for p in partes if p)


def load_dnc():
    try:
        with open(DNC_PATH, "r", encoding="utf-8") as f:
            return {normalize_number(x) for x in f.read().split() if normalize_number(x)}
    except Exception:
        return set()


def add_dnc(number):
    try:
        with open(DNC_PATH, "a", encoding="utf-8") as f:
            f.write(number + "\n")
    except Exception:
        pass


def find_microsip():
    cands = []
    for p in ("LOCALAPPDATA", "ProgramFiles", "ProgramFiles(x86)"):
        base = os.environ.get(p)
        if base:
            cands.append(os.path.join(base, "MicroSIP", "microsip.exe"))
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-Command",
                              "(Get-Process microsip -ErrorAction SilentlyContinue | Select -First 1).Path"],
                             capture_output=True, text=True, timeout=6,
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).stdout.strip()
        if out:
            cands.insert(0, out)
    except Exception:
        pass
    for c in cands:
        if os.path.isfile(c):
            return c
    return ""


# --------------------------------------------------------------------------
# Eventos de MicroSIP (cmdCallRing / cmdCallAnswer / cmdCallBusy / cmdCallEnd)
# MicroSIP ejecuta "autodialpro.exe --event <nombre>"; esa copia solo envia un
# datagrama UDP local a la instancia principal y termina.
# --------------------------------------------------------------------------
def send_event(name):
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        s.sendto(name.encode("ascii", "ignore"), ("127.0.0.1", EVENT_PORT))
        s.close()
    except Exception:
        pass


def notify_companion(cfg, event, contact=None, result=None):
    """Avisa a Companion bot (app del celular) de un cambio en la llamada. En segundo plano y sin molestar si no está."""
    if not cfg.get("notify_companion", False):
        return

    def _send():
        try:
            import urllib.request
            c = contact or {}
            extra = c.get("extra") or {}
            partes = []
            extra = {**extra, **{k.lower().translate(str.maketrans("áéíóúÁÉÍÓÚ", "aeiouaeiou")).replace(" ", "_"): v for k, v in extra.items()}}
            extra.setdefault("monto", extra.get("deuda", ""))
            extra.setdefault("id_pedido", extra.get("id_de_pedido", ""))
            m_formato = ""
            if extra.get("monto"):
                m = str(extra["monto"]).strip()
                if re.fullmatch(r"\d{1,3}(\.\d{3})+", m):          # la consola usa punto de miles: 4.000 = 4,000
                    m = f"{int(m.replace('.', '')):,}"
                m_formato = m
                partes.append(f"Debe ${m}")
            dias = extra.get("dias_vencimiento") or extra.get("dias_de_vencimiento") or extra.get("dias")
            if dias:
                partes.append(f"{dias} días de atraso")
            if extra.get("id_pedido"):
                partes.append(f"pedido {extra['id_pedido']}")
            app = extra.get("producto") or extra.get("app") or ""
            if app:
                partes.append(app)
            info = " · ".join(partes)
            nombre = c.get("name", "")

            # Si es llamada a una referencia, se muestra: nombre ref, titular, monto y app
            is_ref = c.get("is_ref") or extra.get("es_referencia") or c.get("titular")
            if is_ref and event == "answered":
                ref_nombre = c.get("ref_nombre") or extra.get("ref_nombre") or nombre
                ref_rel = c.get("ref_relacion") or extra.get("ref_relacion") or ""
                titular = c.get("titular") or extra.get("titular") or ""
                ref_lbl = f"{ref_nombre} ({ref_rel})" if ref_rel else ref_nombre
                name_display = f"{ref_lbl} [Ref de {titular}]" if titular else ref_lbl
                if m_formato:
                    name_display += f" — Debe ${m_formato}"
                if app:
                    name_display += f" · {app}"
            else:
                name_display = f"{nombre} — {info}" if (info and event == "answered") else nombre

            body = json.dumps({
                "event": event,
                "number": c.get("number", ""),
                "name": name_display,
                "info": info,
                "debt": extra,
                "result": result or "",
            }).encode("utf-8")
            req = urllib.request.Request(cfg.get("companion_url", "http://127.0.0.1:8000").rstrip("/") + "/api/call/event",
                                         data=body, headers={"Content-Type": "application/json"}, method="POST")
            urllib.request.urlopen(req, timeout=2).read()
        except Exception:
            pass
    threading.Thread(target=_send, daemon=True).start()


class CommandListener(threading.Thread):
    """Recibe órdenes locales (UDP) del celular: release = terminé de hablar, next = saltar, stop = detener, pause."""

    COMMANDS = ("release", "next", "stop", "pause", "dnc", "buzon", "silencio", "voz")

    def __init__(self, callback):
        super().__init__(daemon=True)
        self.callback = callback
        self.ok = False
        self.sock = None

    def run(self):
        try:
            self.sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            self.sock.bind(("127.0.0.1", COMMAND_PORT))
            self.sock.settimeout(0.5)
            self.ok = True
        except Exception:
            self.ok = False
            return
        while self.ok:
            try:
                data, _ = self.sock.recvfrom(64)
            except socket.timeout:
                continue
            except Exception:
                break
            name, _, extra = data.decode("ascii", "ignore").strip().lower().partition(":")
            if name in self.COMMANDS:
                try:
                    self.callback(name, extra)
                except Exception:
                    pass

    def stop(self):
        self.ok = False
        try:
            self.sock.close()
        except Exception:
            pass


class EventListener(threading.Thread):
    """Recibe eventos de llamada. Cada evento activa su Event y guarda la marca de tiempo."""

    def __init__(self):
        super().__init__(daemon=True)
        self.ev = {n: threading.Event() for n in EVENT_NAMES}
        self.last = {n: 0.0 for n in EVENT_NAMES}
        self.count = 0
        self.ok = False
        self.sock = None

    def run(self):
        try:
            self.sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            self.sock.bind(("127.0.0.1", EVENT_PORT))
            self.sock.settimeout(0.5)
            self.ok = True
        except Exception:
            self.ok = False
            return
        while self.ok:
            try:
                data, _ = self.sock.recvfrom(64)
            except socket.timeout:
                continue
            except Exception:
                break
            name = data.decode("ascii", "ignore").strip().lower()
            if name in self.ev:
                self.last[name] = time.time()
                self.count += 1
                self.ev[name].set()

    def clear(self):
        for e in self.ev.values():
            e.clear()

    def stop(self):
        self.ok = False
        try:
            self.sock.close()
        except Exception:
            pass


def helper_path():
    return os.path.join(APP_DIR, "adp_event.exe")


def install_helper():
    """Copia el mini-ayudante (embebido en el .exe) junto al programa para que MicroSIP lo llame."""
    if getattr(sys, "frozen", False):
        src = os.path.join(getattr(sys, "_MEIPASS", APP_DIR), "adp_event.exe")
        if os.path.isfile(src):
            shutil.copy2(src, helper_path())


def event_command(name):
    if getattr(sys, "frozen", False):
        return f'"{helper_path()}" {name}'
    pyw = sys.executable.replace("python.exe", "pythonw.exe")
    return f'"{pyw}" "{os.path.join(APP_DIR, "adp_event.py")}" {name}'


def _read_text_any(path):
    raw = open(path, "rb").read()
    for enc in ("utf-8-sig", "utf-16"):
        try:
            return raw.decode(enc), enc
        except Exception:
            continue
    return raw.decode("latin-1"), "latin-1"


def configure_microsip(exe_path):
    """Escribe los cmd* de MicroSIP.ini apuntando a este programa. Devuelve mensaje."""
    ini = os.path.join(os.environ.get("APPDATA", ""), "MicroSIP", "MicroSIP.ini")
    if not os.path.isfile(ini):
        raise RuntimeError("No encuentro MicroSIP.ini (abre MicroSIP al menos una vez).")
    if exe_path and os.path.isfile(exe_path):      # MicroSIP reescribe el .ini al cerrar
        subprocess.run([exe_path, "/exit"], creationflags=NO_WINDOW)
        time.sleep(2.0)
    install_helper()
    text, enc = _read_text_any(ini)
    shutil.copy2(ini, ini + ".autodialpro.bak")
    mapping = {"cmdCallRing": "ring", "cmdCallAnswer": "answer", "cmdCallBusy": "busy", "cmdCallEnd": "end"}
    nl = "\r\n" if "\r\n" in text else "\n"
    lines = text.split(nl)
    done = set()
    for i, ln in enumerate(lines):
        key = ln.split("=", 1)[0].strip()
        if key in mapping:
            lines[i] = f"{key}={event_command(mapping[key])}"
            done.add(key)
    for key in mapping:
        if key not in done:       # agregar dentro de [Settings]
            idx = next((i + 1 for i, l in enumerate(lines) if l.strip().lower() == "[settings]"), len(lines))
            lines.insert(idx, f"{key}={event_command(mapping[key])}")
    with open(ini, "w", encoding=enc if enc != "utf-8-sig" else "utf-8", newline="") as f:
        f.write(nl.join(lines))
    if exe_path and os.path.isfile(exe_path):
        subprocess.Popen([exe_path], creationflags=NO_WINDOW)
    return "Listo. MicroSIP ahora avisa a AutoDial PRO cuando suena, contestan, da ocupado o cuelgan."


# --------------------------------------------------------------------------
# Audio
# --------------------------------------------------------------------------
COMPANION_AUDIO_LABEL = "Companion bot (audio de la PC por UDP)  [Companion]"


def list_input_devices():
    # primera opción: el audio de los parlantes que Companion bot reenvía (sirve cuando MicroSIP suena en los parlantes)
    out = [(-1, COMPANION_AUDIO_LABEL, "Companion bot", "Companion")]
    try:
        apis = sd.query_hostapis()
        for i, d in enumerate(sd.query_devices()):
            if d["max_input_channels"] > 0:
                api = apis[d["hostapi"]]["name"]
                out.append((i, f"{d['name']}  [{api}]", d["name"], api))
    except Exception:
        pass
    return out


class AudioMonitor:
    def __init__(self):
        self.stream = None
        self.det = VoiceDetector()
        self.running = False
        self.error = ""
        self.rec = None                      # lista de bloques mientras se graba una llamada

    def feed(self, x):
        """Todo el audio pasa por aqui: alimenta el detector y, si hay grabacion activa, lo guarda."""
        self.det.process(x)
        r = self.rec
        if r is not None:
            r.append(np.array(x, dtype=np.float32))

    def rec_start(self):
        self.rec = []

    def rec_stop(self):
        r, self.rec = self.rec, None
        audio = np.concatenate(r) if r else np.zeros(0, dtype=np.float32)
        return audio, self.det.sr

    def _start_udp(self, sensitivity):
        """Fuente de audio = Companion bot por UDP local: mismas muestras, mismo detector de voz."""
        try:
            self.det = VoiceDetector(16000, sensitivity)
            self._udp = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
            self._udp.bind(("127.0.0.1", AUDIO_PORT))
            self._udp.settimeout(0.5)
        except Exception as e:
            self.running, self.error = False, f"No se pudo abrir el puerto de audio {AUDIO_PORT}: {e}"
            return
        self.running, self.error = True, ""
        sock = self._udp

        def loop():
            while self.running and self._udp is sock:
                try:
                    data, _ = sock.recvfrom(8192)
                except socket.timeout:
                    # sin audio de Companion bot: no se queda «hay voz» pegado con el último dato
                    self.det.voice = False
                    self.det.speechy = False
                    self.det.hist.clear()
                    continue
                except Exception:
                    break
                x = np.frombuffer(data[: len(data) // 2 * 2], dtype="<i2").astype(np.float32) / 32768.0
                self.feed(x)
        threading.Thread(target=loop, daemon=True).start()

    def start(self, device_index, sensitivity):
        self.stop()
        if device_index == -1:
            return self._start_udp(sensitivity)
        try:
            info = sd.query_devices(device_index)
            sr = int(info["default_samplerate"])
            ch = 1 if info["max_input_channels"] < 2 else 2
            self.det = VoiceDetector(sr, sensitivity)

            def cb(indata, frames, t, status):
                x = indata[:, 0] if ch == 1 else indata.mean(axis=1)
                self.feed(x)

            self.stream = sd.InputStream(device=device_index, channels=ch, samplerate=sr,
                                         blocksize=int(sr * 0.03), dtype="float32", callback=cb)
            self.stream.start()
            self.running, self.error = True, ""
        except Exception as e:
            self.running, self.error = False, str(e)

    def stop(self):
        self.running = False
        udp, self._udp = getattr(self, "_udp", None), None
        if udp is not None:
            try:
                udp.close()
            except Exception:
                pass
        if self.stream is not None:
            try:
                self.stream.stop()
                self.stream.close()
            except Exception:
                pass
            self.stream = None


# --------------------------------------------------------------------------
def find_zoiper():
    cands = [os.path.join(os.environ.get(p, ""), "Zoiper5", "Zoiper5.exe")
             for p in ("ProgramFiles", "ProgramFiles(x86)")]
    try:
        out = subprocess.run(["powershell", "-NoProfile", "-Command",
                              "(Get-Process Zoiper5 -ErrorAction SilentlyContinue | Select -First 1).Path"],
                             capture_output=True, text=True, timeout=6,
                             creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).stdout.strip()
        if out:
            cands.insert(0, out)
    except Exception:
        pass
    for c in cands:
        if os.path.isfile(c):
            return c
    return ""


ETIQUETAS_DEFECTO = [
    # nombre que ves, resultado con el que se guarda, etiqueta de calibracion del detector (o null)
    {"nombre": "Buzón", "resultado": "Buzon", "calibra": "buzon"},
    {"nombre": "Mensaje de operadora / robot", "resultado": "No disponible", "calibra": "robot"},
    {"nombre": "Contestó una persona", "resultado": "Contesto", "calibra": "persona"},
    {"nombre": "Cierra la llamada", "resultado": "Cierra la llamada", "calibra": None},
    {"nombre": "Promesa de pago", "resultado": "Promesa de pago", "calibra": None},
    {"nombre": "Llamar después", "resultado": "Llamar después", "calibra": None},
    {"nombre": "Número equivocado / no lo conoce", "resultado": "Número equivocado", "calibra": None},
    {"nombre": "Rechaza pagar", "resultado": "Rechaza pagar", "calibra": None},
    {"nombre": "Ya pagó / reembolso acordado", "resultado": "Ya pagó", "calibra": None},
    {"nombre": "Teléfono apagado / fuera de servicio", "resultado": "Teléfono apagado", "calibra": None},
    {"nombre": "Ocupado", "resultado": "Ocupado", "calibra": None},
    {"nombre": "Tiene WhatsApp, no responde", "resultado": "WhatsApp sin respuesta", "calibra": None},
    {"nombre": "Cliente bloqueado / fraude", "resultado": "Bloqueado / fraude", "calibra": None},
    {"nombre": "Préstamo a nombre de otro", "resultado": "Préstamo de otro", "calibra": None},
    {"nombre": "Falla de línea", "resultado": "Falla de línea", "calibra": None},
    {"nombre": "No contesta", "resultado": "Sin respuesta", "calibra": None},
    {"nombre": "Otro", "resultado": "Otro", "calibra": None},
]


def load_etiquetas():
    """Etiquetas que puedes elegir antes de 'Colgar y siguiente'. Se edita en registros\\etiquetas.json."""
    path = os.path.join(APP_DIR, "registros", "etiquetas.json")
    try:
        with open(path, encoding="utf-8") as f:
            lista = json.load(f)
        if isinstance(lista, list) and lista:
            return lista
    except Exception:
        pass
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        with open(path, "w", encoding="utf-8") as f:
            json.dump(ETIQUETAS_DEFECTO, f, ensure_ascii=False, indent=1)
    except Exception:
        pass
    return list(ETIQUETAS_DEFECTO)


def escritorio():
    """Carpeta Escritorio del usuario (resuelve OneDrive/ubicaciones movidas); si falla, ~/Desktop."""
    try:
        import ctypes
        from ctypes import wintypes
        buf = ctypes.create_unicode_buffer(260)
        if ctypes.windll.shell32.SHGetFolderPathW(None, 0x0000, None, 0, buf) == 0 and buf.value:   # CSIDL_DESKTOP
            return buf.value
    except Exception:
        pass
    return os.path.join(os.path.expanduser("~"), "Desktop")


def diag_log(obj):
    """Diario tecnico de llamadas (una linea JSON por evento) para entender buzones y mensajes de operadora."""
    try:
        os.makedirs(os.path.join(APP_DIR, "registros"), exist_ok=True)
        path = os.path.join(APP_DIR, "registros", f"diagnostico_{time.strftime('%Y%m%d')}.jsonl")
        obj = dict(obj)
        obj["ts"] = time.strftime("%Y-%m-%d %H:%M:%S")
        with open(path, "a", encoding="utf-8") as f:
            f.write(json.dumps(obj, ensure_ascii=False) + "\n")
    except Exception:
        pass


SMS_TEXTOS_DEFECTO = [      # cortos y generales; cada llamada usa uno distinto. {app}=producto, {nombre}=primer nombre, {a|b}=variante al azar
    "{app}: Hola {nombre}, tienes un asunto pendiente con tu préstamo. Comunícate con nosotros hoy. Gracias.",
    "Hola {nombre}, te escribe {app}. Tu préstamo tiene un pago pendiente; escríbenos o llámanos y te ayudamos.",
    "{Aviso|Recordatorio} de {app}: {nombre}, necesitamos hablar contigo sobre tu préstamo. Contáctanos hoy.",
    "{nombre}, {app} te recuerda que tu préstamo requiere atención. Comunícate hoy. Gracias.",
    "Hola {nombre}, intentamos comunicarnos contigo de parte de {app} por tu préstamo. Responde este mensaje o llámanos.",
]
MAPA_CONSOLA_DEFECTO = {   # resultado de AutoDial -> (¿contactado?, «Resultado de cobro» de la consola)
    "Buzon": (False, "Sin respuesta"), "No disponible": (False, "Teléfono suspendido/apagado/ocupado"),
    "Contesto": (True, "Otro"), "Cierra la llamada": (True, "Otro"),
    "Promesa de pago": (True, "Reembolso acordado"), "Llamar después": (True, "Cliente ocupado / devolver llamada"),
    "Número equivocado": (True, "EC no conoce al cliente"), "Rechaza pagar": (True, "Rechazo de pago / cliente sin intención de pago"),
    "Ya pagó": (True, "Reembolso acordado"), "Teléfono apagado": (False, "Teléfono suspendido/apagado/ocupado"),
    "Ocupado": (False, "Teléfono suspendido/apagado/ocupado"), "WhatsApp sin respuesta": (False, "Tiene WA, pero el cliente no responde"),
    "Sin respuesta": (False, "Sin respuesta"), "Silencio": (False, "Sin respuesta"), "Rechazada": (False, "Teléfono suspendido/apagado/ocupado"),
    "Falla de línea": (False, "Otro"), "Otro": (False, "Otro"),
}
MEDIO_POR_TELEFONO = {"Zoiper": "telefono", "MicroSIP": "telefono", "Auto": "telefono", "Pantalla": "telefono", "Web": "sistema"}
FIRMA_REGISTRO = "SR"


class RegistroConsola:
    """Registra cada llamada en el «Récord de cobro» de la consola (registro_consola.py, uno a la vez, en segundo plano).
    Modo: 'off' no hace nada · 'preparar' llena el formulario y lo deja abierto para que tú confirmes · 'auto' lo guarda."""

    def __init__(self, app):
        self.app = app
        self.cola = queue.Queue()
        self.mapa = dict(MAPA_CONSOLA_DEFECTO)
        ruta = os.path.join(APP_DIR, "registros", "mapa_consola.json")
        try:
            if os.path.isfile(ruta):
                for k, v in json.load(open(ruta, encoding="utf-8")).items():
                    self.mapa[k] = (bool(v[0]), str(v[1]))
            else:
                os.makedirs(os.path.dirname(ruta), exist_ok=True)
                json.dump({k: list(v) for k, v in self.mapa.items()}, open(ruta, "w", encoding="utf-8"), ensure_ascii=False, indent=1)
        except Exception:
            pass
        threading.Thread(target=self._hilo, daemon=True).start()

    @property
    def modo(self):
        return self.app.cfg.get("registro_modo", "off")

    def encolar(self, c, resultado, forzar=None):
        """forzar: 'preparar'/'auto' ignora el modo (botón manual)."""
        modo = forzar or self.modo
        if modo == "off" or resultado not in self.mapa:
            return False
        d = caso_campos(c)
        pedido = d.get("pedido")
        if not pedido:
            self.app.root.after(0, lambda: self.app._info("Registro en consola: este contacto no tiene ID de pedido"))
            return False
        contactado, res_consola = self.mapa[resultado]
        tel = re.sub(r"\D", "", str(c.get("number", "")))[-10:]
        contacto = "Personal"
        if c.get("is_ref"):
            refs = caso_refs_cols({**c, "is_ref": False})
            for i, t in ((1, refs[1]), (2, refs[4])):
                if t and re.sub(r"\D", "", t)[-10:] == tel:
                    contacto = f"Contacto {i}"
        tel_sel = self.app.v_tel.get() if hasattr(self.app, "v_tel") else "Zoiper"
        base = f"{resultado}"
        quiere_sms = self._quiere_sms(c, resultado, str(pedido))
        nombre1 = (str(c.get("name", "")).split() or [""])[0].capitalize()
        sms_texto = self._texto_sms(nombre1, caso_campos(c).get("producto") or "")
        if c.get("is_ref"):
            base += f" ({c.get('ref_nombre', '')}, {c.get('ref_relacion', '')})".replace(", )", ")")
        nota = f"{base}.{{SMS}} {datetime.datetime.now():%d/%m/%Y %H:%M} - {FIRMA_REGISTRO}"
        self.cola.put(dict(pedido=pedido, resultado=res_consola, contactado=contactado, contacto=contacto,
                           medio=MEDIO_POR_TELEFONO.get(tel_sel, "telefono"), nota=nota, confirmar=(modo == "auto"),
                           nombre=c.get("name", ""), sms=quiere_sms, sms_texto=sms_texto))
        return True

    def _texto_sms(self, nombre1, app=""):
        """Elige un texto distinto en cada llamada (nunca el mismo dos veces seguidas) y resuelve {a|b} y {nombre}."""
        textos = [t.strip() for t in (self.app.cfg.get("sms_textos") or SMS_TEXTOS_DEFECTO) if str(t).strip()] or list(SMS_TEXTOS_DEFECTO)
        ult = getattr(self, "_sms_ult", -1)
        opciones = [i for i in range(len(textos)) if i != ult] or [0]
        i = random.choice(opciones)
        self._sms_ult = i
        t = textos[i].replace("{nombre}", nombre1).replace("{app}", app or "tu préstamo")
        return re.sub(r"\{([^{}|]+(?:\|[^{}]+)+)\}", lambda m: random.choice(m.group(1).split("|")), t).strip()

    SMS_SI_NO_CONTESTO = ("Buzon", "No disponible", "Sin respuesta", "Silencio", "Ocupado", "Rechazada")

    def _quiere_sms(self, c, resultado, pedido):
        """¿Mandar el SMS de la consola junto con este registro? Solo al titular, una vez por pedido y día, y solo en modo automático."""
        modo = self.app.cfg.get("sms_modo", "siempre")
        if modo == "off" or self.modo != "auto" or c.get("is_ref"):
            return False
        if modo == "no_contesto" and resultado not in self.SMS_SI_NO_CONTESTO:
            return False
        hoy = datetime.datetime.now().strftime("%Y-%m-%d")
        return self._sms_hechos().get(pedido) != hoy

    @staticmethod
    def _sms_ruta():
        return os.path.join(APP_DIR, "registros", "sms_enviados.json")

    def _sms_hechos(self):
        try:
            return json.load(open(self._sms_ruta(), encoding="utf-8"))
        except Exception:
            return {}

    def _sms_marcar(self, pedido):
        d = self._sms_hechos()
        d[pedido] = datetime.datetime.now().strftime("%Y-%m-%d")
        try:
            json.dump(d, open(self._sms_ruta(), "w", encoding="utf-8"))
        except Exception:
            pass

    def _hilo(self):
        while True:
            j = self.cola.get()
            args = [self.app.cfg.get("py_extrae") or sys.executable, os.path.join(APP_DIR, "registro_consola.py"), "registrar",
                    "--pedido", j["pedido"], "--resultado", j["resultado"], "--contactado", "si" if j["contactado"] else "no",
                    "--medio", j["medio"], "--contacto", j["contacto"], "--nota", j["nota"]] + (["--confirmar"] if j["confirmar"] else []) + (["--sms", "--sms-texto", j.get("sms_texto", "")] if j.get("sms") else [])
            try:
                p = subprocess.run(args, capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=60,
                                   creationflags=NO_WINDOW, cwd=APP_DIR)
                sal = ((p.stdout or "") + (p.stderr or "")).strip().splitlines()
                linea = next((l for l in sal if l.startswith("REGISTRO")), sal[-1] if sal else "sin respuesta")
            except Exception as e:
                linea = f"REGISTRO error {e}"
            ok = linea.split()[1:2] in (["guardado"], ["llenado"])
            if "sms=enviado" in linea:
                self._sms_marcar(j["pedido"])
            try:
                with open(os.path.join(APP_DIR, "registros", "registro_consola.log"), "a", encoding="utf-8") as f:
                    f.write(" | ".join([f"{datetime.datetime.now():%Y-%m-%d %H:%M:%S}", j["pedido"], j["nombre"], j["resultado"], linea]) + chr(10))
            except Exception:
                pass
            txt = f"Consola: {j['nombre'] or j['pedido']} → {linea.replace('REGISTRO ', '')}"
            self.app.root.after(0, lambda t=txt, o=ok: self.app._info(("✔ " if o else "⚠ ") + t))


class BuzonEscucha:
    """Lanza y controla las dos herramientas que oyen la llamada: zoiper_tap.py (audio solo de Zoiper) y
    buzon_listener.py (transcripcion con faster-whisper). Si no estan disponibles, AutoDial sigue sin ellas."""
    PUERTO = 47840

    def __init__(self, cfg):
        self.cfg = cfg
        self.procs = []
        self.sock = socket.socket(socket.AF_INET, socket.SOCK_DGRAM)
        self.error = ""

    @property
    def activo(self):
        return bool(self.procs) and all(p.poll() is None for p in self.procs)

    def iniciar(self):
        if not self.cfg.get("buzon_escucha", True) or self.activo:
            return
        self.detener()
        self._matar_huerfanos()
        tap_py, esc_py = self.cfg.get("py_tap", ""), self.cfg.get("py_escucha", "")
        if not (os.path.isfile(tap_py) and os.path.isfile(esc_py)):
            self.error = "Faltan los Python de las herramientas de audio (Ajustes: py_tap / py_escucha)"
            return
        os.makedirs(os.path.join(APP_DIR, "registros"), exist_ok=True)
        self._log_path = os.path.join(APP_DIR, "registros", "escucha.log")
        try:
            self._pos_log = os.path.getsize(self._log_path)
        except OSError:
            self._pos_log = 0
        log = open(self._log_path, "ab")
        env = dict(os.environ, PYTHONIOENCODING="utf-8")
        try:
            self.procs = [
                subprocess.Popen([tap_py, os.path.join(APP_DIR, "zoiper_tap.py"), "--puertos",
                                  f"{self.PUERTO},{AUDIO_PORT}"], stdout=log, stderr=log, env=env,
                                 creationflags=NO_WINDOW),
                subprocess.Popen([esc_py, os.path.join(APP_DIR, "buzon_listener.py"), "--modelo",
                                  self.cfg.get("buzon_modelo", "small")], stdout=log, stderr=log, env=env,
                                 creationflags=NO_WINDOW)]
            self.error = ""
        except Exception as e:
            self.error = str(e)

    @staticmethod
    def _matar_huerfanos():
        """Si AutoDial se cerró a la fuerza, sus herramientas de audio siguen vivas y ocupan el puerto: se cierran."""
        try:
            subprocess.run(["powershell", "-NoProfile", "-Command",
                            "Get-CimInstance Win32_Process | Where-Object { $_.CommandLine -match 'buzon_listener\.py|zoiper_tap\.py' } "
                            "| ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"],
                           creationflags=NO_WINDOW, timeout=15, capture_output=True)
            time.sleep(0.5)
        except Exception:
            pass

    def listo(self):
        """True cuando la captura de audio y la transcripcion ya cargaron (el modelo tarda unos segundos)."""
        if not self.cfg.get("buzon_escucha", True):
            return True
        if not self.activo:
            return False
        try:
            with open(self._log_path, "rb") as f:
                f.seek(self._pos_log)
                txt = f.read().decode("utf-8", "ignore")
        except (OSError, AttributeError):
            return False
        return "escuchando en" in txt and "capturando el audio" in txt

    def _enviar(self, msg):
        try:
            self.sock.sendto(msg, ("127.0.0.1", self.PUERTO))
        except Exception:
            pass

    def reset(self):
        self._enviar(b"RESET")           # llamada nueva: empieza a escuchar

    def conectada(self):
        self._enviar(b"CONECTA")         # desde aqui se vigila el silencio de la otra parte

    def fin(self):
        self._enviar(b"FIN")             # llamada terminada

    def pausa(self):
        self._enviar(b"PAUSA")           # ya se decidio: no se transcribe la conversacion con la persona

    def detener(self):
        for p in self.procs:
            try:
                p.terminate()
            except Exception:
                pass
        self.procs = []


def base_a_excel(db_path, out_path):
    """Convierte base_casos.db (descargada de la consola) en un Excel con nombre, teléfono, deuda, links y referencias."""
    import sqlite3
    con = sqlite3.connect(db_path)
    cols = {r[1] for r in con.execute("PRAGMA table_info(casos)").fetchall()}
    has_links = "link_total" in cols and "link_abono" in cols
    has_refs = "ref1_tel" in cols

    query_cols = ["nombre", "telefono", "monto", "pagado", "dias_vencimiento", "id_pedido",
                  "producto", "tipo_cliente", "sistema", "cuenta", "asesor", "extraido"]
    if has_links:
        query_cols += ["link_total", "link_abono"]
    if has_refs:
        query_cols += ["ref1_nombre", "ref1_tel", "ref1_rel", "ref2_nombre", "ref2_tel", "ref2_rel"]

    rows = con.execute(f"SELECT {', '.join(query_cols)} FROM casos WHERE telefono<>'' ORDER BY rowid").fetchall()
    sin_tel = con.execute("SELECT COUNT(*) FROM casos WHERE telefono=''").fetchone()[0]
    con.close()

    def dinero(v):
        v = str(v or "").strip()
        if re.fullmatch(r"\d{1,3}(\.\d{3})+", v):              # la consola usa punto de miles: 4.000 = 4,000
            return int(v.replace(".", ""))
        try:
            return float(v.replace(",", ""))
        except ValueError:
            return v

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Base"
    headers = ["Nombre", "Teléfono", "Deuda", "Pagado", "Días de vencimiento", "ID de pedido", "Producto",
               "Tipo de cliente", "Sistema", "Cuenta", "Asesor", "Descargado"]
    if has_links:
        headers += ["Link total", "Link abono"]
    if has_refs:
        headers += ["Ref 1 Nombre", "Ref 1 Teléfono", "Ref 1 Relación",
                    "Ref 2 Nombre", "Ref 2 Teléfono", "Ref 2 Relación"]
    ws.append(headers)

    guardados = links_pago.leer(os.path.dirname(os.path.abspath(db_path))) if links_pago else {}
    for r in rows:
        ped = str(r[5])
        lk = guardados.get(ped, {})
        base_vals = [r[0], r[1], dinero(r[2]), dinero(r[3]), int(r[4]) if str(r[4]).isdigit() else r[4], r[5], r[6],
                     r[7], r[8], r[9], r[10], r[11]]
        idx = 12
        if has_links:
            lt = (r[idx] if len(r) > idx and r[idx] else "") or lk.get("link_total", "")
            la = (r[idx + 1] if len(r) > idx + 1 and r[idx + 1] else "") or lk.get("link_abono", "")
            base_vals += [lt, la]
            idx += 2
        if has_refs:
            base_vals += [
                r[idx] if len(r) > idx and r[idx] else "",
                r[idx + 1] if len(r) > idx + 1 and r[idx + 1] else "",
                r[idx + 2] if len(r) > idx + 2 and r[idx + 2] else "",
                r[idx + 3] if len(r) > idx + 3 and r[idx + 3] else "",
                r[idx + 4] if len(r) > idx + 4 and r[idx + 4] else "",
                r[idx + 5] if len(r) > idx + 5 and r[idx + 5] else ""
            ]
        ws.append(base_vals)

    for c in ws[1]:
        c.font = openpyxl.styles.Font(bold=True, color="FFFFFF")
        c.fill = openpyxl.styles.PatternFill("solid", fgColor="2C4A6E")
    for fila in ws.iter_rows(min_row=2):
        fila[1].number_format = "@"                                  # el teléfono como texto
        fila[2].number_format = fila[3].number_format = '"$"#,##0.00'
        if has_refs:
            idx_r1 = 15 if has_links else 13
            idx_r2 = 18 if has_links else 16
            if len(fila) > idx_r1:
                fila[idx_r1].number_format = "@"
            if len(fila) > idx_r2:
                fila[idx_r2].number_format = "@"

    anchos = [28, 16, 12, 10, 12, 14, 22, 14, 10, 16, 16, 18]
    if has_links:
        anchos += [30, 30]
    if has_refs:
        anchos += [22, 16, 16, 22, 16, 16]

    for col_idx, ancho in enumerate(anchos, 1):
        letra = openpyxl.utils.get_column_letter(col_idx)
        ws.column_dimensions[letra].width = ancho

    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    wb.save(out_path)
    return len(rows), sin_tel


# Backends de marcado
# --------------------------------------------------------------------------
NO_WINDOW = getattr(subprocess, "CREATE_NO_WINDOW", 0)


class MicroSipBackend:
    name = "MicroSIP"

    def __init__(self, cfg):
        self.path = cfg.get("microsip_path") or find_microsip()
        if not self.path or not os.path.isfile(self.path):
            raise RuntimeError("No encuentro MicroSIP.exe. Indica la ruta en Ajustes.")

    def dial(self, number):
        subprocess.Popen([self.path, number], creationflags=NO_WINDOW)

    def hangup(self):
        subprocess.Popen([self.path, "/hangupall"], creationflags=NO_WINDOW)


class LineaOcupada(RuntimeError):
    """Zoiper tiene una llamada abierta que no se pudo colgar: no se marca otra (solo una llamada a la vez)."""


class ZoiperBackend:
    """Zoiper5 controlado POR DETRAS: manda clic y teclas directo a su ventana (no necesita estar visible
    ni en primer plano). El comando --dial de Zoiper no marca en esta version, por eso se usa la ventana."""
    name = "Zoiper"
    BOX = (143, 40)          # caja de busqueda/marcado, en pixeles de la ventana interna de Zoiper
    HANG = None              # boton colgar (se calibra con una llamada activa)

    def __init__(self, cfg):
        self.path = cfg.get("zoiper_path") or find_zoiper()
        if not self.path or not os.path.isfile(self.path):
            raise RuntimeError("No encuentro Zoiper5.exe. Indica la ruta en Ajustes.")
        box = cfg.get("zoiper_box")
        if box:
            self.BOX = tuple(box)
        if cfg.get("zoiper_hang"):
            self.HANG = tuple(cfg["zoiper_hang"])
        self.hwnd = self._find()
        if not self.hwnd:
            raise RuntimeError("No encuentro la ventana de Zoiper (abrelo; puede estar tapado, no minimizado a la bandeja).")

    @staticmethod
    def _find(restore=True):
        """Ventana interna de Zoiper. Si esta minimizada (pasa tras colgar) la restaura sin activarla."""
        import ctypes
        from ctypes import wintypes
        u = ctypes.windll.user32
        u.IsIconic.argtypes = [wintypes.HWND]
        u.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
        found, tops = [0], []
        buf = ctypes.create_unicode_buffer(256)

        @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        def child(h, _):
            u.GetClassNameW(h, buf, 256)
            if buf.value == "Chrome_RenderWidgetHostHWND":
                found[0] = h
                return False
            return True

        @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        def top(h, _):
            u.GetClassNameW(h, buf, 256)
            if buf.value == "ZoiperWindowClass" and u.IsWindowVisible(h):
                tops.append(h)
            return True
        u.EnumWindows(top, 0)
        if not tops:
            return 0
        t = tops[0]
        if restore and u.IsIconic(t):
            u.ShowWindow(t, 4)                       # SW_SHOWNOACTIVATE
            time.sleep(0.7)
        u.EnumChildWindows(t, child, 0)
        return found[0]

    @staticmethod
    def _ventana_visible():
        """True si hay una ventana de Zoiper (aunque esté minimizada y aún no tenga su contenido dibujado)."""
        import ctypes
        from ctypes import wintypes
        u = ctypes.windll.user32
        hallada, buf = [False], ctypes.create_unicode_buffer(256)

        @ctypes.WINFUNCTYPE(wintypes.BOOL, wintypes.HWND, wintypes.LPARAM)
        def top(h, _):
            u.GetClassNameW(h, buf, 256)
            if buf.value == "ZoiperWindowClass" and u.IsWindowVisible(h):
                hallada[0] = True
                return False
            return True
        u.EnumWindows(top, 0)
        return hallada[0]

    @staticmethod
    def _sin_dpi():
        """Zoiper ignora los mensajes de un proceso 'DPI aware'; en este hilo se finge DPI-unaware."""
        import contextlib, ctypes

        @contextlib.contextmanager
        def ctx():
            u = ctypes.windll.user32
            try:
                u.SetThreadDpiAwarenessContext.restype = ctypes.c_void_p
                u.SetThreadDpiAwarenessContext.argtypes = [ctypes.c_void_p]
                old = u.SetThreadDpiAwarenessContext(ctypes.c_void_p(-1))      # DPI_AWARENESS_CONTEXT_UNAWARE
            except Exception:
                old = None
            try:
                yield
            finally:
                if old:
                    u.SetThreadDpiAwarenessContext(ctypes.c_void_p(old))
        return ctx()

    @staticmethod
    def _u():
        import ctypes
        from ctypes import wintypes
        u = ctypes.windll.user32
        u.PostMessageW.argtypes = [wintypes.HWND, wintypes.UINT, wintypes.WPARAM, wintypes.LPARAM]
        u.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
        u.GetAncestor.restype = wintypes.HWND
        return u

    def _post(self, msg, wp, lp, hwnd=None):
        self._u().PostMessageW(hwnd or self.hwnd, msg, wp, lp)

    def _click(self, x, y):
        lp = (y << 16) | (x & 0xFFFF)
        self._post(0x0200, 0, lp)            # WM_MOUSEMOVE
        time.sleep(0.05)
        self._post(0x0201, 1, lp)            # WM_LBUTTONDOWN
        time.sleep(0.05)
        self._post(0x0202, 0, lp)            # WM_LBUTTONUP
        time.sleep(0.2)

    def _key(self, vk, char=None):
        self._post(0x0100, vk, 0)            # WM_KEYDOWN
        if char is not None:
            self._post(0x0102, char, 0)      # WM_CHAR (Enter / Retroceso lo necesitan)
        self._post(0x0101, vk, 0)            # WM_KEYUP

    def _activate(self):
        """Avisa a Zoiper que esta activo y con foco (sin traerlo al frente); si no, ignora clics y teclas."""
        top = self._u().GetAncestor(self.hwnd, 2)         # GA_ROOT
        self._post(0x0006, 1, 0, top)                     # WM_ACTIVATE (WA_ACTIVE)
        self._post(0x001C, 1, 0, top)                     # WM_ACTIVATEAPP
        self._post(0x0007, 0, 0)                          # WM_SETFOCUS
        time.sleep(0.2)

    ACTIVAS = ("calling", "early", "connected")

    def _reiniciar_zoiper(self):
        """Cierra Zoiper y lo vuelve a abrir (se registra solo). Devuelve True si la ventana volvió y no quedan tarjetas."""
        diag_log({"tipo": "aviso", "texto": "llamada fantasma: se reinicia Zoiper"})
        try:
            subprocess.run(["taskkill", "/F", "/IM", "Zoiper5.exe"], creationflags=NO_WINDOW, timeout=15, capture_output=True)
            time.sleep(2)
            subprocess.Popen([self.path], creationflags=NO_WINDOW)
            t0 = time.time()
            while time.time() - t0 < 45:
                time.sleep(2)
                h = self._find()
                if h:
                    self.hwnd = h
                    time.sleep(8)                      # tiempo para que se registre con el servidor
                    self.call_state()
                    return not any(st in self.ACTIVAS for st in getattr(self, "tarjetas", []))
        except Exception as e:  # noqa: BLE001
            diag_log({"tipo": "aviso", "texto": f"no pude reiniciar Zoiper: {e}"})
        return False

    def _asegurar_libre(self, maximo=8.0):
        """Solo una llamada a la vez: si hay alguna abierta (o en espera) se cuelga y se verifica antes de marcar."""
        self.hwnd = self._find() or self.hwnd
        t0 = time.time()
        while True:
            self.call_state()
            if not any(st in self.ACTIVAS for st in getattr(self, "tarjetas", [])):
                return
            if time.time() - t0 > maximo:
                diag_log({"tipo": "aviso", "texto": "linea ocupada: no se pudo colgar la llamada anterior",
                          "tarjetas": getattr(self, "tarjetas", [])})
                # Una tarjeta «calling» que no se deja colgar es una llamada fantasma (nadie contestó): se reinicia Zoiper
                # y se sigue solo. Si hay una llamada conectada (persona hablando) NUNCA se reinicia.
                if all(st == "calling" for st in getattr(self, "tarjetas", []) if st in self.ACTIVAS) and self._reiniciar_zoiper():
                    return
                raise LineaOcupada("Zoiper sigue con una llamada abierta que no se pudo colgar")
            self.hangup()
            time.sleep(0.3)

    def dial(self, number):
        self._asegurar_libre()                    # fuera del modo 'sin DPI': la lectura de pantalla usa pixeles reales
        with self._sin_dpi():
            self._dial(number)

    def _dial(self, number):
        self.hwnd = self._find() or self.hwnd
        self._restaurar()
        digits = "".join(c for c in str(number) if c.isdigit() or c == "+")
        self._activate()
        self._click(*self.BOX)
        for _ in range(24):                  # limpia la caja
            self._key(0x08, 8)
            self._key(0x2E)
        time.sleep(0.15)
        for ch in digits:
            self._post(0x0102, ord(ch), 0)   # WM_CHAR
            time.sleep(0.03)
        time.sleep(0.25)
        self._key(0x0D, 13)                  # Enter = llamar

    def call_state(self):
        """Lee el estado de la llamada desde la tarjeta 'Calls' de Zoiper (captura de su ventana, sin mostrarla):
        'idle' | 'calling' | 'early' (media temprana/timbre) | 'connected' (contestaron) | 'ended'."""
        import ctypes
        from ctypes import wintypes
        u, g = ctypes.windll.user32, ctypes.windll.gdi32
        u.GetAncestor.argtypes = [wintypes.HWND, wintypes.UINT]
        u.GetAncestor.restype = wintypes.HWND
        u.GetWindowDC.argtypes = [wintypes.HWND]
        u.GetWindowDC.restype = wintypes.HDC
        u.ReleaseDC.argtypes = [wintypes.HWND, wintypes.HDC]
        u.GetWindowRect.argtypes = [wintypes.HWND, ctypes.POINTER(wintypes.RECT)]
        u.PrintWindow.argtypes = [wintypes.HWND, wintypes.HDC, wintypes.UINT]
        g.CreateCompatibleDC.argtypes = [wintypes.HDC]
        g.CreateCompatibleDC.restype = wintypes.HDC
        g.CreateCompatibleBitmap.argtypes = [wintypes.HDC, ctypes.c_int, ctypes.c_int]
        g.CreateCompatibleBitmap.restype = wintypes.HBITMAP
        g.SelectObject.argtypes = [wintypes.HDC, wintypes.HGDIOBJ]
        g.SelectObject.restype = wintypes.HGDIOBJ
        g.DeleteObject.argtypes = [wintypes.HGDIOBJ]
        g.DeleteDC.argtypes = [wintypes.HDC]
        g.GetDIBits.argtypes = [wintypes.HDC, wintypes.HBITMAP, wintypes.UINT, wintypes.UINT, ctypes.c_void_p,
                                ctypes.c_void_p, wintypes.UINT]

        class BIH(ctypes.Structure):
            _fields_ = [("biSize", wintypes.DWORD), ("biWidth", wintypes.LONG), ("biHeight", wintypes.LONG),
                        ("biPlanes", wintypes.WORD), ("biBitCount", wintypes.WORD), ("biCompression", wintypes.DWORD),
                        ("biSizeImage", wintypes.DWORD), ("biXPels", wintypes.LONG), ("biYPels", wintypes.LONG),
                        ("biClrUsed", wintypes.DWORD), ("biClrImportant", wintypes.DWORD)]
        top = u.GetAncestor(self.hwnd, 2)
        if not top:
            return "idle"
        u.IsIconic.argtypes = [wintypes.HWND]
        if u.IsIconic(top):                          # minimizada: se restaura para poder leerla
            self._restaurar()
        r = wintypes.RECT()
        u.GetWindowRect(top, ctypes.byref(r))
        w, h = r.right - r.left, r.bottom - r.top
        if w < 400 or h < 300:
            return "idle"
        hdc = u.GetWindowDC(top)
        mdc = g.CreateCompatibleDC(hdc)
        bmp = g.CreateCompatibleBitmap(hdc, w, h)
        old = g.SelectObject(mdc, bmp)
        try:
            u.PrintWindow(top, mdc, 2)               # 2 = PW_RENDERFULLCONTENT
            bi = BIH(ctypes.sizeof(BIH), w, -h, 1, 32, 0, 0, 0, 0, 0, 0)
            buf = (ctypes.c_ubyte * (w * h * 4))()
            g.GetDIBits(mdc, bmp, 0, h, buf, ctypes.byref(bi), 0)
        finally:
            g.SelectObject(mdc, old)
            g.DeleteObject(bmp)
            g.DeleteDC(mdc)
            u.ReleaseDC(top, hdc)
        a = np.frombuffer(buf, dtype=np.uint8).reshape(h, w, 4)[:, :, :3][:, :, ::-1].astype(int)   # RGB
        estados = self._estados_tarjetas(a)
        self._ultimo_a = a
        self.tarjetas = estados
        return estados[-1] if estados else "idle"

    @staticmethod
    def _estados_tarjetas(a):
        """Estado de cada tarjeta de la lista 'Calls' (arriba la mas vieja, abajo la mas nueva; 76 px entre ellas)."""
        out = []
        for k in range(6):
            oy = 76 * k
            av = a[160 + oy:200 + oy, 25:75]
            if av.shape[0] < 30:
                break
            gris = (abs(av[:, :, 0] - av[:, :, 1]) < 7) & (abs(av[:, :, 1] - av[:, :, 2]) < 7) & \
                   (av[:, :, 0] > 185) & (av[:, :, 0] < 226)
            if gris.mean() < 0.12:                    # sin avatar = no hay tarjeta
                break
            reg = a[190 + oy:230 + oy, 190:310]
            verde = (abs(reg[:, :, 0] - 172) < 30) & (abs(reg[:, :, 1] - 205) < 30) & (abs(reg[:, :, 2] - 85) < 45)
            rojo = (reg[:, :, 0] > 190) & (reg[:, :, 1] < 80) & (reg[:, :, 2] < 80)
            if rojo.sum() > 500:
                out.append("ended")
                continue
            if verde.sum() > 500:
                xs = np.where(verde.any(axis=0))[0]
                out.append("early" if xs.max() - xs.min() >= 70 else "calling")
                continue
            barras = a[195 + oy:212 + oy, 85:125]
            if ((abs(barras[:, :, 0] - 150) < 60) & (barras[:, :, 1] > 150) & (barras[:, :, 2] < 110)).sum() > 60:
                out.append("connected")
            else:
                out.append("ended")                   # tarjeta sin llamada activa (en espera, terminada...)
        return out

    def _restaurar(self):
        """Si Zoiper quedo minimizado (pasa tras colgar), lo restaura SIN activarlo ni traerlo al frente."""
        import ctypes
        from ctypes import wintypes
        u = ctypes.windll.user32
        u.IsIconic.argtypes = [wintypes.HWND]
        u.ShowWindow.argtypes = [wintypes.HWND, ctypes.c_int]
        top = self._u().GetAncestor(self.hwnd, 2)
        if top and u.IsIconic(top):
            u.ShowWindow(top, 4)                  # SW_SHOWNOACTIVATE
            time.sleep(0.5)

    def _pos_colgar(self, k):
        """Posición (en la captura de la ventana) del botón rojo de colgar de la tarjeta k. Se busca por color, porque su
        posición cambia con el ancho del panel de Zoiper; si no se encuentra se usa la calibración vieja."""
        try:
            a, oy = self._ultimo_a, 76 * k
            reg = a[160 + oy:205 + oy, 200:]
            rojo = (reg[:, :, 0] > 150) & (reg[:, :, 1] < 70) & (reg[:, :, 2] < 70)
            if rojo.sum() >= 20:
                ys, xs = np.where(rojo)
                return int(xs.mean()) + 200, int(ys.mean()) + 160 + oy
        except Exception:
            pass
        return 292, 179 + 76 * k

    def _click_img(self, ix, iy):
        """Clic en el punto (ix, iy) de una captura de la ventana de Zoiper (pixeles fisicos)."""
        import ctypes
        scale = ctypes.windll.user32.GetDpiForSystem() / 96.0
        with self._sin_dpi():                                  # en este modo las coordenadas son logicas
            self._click(int(ix / scale - 7), int(iy / scale - 30))

    def hangup(self):
        """Cuelga TODAS las llamadas activas pulsando el boton rojo de su tarjeta (de la mas nueva a la mas vieja).
        Se verifica con el estado de la ventana; --hang all queda de respaldo."""
        try:
            self._restaurar()
        except Exception:
            pass
        ACTIVAS = ("calling", "early", "connected")
        for _ in range(8):
            try:
                self.call_state()
                activas = [k for k, st in enumerate(getattr(self, "tarjetas", [])) if st in ACTIVAS]
            except Exception:
                break
            if not activas:
                break
            self._click_img(*self._pos_colgar(activas[-1]))
            time.sleep(0.35)
        try:
            self.call_state()
            if any(st in ACTIVAS for st in getattr(self, "tarjetas", [])):
                diag_log({"tipo": "aviso", "texto": "hangup por clic no funciono, se usa --hang all"})
                subprocess.run([self.path, "--hang", "all"], creationflags=NO_WINDOW, timeout=10)
        except Exception:
            pass
        try:
            self._restaurar()
        except Exception:
            pass


class AutoBackend:
    """Cascada: MicroSIP por comando -> Zoiper por comando -> clics en pantalla (coordenadas/imagenes).
    Si un metodo falla al marcar, pasa al siguiente y recuerda el que funciono."""

    def __init__(self, cfg):
        self.chain = []
        for cls in (MicroSipBackend, ZoiperBackend, PointBackend, ImageBackend):
            try:
                self.chain.append(cls(cfg))
            except Exception:
                pass
        if not self.chain:
            raise RuntimeError("No hay ningun metodo de marcado disponible (instala MicroSIP/Zoiper o calibra).")
        self.cur = 0

    @property
    def name(self):
        return self.chain[self.cur].name

    def dial(self, number):
        last = None
        for i in list(range(self.cur, len(self.chain))) + list(range(0, self.cur)):
            try:
                self.chain[i].dial(number)
                self.cur = i
                return
            except Exception as e:
                last = e
        raise last

    def hangup(self):
        for b in self.chain:      # colgar en todos es inofensivo y cubre el cambio de metodo
            try:
                b.hangup()
            except Exception:
                pass


class PointBackend:
    name = "Coordenadas"

    def __init__(self, cfg):
        self.pts = cfg.get("points", {})
        for k, label in (("dial", "caja de marcado"), ("call", "boton llamar"), ("hang", "boton colgar")):
            if k not in self.pts:
                raise RuntimeError(f"Falta calibrar: {label} (Ajustes > Calibrar).")

    def dial(self, number):
        pyautogui.click(*self.pts["dial"])
        pyautogui.hotkey("ctrl", "a")
        pyautogui.press("backspace")
        pyautogui.write(number, interval=0.02)
        time.sleep(0.4)
        pyautogui.click(*self.pts["call"])

    def hangup(self):
        pyautogui.click(*self.pts["hang"])
        time.sleep(0.15)
        pyautogui.click(*self.pts["hang"])


class ImageBackend:
    name = "Imagenes"

    def __init__(self, cfg):
        self.t = {k: sorted(glob.glob(os.path.join(TEMPLATE_DIR, f"{k}*.png"))) for k in ("dial", "call", "hang")}
        for k, label in (("dial", "caja de marcado"), ("call", "boton llamar"), ("hang", "boton colgar")):
            if not self.t[k]:
                raise RuntimeError(f"Falta captura de: {label} (Ajustes > Capturar).")

    @staticmethod
    def _locate(path):
        try:
            try:
                return pyautogui.locateCenterOnScreen(path, confidence=0.88, grayscale=True)
            except (NotImplementedError, TypeError):
                return pyautogui.locateCenterOnScreen(path)
        except Exception:
            return None

    def _find(self, kind, tries=3):
        for _ in range(tries):
            for p in self.t[kind]:
                pos = self._locate(p)
                if pos:
                    return pos
            time.sleep(0.5)
        return None

    def dial(self, number):
        box = self._find("dial")
        if not box:
            raise RuntimeError("No se encuentra la caja de marcado en pantalla.")
        pyautogui.click(box)
        pyautogui.hotkey("ctrl", "a")
        pyautogui.press("backspace")
        pyautogui.write(number, interval=0.02)
        time.sleep(0.4)
        btn = self._find("call")
        if not btn:
            raise RuntimeError("No se encuentra el boton de llamar en pantalla.")
        pyautogui.click(btn)

    def hangup(self):
        btn = self._find("hang", tries=2)
        if btn:
            pyautogui.click(btn)
            time.sleep(0.15)
            pyautogui.click(btn)


def make_backend(cfg):
    b = cfg["backend"]
    if b.startswith("Automatico"):
        return AutoBackend(cfg)
    if b.startswith("Zoiper"):
        return ZoiperBackend(cfg)
    if b.startswith("MicroSIP"):
        return MicroSipBackend(cfg)
    if b.startswith("Coordenadas"):
        return PointBackend(cfg)
    return ImageBackend(cfg)


# --------------------------------------------------------------------------
# Motor de llamadas
# --------------------------------------------------------------------------
class Engine(threading.Thread):
    def __init__(self, contacts, cfg, monitor, ui, events=None, buzon=None):
        super().__init__(daemon=True)
        self.contacts, self.cfg, self.monitor, self.ui = contacts, cfg, monitor, ui
        self.events = events
        self.buzon = buzon
        self.forced = None
        self.voz_ok = False
        self.etiqueta = None                 # (nombre, resultado) elegido por ti para la llamada en curso
        self.t_dial_ts = 0.0
        self.t_talk_ts = 0.0
        self.stop_ev, self.paused, self.skip, self.release = (threading.Event() for _ in range(4))
        self.in_talk = False
        self.current = None

    # controles ------------------------------------------------------
    def toggle_pause(self):
        if self.in_talk:
            return
        if self.paused.is_set():
            self.paused.clear()
            self.ui("state", "Reanudado")
        else:
            self.paused.set()
            self.ui("state", "En pausa")

    def resume(self):
        if self.in_talk:
            self.release.set()
        elif self.paused.is_set():
            self.paused.clear()
            self.ui("state", "Reanudado")

    def next(self):
        self.skip.set()
        self.release.set()

    def mark_voz(self):
        """Orden del escucha: la otra parte lleva medio segundo de sonido claro (alguien habla)."""
        self.voz_ok = True

    def mark_silencio(self):
        """Orden del escucha: la llamada conectada lleva 30 s sin sonido de la otra parte. Se cuelga como no conectada."""
        if not self.forced:
            self.forced = ("Silencio", "silencio")

    def mark_buzon(self, frase=""):
        """Orden del escucha: se oyo un buzon / mensaje de operadora. Cuelga y pasa a la siguiente."""
        dura = any(k in frase for k in ("buzon", "buson", "vos son", "mensaje", "tono", "senal", "grabadora",
                                        "contestador", "bienvenido", "su mensaje", "deje su", "persona",
                                        "motivo", "nombre", "cobrara", "filtro", "asistente", "revisare"))
        if self.in_talk:                     # ya se te aviso como 'contesto': solo frases claras de buzon y al inicio
            if not dura or time.time() - self.t_talk_ts > self.cfg.get("buzon_ventana", 15):
                return
        elif time.time() - self.t_dial_ts < 0.3:
            return
        self.forced = ("Buzon" if dura else "No disponible", frase)

    def stop(self):
        self.stop_ev.set()
        self.release.set()
        self.paused.clear()

    # utilidades -----------------------------------------------------
    def _guardar_calibracion(self, c, result, ring_s, answered_s, timeline):
        """Guarda el audio (max. 90 s) y la linea de tiempo de la llamada hasta que se decidio el resultado.
        Sirve para entender buzones: se rotula luego (campo etiqueta) y se usa para calibrar el detector."""
        import wave
        audio, sr = self.monitor.rec_stop()
        audio = audio[: int(sr * 90)]
        folder = os.path.join(APP_DIR, "registros", "calibracion")
        os.makedirs(folder, exist_ok=True)
        base = f"{time.strftime('%Y%m%d_%H%M%S')}_{str(c['number'])[-4:]}_{result}"
        if len(audio):
            pcm = (np.clip(audio, -1, 1) * 32767).astype("<i2")
            with wave.open(os.path.join(folder, base + ".wav"), "wb") as w:
                w.setnchannels(1)
                w.setsampwidth(2)
                w.setframerate(int(sr))
                w.writeframes(pcm.tobytes())
        meta = {"numero_final": str(c["number"])[-4:], "resultado_automatico": result, "etiqueta": None,
                "timbre_s": round(ring_s, 2), "contesto_sip_s": answered_s and round(answered_s, 2),
                "audio_s": round(len(audio) / sr, 2) if len(audio) else 0, "sample_rate": int(sr),
                "sensibilidad": self.cfg.get("sensitivity"),
                "timeline_columnas": ["t_s", "voz", "parece_habla", "nivel_db"], "timeline": timeline}
        with open(os.path.join(folder, base + ".json"), "w", encoding="utf-8") as f:
            json.dump(meta, f, ensure_ascii=False)

    def _beep(self, kind):
        if not (self.cfg["beep"] and winsound):
            return
        try:
            if kind == "answer":
                for f in (880, 1175, 1568):
                    winsound.Beep(f, 120)
            else:
                winsound.Beep(500, 150)
        except Exception:
            pass

    def _wait_gap(self):
        end = time.time() + self.cfg["gap"] + random.uniform(0, self.cfg["jitter"])
        while time.time() < end and not self.stop_ev.is_set():
            if self.skip.is_set():
                break
            time.sleep(0.05)
        self.skip.clear()

    def _wait_unpaused(self):
        while self.paused.is_set() and not self.stop_ev.is_set():
            time.sleep(0.1)

    # ciclo ----------------------------------------------------------
    def run(self):
        try:
            backend = make_backend(self.cfg)
        except Exception as e:
            self.ui("fatal", str(e))
            return
        self.backend = backend
        notify_companion(self.cfg, "campaign_start")
        queue_ = list(self.contacts)
        rnd = 0
        try:
            self.ui("state", "Marcando")
            while queue_ and not self.stop_ev.is_set():
                retry = []
                for c in queue_:
                    if self.stop_ev.is_set():
                        break
                    self._wait_unpaused()
                    if self.stop_ev.is_set():
                        break
                    res = self._call_one(c, rnd)
                    if res == "Sin respuesta" and rnd < self.cfg["retries"]:
                        retry.append(c)
                    if not self.stop_ev.is_set():
                        self._wait_gap()
                rnd += 1
                queue_ = retry if not self.stop_ev.is_set() else []
                if queue_:
                    self.ui("info", f"Reintentando {len(queue_)} sin respuesta (ronda {rnd + 1})")
        except Exception as e:
            self.ui("fatal", f"Error inesperado: {e}")
        finally:
            try:
                backend.hangup()
            except Exception:
                pass
            self.in_talk = False
            notify_companion(self.cfg, "campaign_end")
            self.ui("finished", self.stop_ev.is_set())

    def _call_one(self, c, rnd):
        cfg, det = self.cfg, self.monitor.det
        use_vad = cfg["vad_enabled"] and self.monitor.running
        self.current = c
        self.ui("calling", c)
        det.reset()
        self.skip.clear()
        t_dial = time.time()
        result, ring_s, talk_s = "Sin respuesta", 0.0, 0.0
        use_ev = cfg.get("use_events") and self.events is not None and self.events.ok
        if use_ev:
            self.events.clear()
        self.forced = None
        self.voz_ok = False
        self.etiqueta = None
        escucha = bool(self.buzon and self.buzon.activo and self.buzon.listo())
        if escucha:
            self.buzon.reset()
        self.t_dial_ts = time.time()
        try:
            self.backend.dial(c["number"])
        except Exception as e:
            if isinstance(e, LineaOcupada):
                self.paused.set()                 # no se marca otra mientras haya una llamada abierta
                self.ui("state", "En pausa")
                self.ui("info", "Zoiper tiene una llamada abierta que no se pudo colgar. Cuélgala y reanuda (Ctrl+P).")
                if escucha:
                    self.buzon.fin()
                self.ui("result", c, "Error", 0, 0, rnd)
                return "Error"
            self.ui("info", f"Error al marcar {c['number']}: {e}")
            self.ui("result", c, "Error", 0, 0, rnd)
            return "Error"
        ev = self.events if (use_ev and getattr(self.backend, "name", "") == "MicroSIP") else None
        t_dial = time.time()
        grabando = bool(cfg.get("record_calls", True) and self.monitor.running)
        timeline, t_last = [], 0.0
        if grabando:
            self.monitor.rec_start()
        limit = cfg["ring_timeout"] if (use_vad or ev) else cfg["fixed_time"]
        if getattr(self.backend, "call_state", None):
            limit = cfg.get("zoiper_max_ring", 90)       # solo tope de seguridad: manda el aviso 'Call ended'
        deadline = t_dial + limit
        answered_at = None
        sfn = getattr(self.backend, "call_state", None)
        st, t_poll, vio_activa = "idle", 0.0, False
        st_prev, transiciones = None, []
        t_idle = None
        while True:
            time.sleep(0.05)
            if grabando and time.time() - t_last >= 0.1:        # linea de tiempo del detector (cada 0,1 s)
                t_last = time.time()
                timeline.append([round(t_last - t_dial, 2), int(det.voice), int(det.speechy), round(det.last_db, 1)])
            if self.stop_ev.is_set():
                result = "Detenido"
                break
            if self.skip.is_set():
                self.skip.clear()
                result = "Omitido"
                break
            if self.forced:                                  # orden del escucha de buzones
                result, frase_buzon = self.forced
                self.forced = None
                self.ui("info", f"{c['number']}: {result.lower()} detectado ({frase_buzon})")
                break
            if self.paused.is_set():
                ps = time.time()
                self._wait_unpaused()
                deadline += time.time() - ps
                continue
            now = time.time()
            ring_s = now - t_dial
            if sfn:                                  # Zoiper: el estado sale de su propia ventana
                if now - t_poll >= 0.3:
                    t_poll = now
                    try:
                        st = sfn()
                    except Exception:
                        st = "idle"
                if st != st_prev:                    # linea de tiempo de estados de Zoiper
                    transiciones.append([round(now - t_dial, 2), st])
                    st_prev = st
                if st in ("calling", "early", "connected"):
                    vio_activa = True
                if st == "connected":
                    if answered_at is None:
                        answered_at = now
                        if escucha:
                            self.buzon.conectada()
                    if escucha and now - answered_at < cfg.get("buzon_espera", 1.5):
                        self.ui("tick", ring_s, limit, "verificando buzón")
                        continue                              # un instante por si es un buzon
                    result = "Contesto"
                    break
                if st == "ended" and (vio_activa or ring_s > 8):    # 'ended' viejo de la llamada anterior se ignora
                    result = "Rechazada"
                    break
                # una llamada rechazada desaparece de la lista sin mostrar 'Call ended': tarjeta ausente = terminada
                if st == "idle":
                    t_idle = t_idle or now
                    if (vio_activa and now - t_idle >= 1.2) or (not vio_activa and now - t_idle >= 8):
                        result = "Rechazada"
                        break
                else:
                    t_idle = None
                self.ui("tick", ring_s, limit, "timbrando" if st in ("calling", "early") else "marcando")
                if now >= deadline:
                    result = "Sin respuesta"
                    break
                continue
            if ev:
                if ev.ev["busy"].is_set():
                    result = "Ocupado"
                    break
                if answered_at is None and ev.ev["answer"].is_set():
                    answered_at = now
                    det.reset()
                    self.ui("info", f"{c['number']}: contestaron (señal SIP), verificando voz...")
                if answered_at is not None:
                    self.ui("tick", ring_s, limit, "verificando voz")
                    if not use_vad:
                        result = "Contesto"
                        break
                    if det.voice:
                        result = "Contesto"
                        break
                    if now - answered_at >= cfg["voice_confirm"]:
                        result = "Buzon"
                        break
                    if ev.ev["end"].is_set():
                        result = "Rechazada"
                        break
                    continue
                if ev.ev["end"].is_set():
                    result = "Rechazada"
                    break
                self.ui("tick", ring_s, limit, "timbrando")
                if now >= deadline:
                    result = "Sin respuesta"
                    break
                continue
            self.ui("tick", ring_s, limit, "")
            if use_vad and ring_s >= cfg["min_ring"] and det.voice:
                result = "Contesto"
                break
            if now >= deadline:
                result = "Sin respuesta" if use_vad else "Completada"
                break

        if escucha and result != "Contesto":
            self.buzon.pausa()                    # decidido: no hace falta seguir escuchando
        if grabando:                          # se corta aqui: no se graba la conversacion con la persona
            try:
                self._guardar_calibracion(c, result, ring_s, answered_at and (answered_at - t_dial), timeline)
            except Exception as e:
                self.ui("info", f"No se pudo guardar la calibracion: {e}")
        if result == "Contesto":
            self.in_talk = True
            self.release.clear()
            if ev:
                ev.ev["end"].clear()
            t_talk = time.time()
            self.t_talk_ts = t_talk
            pausa_enviada = not escucha
            wait_mode = cfg["on_voice"].startswith("Pausar")
            limit_talk = cfg["max_talk"]
            avisado = False
            companion_avisado = False
            espera_aviso = cfg.get("companion_espera", 6) if escucha else 0
            t_fin = None
            act_seguidas = 0
            t_estado = 0.0
            self.ui("state", "Verificando que no sea buzón…")
            while not self.stop_ev.is_set() and not self.release.is_set():
                talk_s = time.time() - t_talk
                if self.forced:                       # buzon / silencio detectado por el escucha
                    result, frase_buzon = self.forced
                    self.forced = None
                    if frase_buzon == "silencio":
                        self.ui("info", f"{c['number']}: 30 s en silencio, se cuelga (no conectada)")
                    else:
                        self.ui("info", f"{c['number']}: era un {result.lower()} ({frase_buzon})")
                    break
                # persona confirmada = pasó la verificación de buzón Y se oyó voz (el silencio no cuenta)
                if not avisado and talk_s >= espera_aviso and (self.voz_ok or not escucha):
                    avisado = True
                    self._beep("answer")
                    self.ui("answered", c)
                    if escucha:                                   # sin escucha no se puede confirmar: no se avisa a Companion
                        companion_avisado = True
                        notify_companion(cfg, "answered", c)
                if avisado:
                    self.ui("talk", talk_s)
                else:
                    self.ui("tick", talk_s, espera_aviso,
                            "verificando buzón" if talk_s < espera_aviso else "esperando voz")
                if sfn and time.time() - t_estado >= 0.5:         # la llamada se cierra sola si la otra parte cuelga
                    t_estado = time.time()
                    try:
                        st_t = sfn()
                    except Exception:
                        st_t = "connected"
                    if st_t in ("ended", "idle"):
                        t_fin = t_fin or time.time()
                        act_seguidas = 0
                        if time.time() - t_fin >= 1.2:
                            self.ui("info", f"{c['number']}: la llamada terminó")
                            break
                    else:
                        act_seguidas += 1
                        if act_seguidas >= 3:        # 3 lecturas activas seguidas (~1.5 s) = sigue viva de verdad
                            t_fin = None              # un parpadeo suelto al restaurar la ventana no reinicia el fin
                if not pausa_enviada and talk_s >= cfg.get("buzon_ventana", 15):
                    self.buzon.pausa()                # pasada la ventana ya no se transcribe la conversacion
                    pausa_enviada = True
                if not wait_mode and talk_s >= max(1, limit_talk):
                    break
                if wait_mode and limit_talk and talk_s >= limit_talk:
                    break
                if ev and ev.ev["end"].is_set():
                    self.ui("info", f"{c['number']}: la llamada terminó")
                    break
                time.sleep(0.1)
            talk_s = time.time() - t_talk
            self.in_talk = False
            if escucha and not pausa_enviada:
                self.buzon.pausa()
            self.skip.clear()
            if companion_avisado:
                notify_companion(cfg, "ended", c, result)
        result_auto = result
        if self.etiqueta:                      # lo que tu elijas manda sobre lo que detecto el programa
            result = self.etiqueta[1]
        diag_log({"tipo": "llamada", "numero_final": str(c["number"])[-4:], "nombre": c.get("name", ""),
                  "resultado": result, "resultado_auto": result_auto,
                  "etiqueta": self.etiqueta[0] if self.etiqueta else None, "timbre_s": round(ring_s, 2), "hablado_s": round(talk_s, 2),
                  "transiciones": transiciones, "backend": getattr(self.backend, "name", "")})
        try:
            self.backend.hangup()                 # si la llamada ya termino solo verifica; nunca se omite
        except Exception:
            pass
        if escucha:
            self.buzon.fin()
        self.ui("result", c, result, ring_s, talk_s, rnd)
        return result


# --------------------------------------------------------------------------
# Interfaz
# --------------------------------------------------------------------------
COLUMNAS_DEF = [("n", 40, "#", False), ("nombre", 170, "Nombre", True), ("numero", 115, "Número", False),
                ("estado", 115, "Estado", False), ("deuda", 76, "Deuda", False), ("dias", 52, "Días", False),
                ("r1n", 130, "Ref 1 Nombre", False), ("r1t", 112, "Ref 1 Teléfono", False),
                ("r1r", 90, "Ref 1 Relación", False), ("r2n", 130, "Ref 2 Nombre", False),
                ("r2t", 112, "Ref 2 Teléfono", False), ("r2r", 90, "Ref 2 Relación", False),
                ("link", 44, "Link", False), ("pedido", 96, "ID pedido", False),
                ("producto", 120, "Producto", False), ("pagado", 70, "Pagado", False),
                ("tipo", 100, "Tipo cliente", False), ("sistema", 64, "Sistema", False),
                ("cuenta", 90, "Cuenta", False), ("asesor", 100, "Asesor", False),
                ("timbre", 60, "Timbre", False), ("hablado", 68, "Hablado", False),
                ("hora", 62, "Hora", False)]


class App:
    APP_DIR = APP_DIR
    COLORS = {"bg": C_BG, "panel": C_PANEL, "panel2": C_PANEL2, "text": C_TEXT, "muted": C_MUTED}

    def __init__(self, root):
        self.root = root
        self.cfg = load_json(CONFIG_PATH, DEFAULTS)
        self.monitor = AudioMonitor()
        self.engine = None
        self.contacts, self.all_contacts = [], []
        self.registro_consola = RegistroConsola(self)
        self.session = []            # resultados de esta sesion
        self.counts = {"Contesto": 0, "Sin respuesta": 0, "Ocupado": 0, "Buzon": 0, "Rechazada": 0,
                       "Omitido": 0, "Error": 0, "Completada": 0, "No disponible": 0, "Silencio": 0}
        self.events = EventListener()
        self.events.start()
        self.buzon = BuzonEscucha(self.cfg)
        threading.Thread(target=self.buzon.iniciar, daemon=True).start()      # el modelo tarda unos segundos
        self.cmd_listener = CommandListener(self._remote_command)
        self.cmd_listener.start()
        self.dnc = load_dnc()
        self.progress = load_json(PROGRESS_PATH, {})
        self._cargar_sesion_hoy()                 # al reiniciar, continúa el registro/contadores del día
        self.q = queue.Queue()
        self.devices = list_input_devices()
        self.t_start = None
        self.total = 0
        self.done = 0

        root.title(f"{APP_NAME} {APP_VERSION}")
        root.geometry("1280x940")
        root.minsize(1100, 760)
        root.configure(bg=C_BG)
        self._style()
        self._build()
        self._ult_tam, self._redim, self._redim_id = None, False, None
        self.root.bind("<Configure>", self._al_redimensionar, add="+")
        self._apply_topmost()
        self._restart_audio()
        self._register_hotkeys()
        self.root.bind_all("<Control-l>", lambda e: self.link_pago())
        if self.cfg.get("last_file") and os.path.isfile(self.cfg["last_file"]):
            self._load_file(self.cfg["last_file"])
        root.protocol("WM_DELETE_WINDOW", self.on_close)
        self.root.after(50, self._poll)
        self.root.after(80, self._meter)
        self._t_escucha = time.time()
        self.root.after(300, self._esperar_escucha)
        self.root.after(15000, self._auto_base)

    # estilo ---------------------------------------------------------
    def _style(self):
        st = ttk.Style()
        st.theme_use("clam")
        sel = mezcla(P["prim"], C_PANEL, .20)
        st.configure(".", background=C_BG, foreground=C_TEXT, fieldbackground=C_PANEL2, bordercolor=C_PANEL,
                     lightcolor=C_PANEL, darkcolor=C_PANEL, font=("Segoe UI", 10))
        st.configure("TFrame", background=C_BG)
        st.configure("Panel.TFrame", background=C_PANEL)
        st.configure("TLabel", background=C_BG, foreground=C_TEXT)
        st.configure("Panel.TLabel", background=C_PANEL, foreground=C_TEXT)
        st.configure("Muted.TLabel", background=C_PANEL, foreground=C_MUTED)
        st.configure("TCheckbutton", background=C_PANEL, foreground=C_TEXT)
        st.map("TCheckbutton", background=[("active", C_PANEL)])
        st.configure("TButton", background=C_PANEL2, foreground=C_TEXT, padding=(14, 8), borderwidth=0)
        st.map("TButton", background=[("active", "#E0D9E6"), ("disabled", C_PANEL)], foreground=[("disabled", "#A39DA9")])
        st.configure("Go.TButton", background=P["prim"], foreground=P["prim_t"], font=("Segoe UI Semibold", 10))
        st.map("Go.TButton", background=[("active", P["prim_h"]), ("disabled", C_PANEL)])
        st.configure("Stop.TButton", background=P["mal"], foreground="#FFFFFF", font=("Segoe UI Semibold", 10))
        st.map("Stop.TButton", background=[("active", P["mal_h"]), ("disabled", C_PANEL)])
        st.configure("Treeview", background=C_PANEL, fieldbackground=C_PANEL, foreground=C_TEXT, rowheight=30,
                     borderwidth=0, font=("Segoe UI", 10))
        st.configure("Treeview.Heading", background=C_PANEL2, foreground=C_MUTED, borderwidth=0, padding=(8, 8),
                     font=("Segoe UI Semibold", 10))
        st.map("Treeview.Heading", background=[("active", "#E0D9E6")])
        st.map("Treeview", background=[("selected", sel)], foreground=[("selected", C_TEXT)])
        for o in ("Vertical", "Horizontal"):
            st.configure(f"{o}.TScrollbar", background="#CAC4D0", troughcolor=C_PANEL, bordercolor=C_PANEL,
                         arrowcolor="#CAC4D0", relief="flat", gripcount=0, arrowsize=10)
            st.map(f"{o}.TScrollbar", background=[("active", "#A39DA9")])
        st.configure("TCombobox", fieldbackground=C_PANEL2, background=C_PANEL2, foreground=C_TEXT, arrowcolor=C_ACC,
                     bordercolor=C_PANEL2, padding=8)
        st.map("TCombobox", fieldbackground=[("readonly", C_PANEL2)], foreground=[("readonly", C_TEXT)])
        st.configure("TSpinbox", fieldbackground=C_PANEL2, background=C_PANEL2, foreground=C_TEXT, arrowcolor=C_ACC,
                     bordercolor=C_PANEL2, padding=6)
        st.configure("TEntry", fieldbackground=C_PANEL2, foreground=C_TEXT, bordercolor=C_PANEL2, padding=8)
        st.configure("TSeparator", background="#E0D9E6")
        st.configure("Horizontal.TProgressbar", troughcolor=C_PANEL2, background=P["ok"], borderwidth=0)
        st.configure("TScale", background=C_PANEL)
        self.root.option_add("*TCombobox*Listbox.background", C_PANEL2)
        self.root.option_add("*TCombobox*Listbox.foreground", C_TEXT)
        self.root.option_add("*TCombobox*Listbox.selectBackground", sel)

    # construccion ---------------------------------------------------
    def _build(self):
        nb = Pestanas(self.root, bg=C_BG)
        nb.pack(fill="both", expand=True, padx=16, pady=14)
        tk.Label(nb.derecha, text="📞  AutoDial PRO", bg=C_BG, fg=C_ACC, font=fuente(16, True)).pack(side="right", padx=(0, 4))
        self.nb = nb
        self.tab_main = tk.Frame(nb, bg=C_BG)
        self.tab_msg = tk.Frame(nb, bg=C_BG)
        self.tab_resp = tk.Frame(nb, bg=C_BG)
        self.tab_set = ttk.Frame(nb)
        nb.add(self.tab_main, text="📞  Llamadas")
        nb.add(self.tab_msg, text="💬  Mensajes")
        nb.add(self.tab_resp, text="📥  Respuestas")
        nb.add(self.tab_set, text="⚙  Ajustes")
        self._build_main()
        self._build_settings()
        colores = dict(bg=C_BG, panel=C_PANEL, panel2=C_PANEL2, text=C_TEXT, muted=C_MUTED, ok=C_OK, bad=C_BAD,
                       warn=C_WARN, acc=C_ACC)
        self.m_msg = MensajesTab(self, self.tab_msg, APP_DIR, colores)
        self.m_resp = RespuestasTab(self, self.tab_resp, APP_DIR, colores)
        nb.bind("<<NotebookTabChanged>>", lambda e: self.m_msg._actualizar_conteo())
        self.root.after(1500, self._actualizar_banda)

    def _actualizar_banda(self):
        """Franja de estado como la «ConnectionBar» de la app del celular."""
        try:
            zoiper = bool(ZoiperBackend._find(restore=False) or ZoiperBackend._ventana_visible())
        except Exception:
            zoiper = False
        escucha = self.buzon.listo() if hasattr(self, "buzon") else False
        usa_escucha = self.cfg.get("buzon_escucha", True)
        if not zoiper:
            self.nb.banda.set("No encuentro Zoiper: ábrelo para poder marcar", "mal")
        elif usa_escucha and not escucha:
            self.nb.banda.set("Zoiper listo · cargando la escucha de buzones…", "aviso")
        else:
            self.nb.banda.set("Todo listo · Zoiper conectado" + (" · escucha de buzones activa" if usa_escucha else ""), "ok")
        self.root.after(4000, self._actualizar_banda)

    def _elegir_telefono(self):
        nuevo = dict(self._tel_opts).get(self.v_tel.get())
        if not nuevo:
            return
        self.cfg["backend"] = nuevo
        self.guardar_cfg()
        marcando = bool(getattr(self, "engine", None) and self.engine.is_alive())
        self._info("Teléfono: " + self.v_tel.get() + (" — cambia al terminar esta tanda." if marcando else " — se usará al darle Iniciar."))

    def _elegir_registro(self, guardar=True):
        m = self.v_regcons.get()
        if guardar:
            self.cfg["registro_modo"] = m
            self.guardar_cfg()
        if guardar:
            self._info({"off": "Registro en la consola apagado.", "preparar": "Registro en consola: tras cada llamada se llena el «Récord de cobro» y tú confirmas.",
                        "auto": "Registro en consola automático: se guarda solo tras cada llamada."}[m])
        self.lbl_regcons.config(text={
            "off": "No se escribe nada en la consola.",
            "preparar": "Tras cada llamada llena el «Récord de cobro» y lo deja abierto para que tú confirmes.",
            "auto": "After each call, log the result automatically in the external collections console (optional plugin)."}[m])

    def _editar_sms(self):
        """Ventana para escribir los textos del SMS (cortos y generales). Se separan con una línea en blanco; cada llamada usa uno distinto."""
        win = tk.Toplevel(self.root)
        win.title("Textos del SMS")
        win.configure(bg=C_BG)
        win.geometry("600x470")
        win.transient(self.root)
        tk.Label(win, text="Textos del SMS", bg=C_BG, fg=C_TEXT, font=fuente(14, True)).pack(anchor="w", padx=20, pady=(16, 2))
        tk.Label(win, text="Un texto por bloque, separados con una línea en blanco. Cada llamada usa uno distinto. {nombre} = primer nombre; "
                           "{app} = nombre del producto, {Hola|Buenas} = variante al azar, {link} = el link de pago que la consola prepara para ese caso (opcional). "
                           "Reemplaza al texto de la consola.",
                 bg=C_BG, fg=C_MUTED, font=fuente(9), wraplength=560, justify="left").pack(anchor="w", padx=20)
        caja = tk.Text(win, height=14, wrap="word", font=fuente(11), relief="flat", bg=C_PANEL2, fg=C_TEXT, padx=10, pady=8)
        caja.pack(fill="both", expand=True, padx=20, pady=10)
        caja.insert("1.0", "\n\n".join(self.cfg.get("sms_textos") or SMS_TEXTOS_DEFECTO))
        cont = tk.Label(win, text="", bg=C_BG, fg=C_MUTED, font=fuente(9))
        cont.pack(anchor="w", padx=20)

        def bloques():
            return [b.strip() for b in re.split(r"\n\s*\n", caja.get("1.0", "end-1c")) if b.strip()]

        def contar(_=None):
            bs = bloques()
            largos = sum(1 for b in bs if len(b) > 160)
            cont.config(text=f"{len(bs)} texto(s)" + (f" · {largos} pasan de 160 caracteres (se dividen en varios SMS)" if largos else " · todos caben en 1 SMS"))
        caja.bind("<KeyRelease>", contar)
        contar()

        def guardar():
            bs = bloques()
            if bs:
                self.cfg["sms_textos"] = bs
                self.guardar_cfg()
                self._info(f"{len(bs)} texto(s) de SMS guardados.")
            win.destroy()
        fila = tk.Frame(win, bg=C_BG)
        fila.pack(fill="x", padx=20, pady=(4, 14))
        Boton(fila, "Guardar", guardar, "primario", alto=40).pack(side="right")
        Boton(fila, "Cancelar", win.destroy, "sec", alto=40).pack(side="right", padx=8)

    def _elegir_sms(self):
        m = self.v_sms.get()
        self.cfg["sms_modo"] = m
        self.guardar_cfg()
        self._info("SMS sin enviar." if m == "off" else
                   "Cada llamada al titular lleva su SMS y queda registrada en UNA sola gestión de la consola.")
        if m != "off" and self.cfg.get("registro_modo", "off") != "auto":
            self._info("Ojo: el SMS sale junto con el registro; pon «Consola» en Automático.")

    def registrar_seleccion(self):
        sel = self.tree.selection()
        if not sel:
            self._info("Elige una fila de la lista para registrarla en la consola")
            return
        iid = sel[0]
        c = next((x for x in self.all_contacts if x["number"] == iid), None)
        res = self.progress.get(iid)
        if not c or res not in self.registro_consola.mapa:
            self._info("Esa fila aún no tiene una llamada con resultado para registrar")
            return
        modo = self.cfg.get("registro_modo", "off")
        self.registro_consola.encolar(c, res, forzar="preparar" if modo in ("off", "preparar") else "auto")

    def _build_main(self):
        f = self.tab_main
        f.columnconfigure(0, weight=0, minsize=410)
        f.columnconfigure(1, weight=1)
        f.rowconfigure(0, weight=1)
        T = lambda parent, **kw: tk.Label(parent, bg=C_PANEL, **kw)

        # ---- columna izquierda: quién está en llamada + controles ----
        izq = tk.Frame(f, bg=C_BG)
        izq.grid(row=0, column=0, sticky="nsew", padx=(0, 14))

        t1 = Tarjeta(izq, bg=C_BG, pad=14)
        t1.pack(fill="x", pady=(0, 8))
        c1 = t1.cuerpo
        T(c1, text="AHORA", fg=C_MUTED, font=fuente(10, True)).pack(anchor="w")
        self.lbl_state = T(c1, text="Listo", fg=C_OK, font=fuente(18, True), anchor="w")
        self.lbl_state.pack(fill="x", pady=(2, 0))
        self.lbl_name = T(c1, text="", fg=C_TEXT, font=fuente(16, True), anchor="w", justify="left", wraplength=340)
        self.lbl_name.pack(fill="x", pady=(2, 0))
        self.lbl_number = T(c1, text="—", fg=C_ACC, font=fuente(16, mono=True), anchor="w")
        self.lbl_number.pack(fill="x")
        self.lbl_timer = T(c1, text="", fg=C_MUTED, font=fuente(11), anchor="w")
        self.lbl_timer.pack(fill="x", pady=(2, 0))
        self.lbl_note = T(c1, text="", fg=C_MUTED, font=fuente(10), anchor="w", justify="left", wraplength=340)
        self.lbl_note.pack(fill="x", pady=(2, 8))
        T(c1, text="Etiqueta de esta llamada  (Ctrl+1…9)", fg=C_MUTED, font=fuente(10)).pack(anchor="w")
        self.etiquetas = load_etiquetas()
        self.AUTO = "(automática)"
        self.cb_tag = ttk.Combobox(c1, state="readonly", width=38,
                                   values=[self.AUTO] + [f"{k + 1}. {e['nombre']}" if k < 9 else e["nombre"]
                                                         for k, e in enumerate(self.etiquetas)])
        self.cb_tag.set(self.AUTO)
        self.cb_tag.pack(fill="x", pady=(4, 0))
        self.cb_tag.bind("<<ComboboxSelected>>", lambda e: self._tag_desde_lista())
        fila_a = tk.Frame(c1, bg=C_PANEL)
        fila_a.pack(fill="x", pady=(8, 0))
        self.lbl_audio = T(fila_a, text="", fg=C_MUTED, font=fuente(9), anchor="e")
        self.lbl_audio.pack(side="right", padx=(8, 0))
        self.meter = tk.Canvas(fila_a, width=150, height=14, bg=C_PANEL, highlightthickness=0, bd=0)
        self.meter.pack(side="left", fill="x", expand=True)

        t2 = Tarjeta(izq, bg=C_BG, pad=14)
        t2.pack(fill="x", pady=(0, 8))
        c2 = t2.cuerpo
        self._tel_opts = [("Zoiper", "Zoiper (comando)"), ("MicroSIP", "MicroSIP (comando)"),
                          ("Auto", "Automatico (MicroSIP > Zoiper > pantalla)"), ("Pantalla", "Coordenadas (cualquier softphone)")]
        actual = self.cfg.get("backend", "")
        self.v_tel = tk.StringVar(value=next((k for k, v in self._tel_opts if v == actual),
                                             "Imagenes" if actual.startswith("Imagenes") else "Zoiper"))
        self.lbl_tel = T(c2, text="", fg=C_MUTED, font=fuente(9))      # aviso corto (no ocupa espacio si está vacío)
        fila_t = tk.Frame(c2, bg=C_PANEL)
        fila_t.pack(fill="x")
        T(fila_t, text="Teléfono", fg=C_MUTED, font=fuente(10, True), width=9, anchor="w").pack(side="left")
        self.seg_tel = Segmentado(fila_t, [(k, k) for k, _ in self._tel_opts], self.v_tel, command=self._elegir_telefono,
                                  bg=C_PANEL, alto=34, pad=11, pista=C_PANEL2, fuente_=fuente(9, True))
        self.seg_tel.pack(side="left")
        fila_r = tk.Frame(c2, bg=C_PANEL)
        fila_r.pack(fill="x", pady=(4, 0))
        T(fila_r, text="Consola", fg=C_MUTED, font=fuente(10, True), width=9, anchor="w").pack(side="left")
        self.v_regcons = tk.StringVar(value=self.cfg.get("registro_modo", "off"))
        Segmentado(fila_r, [("off", "Apagado"), ("preparar", "Preparar"), ("auto", "Automático")], self.v_regcons,
                   command=self._elegir_registro, bg=C_PANEL, alto=34, pad=11, pista=C_PANEL2,
                   fuente_=fuente(9, True)).pack(side="left")
        fila_s = tk.Frame(c2, bg=C_PANEL)
        fila_s.pack(fill="x", pady=(4, 0))
        T(fila_s, text="SMS", fg=C_MUTED, font=fuente(10, True), width=9, anchor="w").pack(side="left")
        self.v_sms = tk.StringVar(value="off" if self.cfg.get("sms_modo", "siempre") == "off" else "siempre")
        Segmentado(fila_s, [("siempre", "Con cada llamada"), ("off", "No")], self.v_sms,
                   command=self._elegir_sms, bg=C_PANEL, alto=30, pad=10, pista=C_PANEL2,
                   fuente_=fuente(9, True)).pack(side="left")
        Boton(fila_s, "✎ Textos", self._editar_sms, "contorno", alto=30, padx=10, fuente_=fuente(9, True)).pack(side="left", padx=(8, 0))
        self.lbl_regcons = T(c2, text="", fg=C_MUTED, font=fuente(9))   # texto de ayuda: solo en la barra de información
        self._elegir_registro(guardar=False)

        t3 = Tarjeta(izq, bg=C_BG, pad=14)
        t3.pack(fill="x", side="bottom", before=t1)      # Iniciar y compañía nunca quedan cortados
        c3 = t3.cuerpo
        self.btn_start = Boton(c3, "▶  Iniciar", self.start, "primario", alto=56)
        self.btn_start.pack(fill="x", pady=(0, 8))
        self.btn_next = Boton(c3, "📞  Colgar y siguiente   (Ctrl+N)", self.next, "peligro", alto=52, state="disabled")
        self.btn_next.pack(fill="x", pady=(0, 8))
        fila = tk.Frame(c3, bg=C_PANEL)
        fila.pack(fill="x", pady=(0, 8))
        fila.columnconfigure((0, 1), weight=1, uniform="b")
        self.btn_pause = Boton(fila, "⏸  Pausar", self.toggle_pause, "sec", state="disabled")
        self.btn_pause.grid(row=0, column=0, sticky="ew", padx=(0, 4))
        self.btn_resume = Boton(fila, "✔  Terminé", self.resume, "sec", state="disabled")
        self.btn_resume.grid(row=0, column=1, sticky="ew", padx=(4, 0))
        fila2 = tk.Frame(c3, bg=C_PANEL)
        fila2.pack(fill="x", pady=(0, 8))
        fila2.columnconfigure((0, 1), weight=1, uniform="b")
        self.btn_dnc = Boton(fila2, "🚫  No llamar", self.mark_dnc, "sec", state="disabled")
        self.btn_dnc.grid(row=0, column=0, sticky="ew", padx=(0, 4))
        Boton(fila2, "💳  Link de pago", self.link_pago, "contorno").grid(row=0, column=1, sticky="ew", padx=(4, 0))
        self.btn_stop = Boton(c3, "■  Detener   (Ctrl+Alt+F)", self.stop, "contorno_rojo", alto=44, state="disabled")
        self.btn_stop.pack(fill="x")

        # ---- columna derecha: lista completa con el avance ----
        der = tk.Frame(f, bg=C_BG)
        der.grid(row=0, column=1, sticky="nsew")
        tarj = Tarjeta(der, bg=C_BG, relleno=True)
        tarj.pack(fill="both", expand=True)
        right = tarj.cuerpo

        head = tk.Frame(right, bg=C_PANEL)
        head.pack(fill="x")
        Boton(head, "📂  Abrir lista", self.browse, "sec", alto=40).pack(side="left")
        self.lbl_file = T(head, text="Sin lista cargada", fg=C_TEXT, font=fuente(11, True))
        self.lbl_file.pack(side="left", padx=12)
        self.lbl_info = T(head, text="", fg=C_MUTED, font=fuente(10))
        self.lbl_info.pack(side="left")
        self.progress_bar = BarraProgreso(right, bg=C_PANEL)
        self.progress_bar.pack(fill="x", pady=(12, 8))
        self.lbl_stats = T(right, text="", fg=C_TEXT, font=fuente(10), anchor="w")
        self.lbl_stats.pack(fill="x")

        # barra inferior: la base y los registros
        inferior = tk.Frame(right, bg=C_PANEL)
        inferior.pack(side="bottom", fill="x", pady=(10, 0))
        fila_base = tk.Frame(inferior, bg=C_PANEL)
        fila_base.pack(fill="x")
        T(fila_base, text="BASE", fg=C_MUTED, font=fuente(10, True), width=9, anchor="w").pack(side="left")
        T(fila_base, text="Casos a bajar", fg=C_MUTED, font=fuente(10)).pack(side="left")
        self.v_casos = tk.IntVar(value=int(self.cfg.get("auto_base_casos") or 150))
        self.v_casos.trace_add("write", lambda *_: self._cfg_changed())
        ttk.Spinbox(fila_base, from_=10, to=1000, increment=10, width=6, textvariable=self.v_casos).pack(side="left", padx=(6, 12))
        self.btn_web = Boton(fila_base, "⬇  Bajar de la consola", self.descargar_base, "primario", alto=40)
        self.btn_web.pack(side="left")
        self.btn_base = Boton(fila_base, "📄  Excel de la base", self.exportar_base, "sec", alto=40)
        self.btn_base.pack(side="left", padx=8)
        self.v_marcar_refs = tk.BooleanVar(value=bool(self.cfg.get("marcar_referencias", False)))
        self.v_marcar_refs.trace_add("write", lambda *_: self._on_marcar_refs_changed())
        Interruptor(fila_base, self.v_marcar_refs, bg=C_PANEL).pack(side="left", padx=(8, 4))
        T(fila_base, text="Marcar referencias", fg=C_TEXT, font=fuente(10)).pack(side="left")
        self.lbl_desc = T(fila_base, text="", fg=C_MUTED, font=fuente(10))
        self.lbl_desc.pack(side="left", padx=10)
        fila_reg = tk.Frame(inferior, bg=C_PANEL)
        fila_reg.pack(fill="x", pady=(8, 0))
        T(fila_reg, text="REGISTRO", fg=C_MUTED, font=fuente(10, True), width=9, anchor="w").pack(side="left")
        Boton(fila_reg, "📊  Resultados", self.export_xlsx, "sec", alto=40).pack(side="left")
        Boton(fila_reg, "📁  Registros", self.open_logs, "sec", alto=40).pack(side="left", padx=8)
        Boton(fila_reg, "🔁  Nueva ronda", self.nueva_ronda, "contorno", alto=40).pack(side="left")
        Boton(fila_reg, "Reiniciar", self.reset_progress, "suave", alto=40).pack(side="left", padx=8)

        # búsqueda y columnas
        barra_t = tk.Frame(right, bg=C_PANEL)
        barra_t.pack(fill="x", pady=(12, 8))
        self.v_buscar = tk.StringVar()
        campo = Campo(barra_t, textvariable=self.v_buscar, ancho=330, alto=40, placeholder="Buscar", bg=C_PANEL)
        campo.pack(side="left")
        self.ent_buscar = campo.entry
        self.v_buscar.trace_add("write", lambda *a: self._filtrar_tabla())
        T(barra_t, text="🔍", fg=C_MUTED, font=fuente(12)).place(in_=campo, relx=1.0, x=-30, rely=0.5, anchor="center")
        self.lbl_filtro = T(barra_t, text="", fg=C_MUTED, font=fuente(10))
        self.lbl_filtro.pack(side="left", padx=12)
        Boton(barra_t, "⚙  Columnas", lambda: self.cols.dialogo(), "contorno", alto=40).pack(side="right")
        Boton(barra_t, "📝  Registrar fila", self.registrar_seleccion, "contorno", alto=40).pack(side="right", padx=(0, 8))

        # tabla
        self._sort_state = {}
        cols = tuple(c for c, *_ in COLUMNAS_DEF)
        self.tree = ttk.Treeview(right, columns=cols, show="headings", selectmode="browse")
        for c, w, t, st in COLUMNAS_DEF:
            self.tree.heading(c, text=t, command=lambda col=c: self._sort_col(col))
            self.tree.column(c, width=w, anchor="w", stretch=st)
        self.tree.tag_configure("Pendiente", foreground=C_MUTED)
        self.tree.tag_configure("now", background=mezcla(P["prim"], C_PANEL, .25), foreground=C_TEXT)
        self.tree.tag_configure("Contesto", foreground=C_OK)
        self.tree.tag_configure("Sin respuesta", foreground=C_MUTED)
        self.tree.tag_configure("Omitido", foreground=C_WARN)
        self.tree.tag_configure("Ocupado", foreground=C_WARN)
        self.tree.tag_configure("Buzon", foreground=C_WARN)
        self.tree.tag_configure("No disponible", foreground=C_WARN)
        self.tree.tag_configure("Silencio", foreground=C_MUTED)
        self.tree.tag_configure("Rechazada", foreground=C_MUTED)
        self.tree.tag_configure("Error", foreground=C_BAD)
        self.tree.tag_configure("No llamar", foreground=C_BAD)
        sb = ttk.Scrollbar(right, command=self.tree.yview)
        hsb = ttk.Scrollbar(right, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=sb.set, xscrollcommand=hsb.set)
        hsb.pack(side="bottom", fill="x")
        sb.pack(side="right", fill="y")
        self.tree.pack(fill="both", expand=True)
        self.cols = GestorColumnas(self, self.tree, COLUMNAS_DEF, dict(
            bg=C_BG, panel=C_PANEL, panel2=C_PANEL2, text=C_TEXT, muted=C_MUTED, acc=C_ACC))
        self._update_stats()

    def _sort_col(self, col):
        """Ordena la lista por la columna al hacer clic en su encabezado (alterna asc/desc)."""
        rev = self._sort_state.get(col, False)
        filas = [(self.tree.set(k, col), k) for k in getattr(self, "_orden_iids", self.tree.get_children(""))
                 if self.tree.exists(k)]

        def clave(t):
            v = (t[0] or "").strip()
            num = re.sub(r"[^\d.\-]", "", v)
            try:
                return (0, float(num)) if num not in ("", "-", ".", "-.") else (1, v.lower())
            except ValueError:
                return (1, v.lower())

        filas.sort(key=clave, reverse=rev)
        self._orden_iids = [k for _, k in filas]                  # orden maestro; la búsqueda acomoda lo visible
        self._filtrar_tabla()
        self._sort_state[col] = not rev
        for c_, w_, t_, st_ in COLUMNAS_DEF:                      # ▲/▼ solo en la columna ordenada
            self.tree.heading(c_, text=t_ + ((" ▼" if rev else " ▲") if c_ == col else ""))

    ESTADOS = {"Contesto": "Contestó", "Buzon": "Buzón", "Rechazada": "Rechazada", "Ocupado": "Ocupado",
               "Sin respuesta": "Sin respuesta", "Omitido": "Omitido", "Error": "Error", "Completada": "Completada",
               "No disponible": "No disponible", "Silencio": "No conectada (silencio)"}

    def _on_marcar_refs_changed(self):
        val = bool(self.v_marcar_refs.get())
        if self.cfg.get("marcar_referencias") != val:
            self.cfg["marcar_referencias"] = val
            save_json(CONFIG_PATH, self.cfg)
            if hasattr(self, "v") and "marcar_referencias" in self.v:
                try:
                    self.v["marcar_referencias"].set(val)
                except Exception:
                    pass
            self._refresh_queue()

    def _fill_tree(self):
        """Lista completa en orden, con el estado de cada numero (pendiente / llamado / en llamada)."""
        for iid_ in getattr(self, "_orden_iids", []):          # incluye las filas ocultas por la búsqueda
            if self.tree.exists(iid_):
                self.tree.delete(iid_)
        self.tree.delete(*self.tree.get_children())
        self._orden_iids = []
        marcar_refs = self.cfg.get("marcar_referencias", False)
        prefix = self.cfg.get("prefix", "")
        items = []
        for c in self.all_contacts:
            items.append(c)
            if marcar_refs:
                items.extend(get_referencias_de_contacto(c, prefix))
        for i, c in enumerate(items, 1):
            st = "No llamar" if c["number"] in self.dnc else self.progress.get(c["number"], "Pendiente")
            iid = c["number"] if not self.tree.exists(c["number"]) else f"{c['number']}_{i}"
            d = caso_campos(c)
            r1n, r1t, r1r, r2n, r2t, r2r = caso_refs_cols(c, prefix)
            self.tree.insert("", "end", iid=iid, tags=(st,), values=(
                i, c["name"], c["number"], self.ESTADOS.get(st, st), d["deuda"], d["dias"],
                r1n, r1t, r1r, r2n, r2t, r2r, d["link"], d["pedido"], d["producto"], d["pagado"],
                d["tipo"], d["sistema"], d["cuenta"], d["asesor"], "", "", ""))
            self._orden_iids.append(iid)
        if hasattr(self, "v_buscar"):
            self._filtrar_tabla()

    def _build_settings(self):
        f = ttk.Frame(self.tab_set, style="Panel.TFrame", padding=18)
        f.pack(fill="both", expand=True, pady=(8, 0))
        f.columnconfigure(1, weight=1)
        self.v = {}
        r = 0

        def row(label, widget_factory, hint=""):
            nonlocal r
            ttk.Label(f, text=label, style="Panel.TLabel").grid(row=r, column=0, sticky="w", pady=5, padx=(0, 14))
            w = widget_factory()
            w.grid(row=r, column=1, sticky="ew", pady=5)
            if hint:
                ttk.Label(f, text=hint, style="Muted.TLabel").grid(row=r, column=2, sticky="w", padx=10)
            r += 1
            return w

        def var(key, kind):
            v = {"s": tk.StringVar, "i": tk.IntVar, "d": tk.DoubleVar, "b": tk.BooleanVar}[kind](value=self.cfg[key])
            v.trace_add("write", lambda *_: self._cfg_changed())
            self.v[key] = v
            return v

        row("Método de marcado", lambda: ttk.Combobox(f, textvariable=var("backend", "s"), values=BACKENDS,
                                                       state="readonly"))
        row("Ruta de MicroSIP", lambda: self._entry_browse(f, var("microsip_path", "s")),
            "vacío = autodetectar")
        row("Ruta de Zoiper", lambda: self._entry_browse(f, var("zoiper_path", "s")),
            "vacío = autodetectar")
        names = [d[1] for d in self.devices]
        self.cb_dev = row("Fuente de audio para detectar voz",
                          lambda: ttk.Combobox(f, values=names, state="readonly"),
                          "CABLE Output o Mezcla estéreo")
        cur = self.cfg["audio_device"]
        if cur in names:
            self.cb_dev.set(cur)
        else:
            self.cb_dev.set(self._default_device(names))
        self.cb_dev.bind("<<ComboboxSelected>>", lambda e: self._cfg_changed(restart_audio=True))

        row("Eventos de MicroSIP", lambda: self._events_row(f, var))
        row("Detección de voz", lambda: ttk.Checkbutton(f, text="Activada (si se desactiva: cuelga a los N seg. fijos)",
                                                         variable=var("vad_enabled", "b")))
        row("Calibración de buzones", lambda: ttk.Checkbutton(
            f, text="Guardar audio y línea de tiempo de cada llamada hasta decidir (carpeta registros\calibracion)",
            variable=var("record_calls", "b")))
        row("Sensibilidad (1-10)", lambda: ttk.Scale(f, from_=1, to=10, variable=var("sensitivity", "d")),
            "más alto = detecta voz más baja")
        row("Máx. segundos de timbre", lambda: ttk.Spinbox(f, from_=5, to=120, increment=1,
                                                           textvariable=var("ring_timeout", "i"), width=8),
            "sin voz → 'Sin respuesta' y cuelga")
        row("Confirmar voz tras contestar (seg)", lambda: ttk.Spinbox(f, from_=1, to=30, increment=1,
                                                                     textvariable=var("voice_confirm", "i"), width=8),
            "contestan y no hay voz → 'Buzón'")
        row("Ignorar voz los primeros (seg)", lambda: ttk.Spinbox(f, from_=0, to=10, increment=0.5,
                                                                  textvariable=var("min_ring", "d"), width=8),
            "evita falsos positivos al inicio")
        row("Tiempo fijo sin detección (seg)", lambda: ttk.Spinbox(f, from_=3, to=120, increment=1,
                                                                   textvariable=var("fixed_time", "i"), width=8))
        row("Al detectar voz", lambda: ttk.Combobox(f, textvariable=var("on_voice", "s"), values=ON_VOICE,
                                                     state="readonly"))
        row("N seg. hablando (0 = sin límite)", lambda: ttk.Spinbox(f, from_=0, to=3600, increment=5,
                                                                    textvariable=var("max_talk", "i"), width=8))
        row("Pausa entre llamadas (seg)", lambda: ttk.Spinbox(f, from_=0, to=120, increment=0.5,
                                                              textvariable=var("gap", "d"), width=8))
        row("Variación aleatoria (+seg)", lambda: ttk.Spinbox(f, from_=0, to=60, increment=0.5,
                                                              textvariable=var("jitter", "d"), width=8))
        row("Reintentos sin respuesta", lambda: ttk.Spinbox(f, from_=0, to=5, increment=1,
                                                            textvariable=var("retries", "i"), width=8),
            "rondas extra al final")
        row("Prefijo a anteponer", lambda: ttk.Entry(f, textvariable=var("prefix", "s"), width=12),
            "ej: +593 (se omite si ya lo tiene)")
        row("Opciones", lambda: self._opts(f, var))
        row("Base automática", lambda: self._auto_base_ui(f, var),
            "cada día descarga la base de la consola y la carga (Chrome (CDP) con la consola abierta)")
        # calibracion
        cal = ttk.Frame(f, style="Panel.TFrame")
        ttk.Label(f, text="Calibrar softphone", style="Panel.TLabel").grid(row=r, column=0, sticky="w", pady=8)
        cal.grid(row=r, column=1, sticky="w", pady=8)
        for k, lbl in (("dial", "Caja de marcado"), ("call", "Botón llamar"), ("hang", "Botón colgar")):
            ttk.Button(cal, text=lbl, command=lambda k=k: self.calibrate(k)).pack(side="left", padx=(0, 6))
        self.lbl_cal = ttk.Label(f, text="", style="Muted.TLabel")
        self.lbl_cal.grid(row=r, column=2, sticky="w", padx=10)
        r += 1
        ttk.Label(f, text="Coordenadas: pasa el mouse sobre el elemento y pulsa F8.   "
                          "Imágenes: marca esquina sup-izq y luego inf-der con F8.",
                  style="Muted.TLabel").grid(row=r, column=0, columnspan=3, sticky="w", pady=(2, 0))
        self._update_cal_label()

    def _events_row(self, parent, var):
        fr = ttk.Frame(parent, style="Panel.TFrame")
        ttk.Checkbutton(fr, text="Usar señales de MicroSIP (contestó / ocupado / colgó)",
                        variable=var("use_events", "b")).pack(anchor="w")
        line = ttk.Frame(fr, style="Panel.TFrame")
        line.pack(anchor="w", pady=(4, 0))
        ttk.Button(line, text="Configurar MicroSIP automáticamente", command=self.setup_microsip).pack(side="left")
        self.lbl_events = ttk.Label(line, text="", style="Muted.TLabel")
        self.lbl_events.pack(side="left", padx=10)
        self.root.after(1000, self._events_status)
        return fr

    def _events_status(self):
        n = self.events.count
        if not self.events.ok:
            txt = "puerto de eventos ocupado (¿otra copia abierta?)"
        elif n:
            txt = f"✓ recibiendo eventos ({n})"
        else:
            txt = "sin eventos aún"
        self.lbl_events.config(text=txt)
        self.root.after(1000, self._events_status)

    def setup_microsip(self):
        exe = self.cfg.get("microsip_path") or find_microsip()
        if not messagebox.askokcancel(
                "Configurar MicroSIP",
                "Voy a cerrar MicroSIP, guardar una copia de su MicroSIP.ini (MicroSIP.ini.autodialpro.bak), "
                "apuntar sus comandos de eventos a este programa y volver a abrirlo.\n\n¿Continuar?"):
            return
        try:
            msg = configure_microsip(exe)
            messagebox.showinfo("Configurar MicroSIP", msg)
        except Exception as e:
            messagebox.showerror("Configurar MicroSIP", str(e))

    def _opts(self, parent, var):
        fr = ttk.Frame(parent, style="Panel.TFrame")
        ttk.Checkbutton(fr, text="Omitir los que ya contestaron antes", variable=var("skip_answered", "b")).pack(anchor="w")
        ttk.Checkbutton(fr, text="Sonido al detectar voz", variable=var("beep", "b")).pack(anchor="w")
        ttk.Checkbutton(fr, text="Ventana siempre visible", variable=var("topmost", "b")).pack(anchor="w")
        ttk.Checkbutton(fr, text="Marcar a las referencias de los clientes", variable=var("marcar_referencias", "b")).pack(anchor="w")
        return fr

    def _auto_base_ui(self, parent, var):
        fr = ttk.Frame(parent, style="Panel.TFrame")
        ttk.Checkbutton(fr, text="Descargar sola cada día a las", variable=var("auto_base", "b")).pack(side="left")
        ttk.Entry(fr, textvariable=var("auto_base_hora", "s"), width=6).pack(side="left", padx=4)
        ttk.Label(fr, text="casos:", style="Panel.TLabel").pack(side="left", padx=(8, 2))
        self.v["auto_base_casos"] = self.v_casos            # el mismo valor que la barra de la lista
        ttk.Spinbox(fr, from_=10, to=1000, increment=10, width=6, textvariable=self.v_casos).pack(side="left")
        ttk.Button(fr, text="Probar ahora", command=lambda: self._auto_base(forzar=True)).pack(side="left", padx=8)
        return fr

    def _auto_base(self, forzar=False):
        """Revisa cada 30 s si toca la descarga diaria. No corre con una campaña en curso ni con otra descarga."""
        if not forzar:
            self.root.after(30000, self._auto_base)
        cfg = self.cfg
        if not (forzar or cfg.get("auto_base")):
            return
        hoy = time.strftime("%Y-%m-%d")
        m = re.fullmatch(r"\s*(\d{1,2})[:.](\d{2})\s*", str(cfg.get("auto_base_hora", "")))
        if not forzar:
            if not m or cfg.get("auto_base_ultima") == hoy:
                return
            if time.strftime("%H:%M") < f"{int(m.group(1)):02d}:{m.group(2)}":
                return
        proc = getattr(self, "_desc_proc", None)
        if (proc is not None and proc.poll() is None) or (self.engine and self.engine.is_alive()):
            if forzar:
                messagebox.showinfo(APP_NAME, "Hay una campaña o una descarga en curso; espera a que termine.",
                                    parent=self.root)
            return
        cfg["auto_base_ultima"] = hoy
        save_json(CONFIG_PATH, cfg)
        n = int(cfg.get("auto_base_casos") or 0)
        self._info(f"Descarga automática de la base: {n or 'todos'} casos…")
        self.btn_web.config(text="■  Cancelar descarga")
        self.lbl_desc.config(text="Descarga automática: conectando con la consola…")
        threading.Thread(target=self._descarga_hilo, args=(n, True), daemon=True).start()

    def _entry_browse(self, parent, variable):
        fr = ttk.Frame(parent, style="Panel.TFrame")
        fr.columnconfigure(0, weight=1)
        ttk.Entry(fr, textvariable=variable).grid(row=0, column=0, sticky="ew")
        ttk.Button(fr, text="...", width=3, command=lambda: variable.set(
            filedialog.askopenfilename(filetypes=[("Programa", "*.exe")]) or variable.get())).grid(row=0, column=1, padx=4)
        return fr

    def _default_device(self, names):
        for key in ("CABLE Output", "Stereo Mix", "Mezcla"):
            for n in names:
                if key.lower() in n.lower() and "[MME]" in n:
                    return n
        for key in ("CABLE Output", "Stereo Mix", "Mezcla"):
            for n in names:
                if key.lower() in n.lower():
                    return n
        return names[0] if names else ""

    # configuracion --------------------------------------------------
    def _al_redimensionar(self, e):
        """Redibujar la tabla grande en cada paso de un arrastre cuesta ~100 ms (se siente trabado).
        Mientras cambia el tamaño de la ventana se oculta la tabla y reaparece al soltar."""
        if e.widget is not self.root:
            return
        tam = (e.width, e.height)
        if tam == self._ult_tam:
            return
        primera = self._ult_tam is None
        self._ult_tam = tam
        if primera:
            return
        if not self._redim:
            self._redim = True
            try:
                self.tree.pack_forget()
            except tk.TclError:
                pass
        if self._redim_id:
            self.root.after_cancel(self._redim_id)
        self._redim_id = self.root.after(160, self._fin_redim)

    def _fin_redim(self):
        self._redim_id = None
        if self._redim:
            self._redim = False
            self.tree.pack(fill="both", expand=True)

    def guardar_cfg(self):
        save_json(CONFIG_PATH, self.cfg)

    def _filtrar_tabla(self):
        """Muestra solo las filas que contienen el texto buscado (en cualquier columna, sin importar acentos)."""
        orden = getattr(self, "_orden_iids", [])
        q = _sin_acentos(self.v_buscar.get()).strip()
        visibles = 0
        for iid in orden:
            if not self.tree.exists(iid):
                continue
            if q:
                txt = _sin_acentos(" ".join(str(v) for v in self.tree.item(iid, "values")))
                ok = all(t in txt for t in q.split())
            else:
                ok = True
            if ok:
                self.tree.move(iid, "", visibles)          # reaparece en su orden original
                visibles += 1
            else:
                self.tree.detach(iid)
        self.lbl_filtro.config(text=(f"{visibles} de {len(orden)}" if q else f"{len(orden)} filas"))

    def _cfg_changed(self, restart_audio=False):
        for k, v in self.v.items():
            try:
                self.cfg[k] = v.get()
            except tk.TclError:
                pass
        self.cfg["audio_device"] = self.cb_dev.get()
        save_json(CONFIG_PATH, self.cfg)
        self._apply_topmost()
        if self.monitor.running:
            self.monitor.det.set_sensitivity(self.cfg["sensitivity"])
        if restart_audio:
            self._restart_audio()

    def _apply_topmost(self):
        self.root.attributes("-topmost", bool(self.cfg.get("topmost")))

    def _restart_audio(self):
        name = self.cfg.get("audio_device") or self.cb_dev.get()
        idx = next((d[0] for d in self.devices if d[1] == name), None)
        if idx is None:
            self.lbl_audio.config(text="Sin dispositivo de audio. Elige uno en Ajustes.")
            return
        self.monitor.start(idx, self.cfg["sensitivity"])

    def _update_cal_label(self):
        p = self.cfg.get("points", {})
        n_img = {k: len(glob.glob(os.path.join(TEMPLATE_DIR, f"{k}*.png"))) for k in ("dial", "call", "hang")}
        self.lbl_cal.config(text="coords: " + " ".join(f"{k}{'✓' if k in p else '✗'}" for k in ("dial", "call", "hang"))
                                 + "   imágenes: " + "/".join(str(n_img[k]) for k in ("dial", "call", "hang")))

    # calibracion ----------------------------------------------------
    def calibrate(self, kind):
        names = {"dial": "la CAJA DE MARCADO", "call": "el BOTÓN DE LLAMAR", "hang": "el BOTÓN DE COLGAR"}
        use_img = self.cfg["backend"].startswith("Imagenes")
        if use_img:
            msg = (f"Imágenes: coloca el mouse en la esquina SUPERIOR-IZQUIERDA de {names[kind]} y pulsa F8; "
                   "luego en la INFERIOR-DERECHA y pulsa F8.")
        else:
            msg = f"Coloca el mouse sobre {names[kind]} y pulsa F8."
        if not messagebox.askokcancel("Calibrar", msg + "\n\nPulsa Aceptar y luego haz lo indicado."):
            return
        self.root.iconify()

        def work():
            try:
                keyboard.wait("f8")
                p1 = pyautogui.position()
                if use_img:
                    time.sleep(0.4)
                    keyboard.wait("f8")
                    p2 = pyautogui.position()
                    x0, y0 = min(p1.x, p2.x), min(p1.y, p2.y)
                    w, h = abs(p2.x - p1.x), abs(p2.y - p1.y)
                    if w < 4 or h < 4:
                        raise RuntimeError("Región demasiado pequeña.")
                    os.makedirs(TEMPLATE_DIR, exist_ok=True)
                    n = len(glob.glob(os.path.join(TEMPLATE_DIR, f"{kind}*.png"))) + 1
                    pyautogui.screenshot(region=(x0, y0, w, h)).save(os.path.join(TEMPLATE_DIR, f"{kind}{n}.png"))
                else:
                    self.cfg.setdefault("points", {})[kind] = [p1.x, p1.y]
                    save_json(CONFIG_PATH, self.cfg)
                self.q.put(lambda: (self.root.deiconify(), self._update_cal_label(),
                                    messagebox.showinfo("Calibrar", "Guardado.")))
            except Exception as e:
                self.q.put(lambda e=e: (self.root.deiconify(), messagebox.showerror("Calibrar", str(e))))

        threading.Thread(target=work, daemon=True).start()

    # lista ----------------------------------------------------------
    def browse(self):
        p = filedialog.askopenfilename(filetypes=[("Listas", "*.xlsx *.xlsm *.csv *.txt"), ("Todos", "*.*")])
        if p:
            self._load_file(p)

    def _load_file(self, path):
        try:
            contacts, dropped = load_contacts(path, self.cfg.get("prefix", ""))
        except Exception as e:
            messagebox.showerror("Lista", f"No se pudo leer el archivo:\n{e}")
            return
        try:
            nuevos, con_link = links_pago.sincronizar(APP_DIR, contacts)
            if nuevos or con_link:
                self._info(f"Links de pago: {con_link} clientes con link" + (f" ({nuevos} nuevos guardados)" if nuevos else ""))
        except Exception as e:
            self._info(f"No se pudieron leer los links de pago: {e}")
        try:
            n_refs = completar_refs(contacts)
            if n_refs:
                self._info(f"Referencias: completadas {n_refs} casos desde la base local (la lista no las traía)")
        except Exception as e:
            self._info(f"No se pudieron completar las referencias: {e}")
        self.all_contacts = contacts
        self.cfg["last_file"] = path
        save_json(CONFIG_PATH, self.cfg)
        self.lbl_file.config(text=os.path.basename(path))
        self._refresh_queue(dropped)

    YA_LLAMADO = ("Contesto", "Buzon", "No disponible", "Silencio", "Rechazada", "Ocupado", "Sin respuesta", "Omitido",
                  "Completada")

    def exportar_base(self):
        """Excel con TODA la base cargada en AutoDial: nombre, teléfono, deuda, días, pedido y el estado de cada llamada."""
        if not self.all_contacts:
            messagebox.showinfo("Descargar base", "Primero carga una lista.", parent=self.root)
            return

        def dinero(v):
            v = str(v or "").strip()
            if re.fullmatch(r"\d{1,3}(\.\d{3})+", v):          # la consola usa punto de miles: 4.000 = 4,000
                return int(v.replace(".", ""))
            try:
                return float(v.replace(",", ""))
            except ValueError:
                return v

        def clave(k):
            return k.lower().replace("í", "i").replace(" ", "_")

        import sqlite3
        refmap = {}                                                  # id_pedido -> (producto, ref1_nom, ref1_tel, ref1_rel, ref2_nom, ref2_tel, ref2_rel)
        dbp = os.path.join(APP_DIR, "base_casos.db")
        if os.path.exists(dbp):
            try:
                con = sqlite3.connect(dbp)
                cols = {row[1] for row in con.execute("PRAGMA table_info(casos)")}
                if "ref1_tel" in cols:
                    for row in con.execute("SELECT id_pedido, producto, ref1_nombre, ref1_tel, ref1_rel, "
                                           "ref2_nombre, ref2_tel, ref2_rel FROM casos"):
                        refmap[str(row[0])] = row
                con.close()
            except Exception:
                refmap = {}

        def es_ref_o_prod(k):
            k = clave(k)
            return k == "producto" or k.startswith(("ref_1", "ref_2", "ref1", "ref2", "referencias"))

        otras = []                                                   # columnas extra de la lista, en su orden
        for c in self.all_contacts:
            for k in (c.get("extra") or {}):
                if clave(k) not in ("monto", "deuda", "dias_vencimiento", "dias_de_vencimiento", "id_pedido",
                                    "id_de_pedido", "link_total", "link_abono") and not es_ref_o_prod(k) and k not in otras:
                    otras.append(k)
        ultimo = {r["numero"]: r for r in self.session}              # lo ocurrido en esta sesion
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Base"
        ws.append(["#", "Nombre", "Teléfono", "Deuda", "Días de vencimiento", "ID de pedido", "Producto"] +
                  [o.capitalize() for o in otras] + ["Link total", "Link abono"] +
                  ["Ref 1 Nombre", "Ref 1 Teléfono", "Ref 1 Relación",
                   "Ref 2 Nombre", "Ref 2 Teléfono", "Ref 2 Relación"] +
                  ["Estado de la llamada", "Hora", "Timbre (s)", "Hablado (s)"])
        for i, c in enumerate(self.all_contacts, 1):
            ex = {clave(k): v for k, v in (c.get("extra") or {}).items()}
            st = "No llamar" if c["number"] in self.dnc else self.progress.get(c["number"], "Pendiente")
            r = ultimo.get(c["number"], {})
            dias = ex.get("dias_vencimiento") or ex.get("dias_de_vencimiento") or ""
            pedido = str(ex.get("id_pedido") or ex.get("id_de_pedido") or "")
            db = refmap.get(pedido)                                   # refs/producto que falten se toman de base_casos.db
            producto = ex.get("producto") or (db[1] if db else "")
            r1n = ex.get("ref_1_nombre") or ex.get("ref1_nombre") or (db[2] if db else "")
            r1t = ex.get("ref_1_telefono") or ex.get("ref_1_tel") or ex.get("ref1_tel") or (db[3] if db else "")
            r1r = ex.get("ref_1_relacion") or ex.get("ref_1_rel") or ex.get("ref1_rel") or (db[4] if db else "")
            r2n = ex.get("ref_2_nombre") or ex.get("ref2_nombre") or (db[5] if db else "")
            r2t = ex.get("ref_2_telefono") or ex.get("ref_2_tel") or ex.get("ref2_tel") or (db[6] if db else "")
            r2r = ex.get("ref_2_relacion") or ex.get("ref_2_rel") or ex.get("ref2_rel") or (db[7] if db else "")
            ws.append([i, c["name"], c["number"], dinero(ex.get("monto") or ex.get("deuda")),
                       int(dias) if str(dias).isdigit() else dias, pedido, producto] +
                      [(c.get("extra") or {}).get(o, "") for o in otras] +
                      [ex.get("link_total", ""), ex.get("link_abono", "")] +
                      [r1n, r1t, r1r, r2n, r2t, r2r] +
                      [self.ESTADOS.get(st, st), r.get("hora", ""), r.get("timbre_s", ""), r.get("hablado_s", "")])
        for c in ws[1]:
            c.font = openpyxl.styles.Font(bold=True, color="FFFFFF")
            c.fill = openpyxl.styles.PatternFill("solid", fgColor="2C4A6E")
        for fila in ws.iter_rows(min_row=2):
            fila[2].number_format = "@"                              # el teléfono como texto
            fila[3].number_format = '"$"#,##0.00'
        for col, ancho in zip("ABCDEF", (6, 30, 16, 12, 12, 14)):
            ws.column_dimensions[col].width = ancho
        ws.freeze_panes = "A2"
        ws.auto_filter.ref = ws.dimensions
        carpeta = escritorio()
        os.makedirs(carpeta, exist_ok=True)
        ruta = os.path.join(carpeta, f"base_{time.strftime('%Y%m%d_%H%M%S')}.xlsx")
        try:
            wb.save(ruta)
        except Exception as e:
            messagebox.showerror("Descargar base", f"No se pudo guardar el Excel: {e}", parent=self.root)
            return
        self.lbl_desc.config(text=f"Base guardada: {len(self.all_contacts)} casos")
        if messagebox.askyesno("Descargar base", f"Excel con {len(self.all_contacts)} casos guardado en:\n{ruta}"
                                                  "\n\n¿Abrirlo?", parent=self.root):
            try:
                os.startfile(ruta)
            except Exception:
                pass

    # descarga de la base desde la consola -------------------------------------------------
    def descargar_base(self):
        proc = getattr(self, "_desc_proc", None)
        if proc is not None and proc.poll() is None:
            if messagebox.askyesno(APP_NAME, "Hay una descarga en curso. ¿Cancelarla?"):
                proc.terminate()
            return
        try:
            val_ini = str(max(0, int(self.v_casos.get())))
        except (tk.TclError, ValueError):
            val_ini = str(self.cfg.get("auto_base_casos") or 150)
        resp = simpledialog.askstring(
            APP_NAME, "Descargar base de la consola con links de pago.\n\n"
                      "Antes: en Chrome deja abierta «Plataforma de cobro» con tu búsqueda.\n\n"
                      "¿Cuántos casos descargar? (ej: 150, o vacío = todos):",
            parent=self.root, initialvalue=val_ini)
        if resp is None:
            return
        n = int(resp) if resp.strip().isdigit() else 0
        try:
            self.v_casos.set(n)
        except Exception:
            pass
        self.btn_web.config(text="■  Cancelar descarga")
        self.lbl_desc.config(text="Conectando con la consola…")
        threading.Thread(target=self._descarga_hilo, args=(n,), daemon=True).start()

    def _descarga_hilo(self, n, auto=False):
        py = self.cfg.get("py_extrae") or sys.executable
        # --no-links: la descarga NO genera órdenes de pago (eso crea links reales en la consola).
        # Los links que ya generaste a mano se reaplican desde registros\links_pago.json en base_a_excel.
        cmd = [py, "-u", os.path.join(APP_DIR, "extraer_base.py"), "--tam", "1000", "--fresh", "--no-links"]
        if n:
            cmd += ["--max", str(n)]
        ui = lambda f: self.q.put(f)
        mensajes, hecho = [], 0
        try:
            p = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT, text=True,
                                 encoding="utf-8", errors="replace", creationflags=NO_WINDOW)
            self._desc_proc = p
            for linea in p.stdout:
                linea = linea.strip()
                if linea.startswith("PROGRESO"):
                    _, h, o = linea.split()[:3]
                    hecho = int(h)
                    ui(lambda h=h, o=o: self.lbl_desc.config(text=f"Descargando base: {h} de {o}"))
                elif linea.startswith(("ERROR", "AVISO")):
                    mensajes.append(linea)
            rc = p.wait()
        except Exception as e:
            rc, mensajes = 1, [f"ERROR: {e}"]
        if rc != 0 or hecho == 0:
            texto = "\n".join(mensajes) or "La descarga se canceló o no devolvió casos."
            if auto:                                        # sin ventanas: se avisa en la barra y se reintenta mañana
                save_json(CONFIG_PATH, {**self.cfg, "auto_base_ultima": ""})
                ui(lambda: (self.btn_web.config(text="Desde consola"),
                            self.lbl_desc.config(text="Descarga automática falló"),
                            self._info("Descarga automática falló: " + texto.splitlines()[0][:90])))
                return
            ui(lambda: (self.btn_web.config(text="Desde consola"), self.lbl_desc.config(text=""),
                        messagebox.showwarning("Descargar base", texto, parent=self.root)))
            return
        try:
            carpeta = escritorio()
            os.makedirs(carpeta, exist_ok=True)
            ruta = os.path.join(carpeta, f"base_{time.strftime('%Y%m%d_%H%M%S')}.xlsx")
            filas, sin_tel = base_a_excel(os.path.join(APP_DIR, "base_casos.db"), ruta)
        except Exception as e:
            ui(lambda: (self.btn_web.config(text="Desde consola"), self.lbl_desc.config(text=""),
                        messagebox.showerror("Descargar base", f"No se pudo crear el Excel: {e}", parent=self.root)))
            return
        if auto:
            ui(lambda: self._descarga_auto_lista(ruta, filas, sin_tel))
            return
        ui(lambda: self._descarga_lista(ruta, filas, sin_tel, mensajes))

    def _descarga_auto_lista(self, ruta, filas, sin_tel):
        self.btn_web.config(text="Desde consola")
        self.lbl_desc.config(text=f"Base automática: {filas} casos")
        if self.engine and self.engine.is_alive():
            self._info(f"Base del día lista ({filas} casos) en el escritorio; no se cargó porque hay una campaña")
            return
        self._load_file(ruta)
        self._info(f"Base del día cargada: {filas} casos" + (f" ({sin_tel} sin teléfono)" if sin_tel else ""))

    def _descarga_lista(self, ruta, filas, sin_tel, mensajes):
        self.btn_web.config(text="Desde consola")
        self.lbl_desc.config(text=f"Base lista: {filas} casos")
        extra = f"\n({sin_tel} casos sin teléfono no se incluyeron)" if sin_tel else ""
        avisos = "\n\n" + "\n".join(m for m in mensajes if m.startswith("AVISO: la consola")) if mensajes else ""
        messagebox.showinfo("Descargar base", f"Excel listo con {filas} casos:\n{ruta}{extra}{avisos}", parent=self.root)
        if messagebox.askyesno("Descargar base", "¿Abrir el Excel?", parent=self.root):
            try:
                os.startfile(ruta)
            except Exception:
                pass
        if messagebox.askyesno("Descargar base", "¿Cargar esta base en AutoDial para llamar?", parent=self.root):
            self._load_file(ruta)

    def _tag_desde_lista(self):
        k = self.cb_tag.current() - 1
        if k < 0:
            self._aplicar_tag(None)
        else:
            self._aplicar_tag(self.etiquetas[k])

    def _esperar_escucha(self):
        """Iniciar queda bloqueado hasta que el escucha de buzones este listo (sin el, no se puede confirmar nada)."""
        if self.engine and self.engine.is_alive():
            return
        if self.buzon.listo():
            self.btn_start.config(state="normal", text="▶  Iniciar")
            self._info("Escucha de buzones lista")
            return
        if time.time() - self._t_escucha > 90:
            self.btn_start.config(state="normal", text="▶  Iniciar")
            self._info("Escucha de buzones NO disponible: no se avisará a Companion")
            return
        self.btn_start.config(state="disabled", text="Cargando escucha de buzones…")
        self.root.after(500, self._esperar_escucha)

    def tag_call(self, k):
        """Atajo Ctrl+1..9: elige la etiqueta k-esima para la llamada en curso."""
        if 0 <= k < len(self.etiquetas):
            self.cb_tag.set(self.cb_tag["values"][k + 1])
            self._aplicar_tag(self.etiquetas[k])

    def _aplicar_tag(self, e):
        """La etiqueta elegida se guarda como resultado de la llamada al colgar (o al terminar)."""
        eng = self.engine if (self.engine and self.engine.is_alive()) else None
        c = getattr(eng, "current", None) if eng else None
        if eng:
            eng.etiqueta = (e["nombre"], e["resultado"]) if e else None
        if not e:
            self.lbl_note.config(text="Etiqueta: automática")
            return
        if c and e.get("calibra"):
            diag_log({"tipo": "etiqueta", "numero_final": str(c["number"])[-4:], "etiqueta": e["calibra"]})
        donde = f" ({str(c['number'])[-4:]})" if c else ""
        self.lbl_note.config(text=f"Etiqueta: {e['nombre']}{donde} — se guarda al colgar")

    def nueva_ronda(self):
        """Elige qué resultados volver a llamar; los demás siguen como llamados."""
        from collections import Counter
        conteo = Counter(self.progress.get(c["number"]) for c in self.all_contacts if self.progress.get(c["number"]))
        if not conteo:
            messagebox.showinfo("Nueva ronda", "No hay nadie marcado como llamado.", parent=self.root)
            return
        win = tk.Toplevel(self.root)
        win.title("Nueva ronda")
        win.configure(bg=C_PANEL)
        win.transient(self.root)
        ttk.Label(win, text="¿A quiénes volver a llamar?", style="Panel.TLabel",
                  font=("Segoe UI", 11, "bold")).pack(anchor="w", padx=16, pady=(14, 6))
        sugeridos = ("Sin respuesta", "Rechazada", "Omitido", "Silencio", "Ocupado")
        vars_ = {}
        for res, n in sorted(conteo.items(), key=lambda kv: -kv[1]):
            v = tk.BooleanVar(value=res in sugeridos)
            vars_[res] = v
            ttk.Checkbutton(win, text=f"{self.ESTADOS.get(res, res)}   ({n})", variable=v).pack(anchor="w", padx=24, pady=1)
        info = ttk.Label(win, text="", style="Muted.TLabel")
        info.pack(anchor="w", padx=16, pady=(8, 0))

        def contar(*_):
            n = sum(conteo[r] for r, v in vars_.items() if v.get())
            info.config(text=f"Se volverán a llamar {n} números")
        for v in vars_.values():
            v.trace_add("write", contar)
        contar()

        def aplicar():
            elegidos = {r for r, v in vars_.items() if v.get()}
            if not elegidos:
                return
            for c in self.all_contacts:
                if self.progress.get(c["number"]) in elegidos:
                    del self.progress[c["number"]]
            save_json(PROGRESS_PATH, self.progress)
            win.destroy()
            self._refresh_queue()
            self._info(f"Nueva ronda lista: {len(self.contacts)} por llamar. Pulsa Iniciar.")
        fila = ttk.Frame(win, style="Panel.TFrame")
        fila.pack(fill="x", padx=16, pady=14)
        ttk.Button(fila, text="Preparar nueva ronda", style="Go.TButton", command=aplicar).pack(side="left")
        ttk.Button(fila, text="Cancelar", command=win.destroy).pack(side="left", padx=8)
        win.grab_set()

    def reset_progress(self):
        if not messagebox.askyesno(APP_NAME, "¿Borrar el progreso y volver a llamar a TODA la lista desde cero?"):
            return
        self.progress = {}
        save_json(PROGRESS_PATH, self.progress)
        self.session = []                         # el contador y el Excel de resultados también vuelven a cero
        for k in self.counts:
            self.counts[k] = 0
        self.done = 0
        self._refresh_queue()

    def _refresh_queue(self, dropped=0):
        dnc = self.dnc
        skip_ans = self.cfg.get("skip_answered", True)
        marcar_refs = self.cfg.get("marcar_referencias", False)
        prefix = self.cfg.get("prefix", "")
        out, n_dnc, n_ans = [], 0, 0
        seen_numbers = set()

        for c in self.all_contacts:
            num = c["number"]
            if num in dnc:
                n_dnc += 1
            else:
                prev = self.progress.get(num)
                if skip_ans and prev and prev not in ("Error", "Detenido"):
                    n_ans += 1
                else:
                    if num not in seen_numbers:
                        seen_numbers.add(num)
                        out.append(c)

            if marcar_refs:
                for rc in get_referencias_de_contacto(c, prefix):
                    r_num = rc["number"]
                    if r_num in dnc:
                        n_dnc += 1
                    else:
                        r_prev = self.progress.get(r_num)
                        if skip_ans and r_prev and r_prev not in ("Error", "Detenido"):
                            n_ans += 1
                        else:
                            if r_num not in seen_numbers:
                                seen_numbers.add(r_num)
                                out.append(rc)

        self.contacts = out
        self.lbl_info.config(text=f"{len(out)} por llamar  ·  {n_ans} ya llamados  ·  {n_dnc} no llamar  ·  "
                                  f"{dropped} inválidos")
        self._fill_tree()
        self._update_stats()

    # control --------------------------------------------------------
    def start(self):
        if self.engine and self.engine.is_alive():
            return
        self._refresh_queue()
        if not self.contacts:
            if self.all_contacts:
                if messagebox.askyesno("Lista completa", "Ya se llamó a todos los de la lista.\n"
                                       "¿Preparar una nueva ronda con los que quieras volver a llamar?", parent=self.root):
                    self.nueva_ronda()
            else:
                messagebox.showwarning("Lista", "No hay números por llamar. Abre una lista primero.")
            return
        if self.cfg["vad_enabled"] and not self.monitor.running:
            if not messagebox.askyesno("Audio", "La detección de voz no está activa (" +
                                       (self.monitor.error or "sin dispositivo") +
                                       ").\n¿Continuar usando tiempo fijo?"):
                return
        self._fill_tree()                         # NO se borra session/counts: el registro del día se conserva y acumula
        previos = sum(1 for n, r in self.progress.items() if r not in ("Error", "Detenido") and n not in self.dnc)
        self.total, self.done = previos + len(self.contacts), previos
        self.t_start = time.time()
        if self.cfg.get("buzon_escucha", True) and not self.buzon.activo:
            self.buzon.iniciar()
        self.engine = Engine(list(self.contacts), dict(self.cfg), self.monitor, self._ui_cb, self.events, self.buzon)
        self.engine.start()
        self._set_running(True)

    def _set_running(self, running):
        st = "normal" if running else "disabled"
        self.btn_start.config(state="disabled" if running else "normal")
        for b in (self.btn_pause, self.btn_next, self.btn_resume, self.btn_dnc, self.btn_stop):
            b.config(state=st)

    def toggle_pause(self):
        if self.engine and self.engine.is_alive():
            self.engine.toggle_pause()

    def resume(self):
        if self.engine and self.engine.is_alive():
            self.engine.resume()

    def next(self):
        if self.engine and self.engine.is_alive():
            self.engine.next()

    def stop(self):
        if self.engine and self.engine.is_alive():
            self.engine.stop()
            self._state("Deteniendo...", C_WARN)

    def link_pago(self):
        """Mensaje de pago del cliente en llamada (o del seleccionado en la lista)."""
        c = self.engine.current if (self.engine and self.engine.is_alive() and self.engine.current) else None
        if c is None:
            sel = self.tree.selection()
            c = next((x for x in self.all_contacts or self.contacts if sel and x["number"] == sel[0]), None)
        if c is None:
            messagebox.showinfo("Link de pago", "Elige un cliente en la lista (o úsalo durante una llamada).")
            return
        VentanaPago(self, c)

    def mark_dnc(self):
        if self.engine and self.engine.current:
            n = self.engine.current["number"]
            self.dnc.add(n)
            add_dnc(n)
            self._info(f"{n} agregado a 'no llamar'")
            self.engine.next()

    def _remote_command(self, name, extra=""):
        """Órdenes del celular: se ejecutan igual que los atajos de teclado (en el hilo de la interfaz)."""
        action = {"release": self.resume, "next": self.next, "stop": self.stop,
                  "pause": self.toggle_pause, "dnc": self.mark_dnc,
                  "buzon": lambda: self.engine and self.engine.is_alive() and self.engine.mark_buzon(extra),
                  "silencio": lambda: self.engine and self.engine.is_alive() and self.engine.mark_silencio(),
                  "voz": lambda: self.engine and self.engine.is_alive() and self.engine.mark_voz()}.get(name)
        if action:
            self.q.put(action)

    def _register_hotkeys(self):
        try:
            keyboard.add_hotkey("ctrl+p", lambda: self.q.put(self.toggle_pause))
            keyboard.add_hotkey("ctrl+r", lambda: self.q.put(self.resume))
            keyboard.add_hotkey("ctrl+n", lambda: self.q.put(self.next))
            keyboard.add_hotkey("ctrl+h", lambda: self.q.put(self.next))
            for k in range(9):
                keyboard.add_hotkey(f"ctrl+{k + 1}", lambda k=k: self.q.put(lambda: self.tag_call(k)))
            keyboard.add_hotkey("ctrl+x", lambda: self.q.put(self.mark_dnc))
            keyboard.add_hotkey("ctrl+alt+f", lambda: self.q.put(self.stop))
        except Exception:
            pass

    # eventos del motor ---------------------------------------------
    def _ui_cb(self, kind, *args):
        self.q.put(lambda: self._handle(kind, *args))

    def _poll(self):
        try:
            while True:
                self.q.get_nowait()()
        except queue.Empty:
            pass
        self.root.after(50, self._poll)

    def _state(self, text, color=C_OK):
        self.lbl_state.config(text=text, fg=color)

    def _info(self, text):
        self.lbl_note.config(text=f"{time.strftime('%H:%M:%S')}  {text}")

    def _handle(self, kind, *a):
        if kind == "calling":
            c = a[0]
            self.cb_tag.set(self.AUTO)
            self.lbl_number.config(text=c["number"])
            self.lbl_name.config(text=c["name"] or "(sin nombre)")
            self._state("Marcando...", C_ACC)
            if self.tree.exists(c["number"]):
                self.tree.item(c["number"], tags=("now",))
                self.tree.set(c["number"], "estado", "Llamando…")
                try:
                    self.tree.selection_set(c["number"])
                    self.tree.see(c["number"])
                except tk.TclError:
                    pass                                           # la fila está oculta por la búsqueda
        elif kind == "tick":
            ring, limit = a[0], a[1]
            tag = a[2] if len(a) > 2 and a[2] else "timbre"
            self.lbl_timer.config(text=f"{tag.capitalize()} {ring:4.1f}s / {limit}s")
        elif kind == "answered":
            self._state("¡CONTESTÓ! — habla tú", C_OK)
            self.lbl_timer.config(text="En llamada · pulsa Terminé/Continuar al acabar")
            self.root.bell()
            self.root.deiconify()
            self.root.lift()
        elif kind == "talk":
            self.lbl_timer.config(text=f"Hablando {a[0]:4.0f}s")
        elif kind == "state":
            self._state(a[0], C_WARN if "pausa" in a[0].lower() else C_ACC)
            self.btn_pause.config(text="▶  Reanudar   (Ctrl+P)" if a[0] == "En pausa" else "⏸  Pausar   (Ctrl+P)")
        elif kind == "info":
            self._info(a[0])
        elif kind == "fatal":
            self._info(a[0])
            messagebox.showerror(APP_NAME, a[0])
        elif kind == "result":
            self._record(*a)
        elif kind == "finished":
            self._set_running(False)
            self._state("Detenido" if a[0] else "Completado", C_WARN if a[0] else C_OK)
            self.lbl_timer.config(text="")
            self.btn_pause.config(text="⏸  Pausar   (Ctrl+P)")
            self._autosave_xlsx()

    def _record(self, c, result, ring, talk, rnd):
        now = datetime.datetime.now()
        if result in self.counts:
            self.counts[result] += 1
        if result not in ("Detenido",):
            self.done += 1 if rnd == 0 else 0
        row = (now.strftime("%H:%M:%S"), c["number"], c["name"], result, f"{ring:.0f}s",
               f"{talk:.0f}s" if talk else "")
        if self.tree.exists(c["number"]):
            iid = c["number"]
            self.tree.item(iid, tags=(result,))
            self.tree.set(iid, "estado", self.ESTADOS.get(result, result))
            self.tree.set(iid, "timbre", f"{ring:.0f}s")
            self.tree.set(iid, "hablado", f"{talk:.0f}s" if talk else "")
            self.tree.set(iid, "hora", row[0])
        self.session.append({"fecha": now.strftime("%Y-%m-%d"), "hora": row[0], "numero": c["number"],
                             "nombre": c["name"], "resultado": result, "timbre_s": round(ring, 1),
                             "hablado_s": round(talk, 1), "ronda": rnd + 1})
        if result not in ("Detenido", "Error"):             # lo interrumpido o fallido se vuelve a intentar
            self.progress[c["number"]] = result             # ultimo resultado de cada numero, guardado en disco
            save_json(PROGRESS_PATH, self.progress)
            self._append_csv(self.session[-1])
            try:
                self.registro_consola.encolar(c, result)
            except Exception:
                pass
        self._update_stats()

    def _update_stats(self):
        done = min(self.done, self.total) if self.total else 0
        self.progress_bar["value"] = (done / self.total * 100) if self.total else 0
        el = ""
        if self.t_start and self.engine and self.engine.is_alive():
            s = int(time.time() - self.t_start)
            el = f"   ·   {s // 3600:02d}:{s % 3600 // 60:02d}:{s % 60:02d}"
        self.lbl_stats.config(text=(f"{done}/{self.total}   ·   Contestaron: {self.counts['Contesto']}   ·   "
                                    f"Sin respuesta: {self.counts['Sin respuesta']}   ·   "
                                    f"Ocupado/Rechazada: {self.counts['Ocupado'] + self.counts['Rechazada']}   ·   "
                                    f"Buzón: {self.counts['Buzon']}   ·   "
                                    f"Omitidos: {self.counts['Omitido']}   ·   Errores: {self.counts['Error']}" + el))
        if self.engine and self.engine.is_alive():
            self.root.after(1000, self._update_stats)

    # registros ------------------------------------------------------
    FIELDS = ["fecha", "hora", "numero", "nombre", "resultado", "timbre_s", "hablado_s", "ronda"]

    def _cargar_sesion_hoy(self):
        """Carga el registro de llamadas de HOY para que al reiniciar los contadores y el Excel de
        resultados continúen donde se quedaron (la cola ya se reanuda con progreso.json)."""
        path = os.path.join(LOG_DIR, f"llamadas_{datetime.datetime.now():%Y%m%d}.csv")
        if not os.path.isfile(path):
            return
        try:
            with open(path, encoding="utf-8-sig", newline="") as f:
                filas = list(csv.DictReader(f))
        except Exception:
            return

        def _num(v):
            try:
                return float(v)
            except (TypeError, ValueError):
                return 0.0

        for k in self.counts:
            self.counts[k] = 0
        self.session = []
        for r in filas:
            try:
                ronda = int(float(r.get("ronda") or 1))
            except ValueError:
                ronda = 1
            rec = {"fecha": r.get("fecha", ""), "hora": r.get("hora", ""), "numero": r.get("numero", ""),
                   "nombre": r.get("nombre", ""), "resultado": r.get("resultado", ""),
                   "timbre_s": _num(r.get("timbre_s")), "hablado_s": _num(r.get("hablado_s")), "ronda": ronda}
            self.session.append(rec)
            if rec["resultado"] in self.counts:
                self.counts[rec["resultado"]] += 1
        self.done = sum(1 for r in self.session if r["ronda"] == 1)

    def _append_csv(self, rec):
        try:
            os.makedirs(LOG_DIR, exist_ok=True)
            path = os.path.join(LOG_DIR, f"llamadas_{rec['fecha'].replace('-', '')}.csv")
            new = not os.path.isfile(path)
            with open(path, "a", newline="", encoding="utf-8-sig") as f:
                w = csv.DictWriter(f, fieldnames=self.FIELDS)
                if new:
                    w.writeheader()
                w.writerow(rec)
        except Exception:
            pass

    def export_xlsx(self, quiet=False):
        if not self.session:
            if not quiet:
                messagebox.showinfo("Exportar", "Aún no hay resultados en esta sesión.")
            return None
        os.makedirs(LOG_DIR, exist_ok=True)
        path = os.path.join(LOG_DIR, f"resultado_{datetime.datetime.now():%Y%m%d_%H%M%S}.xlsx")
        wb = openpyxl.Workbook()
        ws = wb.active
        ws.title = "Resultados"
        ws.append([x.capitalize() for x in self.FIELDS])
        for rec in self.session:
            ws.append([rec[k] for k in self.FIELDS])
        for col, w in zip("ABCDEFGH", (12, 10, 16, 24, 14, 10, 11, 8)):
            ws.column_dimensions[col].width = w
        wb.save(path)
        if not quiet:
            messagebox.showinfo("Exportar", f"Guardado en:\n{path}")
        return path

    def _autosave_xlsx(self):
        self.export_xlsx(quiet=True)

    def open_logs(self):
        os.makedirs(LOG_DIR, exist_ok=True)
        os.startfile(LOG_DIR)

    # medidor --------------------------------------------------------
    def _meter(self):
        c, det = self.meter, self.monitor.det
        c.delete("all")
        w = max(60, c.winfo_width())
        rr(c, 0, 0, w, 16, 8, fill=C_PANEL2, outline="")
        if self.monitor.running:
            db = max(-80.0, min(0.0, det.last_db))
            x = max(0, int((db + 80) / 80 * w))
            col = P["ok"] if det.voice else (P["prim"] if det.speechy else "#CAC4D0")
            if x > 10:
                rr(c, 0, 0, x, 16, 8, fill=col, outline="")
            if det.voice:
                c.create_text(w - 10, 8, text="VOZ", anchor="e", fill="#FFFFFF", font=fuente(9, True))
            self.lbl_audio.config(text=f"{det.last_db:5.0f} dBFS · ruido {det.floor:4.0f} dB")
        else:
            self.lbl_audio.config(text=("Audio inactivo: " + self.monitor.error) if self.monitor.error
                                  else "Audio inactivo")
        self.root.after(80, self._meter)

    def on_close(self):
        try:
            if self.engine and self.engine.is_alive():
                self.engine.stop()
                time.sleep(0.3)
        except Exception:
            pass
        self.monitor.stop()
        self.events.stop()
        try:
            self.buzon.detener()
        except Exception:
            pass
        try:
            self.cmd_listener.stop()
        except Exception:
            pass
        try:
            keyboard.unhook_all()
        except Exception:
            pass
        self.root.destroy()


def main():
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    root = tk.Tk()
    App(root)
    root.mainloop()


if __name__ == "__main__":
    main()
