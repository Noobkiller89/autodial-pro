"""Registro de llamadas de AutoDial PRO (base unica compartida con Companion bot).

- SQLite local (registros/registro.db) + respaldo CSV diario.
- Categorias editables (registros/categorias.json); algunas piden datos extra (fecha/hora/monto).
- Formateo de notas SIN IA: limpia texto, mayuscula inicial, punto final, y agrega "fecha - FIRMA".
- API local opcional (solo 127.0.0.1) para que Companion bot cree/complete registros:
    POST /registro   {"numero","nombre","categoria","detalle":{...},"nota","firma"}
    GET  /pendientes  promesas/seguimientos
    GET  /categorias
"""
import csv, json, os, re, sqlite3, sys, threading, time
from datetime import datetime
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer

BASE = os.path.dirname(os.path.abspath(sys.argv[0] if getattr(sys, "frozen", False) else __file__))
DIR = os.path.join(BASE, "registros")
DB_PATH = os.path.join(DIR, "registro.db")
CAT_PATH = os.path.join(DIR, "categorias.json")

# origen: auto = lo detecta el programa; agente = lo elige quien habla.
# campos: datos extra que pide la categoria. seguimiento: aparece en "pendientes".
DEFAULT_CATS = [
    {"nombre": "Directo a buzón", "origen": "auto"},
    {"nombre": "Timbró y fue a buzón", "origen": "auto"},
    {"nombre": "No contestó", "origen": "auto"},
    {"nombre": "Ocupado", "origen": "auto"},
    {"nombre": "Rechazada", "origen": "auto"},
    {"nombre": "Número inválido", "origen": "auto"},
    {"nombre": "Cierra llamada", "origen": "agente"},
    {"nombre": "Promesa de pago", "origen": "agente", "campos": ["hora"], "seguimiento": True},
    {"nombre": "Contestó", "origen": "agente"},
]
FIRMA_DEFECTO = "SR"


def load_categorias():
    os.makedirs(DIR, exist_ok=True)
    if os.path.isfile(CAT_PATH):
        return json.load(open(CAT_PATH, encoding="utf-8"))
    json.dump(DEFAULT_CATS, open(CAT_PATH, "w", encoding="utf-8"), indent=2, ensure_ascii=False)
    return list(DEFAULT_CATS)


# ---------------- formato de nota (reglas fijas) ----------------
def formatear_nota(texto, firma=FIRMA_DEFECTO, cuando=None):
    """Limpia el texto del agente y le pone fecha y firma al final."""
    t = re.sub(r"\s+", " ", (texto or "")).strip()
    t = re.sub(r"\s+([,.;:!?])", r"\1", t)            # sin espacio antes de signos
    t = re.sub(r"([,.;:!?])(?=[^\s\d,.;:!?)])", r"\1 ", t)   # espacio despues de signos
    if t:
        t = re.sub(r"(^|[.!?]\s+)([a-záéíóúñ])", lambda m: m.group(1) + m.group(2).upper(), t)
        if t[-1] not in ".!?":
            t += "."
    fecha = (cuando or datetime.now()).strftime("%d/%m/%Y")
    return f"{t} {fecha} - {firma}".strip()


def nota_automatica(categoria, detalle=None):
    """Texto base para categorias que ya traen datos (p. ej. promesa de pago)."""
    d = detalle or {}
    if categoria == "Promesa de pago":      # siempre es para hoy; la fecha va al final de la nota
        t = "Promesa de pago hoy"
        if d.get("hora"):
            t += f" a las {d['hora']}"
        if d.get("monto"):
            t += f" por {d['monto']}"
        return t
    return categoria


# ---------------- base de datos ----------------
_lock = threading.Lock()


def _con():
    os.makedirs(DIR, exist_ok=True)
    con = sqlite3.connect(DB_PATH, check_same_thread=False)
    con.execute("""CREATE TABLE IF NOT EXISTS llamadas(
        id INTEGER PRIMARY KEY, ts TEXT, numero TEXT, nombre TEXT, categoria TEXT, origen TEXT,
        timbres INTEGER, seg_hasta_contestar REAL, duracion REAL, detalle TEXT, nota TEXT,
        firma TEXT, seguimiento INTEGER DEFAULT 0, enviado_web INTEGER DEFAULT 0)""")
    return con


def registrar(numero, categoria, nombre="", origen="agente", nota="", firma=FIRMA_DEFECTO,
              detalle=None, timbres=None, seg_hasta_contestar=None, duracion=None, formatear=True):
    cats = {c["nombre"]: c for c in load_categorias()}
    cat = cats.get(categoria)
    if cat is None:
        raise ValueError(f"Categoria desconocida: {categoria}")
    faltan = [k for k in cat.get("campos", []) if not (detalle or {}).get(k)]
    if faltan:
        raise ValueError(f"Faltan datos para '{categoria}': {', '.join(faltan)}")
    texto = nota or nota_automatica(categoria, detalle)
    if nota and cat.get("campos"):          # nota manual del agente despues del dato clave
        texto = nota_automatica(categoria, detalle) + ". " + nota
    final = formatear_nota(texto, firma) if formatear else texto
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    with _lock:
        con = _con()
        cur = con.execute(
            "INSERT INTO llamadas(ts,numero,nombre,categoria,origen,timbres,seg_hasta_contestar,duracion,"
            "detalle,nota,firma,seguimiento) VALUES(?,?,?,?,?,?,?,?,?,?,?,?)",
            (ts, numero, nombre, categoria, origen, timbres, seg_hasta_contestar, duracion,
             json.dumps(detalle or {}, ensure_ascii=False), final, firma, 1 if cat.get("seguimiento") else 0))
        con.commit()
        rid = cur.lastrowid
        con.close()
    _respaldo_csv(ts, numero, nombre, categoria, final, firma, detalle)
    return {"id": rid, "ts": ts, "nota": final}


def _respaldo_csv(ts, numero, nombre, categoria, nota, firma, detalle):
    path = os.path.join(DIR, f"registro_{ts[:10].replace('-', '')}.csv")
    nuevo = not os.path.isfile(path)
    with open(path, "a", encoding="utf-8-sig", newline="") as f:
        w = csv.writer(f)
        if nuevo:
            w.writerow(["fecha_hora", "numero", "nombre", "categoria", "nota", "firma", "detalle"])
        w.writerow([ts, numero, nombre, categoria, nota, firma, json.dumps(detalle or {}, ensure_ascii=False)])


def pendientes():
    with _lock:
        con = _con()
        rows = con.execute("SELECT id,ts,numero,nombre,categoria,detalle,nota FROM llamadas "
                           "WHERE seguimiento=1 ORDER BY ts DESC").fetchall()
        con.close()
    return [dict(zip(("id", "ts", "numero", "nombre", "categoria", "detalle", "nota"), r)) for r in rows]


# ---------------- API local (para Companion bot) ----------------
class _H(BaseHTTPRequestHandler):
    def _send(self, code, obj):
        body = json.dumps(obj, ensure_ascii=False).encode("utf-8")
        self.send_response(code)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self):
        if self.path == "/categorias":
            return self._send(200, load_categorias())
        if self.path == "/pendientes":
            return self._send(200, pendientes())
        self._send(404, {"error": "no existe"})

    def do_POST(self):
        if self.path != "/registro":
            return self._send(404, {"error": "no existe"})
        try:
            n = int(self.headers.get("Content-Length", 0))
            d = json.loads(self.rfile.read(n) or b"{}")
            r = registrar(d["numero"], d["categoria"], d.get("nombre", ""), d.get("origen", "agente"),
                          d.get("nota", ""), d.get("firma", FIRMA_DEFECTO), d.get("detalle"))
            self._send(200, r)
        except (KeyError, ValueError) as e:
            self._send(400, {"error": str(e)})

    def log_message(self, *a):
        pass


def iniciar_api(puerto=8765):
    srv = ThreadingHTTPServer(("127.0.0.1", puerto), _H)   # solo local
    threading.Thread(target=srv.serve_forever, daemon=True).start()
    return srv


if __name__ == "__main__":
    print(formatear_nota("  promesa  de pago ,quedo en pagar mañana "))
    print(registrar("5551230001", "Promesa de pago", "Ana", nota="dice que paga en la tienda", detalle={"hora": "15:00"}))
