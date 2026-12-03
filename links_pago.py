"""Links de pago de cada cliente (por ID de pedido), para ponerlos en los mensajes con {link_total} y {link_abono}.

Los links los genera el agente en la consola y los pega en el Excel de la base (columnas "Link total" y
"Link abono"). Al cargar ese Excel en AutoDial se guardan aquí (registros\\links_pago.json), así no se pierden
cuando la base se vuelve a descargar: cada base nueva los recupera por ID de pedido.
"""
import json, os, re, time

CAMPOS = ("link_total", "link_abono")


def _ruta(app_dir):
    return os.path.join(app_dir, "registros", "links_pago.json")


def _clave(k):
    return re.sub(r"[^a-z0-9]+", "_", str(k).lower().replace("í", "i")).strip("_")


def pedido_de(extra):
    ex = {_clave(k): v for k, v in (extra or {}).items()}
    return str(ex.get("id_pedido") or ex.get("id_de_pedido") or ex.get("pedido") or "").strip()


def leer(app_dir):
    try:
        return json.load(open(_ruta(app_dir), encoding="utf-8"))
    except (OSError, ValueError):
        return {}


def guardar(app_dir, datos):
    os.makedirs(os.path.dirname(_ruta(app_dir)), exist_ok=True)
    tmp = _ruta(app_dir) + ".tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(datos, f, indent=1, ensure_ascii=False)
    os.replace(tmp, _ruta(app_dir))


def sincronizar(app_dir, contactos):
    """Guarda los links que traiga la lista y completa los que falten con los guardados. Devuelve (nuevos, con_link)."""
    datos, nuevos, con_link = leer(app_dir), 0, 0
    for c in contactos:
        ped = pedido_de(c.get("extra"))
        if not ped:
            continue
        ex = c.setdefault("extra", {})
        claves = {_clave(k): k for k in ex}
        guardado = datos.get(ped, {})
        for campo in CAMPOS:
            v = str(ex.get(claves.get(campo, campo), "") or "").strip()
            if v and v != guardado.get(campo):
                guardado[campo] = v
                guardado["ts"] = time.strftime("%Y-%m-%d %H:%M")
                nuevos += 1
            elif not v and guardado.get(campo):
                ex[campo] = guardado[campo]
        if guardado:
            datos[ped] = guardado
        if any(ex.get(claves.get(f, f)) or ex.get(f) for f in CAMPOS):
            con_link += 1
    if nuevos:
        guardar(app_dir, datos)
    return nuevos, con_link


def faltan(plantilla, datos):
    """Campos de link que la plantilla usa y el cliente no tiene (para no mandar un mensaje con el link vacío)."""
    return [f for f in CAMPOS if "{" + f + "}" in plantilla and not str(datos.get(f, "") or "").strip()]
