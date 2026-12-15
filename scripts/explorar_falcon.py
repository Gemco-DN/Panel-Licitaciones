"""
Recorre los endpoints de consulta de la API de Falcon (licitaciones, compras ágiles y órdenes
de compra) y guarda qué entrega cada uno. Solo lee: no modifica nada en Falcon.

Deja en falcon_comparacion/ (carpeta ignorada por git, tiene datos internos):
  - exploracion.md     inventario: cada campo, en cuántos registros viene con dato y un ejemplo
  - exploracion.json   respuestas completas (sin la clave ni el token)

Uso (pregunta las credenciales; la clave no se muestra ni se guarda):
  python scripts/explorar_falcon.py [ID ...]     IDs extra de licitaciones a revisar en detalle
"""
import json
import sys
from collections import defaultdict
from datetime import datetime, timedelta
from pathlib import Path
from urllib.parse import quote

import falcon

SALIDA = Path(__file__).resolve().parent.parent / "falcon_comparacion"
# con etiqueta asignada en Falcon: sirven para comprobar si la API la entrega
CON_ETIQUETA = ["948354-182-LP26", "4422-3-LE26", "359-141-LP26"]
DETALLES = 5   # registros a pedir en detalle por cada búsqueda


def vacio(v):
    return v is None or v == "" or v == [] or v == {}


def campos(x, ruta=""):
    """(ruta, valor) de cada campo final; las listas se recorren como ruta[]."""
    if isinstance(x, dict) and x:
        for k, v in x.items():
            yield from campos(v, f"{ruta}.{k}" if ruta else k)
    elif isinstance(x, list) and x:
        for v in x:
            yield from campos(v, ruta + "[]")
    else:
        yield ruta, x


def inventario(registros):
    """{campo: [registros donde la clave viene, registros donde trae dato, ejemplo]}"""
    inv = defaultdict(lambda: [0, 0, None])
    for r in registros:
        viene, lleno = set(), set()
        for ruta, v in campos(r):
            viene.add(ruta)
            if not vacio(v):
                lleno.add(ruta)
                if inv[ruta][2] is None:
                    inv[ruta][2] = v
        for c in viene:
            inv[c][0] += 1
        for c in lleno:
            inv[c][1] += 1
    return inv


def main():
    falcon.pedir_credenciales()
    if not falcon.configurado():
        raise SystemExit("Faltan FALCON_EMAIL, FALCON_PASSWORD o FALCON_TENANT")
    cli = falcon.Cliente()
    print("Sesión iniciada. Tarda unos 3 a 5 minutos (12 consultas por minuto como máximo).")
    consultas, grupos = [], {}

    def pedir(nombre, metodo, ruta, cuerpo=None):
        """Una consulta; un error queda anotado y no detiene el resto."""
        reg = {"consulta": nombre, "metodo": metodo, "ruta": ruta, "cuerpo": cuerpo}
        try:
            r = cli._pedir(metodo, ruta, **({"json": cuerpo} if cuerpo is not None else {}))
            reg["http"] = r.status_code
            try:
                reg["respuesta"] = r.json()
            except ValueError:
                reg["respuesta"] = r.text[:500]
        except Exception as e:
            reg["http"], reg["respuesta"] = None, f"{type(e).__name__}: {e}"
        consultas.append(reg)
        j = reg["respuesta"]
        n = f", {len(j['items'])} de {j.get('totalCount')}" if isinstance(j, dict) and isinstance(j.get("items"), list) and "totalCount" in j else ""
        print(f"  {nombre}: HTTP {reg['http']}{n}")
        return j if reg["http"] == 200 and isinstance(j, dict) else {}

    ahora = datetime.now().replace(microsecond=0)
    desde, hasta = (ahora - timedelta(days=29)).isoformat(), ahora.isoformat()
    pag = {"pageNumber": 1, "pageSize": 50}
    creadas = {"createdDateFrom": desde, "createdDateTo": hasta, "pagination": pag}
    gestionadas = {"updatedDateFrom": desde, "updatedDateTo": hasta, "pagination": pag}

    busquedas = [
        ("tenders", "por fecha de creación", creadas),
        ("tenders", "por última gestión", gestionadas),
        ("tenders", "solo adjudicadas", {**gestionadas, "statusId": "Adjudicada"}),
        ("tenders", "con empresas del mismo RUT", {**creadas, "includeConsortium": True}),
        ("quickbids", "por fecha de creación", creadas),
        ("quickbids", "por última gestión", gestionadas),
        ("purchaseorders", "por fecha de creación", creadas),
    ]
    ids = defaultdict(list)
    ids["tenders"] = list(dict.fromkeys(CON_ETIQUETA + sys.argv[1:]))
    for tipo, nombre, cuerpo in busquedas:
        items = pedir(f"{tipo}: {nombre}", "POST", f"/api/v1/{tipo}/search", cuerpo).get("items") or []
        grupos.setdefault(f"{tipo} (listado)", []).extend(items)
        nuevos = [x["id"] for x in items if x.get("id") and x["id"] not in ids[tipo]]
        ids[tipo] += nuevos[:DETALLES]
    for tipo, lista in ids.items():
        for i in lista:
            d = pedir(f"{tipo}: detalle {i}", "GET", f"/api/v1/{tipo}/{quote(str(i), safe='')}")
            if d:
                grupos.setdefault(f"{tipo} (detalle)", []).append(d)

    SALIDA.mkdir(parents=True, exist_ok=True)
    (SALIDA / "exploracion.json").write_text(json.dumps(consultas, ensure_ascii=False, indent=1), encoding="utf-8")

    L = [f"# Qué entrega la API de Falcon — {ahora:%Y-%m-%d %H:%M}", "", "## Consultas", "",
         "| Consulta | HTTP | Registros |", "|---|---|---|"]
    for c in consultas:
        j = c["respuesta"]
        n = j.get("totalCount", "") if isinstance(j, dict) else str(j)[:80]
        L.append(f"| {c['consulta']} | {c['http']} | {n} |")
    L += ["", "## Etiquetas y foro en licitaciones que tienen etiqueta en Falcon", ""]
    for c in consultas:
        i = c["consulta"].removeprefix("tenders: detalle ")
        if i in CON_ETIQUETA and isinstance(c["respuesta"], dict):
            d = c["respuesta"]
            e = d.get("extension") or {}
            L.append(f"- {i} (HTTP {c['http']}): tags={e.get('tags', 'no viene')} · categories={e.get('categories', 'no viene')}"
                     f" · hasEnquiries={d.get('hasEnquiries', 'no viene')} · enquiryPeriod={d.get('enquiryPeriod', 'no viene')}")
    for nombre, regs in grupos.items():
        L += ["", f"## {nombre}: {len(regs)} registros", "", "| Campo | Viene | Con dato | Ejemplo |", "|---|---|---|---|"]
        for campo, (viene, lleno, ej) in sorted(inventario(regs).items()):
            txt = "" if ej is None else str(ej).replace("|", "/").replace("\n", " ").replace("\r", "")[:80]
            L.append(f"| {campo} | {viene} | {lleno} | {txt} |")
    (SALIDA / "exploracion.md").write_text("\n".join(L), encoding="utf-8")
    print(f"Listo: {SALIDA / 'exploracion.md'}")


if __name__ == "__main__":
    main()
