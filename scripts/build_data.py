"""
Lee el Excel de licitaciones (tabla PPublicas) y genera data/data.json
para el panel. Las columnas se buscan por NOMBRE (sin tildes ni mayúsculas), no por
posición, así que reordenar o agregar columnas en el Excel no rompe el panel.

Uso:  python scripts/build_data.py "ruta/al/DN-PL-Licitaciones 2027-1.0.xlsx" [salida.json]
"""
import json
import re
import sys
import unicodedata
import warnings
from datetime import datetime, date, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import openpyxl

warnings.filterwarnings("ignore")


def norm(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Z0-9]+", " ", s.upper()).strip()


# campo del panel -> posibles nombres de columna en el Excel (normalizados)
COLUMNAS = {
    "id": ["ID", "ID LICITACION"],
    "linea": ["LINEA DE NEGOCIO"],
    "estado": ["ESTADO", "ESTADO LICITACION"],
    "resp_licitacion": ["RESPONSABLE LICITACIONES", "RESPONSABLE LICITACION"],
    "resp_producto": ["RESPONSABLE DE PRODUCTOS"],
    "vendedor": ["VENDEDOR", "EJECUTIVO"],
    "nombre": ["NOMBRE LICITACION", "EQUIPAMIENTO"],
    "cliente": ["CLIENTE", "CLIENTE LICITACION"],
    "f_notificacion": ["FECHA DE NOTIFICACION"],
    "f_confirmacion": ["FECHA DE CONFIRMACION"],
    "f_foro": ["FECHA CIERRE FORO DE PREGUNTAS"],
    "f_cierre": ["FECHA DE CIERRE", "FECHA CIERRE"],
    "f_adjudicacion": ["FECHA ADJUDICACION"],
    "preguntas": ["PREGUNTAS REALIZADAS"],
    "visita": ["VISITA"],
    "muestras": ["MUESTRAS"],
    "motivo_descarte": ["MOTIVO DESCARTE"],
    "resp_descarte": ["RESPONSABLE DEL DESCARTE"],
    "adjudicada": ["ADJUDICADA"],
    "motivo_no_adj": ["MOTIVO NO ADJUDICACION"],
}

def a_fecha(v):
    """Convierte celdas de fecha (datetime, serial Excel o texto) a ISO; None si no aplica."""
    if v is None or v == "":
        return None
    if isinstance(v, datetime):
        return v.isoformat(timespec="minutes")
    if isinstance(v, date):
        return datetime(v.year, v.month, v.day).isoformat(timespec="minutes")
    if isinstance(v, (int, float)) and 20000 < v < 80000:
        return (datetime(1899, 12, 30) + timedelta(days=float(v))).isoformat(timespec="minutes")
    s = str(v).strip()
    for fmt in ("%d-%m-%Y %H:%M", "%d/%m/%Y %H:%M", "%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d"):
        try:
            return datetime.strptime(s, fmt).isoformat(timespec="minutes")
        except ValueError:
            pass
    return None  # "Sin información", "N/A", etc.


def texto(v):
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip()


def leer_tabla(wb, nombre_tabla, hoja_preferida, mapa):
    ws, ref = None, None
    for w in wb.worksheets:
        if nombre_tabla in w.tables:
            ws, ref = w, w.tables[nombre_tabla].ref
            break
    if ws is None:
        if hoja_preferida not in wb.sheetnames:
            raise SystemExit(f"No se encontró la tabla '{nombre_tabla}' ni la hoja '{hoja_preferida}'")
        ws = wb[hoja_preferida]
        ref = ws.dimensions
    filas = list(ws[ref])
    # fila de encabezado = primera fila que contenga el campo "id"
    hdr_idx = next(
        (i for i, f in enumerate(filas[:10]) if any(norm(c.value) in mapa["id"] for c in f)), None
    )
    if hdr_idx is None:
        raise SystemExit(f"No se encontró el encabezado en '{nombre_tabla}'")
    encabezados = [norm(c.value) for c in filas[hdr_idx]]
    idx, faltantes = {}, []
    for campo, alias in mapa.items():
        pos = next((encabezados.index(a) for a in alias if a in encabezados), None)
        if pos is None:
            faltantes.append(campo)
        else:
            idx[campo] = pos
    if faltantes:
        print(f"[aviso] {nombre_tabla}: columnas no encontradas -> {faltantes}", file=sys.stderr)
    salida = []
    for f in filas[hdr_idx + 1:]:
        vals = [c.value for c in f]
        if not texto(vals[idx["id"]]):
            continue
        salida.append({campo: vals[pos] for campo, pos in idx.items()})
    return salida


# ---------------------------------------------------------------- Falcon
# Falcon es la fuente principal de lo que entrega su API; el Excel completa lo que no tiene
# (línea de negocio mientras la API no entregue las etiquetas, visita, muestras, adjudicación...).
DESDE_FALCON = "2026-12-01"   # todas las licitaciones incorporadas a Falcon desde esta fecha (historial del panel)
DIAS_ABIERTAS = 120           # y además las abiertas (no eliminadas, sin cerrar) incorporadas en estos días previos
EXCLUIR_MOTIVOS = ["ERROR ASIGNACION"]   # eliminadas por error: no son descartes reales
# campos que vienen de Falcon cuando la licitación está ahí (el resto, del Excel)
CAMPOS_FALCON = ["nombre", "cliente", "f_notificacion", "f_cierre", "f_adjudicacion", "f_foro",
                 "estado", "motivo_descarte", "vendedor", "resp_licitacion", "linea", "adjudicada"]
# datos propios de Falcon que se guardan en data.json para la siguiente actualización
CONTROL_FALCON = ["falcon", "falcon_gestion", "falcon_linea", "falcon_foro"]


def _fecha(s):
    return (s or "")[:16] or None


def _personas(lista):
    return ", ".join(n for n in ((((u or {}).get("contactPoint") or {}).get("name") or "").strip() for u in lista or []) if n)


def _motivo(m):
    """'3 Por presupuesto' -> '3. Por presupuesto' (mismo formato que el Excel)."""
    return re.sub(r"^\s*(\d+)\s*[.)-]?\s*", r"\1. ", (m or "").strip()) if m else ""


def _linea(tags, lineas_conocidas):
    """Línea de negocio desde las etiquetas de Falcon: la primera que sea una línea conocida
    (escrita como en el Excel, para no duplicarla en los gráficos), o si no, la primera etiqueta."""
    tags = [str(t).strip() for t in tags or [] if str(t).strip()]
    return next((lineas_conocidas[norm(t)] for t in tags if norm(t) in lineas_conocidas), tags[0] if tags else "")


# resultado de GEMCO en Falcon -> columna "Adjudicada" del Excel ("No Participada" no cuenta como perdida)
RESULTADOS = {"ADJUDICADA": "SI", "NO ADJUDICADA": "NO"}


def desde_falcon(x, det, previo, lineas_conocidas):
    """Campos del panel a partir del listado (x), el detalle (det, puede ser None) y lo publicado antes."""
    e, de = x.get("extension") or {}, (det or {}).get("extension") or {}
    borrada = e.get("isDeleted")
    acts = de.get("activities") or []
    if borrada:
        estado = "Descartada"
    elif acts and acts[0].get("procurementUserStatus"):
        estado = acts[0]["procurementUserStatus"]          # actividades vienen de la más nueva a la más vieja
    else:
        estado = previo.get("estado") or "Sin confirmar"
    # etiqueta y foro solo vienen en el detalle: se guardan aparte para las actualizaciones que no lo piden
    linea, foro = previo.get("falcon_linea"), previo.get("falcon_foro")
    if det:
        linea = _linea(de.get("tags"), lineas_conocidas)
        foro = _fecha((det.get("enquiryPeriod") or {}).get("endDate")) or ""
    # el listado trae "Adjudicada", pero "No Adjudicada" solo viene en el detalle
    resultado = RESULTADOS.get(norm(e.get("result")) or norm(de.get("result")), "")
    return {
        "id": x["id"],
        "adjudicada": resultado or (previo.get("adjudicada", "") if not det else ""),
        "nombre": (x.get("title") or "").strip(),
        "cliente": ((x.get("procuringEntity") or {}).get("name") or (x.get("buyer") or {}).get("name") or "").strip(),
        "f_notificacion": _fecha(x.get("createdDate")),
        "f_cierre": _fecha((x.get("tenderPeriod") or {}).get("endDate")),
        "f_adjudicacion": _fecha((x.get("awardPeriod") or {}).get("endDate")),
        "f_foro": foro,
        "estado": estado,
        "motivo_descarte": _motivo(e.get("deletedReason")) if borrada else "",
        "vendedor": _personas(de.get("sellers")) if det else previo.get("vendedor", ""),
        "resp_licitacion": _personas(de.get("users")) if det else previo.get("resp_licitacion", ""),
        "linea": linea,
        "falcon_linea": linea,
        "falcon_foro": foro,
        "falcon": "Eliminada" if borrada else (e.get("status") or "").strip() or "Sin registro",
        "falcon_gestion": e.get("lastUpdatedDate"),
    }


def combinar_falcon(excel, destino):
    """Une Falcon y el Excel por ID. Si Falcon no está configurado o falla, deja el Excel y
    conserva lo que se había traído de Falcon en la publicación anterior."""
    anterior = {}
    try:
        anterior = {l["id"]: l for l in json.loads(destino.read_text(encoding="utf-8"))["licitaciones"]}
    except (OSError, ValueError, KeyError):
        pass
    por_id = {l["id"]: l for l in excel}
    try:
        import falcon
        if not falcon.configurado():
            raise RuntimeError("no configurado (faltan los secrets FALCON_*)")
        cli = falcon.Cliente()
        hasta = datetime.now() + timedelta(days=1)
        desde = datetime.fromisoformat(DESDE_FALCON)
        t, listado = min(desde, datetime.now() - timedelta(days=DIAS_ABIERTAS)), {}
        while t < hasta:  # la API acepta rangos de máx. 30 días
            fin = min(t + timedelta(days=30), hasta)
            for x in cli.buscar(t, fin):
                listado[x["id"]] = x
            t = fin
    except Exception as e:  # Falcon caído no debe impedir actualizar el panel
        print(f"[aviso] Falcon no disponible: {e}. Se usa el Excel y lo último traído de Falcon.", file=sys.stderr)
        for i, prev in anterior.items():
            if not prev.get("falcon"):
                continue
            if i not in por_id:          # vino solo de Falcon: se mantiene tal como se publicó
                por_id[i] = prev
            else:                        # está en ambos: los campos de Falcon, como se publicaron
                linea_excel = por_id[i].get("linea")
                por_id[i] = {**por_id[i], **{k: prev.get(k) for k in CAMPOS_FALCON + CONTROL_FALCON}}
                por_id[i]["linea"] = por_id[i]["linea"] or linea_excel
        return list(por_id.values()), "Excel (Falcon no disponible)"

    lineas = {norm(l["linea"]): l["linea"] for l in excel if l.get("linea")}
    resultado, detalles = dict(por_id), 0
    ahora = datetime.now(ZoneInfo("America/Santiago")).replace(tzinfo=None).isoformat(timespec="minutes")
    for i, x in listado.items():
        e = x.get("extension") or {}
        abierta = not e.get("isDeleted") and (_fecha((x.get("tenderPeriod") or {}).get("endDate")) or "") >= ahora
        if i not in por_id:
            if e.get("isDeleted") and any(m in norm(e.get("deletedReason")) for m in EXCLUIR_MOTIVOS):
                continue
            # anteriores a DESDE_FALCON: solo si siguen abiertas o ya estaban en el panel (para no traer todo el historial)
            if (x.get("createdDate") or "") < DESDE_FALCON and not abierta and i not in anterior:
                continue
        previo = anterior.get(i) or por_id.get(i) or {}
        # el detalle (estado interno, vendedor, etiquetas, foro, resultado) solo se pide cuando hace falta, por el
        # límite de 12 consultas/min: la primera vez (también eliminadas); si no está eliminada, cuando cambia en
        # Falcon, si sigue abierta sin etiqueta o foro, o si se adjudicó y aún no se conoce el resultado de GEMCO
        # (la adjudicación no cambia lastUpdatedDate)
        det = None
        cambio = (previo.get("falcon_gestion") != e.get("lastUpdatedDate")
                  or (abierta and not (previo.get("falcon_linea") and previo.get("falcon_foro")))
                  or (norm(x.get("status")) == "ADJUDICADA" and not e.get("result") and not previo.get("adjudicada")))
        if previo.get("falcon_linea") is None or (cambio and not e.get("isDeleted")):
            try:
                det = cli.licitacion(i)
                detalles += 1
            except Exception as err:
                print(f"[falcon] {i}: {err}", file=sys.stderr)
        f = desde_falcon(x, det, previo, lineas)
        base = por_id.get(i, {})
        nuevo = {**base, **{k: v for k, v in f.items() if v}}   # Falcon manda; si viene vacío, queda el Excel
        nuevo.update({k: f[k] for k in ("falcon_linea", "falcon_foro") if f[k] is not None})   # "" = leído y sin dato
        if nuevo["estado"] != "Descartada":
            nuevo["motivo_descarte"] = nuevo["resp_descarte"] = ""
        for k in COLUMNAS:               # mismas claves que las filas del Excel
            nuevo.setdefault(k, None if k.startswith("f_") else "")
        resultado[i] = nuevo
    solo_excel = [i for i in por_id if i not in listado]
    print(f"Falcon: {len(listado)} en el listado, {detalles} detalles pedidos; "
          f"{len(resultado)} licitaciones ({len(solo_excel)} solo en el Excel)")
    return list(resultado.values()), "Falcon + Excel"


def main():
    origen = Path(sys.argv[1]) if len(sys.argv) > 1 else None
    destino = Path(sys.argv[2]) if len(sys.argv) > 2 else Path(__file__).resolve().parent.parent / "data" / "data.json"
    if not origen or not origen.exists():
        raise SystemExit(f"Excel no encontrado: {origen}")

    wb = openpyxl.load_workbook(origen, data_only=True)

    licitaciones = []
    for r in leer_tabla(wb, "PPublicas", "PPublicas", COLUMNAS):
        item = {}
        for campo, v in r.items():
            item[campo] = a_fecha(v) if campo.startswith("f_") else texto(v)
        licitaciones.append(item)

    licitaciones, fuente = combinar_falcon(licitaciones, destino)

    data = {
        "generado": datetime.now(ZoneInfo("America/Santiago")).replace(tzinfo=None).isoformat(timespec="minutes"),
        "fuente": f"{fuente} ({origen.name})",
        "licitaciones": licitaciones,
    }
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"OK: {len(licitaciones)} licitaciones -> {destino}")


if __name__ == "__main__":
    main()
