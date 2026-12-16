"""
Lee el Excel de licitaciones (tabla PPublicas), que es el RESPALDO del panel: se usa si Falcon no responde, y
siempre para el motivo de no adjudicación, que Falcon no entrega.

Las columnas se buscan por NOMBRE (sin tildes ni mayúsculas), no por posición: reordenar o agregar columnas en el
Excel no rompe la lectura.
"""
import re
import sys
import unicodedata
import warnings
from datetime import datetime, date, timedelta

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
    "vendedor": ["VENDEDOR", "EJECUTIVO"],
    "nombre": ["NOMBRE LICITACION", "EQUIPAMIENTO"],
    "cliente": ["CLIENTE", "CLIENTE LICITACION"],
    "f_notificacion": ["FECHA DE NOTIFICACION"],
    "f_foro": ["FECHA CIERRE FORO DE PREGUNTAS"],
    "f_cierre": ["FECHA DE CIERRE", "FECHA CIERRE"],
    "f_adjudicacion": ["FECHA ADJUDICACION"],
    "motivo_descarte": ["MOTIVO DESCARTE"],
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


def leer(ruta):
    """{id: fila} con los mismos campos que usa el panel."""
    tabla = leer_tabla(openpyxl.load_workbook(ruta, data_only=True), "PPublicas", "PPublicas", COLUMNAS)
    filas = {}
    for t in tabla:
        f = {k: a_fecha(t.get(k)) if k.startswith("f_") else texto(t.get(k)) for k in COLUMNAS}
        filas[f["id"]] = f
    return filas
