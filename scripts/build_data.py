"""
Lee el Excel de licitaciones (tabla PPublicas + Checklist) y genera data/data.json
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

COL_CHECKLIST = {
    "id": ["ID LICITACION"],
    "garantia": ["REQUIERE GARANTIA DE SERIEDAD SI NO"],
    "tipo_garantia": ["TIPO DE GARANTIA"],
    "monto_garantia": ["MONTO GARANTIA"],
    "moneda_garantia": ["MONEDA GARANTIA"],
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


def main():
    origen = Path(sys.argv[1]) if len(sys.argv) > 1 else None
    destino = Path(sys.argv[2]) if len(sys.argv) > 2 else Path(__file__).resolve().parent.parent / "data" / "data.json"
    if not origen or not origen.exists():
        raise SystemExit(f"Excel no encontrado: {origen}")

    wb = openpyxl.load_workbook(origen, data_only=True)

    garantias = {}
    try:
        for r in leer_tabla(wb, "Tabla14", "Checklist", COL_CHECKLIST):
            garantias[norm(r["id"])] = {
                "requiere": texto(r.get("garantia")).upper() == "SI",
                "tipo": texto(r.get("tipo_garantia")),
                "monto": texto(r.get("monto_garantia")),
                "moneda": texto(r.get("moneda_garantia")),
            }
    except SystemExit as e:
        print(f"[aviso] Checklist no leído: {e}", file=sys.stderr)

    licitaciones = []
    for r in leer_tabla(wb, "PPublicas", "PPublicas", COLUMNAS):
        item = {}
        for campo, v in r.items():
            item[campo] = a_fecha(v) if campo.startswith("f_") else texto(v)
        g = garantias.get(norm(item["id"]))
        item["garantia"] = g if g else {"requiere": False}
        licitaciones.append(item)

    data = {
        "generado": datetime.now(ZoneInfo("America/Santiago")).replace(tzinfo=None).isoformat(timespec="minutes"),
        "fuente": origen.name,
        "licitaciones": licitaciones,
    }
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"OK: {len(licitaciones)} licitaciones -> {destino}")


if __name__ == "__main__":
    main()
