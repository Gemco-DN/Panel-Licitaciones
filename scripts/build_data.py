"""
Descarga las licitaciones de Falcon y genera data/data.json para el panel.

Si Falcon no responde, usa el Excel de respaldo (ver respaldo). Si tampoco hay Excel, termina con error y NO
toca data.json: el panel sigue mostrando los últimos datos publicados, con la hora de esa publicación.

Uso (con FALCON_EMAIL, FALCON_PASSWORD y FALCON_TENANT definidas; si faltan, las pregunta):
  python scripts/build_data.py [salida.json] [respaldo.xlsx]
"""
import json
import re
import sys
import time
import unicodedata
from datetime import datetime, timedelta
from pathlib import Path
from zoneinfo import ZoneInfo

import excel
import falcon

DESDE = "2026-12-01"    # todas las licitaciones incorporadas a Falcon desde esta fecha (historial del panel)
DIAS_ABIERTAS = 120     # y además las incorporadas en estos días previos que seguían vigentes en esa fecha (ver en_alcance)
EXCLUIR_MOTIVOS = ["ERROR ASIGNACION"]   # eliminadas por error: no son descartes reales
VERSION = 3   # al subirla, la próxima actualización vuelve a leer todo desde Falcon sin reutilizar lo publicado
HORAS_GRACIA = 24        # sin Falcon: antes de esto el Excel solo agrega licitaciones; después, también las actualiza
INTENTOS, ESPERA = 3, 60                 # reintentos (y segundos entre ellos) si Falcon no responde
# Nombres de las líneas de negocio en el panel. La línea sale de la etiqueta de Falcon; esta lista fija cómo
# se escribe (para no duplicarla en los gráficos) y cuál elegir si hay varias etiquetas. Una etiqueta que no
# está aquí igual se muestra, tal como viene.
LINEAS = [
    "Cardiología consumibles", "Cardiología equipos", "Contrato Mantenimiento", "Dental consumibles", "Dental equipos",
    "Endoscopía consumibles", "Endoscopía equipos", "Esterilización consumibles", "Esterilización equipos",
    "Traumatología consumibles", "Traumatología equipos",
]
# resultado de GEMCO en Falcon -> "adjudicada" en el panel ("No Participada" no cuenta como perdida)
RESULTADOS = {"ADJUDICADA": "SI", "NO ADJUDICADA": "NO"}


def norm(s):
    s = unicodedata.normalize("NFKD", str(s or "")).encode("ascii", "ignore").decode()
    return re.sub(r"[^A-Z0-9]+", " ", s.upper()).strip()


CONOCIDAS = {norm(l): l for l in LINEAS}


def _fecha(s):
    return (s or "")[:16] or None


def _personas(lista):
    return ", ".join(n for n in ((((u or {}).get("contactPoint") or {}).get("name") or "").strip() for u in lista or []) if n)


def _motivo(m):
    """'3 Por presupuesto' -> '3. Por presupuesto'."""
    return re.sub(r"^\s*(\d+)\s*[.)-]?\s*", r"\1. ", (m or "").strip()) if m else ""


def _linea(tags):
    tags = [str(t).strip() for t in tags or [] if str(t).strip()]
    return next((CONOCIDAS[norm(t)] for t in tags if norm(t) in CONOCIDAS), tags[0] if tags else "")


def excluida(x):
    e = x.get("extension") or {}
    return bool(e.get("isDeleted")) and any(m in norm(e.get("deletedReason")) for m in EXCLUIR_MOTIVOS)


def abierta(x, ahora):
    return (not (x.get("extension") or {}).get("isDeleted")
            and (_fecha((x.get("tenderPeriod") or {}).get("endDate")) or "") >= ahora)


def _oferta_mp(det):
    """Fecha en que Falcon registró "Oferta gestionada en Mercado Público" ("" = sin ese registro)."""
    fechas = [a.get("activityDate") for a in ((det or {}).get("extension") or {}).get("activities") or []
              if "OFERTA GESTIONADA" in norm(a.get("activityType"))]
    return _fecha(max((f for f in fechas if f), default="")) or ""


def en_alcance(x):
    """Incorporada desde DESDE, o anterior pero vigente en esa fecha: eliminada o cerrada después de DESDE.
    En las eliminadas, lastUpdatedDate del listado es la fecha de eliminación."""
    e = x.get("extension") or {}
    if (x.get("createdDate") or "") >= DESDE:
        return True
    fin = e.get("lastUpdatedDate") if e.get("isDeleted") else (x.get("tenderPeriod") or {}).get("endDate")
    return (fin or "") >= DESDE


def falta_detalle(x, previo, ahora):
    """El detalle (situación, vendedor, etiquetas, foro, resultado) solo se pide cuando hace falta, por el
    límite de 12 consultas por minuto: la primera vez (también las eliminadas) y, si no está eliminada, cuando
    cambia en Falcon, si sigue abierta sin etiqueta o foro, si está cotizada sin oferta en Mercado Público, o si se adjudicó y aún no se conoce el resultado
    de GEMCO (la adjudicación no cambia lastUpdatedDate)."""
    e = x.get("extension") or {}
    if previo.get("falcon_linea") is None:
        return True
    if e.get("isDeleted"):
        return False
    return (previo.get("falcon_gestion") != e.get("lastUpdatedDate")
            or (abierta(x, ahora) and not (previo.get("linea") and previo.get("f_foro")))
            or (norm(e.get("status")) == "COTIZADA" and abierta(x, ahora) and not previo.get("oferta_mp"))
            or (norm(x.get("status")) == "ADJUDICADA" and not e.get("result") and not previo.get("adjudicada")))


def licitacion(x, det, previo):
    """Fila del panel a partir del listado (x), el detalle (det; None si no se pidió) y lo publicado antes."""
    e, de = x.get("extension") or {}, (det or {}).get("extension") or {}
    borrada = bool(e.get("isDeleted"))
    situacion = next((a["procurementUserStatus"] for a in de.get("activities") or []    # de la más nueva a la más vieja
                      if a.get("procurementUserStatus")), "")
    previa = previo.get("estado") if previo.get("estado") != "Descartada" else ""       # pudo haberse restaurado
    # el listado trae "Adjudicada", pero "No Adjudicada" solo viene en el detalle
    resultado = RESULTADOS.get(norm(e.get("result")) or norm(de.get("result")), "")
    linea = _linea(de.get("tags")) if det else previo.get("linea", "")
    return {
        "id": x["id"],
        "linea": linea,
        "estado": "Descartada" if borrada else situacion or previa or "Sin confirmar",
        "falcon": "Eliminada" if borrada else (e.get("status") or "").strip(),
        "oferta_mp": _oferta_mp(det) if det else previo.get("oferta_mp", ""),
        "vendedor": _personas(de.get("sellers")) if det else previo.get("vendedor", ""),
        "nombre": (x.get("title") or "").strip(),
        "cliente": ((x.get("procuringEntity") or {}).get("name") or (x.get("buyer") or {}).get("name") or "").strip(),
        "f_notificacion": _fecha(x.get("createdDate")),
        "f_foro": _fecha((det.get("enquiryPeriod") or {}).get("endDate")) if det else previo.get("f_foro"),
        "f_cierre": _fecha((x.get("tenderPeriod") or {}).get("endDate")),
        "f_adjudicacion": _fecha((x.get("awardPeriod") or {}).get("endDate")),
        "motivo_descarte": _motivo(e.get("deletedReason")) if borrada else "",
        "adjudicada": resultado or ("" if det else previo.get("adjudicada", "")),
        "motivo_no_adj": "",   # se completa con el Excel (ver main)
        # control para la siguiente actualización; None = falta leer el detalle (se reintenta)
        "falcon_linea": linea if det else previo.get("falcon_linea"),
        "falcon_gestion": e.get("lastUpdatedDate"),
    }


class FalconCaido(Exception):
    pass


def descargar_listado():
    """Sesión + todas las licitaciones del periodo. Reintenta; si no lo logra o viene vacío, lanza FalconCaido."""
    if not falcon.configurado():
        raise FalconCaido("faltan FALCON_EMAIL, FALCON_PASSWORD o FALCON_TENANT")
    for intento in range(1, INTENTOS + 1):
        try:
            cli = falcon.Cliente()
            hasta = datetime.now() + timedelta(days=1)
            t, listado = min(datetime.fromisoformat(DESDE), datetime.now() - timedelta(days=DIAS_ABIERTAS)), {}
            while t < hasta:  # la API acepta rangos de máx. 30 días
                fin = min(t + timedelta(days=30), hasta)
                listado.update((x["id"], x) for x in cli.buscar(t, fin))
                t = fin
            if not listado:
                raise RuntimeError("el listado vino vacío")
            return cli, listado
        except Exception as e:
            print(f"[intento {intento}/{INTENTOS}] {e}", file=sys.stderr)
            if intento < INTENTOS:
                time.sleep(ESPERA)
    raise FalconCaido(f"no respondió en {INTENTOS} intentos")


def construir(anterior):
    """Lista de licitaciones del panel. anterior = {id: fila} de la última publicación."""
    cli, listado = descargar_listado()
    ahora = datetime.now(ZoneInfo("America/Santiago")).replace(tzinfo=None).isoformat(timespec="minutes")
    filas, pedidos, fallidos = [], 0, []
    for i, x in listado.items():
        if excluida(x) or not (en_alcance(x) or i in anterior):
            continue
        previo, det = anterior.get(i, {}), None
        pedir = falta_detalle(x, previo, ahora)
        if pedir:
            pedidos += 1
            try:
                det = cli.licitacion(i)
            except Exception as err:
                print(f"[falcon] {i}: {err}", file=sys.stderr)
        fila = licitacion(x, det, previo)
        if pedir and not det:    # no se pudo leer: conserva lo anterior y se reintenta en la próxima actualización
            fallidos.append(i)
            fila["falcon_gestion"] = previo.get("falcon_gestion")
        filas.append(fila)
    # las anteriores a DESDE que ya salieron del rango consultado se mantienen como estaban
    filas += [l for i, l in anterior.items()
              if i not in listado and l.get("falcon") and (l.get("f_notificacion") or "9") < DESDE]
    sin_linea = [l["id"] for l in filas if not l["linea"]]
    print(f"Falcon: {len(listado)} en el listado, {pedidos} detalles pedidos ({len(fallidos)} fallidos); {len(filas)} licitaciones")
    if fallidos:
        print(f"[aviso] detalle no leído, se reintenta en la próxima actualización: {', '.join(fallidos)}", file=sys.stderr)
    if sin_linea:
        print(f"[aviso] sin etiqueta de línea de negocio en Falcon: {', '.join(sin_linea)}", file=sys.stderr)
    return filas


def respaldo(publicadas, planilla, actualizar):
    """Filas del panel sin Falcon: lo último publicado más las licitaciones nuevas del Excel. Con actualizar=True
    (caída larga) el Excel también corrige las ya publicadas. Todo lo que sale del Excel queda con falcon_linea
    vacío, para volver a leerlo completo cuando Falcon responda."""
    filas, nuevas, cambiadas = {i: dict(l) for i, l in publicadas.items()}, [], []
    for i, x in planilla.items():
        if any(m in norm(x["motivo_descarte"]) for m in EXCLUIR_MOTIVOS):
            continue
        x = {**x, "linea": _linea([x["linea"]])}
        if i not in filas:
            filas[i] = {**x, "estado": x["estado"] or "Sin confirmar", "falcon": "", "oferta_mp": "",
                        "falcon_linea": None, "falcon_gestion": None}
            nuevas.append(i)
            continue
        f = filas[i]
        if not actualizar or f["estado"] == "Descartada":   # una descartada en Falcon no se reabre desde el Excel
            continue
        cambios = {}
        for k, v in x.items():
            if not v or k in ("id", "f_notificacion", "motivo_no_adj") or norm(v) == norm(f.get(k)):
                continue
            if k.startswith("f_") and v.endswith("T00:00") and v[:10] == (f.get(k) or "")[:10]:
                continue                                    # misma fecha, pero el Excel no trae la hora
            cambios[k] = v
        if cambios:
            f.update(cambios, falcon_linea=None)
            cambiadas.append(i)
    print(f"Respaldo: {len(filas)} licitaciones; nuevas desde el Excel {nuevas}; actualizadas {cambiadas}")
    return list(filas.values())


def main():
    destino = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).resolve().parent.parent / "data" / "data.json"
    falcon.pedir_credenciales()
    try:
        publicado = json.loads(destino.read_text(encoding="utf-8"))
        publicadas = {l["id"]: l for l in publicado["licitaciones"]}
    except (OSError, ValueError, KeyError):
        publicado, publicadas = {}, {}
    planilla = {}
    if len(sys.argv) > 2:
        try:
            planilla = excel.leer(sys.argv[2])
            print(f"Excel de respaldo: {len(planilla)} licitaciones")
        except (Exception, SystemExit) as e:    # el Excel es solo respaldo: si falla, el panel sigue con Falcon
            print(f"::warning::No se pudo leer el Excel de respaldo: {e}")

    ahora = datetime.now(ZoneInfo("America/Santiago")).replace(tzinfo=None)
    version, falcon_ok = VERSION, ahora.isoformat(timespec="minutes")
    try:
        filas = construir(publicadas if publicado.get("version") == VERSION else {})
        fuente = "Falcon"
        solo_excel = [i for i in planilla if i not in {l["id"] for l in filas}]
        if solo_excel:
            print(f"[aviso] en el Excel y no en el panel: {', '.join(solo_excel)}", file=sys.stderr)
    except FalconCaido as e:
        if not planilla:
            raise SystemExit(f"Falcon: {e}, y no hay Excel de respaldo. El panel queda con los últimos datos publicados.")
        version, fuente = publicado.get("version"), "Excel (Falcon no disponible)"
        falcon_ok = publicado.get("falcon_ok") or publicado.get("generado") or ""
        larga = falcon_ok < (ahora - timedelta(hours=HORAS_GRACIA)).isoformat(timespec="minutes")
        print(f"::warning::Falcon: {e}. Se usa el Excel de respaldo (última lectura de Falcon: {falcon_ok or 'nunca'}).")
        filas = respaldo(publicadas, planilla, larga)
    for l in filas:    # único dato que siempre sale del Excel: la API de Falcon no lo entrega
        l["motivo_no_adj"] = (planilla.get(l["id"]) or publicadas.get(l["id"]) or {}).get("motivo_no_adj") or ""

    data = {
        "generado": ahora.isoformat(timespec="minutes"),
        "fuente": fuente,
        "falcon_ok": falcon_ok,
        "version": version,
        "licitaciones": filas,
    }
    destino.parent.mkdir(parents=True, exist_ok=True)
    destino.write_text(json.dumps(data, ensure_ascii=False, indent=1), encoding="utf-8")
    print(f"OK: {len(filas)} licitaciones ({fuente}) -> {destino}")


if __name__ == "__main__":
    main()
