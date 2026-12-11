"""
Compara las licitaciones del Excel (data/data.json) con las de Falcon, para decidir qué
columnas del Excel podría llenar Falcon solo. Genera, en una carpeta que NO se sube a GitHub:
  - reporte.md          resumen legible (coincidencias, diferencias, valores de los campos internos)
  - falcon_crudo.json   respuestas de la API (para revisar a mano)

Uso (con FALCON_EMAIL, FALCON_PASSWORD y FALCON_TENANT definidas):
  python scripts/comparar_falcon.py [--meses 6] [--detalle 60] [--datos data/data.json] [--salida falcon_comparacion]

Tarda unos minutos: la API permite 12 consultas por minuto.
"""
import argparse
import json
import sys
from collections import Counter, defaultdict
from datetime import datetime, timedelta
from pathlib import Path

import falcon
from build_data import norm

RAIZ = Path(__file__).resolve().parent.parent


def nombres(gente):
    return [((u or {}).get("contactPoint") or {}).get("name") or "" for u in (gente or [])]


def minuto(s):
    return (s or "")[:16]


def dia(s):
    return (s or "")[:10]


def lista(v):
    """tags / categorías pueden venir como textos u objetos: dejarlos como texto."""
    out = []
    for x in v or []:
        if isinstance(x, dict):
            x = x.get("name") or x.get("description") or x.get("id") or json.dumps(x, ensure_ascii=False)
        out.append(str(x))
    return out


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--meses", type=int, default=6, help="meses hacia atrás a descargar de Falcon")
    ap.add_argument("--detalle", type=int, default=60, help="máx. de licitaciones a pedir con detalle")
    ap.add_argument("--datos", default=str(RAIZ / "data" / "data.json"))
    ap.add_argument("--salida", default=str(RAIZ / "falcon_comparacion"))
    a = ap.parse_args()
    falcon.pedir_credenciales()
    if not falcon.configurado():
        raise SystemExit("Faltan FALCON_EMAIL, FALCON_PASSWORD o FALCON_TENANT")

    excel = {l["id"]: l for l in json.loads(Path(a.datos).read_text(encoding="utf-8"))["licitaciones"]}
    # rango a descargar: lo pedido, y al menos desde la notificación más antigua del Excel
    hasta = datetime.now().replace(microsecond=0) + timedelta(days=1)
    desde = hasta - timedelta(days=30 * a.meses)
    fechas = [l.get("f_notificacion") for l in excel.values() if l.get("f_notificacion")]
    if fechas:
        desde = min(desde, datetime.fromisoformat(min(fechas)) - timedelta(days=15))

    cli = falcon.Cliente()
    print(f"Sesión iniciada. Descargando licitaciones publicadas desde {desde:%Y-%m-%d}...")
    masivo, t = {}, desde
    while t < hasta:
        fin = min(t + timedelta(days=30), hasta)
        items = cli.buscar(t, fin)
        for it in items:
            masivo[it.get("id")] = it
        print(f"  {t:%Y-%m-%d} a {fin:%Y-%m-%d}: {len(items)}")
        t = fin

    comunes = [i for i in excel if i in masivo]
    solo_excel = [i for i in excel if i not in masivo]
    # detalle: comunes (para comparar), las del Excel que el listado no trajo (quizás publicadas antes)
    # y algunas solo de Falcon (para ver qué trae)
    pedir = (comunes + solo_excel + [i for i in masivo if i not in excel])[: a.detalle]
    print(f"Pidiendo detalle de {len(pedir)} licitaciones...")
    detalle = {}
    for i in pedir:
        try:
            d = cli.licitacion(i)
        except Exception as e:  # una que falle no detiene el reporte
            print(f"  [error] {i}: {e}", file=sys.stderr)
            continue
        if d:
            detalle[i] = d
    comunes = [i for i in excel if i in masivo or i in detalle]
    solo_excel = [i for i in excel if i not in comunes]
    solo_falcon = [i for i in masivo if i not in excel]

    def dato(i):
        return detalle.get(i) or masivo.get(i) or {}

    # ---- comparación de campos que el Excel llena a mano
    compar = {
        "Fecha de cierre": ("f_cierre", lambda d: (d.get("tenderPeriod") or {}).get("endDate"), minuto),
        "Cierre foro de preguntas": ("f_foro", lambda d: (d.get("enquiryPeriod") or {}).get("endDate"), minuto),
        "Fecha adjudicación": ("f_adjudicacion", lambda d: (d.get("awardPeriod") or {}).get("endDate"), dia),
        "Fecha notificación vs publicación": ("f_notificacion", lambda d: d.get("createdDate"), dia),
        "Cliente": ("cliente", lambda d: (d.get("buyer") or {}).get("name"), norm),
        "Nombre": ("nombre", lambda d: d.get("title"), norm),
        "Vendedor (sellers)": ("vendedor", lambda d: " | ".join(nombres((d.get("extension") or {}).get("sellers"))), None),
        "Resp. licitaciones (users)": ("resp_licitacion", lambda d: " | ".join(nombres((d.get("extension") or {}).get("users"))), None),
    }
    filas_cmp, ejemplos = [], defaultdict(list)
    for titulo, (campo, sacar, fn) in compar.items():
        iguales = vacios = distintos = 0
        for i in comunes:
            ex, fa = excel[i].get(campo) or "", sacar(dato(i)) or ""
            if not fa:
                vacios += 1
                continue
            if fn:
                ok = fn(ex) == fn(fa)
            else:  # nombres de personas: basta que el del Excel aparezca entre los de Falcon
                ok = bool(ex) and norm(ex) in norm(fa)
            if ok:
                iguales += 1
            else:
                distintos += 1
                if len(ejemplos[titulo]) < 5:
                    ejemplos[titulo].append((i, ex, fa))
        filas_cmp.append((titulo, iguales, distintos, vacios))

    # ---- cruces: decisiones internas del Excel vs lo que tiene Falcon
    def cruce(campo_excel, sacar):
        c = Counter()
        for i in comunes:
            for v in (sacar(dato(i)) or ["(vacío)"]):
                c[(excel[i].get(campo_excel) or "(vacío)", v or "(vacío)")] += 1
        return c

    ext = lambda d: d.get("extension") or {}
    cruces = {
        "Estado (Excel) vs Condición (Falcon)": cruce("estado", lambda d: [falcon.condicion(d)]),
        "Estado (Excel) vs estado público (Falcon)": cruce("estado", lambda d: [d.get("status")]),
        "Estado (Excel) vs situación interna de la última actividad": cruce(
            "estado", lambda d: [((ext(d).get("activities") or [{}])[0] or {}).get("procurementUserStatus")]),
        "Motivo descarte (Excel) vs motivo de eliminación (Falcon)": cruce(
            "motivo_descarte", lambda d: [ext(d).get("deletedReason")]),
        "Línea de negocio (Excel) vs categorías (Falcon)": cruce("linea", lambda d: lista(ext(d).get("categories"))),
        "Línea de negocio (Excel) vs tags (Falcon)": cruce("linea", lambda d: lista(ext(d).get("tags"))),
    }

    # ---- qué valores usan los campos de gestión de Falcon (en todo lo descargado)
    todos = list({**masivo, **detalle}.values())
    valores = defaultdict(Counter)
    for d in todos:
        e = ext(d)
        valores["Condición (extension.status)"][falcon.condicion(d) or "(vacío)"] += 1
        valores["Estado público (status)"][d.get("status") or "(vacío)"] += 1
        for v in lista(e.get("tags")):
            valores["Tags"][v] += 1
        for v in lista(e.get("categories")):
            valores["Categorías"][v] += 1
        if e.get("deletedReason"):
            valores["Motivo de eliminación"][e["deletedReason"]] += 1
        for k in (e.get("customFields") or {}) if isinstance(e.get("customFields"), dict) else []:
            valores["Campos personalizados (nombres)"][k] += 1
        for act in e.get("activities") or []:
            valores["Tipos de actividad"][act.get("activityType") or "(vacío)"] += 1
            valores["Situación interna en actividades"][act.get("procurementUserStatus") or "(vacío)"] += 1
        for n in nombres(e.get("users")):
            valores["Usuarios asignados"][n] += 1
        for n in nombres(e.get("sellers")):
            valores["Vendedores asignados"][n] += 1
        valores["Con comentarios"]["sí" if e.get("comments") else "no"] += 1

    # ---- reporte
    out = Path(a.salida)
    out.mkdir(parents=True, exist_ok=True)
    (out / "falcon_crudo.json").write_text(
        json.dumps({"masivo": masivo, "detalle": detalle}, ensure_ascii=False, indent=1), encoding="utf-8")
    L = [f"# Comparación Excel vs Falcon — {datetime.now():%Y-%m-%d %H:%M}", "",
         f"- Licitaciones en el Excel: **{len(excel)}**",
         f"- Descargadas de Falcon (publicadas desde {desde:%Y-%m-%d}): **{len(masivo)}**; con detalle: {len(detalle)}",
         f"- En ambos: **{len(comunes)}** · solo en el Excel: **{len(solo_excel)}** · solo en Falcon: **{len(solo_falcon)}**", ""]
    if solo_excel:
        L += ["## Solo en el Excel (Falcon no las tiene)", ""] + [
            f"- {i} · {excel[i].get('estado','')} · {excel[i].get('nombre','')[:70]}" for i in solo_excel] + [""]
    if solo_falcon:
        L += [f"## Solo en Falcon (primeras 30 de {len(solo_falcon)})", ""] + [
            f"- {i} · {falcon.condicion(dato(i)) or '-'} · {(dato(i).get('title') or '')[:70]}" for i in solo_falcon[:30]] + [""]
    L += ["## ¿Coinciden los campos que hoy se llenan a mano?", "",
          "| Campo | Iguales | Distintos | Falcon vacío |", "|---|---|---|---|"]
    L += [f"| {t} | {s} | {n} | {v} |" for t, s, n, v in filas_cmp] + [""]
    for t, ej in ejemplos.items():
        L += [f"**{t}** — ejemplos de diferencias:", ""] + [f"- {i}: Excel `{e}` · Falcon `{f}`" for i, e, f in ej] + [""]
    L += ["## Decisiones internas: Excel vs Falcon", "",
          "Si cada valor del Excel cae casi siempre en un mismo valor de Falcon, ese campo se puede sacar de Falcon.", ""]
    for t, c in cruces.items():
        L += [f"### {t}", "", "| Excel | Falcon | Cantidad |", "|---|---|---|"]
        L += [f"| {e} | {f} | {n} |" for (e, f), n in sorted(c.items(), key=lambda x: (x[0][0], -x[1]))] + [""]
    L += ["## Valores que usa Falcon (todo lo descargado)", ""]
    for t, c in valores.items():
        L += [f"**{t}:** " + ", ".join(f"{k} ({n})" for k, n in c.most_common(25)), ""]
    (out / "reporte.md").write_text("\n".join(L), encoding="utf-8")
    print(f"Listo: {out / 'reporte.md'}")


if __name__ == "__main__":
    main()
