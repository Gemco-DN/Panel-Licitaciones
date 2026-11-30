"""
Genera data/demo.json (licitaciones ficticias para ?demo=1) usando los valores reales
de la hoja "Listas" del Excel: vendedores, líneas de negocio, responsables y motivos.
Los clientes, IDs y fechas son inventados.

Uso: python scripts/generar_demo.py "DN-PL-Licitaciones 2027-1.0.xlsx"
"""
import json
import random
import sys
import warnings
from datetime import datetime, timedelta
from pathlib import Path

import openpyxl

warnings.filterwarnings("ignore")
sys.path.insert(0, str(Path(__file__).parent))
from build_data import norm  # noqa: E402

CLIENTES = [
    "HOSPITAL REGIONAL DE EJEMPLO", "SERVICIO DE SALUD DEMO NORTE", "HOSPITAL CLÍNICO UNIVERSIDAD FICTICIA",
    "CENTRO MÉDICO DE PRUEBA", "HOSPITAL BASE MODELO", "CLÍNICA DEMOSTRACIÓN SUR",
    "SERVICIO DE SALUD EJEMPLO ORIENTE", "HOSPITAL PROVINCIAL MUESTRA", "INSTITUTO NACIONAL DE PRUEBA",
]
EQUIPOS = {
    "ENDOSCOPIA": ["SUMINISTRO DE INSUMOS DE ENDOSCOPÍA", "TORRE DE VIDEOENDOSCOPÍA"],
    "TRAUMATOLOGIA": ["CONVENIO SISTEMAS DE FIJACIÓN INTERNA", "IMPLANTES DE OSTEOSÍNTESIS"],
    "DENTAL": ["SILLONES DENTALES Y ACCESORIOS", "INSTRUMENTAL ODONTOLÓGICO"],
    "CARDIOLOGIA": ["INSUMOS PARA MONITORIZACIÓN HEMODINÁMICA", "CATÉTERES DE ELECTROFISIOLOGÍA"],
    "ESTERILIZACION": ["ADQUISICIÓN LAVADORA ULTRASÓNICA", "SELLADORAS PARA ESTERILIZACIÓN"],
    "CONTRATO": ["SERVICIO DE MANTENIMIENTO PREVENTIVO Y CORRECTIVO"],
}


def listas(ruta):
    ws = openpyxl.load_workbook(ruta, data_only=True)["Listas"]
    filas = list(ws.iter_rows(values_only=True))
    hdr_i = next(i for i, f in enumerate(filas) if any(norm(c) == "VENDEDOR" for c in f))
    out = {}
    for c, h in enumerate(filas[hdr_i]):
        if h:
            vals = [str(f[c]).strip() for f in filas[hdr_i + 1:] if f[c] not in (None, "")]
            out[norm(h)] = list(dict.fromkeys(vals))  # sin duplicados, en orden
    return out


def main():
    L = listas(sys.argv[1] if len(sys.argv) > 1 else "DN-PL-Licitaciones 2027-1.0.xlsx")
    vendedores, lineas = L["VENDEDOR"], L["LINEA DE NEGOCIO"]
    resp_lic, resp_prod = L["RESPONSABLE LICITACIONES"], L.get("RESPONSABLE DE PRODUCTOS", [""])
    motivos = [m for m in L["MOTIVO DESCARTE"] if m[0].isdigit()]
    resp_desc = [r for r in L["RESPONSABLE DEL DESCARTE"] if r not in ("Pendiente", "Sin información")]

    random.seed(7)
    ahora = datetime.now().replace(second=0, microsecond=0)

    def item(estado, dias):
        linea = random.choice(lineas)
        clave = next((k for k in EQUIPOS if k in norm(linea)), "CONTRATO")
        cierre = (ahora + timedelta(days=dias)).replace(hour=random.choice([12, 15, 15, 16]),
                                                         minute=random.choice([0, 0, 30]))
        desc = estado == "Descartada"
        return {
            "id": f"{random.randint(1000, 9999)}-{random.randint(10, 400)}-{random.choice(['LP', 'LE', 'LR'])}26",
            "linea": linea, "estado": estado,
            "resp_licitacion": random.choice(resp_lic), "resp_producto": random.choice(resp_prod),
            "vendedor": random.choice(vendedores), "nombre": random.choice(EQUIPOS[clave]),
            "cliente": random.choice(CLIENTES),
            "f_notificacion": (cierre - timedelta(days=15)).isoformat(timespec="minutes"),
            "f_confirmacion": None, "f_foro": None, "f_cierre": cierre.isoformat(timespec="minutes"),
            "f_adjudicacion": None, "preguntas": random.choice(L["PREGUNTAS"]),
            "visita": random.choice(L["VISITA"]), "muestras": "NO",
            "motivo_descarte": random.choice(motivos) if desc else "N/A",
            "resp_descarte": random.choice(resp_desc) if desc else "",
            "garantia": {"requiere": random.random() < 0.25},
        }

    datos = (
        [item("Confirmada", d) for d in [1, 2, 2, 3, 5, 7, 8, 10, 12, 15, 18]]
        + [item("Sin confirmar", d) for d in [1, 4, 6, 9, 14]]
        + [item("Descartada", random.randint(-120, 20)) for _ in range(14)]
        + [item("Confirmada", random.randint(-150, -5)) for _ in range(10)]
        + [item("Revocada", random.randint(-60, -5)) for _ in range(2)]
    )
    destino = Path(__file__).resolve().parent.parent / "data" / "demo.json"
    destino.write_text(json.dumps({"generado": ahora.isoformat(timespec="minutes"), "fuente": "DEMO",
                                   "demo": True, "licitaciones": datos}, ensure_ascii=False, indent=1),
                       encoding="utf-8")
    print(f"OK: {len(datos)} licitaciones de muestra -> {destino}")


if __name__ == "__main__":
    main()
