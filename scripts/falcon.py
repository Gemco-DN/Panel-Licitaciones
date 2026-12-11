"""
Cliente de la API de FalicApp (Falconsoft).

API: https://falicapp.falconapps.cl/falicapi/swagger/index.html
  - POST /api/token                -> token (vigencia 5 h; se pide uno nuevo en cada ejecución)
  - POST /api/v1/tenders/search    -> listado paginado (rango de fechas de máx. 30 días)
  - GET  /api/v1/tenders/{id}      -> detalle; extension.status = "Condición" (En proceso, Cotizada...)
  - Límite: 12 consultas por minuto (por eso la pausa entre consultas).

Credenciales (variables de entorno; en GitHub, como secrets):
  FALCON_EMAIL, FALCON_PASSWORD, FALCON_TENANT

Prueba manual:  python scripts/falcon.py 948354-182-LP26 1057540-92-LE26
"""
import os
import sys
import time
from urllib.parse import quote

import requests

BASE = os.environ.get("FALCON_BASE", "https://falicapp.falconapps.cl/falicapi")
PAUSA = 5.5  # segundos entre consultas: 12/min como máximo


def configurado():
    return all(os.environ.get(k, "").strip() for k in ("FALCON_EMAIL", "FALCON_PASSWORD", "FALCON_TENANT"))


def pedir_credenciales():
    """Uso manual en una terminal: pregunta lo que falte (la clave sin mostrarla en pantalla)."""
    import getpass
    if not sys.stdin.isatty():
        return
    if not os.environ.get("FALCON_TENANT", "").strip():
        os.environ["FALCON_TENANT"] = input("Empresa (la misma del login de FalicApp): ").strip()
    if not os.environ.get("FALCON_EMAIL", "").strip():
        os.environ["FALCON_EMAIL"] = input("Usuario / correo de Falcon: ").strip()
    if not os.environ.get("FALCON_PASSWORD", ""):
        os.environ["FALCON_PASSWORD"] = getpass.getpass("Contraseña de Falcon (no se verá al escribir): ")


class Cliente:
    """Sesión con la API: inicia sesión al crearse y respeta el límite de consultas."""

    def __init__(self):
        tenant = os.environ["FALCON_TENANT"].strip()
        r = requests.post(
            f"{BASE}/api/token",
            headers={"tenant": tenant},
            json={"email": os.environ["FALCON_EMAIL"].strip(), "password": os.environ["FALCON_PASSWORD"]},
            timeout=30,
        )
        if r.status_code != 200:
            raise RuntimeError(f"Falcon rechazó el inicio de sesión (HTTP {r.status_code}): {r.text[:200]}")
        self.h = {"Authorization": f"Bearer {r.json()['token']}", "tenant": tenant}
        self.ultima = time.monotonic()

    def _pedir(self, metodo, ruta, **kw):
        for intento in range(2):
            espera = PAUSA - (time.monotonic() - self.ultima)
            if espera > 0:
                time.sleep(espera)
            r = requests.request(metodo, f"{BASE}{ruta}", headers=self.h, timeout=60, **kw)
            self.ultima = time.monotonic()
            if r.status_code != 429:
                return r
            time.sleep(61)  # se pasó del límite: esperar un minuto y reintentar una vez
        return r

    def licitacion(self, lic):
        """Detalle de una licitación, o None si Falcon no la tiene."""
        r = self._pedir("GET", f"/api/v1/tenders/{quote(lic, safe='')}")
        if r.status_code == 404:
            return None
        r.raise_for_status()
        return r.json()

    def buscar(self, desde, hasta, por="created", tam=100):
        """Todas las licitaciones publicadas (por="created") o gestionadas (por="updated")
        entre dos datetime (máx. 30 días), recorriendo todas las páginas."""
        salida, pagina = [], 1
        while True:
            cuerpo = {
                f"{por}DateFrom": desde.isoformat(timespec="seconds"),
                f"{por}DateTo": hasta.isoformat(timespec="seconds"),
                "pagination": {"pageNumber": pagina, "pageSize": tam},
            }
            r = self._pedir("POST", "/api/v1/tenders/search", json=cuerpo)
            r.raise_for_status()
            j = r.json() or {}
            salida += j.get("items") or []
            if not j.get("hasNext"):
                return salida
            pagina += 1


def condicion(detalle):
    ext = (detalle or {}).get("extension") or {}
    if ext.get("isDeleted"):
        return "Eliminada"
    return (ext.get("status") or "").strip()


def condiciones(ids):
    """Devuelve {id: {"condicion": str, "gestion": str|None}}. Condición "" = Falcon no la tiene.
    Las que fallan por otro motivo se omiten (el panel conserva la última conocida)."""
    ids = list(dict.fromkeys(i for i in ids if i))
    if not ids:
        return {}
    cli = Cliente()
    salida = {}
    for lic in ids:
        try:
            d = cli.licitacion(lic)
            salida[lic] = {"condicion": condicion(d),
                           "gestion": ((d or {}).get("extension") or {}).get("lastUpdatedDate")}
        except (requests.RequestException, ValueError) as e:
            print(f"[falcon] {lic}: {e}", file=sys.stderr)
    return salida


if __name__ == "__main__":
    pedir_credenciales()
    if not configurado():
        raise SystemExit("Faltan FALCON_EMAIL, FALCON_PASSWORD o FALCON_TENANT")
    if sys.argv[1:2] == ["--revisar"]:
        # ¿la API ya entrega etiquetas, categorías y fecha del foro? (muestra lo que llega tal cual)
        cli = Cliente()
        for lic in sys.argv[2:]:
            d = cli.licitacion(lic) or {}
            e = d.get("extension") or {}
            print(f"{lic}\n  tags: {e.get('tags', '(no viene)')}\n  categories: {e.get('categories', '(no viene)')}"
                  f"\n  enquiryPeriod: {d.get('enquiryPeriod', '(no viene)')}\n  hasEnquiries: {d.get('hasEnquiries')}")
        sys.exit()
    for lic, v in condiciones(sys.argv[1:]).items():
        print(f"{lic:22} {v['condicion'] or '(sin registro en Falcon)':20} {v['gestion'] or ''}")
