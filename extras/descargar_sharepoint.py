"""
Descarga el Excel de licitaciones desde SharePoint usando Microsoft Graph
(credenciales de aplicación de Azure / Entra ID). Lo usa el workflow de GitHub Actions.

Variables de entorno (se cargan como Secrets en GitHub):
  AZURE_TENANT_ID      Id del tenant de GEMCO
  AZURE_CLIENT_ID      Id de la app registrada
  AZURE_CLIENT_SECRET  Secreto de la app
  SP_HOST              ej: gemco.sharepoint.com
  SP_SITE_PATH         ej: /sites/Licitaciones2026
  SP_FILE_PATH         ruta dentro de "Documentos", ej: Seguimiento/DN-PL-Licitaciones 2027-1.0.xlsx

Uso: python scripts/descargar_sharepoint.py salida.xlsx
"""
import os
import sys
import urllib.parse

import requests

GRAPH = "https://graph.microsoft.com/v1.0"


def env(nombre):
    v = os.environ.get(nombre, "").strip()
    if not v:
        raise SystemExit(f"Falta la variable de entorno {nombre}")
    return v


def token():
    r = requests.post(
        f"https://login.microsoftonline.com/{env('AZURE_TENANT_ID')}/oauth2/v2.0/token",
        data={
            "grant_type": "client_credentials",
            "client_id": env("AZURE_CLIENT_ID"),
            "client_secret": env("AZURE_CLIENT_SECRET"),
            "scope": "https://graph.microsoft.com/.default",
        },
        timeout=30,
    )
    r.raise_for_status()
    return r.json()["access_token"]


def main():
    salida = sys.argv[1] if len(sys.argv) > 1 else "licitaciones.xlsx"
    h = {"Authorization": f"Bearer {token()}"}

    site = requests.get(f"{GRAPH}/sites/{env('SP_HOST')}:{env('SP_SITE_PATH')}", headers=h, timeout=30)
    site.raise_for_status()
    site_id = site.json()["id"]

    ruta = urllib.parse.quote(env("SP_FILE_PATH").strip("/"))
    meta = requests.get(f"{GRAPH}/sites/{site_id}/drive/root:/{ruta}", headers=h, timeout=30)
    meta.raise_for_status()
    info = meta.json()
    print(f"Archivo: {info['name']}  modificado: {info['lastModifiedDateTime']}  "
          f"por: {info.get('lastModifiedBy', {}).get('user', {}).get('displayName', '?')}")

    contenido = requests.get(f"{GRAPH}/sites/{site_id}/drive/root:/{ruta}:/content", headers=h, timeout=120)
    contenido.raise_for_status()
    with open(salida, "wb") as f:
        f.write(contenido.content)
    print(f"Descargado -> {salida} ({len(contenido.content):,} bytes)")


if __name__ == "__main__":
    main()
