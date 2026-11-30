"""
Descarga el Excel de licitaciones desde SharePoint usando Microsoft Graph
(credenciales de aplicación de Entra ID). Lo usa el workflow de GitHub Actions.

Mismo método y mismos nombres de secrets que el panel anterior (Gemco-DN/Panel-Licitaciones),
así que sirve la misma app de Azure:
  SP_TENANT_ID      Id del tenant de GEMCO
  SP_CLIENT_ID      Id de la app registrada
  SP_CLIENT_SECRET  Secreto de la app
  SP_FILE_URL       Enlace para compartir del Excel en SharePoint

Uso: python scripts/descargar_sharepoint.py salida.xlsx
"""
import base64
import os
import sys
import time

import requests

GRAPH = "https://graph.microsoft.com/v1.0"


def env(nombre):
    v = os.environ.get(nombre, "").strip()
    if not v:
        raise SystemExit(f"Falta la variable de entorno {nombre}")
    return v


def token():
    r = requests.post(
        f"https://login.microsoftonline.com/{env('SP_TENANT_ID')}/oauth2/v2.0/token",
        data={
            "grant_type": "client_credentials",
            "client_id": env("SP_CLIENT_ID"),
            "client_secret": env("SP_CLIENT_SECRET"),
            "scope": "https://graph.microsoft.com/.default",
        },
        timeout=30,
    )
    r.raise_for_status()
    return r.json()["access_token"]


def descargar(salida):
    h = {"Authorization": f"Bearer {token()}"}
    share_id = "u!" + base64.urlsafe_b64encode(env("SP_FILE_URL").encode()).decode().rstrip("=")
    meta = requests.get(f"{GRAPH}/shares/{share_id}/driveItem", headers=h, timeout=30)
    meta.raise_for_status()
    info = meta.json()
    print(f"Archivo: {info['name']}  modificado: {info['lastModifiedDateTime']}  "
          f"por: {info.get('lastModifiedBy', {}).get('user', {}).get('displayName', '?')}")
    if "@microsoft.graph.downloadUrl" in info:
        r = requests.get(info["@microsoft.graph.downloadUrl"], timeout=120)
    else:
        r = requests.get(
            f"{GRAPH}/drives/{info['parentReference']['driveId']}/items/{info['id']}/content",
            headers=h, timeout=120)
    r.raise_for_status()
    with open(salida, "wb") as f:
        f.write(r.content)
    print(f"Descargado -> {salida} ({len(r.content):,} bytes)")


def main():
    salida = sys.argv[1] if len(sys.argv) > 1 else "licitaciones.xlsx"
    for intento in range(1, 4):
        try:
            return descargar(salida)
        except requests.RequestException as e:
            print(f"[intento {intento}/3] {e}", file=sys.stderr)
            time.sleep(5)
    raise SystemExit("No se pudo descargar el Excel")


if __name__ == "__main__":
    main()
