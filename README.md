# Panel de Licitaciones GEMCO

Panel web estático (GitHub Pages) que muestra el estado de las licitaciones a partir del
Excel `DN-PL-Licitaciones 2027-1.0.xlsx` alojado en SharePoint.

```
SharePoint (Excel) ─► OneDrive en el PC ─► tarea cada 30 min ─► data/data.json ─► index.html (GitHub Pages)
                                           build_data.py + git push               se recarga cada 5 min
```

## Archivos

| Archivo | Qué hace |
|---|---|
| `index.html` | El panel. Vista **Seguimiento** (TV, rota pantallas) y vista **Análisis** (`?vista=analisis`). |
| `data/data.json` | Datos que lee el panel. Lo genera el script; no se edita a mano. |
| `scripts/build_data.py` | Lee la tabla `PPublicas` y la `Checklist` (garantías) del Excel y escribe `data.json`. |
| `scripts/actualizar_local.ps1` | Copia el Excel sincronizado, regenera `data.json` y hace `git push` si cambió. |
| `scripts/instalar_tarea.ps1` | Registra la tarea programada de Windows que corre lo anterior cada 30 min. |
| `extras/` | Opción futura vía GitHub Actions + Microsoft Graph (desactivada). |

## Columnas que usa el panel

Se buscan **por nombre** (sin importar tildes, mayúsculas ni orden), así que se pueden
reordenar o agregar columnas sin romper nada. Si se **renombra** una, hay que agregar el
nuevo nombre en `COLUMNAS` dentro de `build_data.py`.

Tabla `PPublicas`: ID, LINEA DE NEGOCIO, ESTADO, RESPONSABLE LICITACIONES, Responsable de
Productos, VENDEDOR, NOMBRE LICITACIÓN, CLIENTE, FECHA DE NOTIFICACIÓN, FECHA DE CONFIRMACIÓN,
FECHA CIERRE FORO DE PREGUNTAS, FECHA DE CIERRE, Fecha adjudicación, PREGUNTAS REALIZADAS,
VISITA, MUESTRAS, MOTIVO DESCARTE, RESPONSABLE DEL DESCARTE.

Hoja `Checklist`: se cruza por *ID Licitación* para saber si *Requiere garantía de seriedad*.

Reglas del panel: **Confirmadas** = estado "Confirmada" con cierre en ≤20 días; **Por confirmar** =
"Sin confirmar" con cierre futuro; **Cierran en ≤2 días** = no descartadas que cierran hoy, mañana o pasado.
Los parámetros están en `CFG` al inicio del `<script>` de `index.html`.

## Puesta en marcha (opción actual: PC con OneDrive sincronizado)

```
Excel en SharePoint ─(OneDrive sync)─► este PC ─(tarea cada 30 min)─► data/data.json ─(git push)─► GitHub Pages
```

1. Este repo debe estar clonado en el PC y `git push` debe funcionar sin pedir clave.
2. Sincronizar con OneDrive la biblioteca de SharePoint donde está el Excel maestro
   (en SharePoint: *Sincronizar*), y marcar el archivo como *Mantener siempre en este dispositivo*.
3. Instalar la tarea programada (una sola vez):
   ```powershell
   powershell -ExecutionPolicy Bypass -File scripts\instalar_tarea.ps1 -Excel "C:\ruta\sincronizada\DN-PL-Licitaciones 2027-1.0.xlsx"
   ```
4. Revisar `logs/actualizar.log`: cada ejecución deja una línea (*Publicado*, *Sin cambios* o *ERROR*).

Limitación: solo actualiza mientras el PC esté encendido y con la sesión iniciada.

Para cambiar el Excel o la frecuencia, volver a correr `instalar_tarea.ps1`. Para quitarla:
`Unregister-ScheduledTask -TaskName "Panel Licitaciones"`.

### Más adelante: sin depender de un PC
En `extras/` quedan el workflow de GitHub Actions y el script de descarga por Microsoft Graph.
Usa la misma app de Azure y los mismos secrets que el panel anterior (`Gemco-DN/Panel-Licitaciones`):
`SP_TENANT_ID`, `SP_CLIENT_ID`, `SP_CLIENT_SECRET` y `SP_FILE_URL` (enlace para compartir del Excel nuevo).
Hay que pedir esos valores a quien configuró el panel anterior y cargarlos en este repo. Para activarlo: mover `extras/actualizar-datos.yml` a
`.github/workflows/` y `extras/descargar_sharepoint.py` a `scripts/`, y desinstalar la tarea local.

## Prueba local

```bash
python scripts/build_data.py "DN-PL-Licitaciones 2027-1.0.xlsx" data/data.json
python -m http.server 8000     # abrir http://localhost:8000
```
(Abrir `index.html` con doble clic no funciona: el navegador bloquea la lectura de `data.json`.)
