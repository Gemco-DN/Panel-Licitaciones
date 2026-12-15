# Panel de Licitaciones GEMCO

Panel web estático (GitHub Pages) que muestra el estado de las licitaciones a partir del
Excel `DN-PL-Licitaciones 2027-1.0.xlsx` alojado en SharePoint.

```
SharePoint (Excel) ─► GitHub Actions cada 2 h ─► data/data.json ─► index.html (GitHub Pages)
                      Graph + build_data.py                          datos cada 5 min; página nueva en ≤2 min
```

## Archivos

| Archivo | Qué hace |
|---|---|
| `index.html` | El panel. Vista **Seguimiento** (TV, rota pantallas) y vista **Análisis** (`?vista=analisis`). |
| `data/data.json` | Datos que lee el panel. Lo genera el script; no se edita a mano. |
| `scripts/build_data.py` | Lee la tabla `PPublicas` del Excel y escribe `data.json`. |
| `scripts/actualizar_local.ps1` | Copia el Excel sincronizado, regenera `data.json` y hace `git push` si cambió. |
| `scripts/instalar_tarea.ps1` | Registra la tarea programada de Windows que corre lo anterior cada 30 min. |
| `.github/workflows/actualizar-datos.yml` + `scripts/descargar_sharepoint.py` | Actualización vía GitHub Actions + Microsoft Graph (ver abajo). |

## Columnas que usa el panel

Se buscan **por nombre** (sin importar tildes, mayúsculas ni orden), así que se pueden
reordenar o agregar columnas sin romper nada. Si se **renombra** una, hay que agregar el
nuevo nombre en `COLUMNAS` dentro de `build_data.py`.

Tabla `PPublicas`: ID, LINEA DE NEGOCIO, ESTADO, RESPONSABLE LICITACIONES, Responsable de
Productos, VENDEDOR, NOMBRE LICITACIÓN, CLIENTE, FECHA DE NOTIFICACIÓN, FECHA DE CONFIRMACIÓN,
FECHA CIERRE FORO DE PREGUNTAS, FECHA DE CIERRE, Fecha adjudicación, PREGUNTAS REALIZADAS,
VISITA, MUESTRAS, MOTIVO DESCARTE, RESPONSABLE DEL DESCARTE.


## Falcon como fuente principal

`build_data.py` combina dos fuentes por ID de licitación:

- **Falcon** (API, `scripts/falcon.py`): todas las licitaciones incorporadas desde `DESDE_FALCON`
  (sin las eliminadas por "Error asignación"), con nombre, cliente (organismo), fechas de notificación,
  cierre y adjudicación, estado (Eliminada = Descartada; si no, la situación Confirmada/Sin confirmar
  de su última actividad), motivo de descarte, vendedor, responsable y la *Condición*
  (En proceso, Cotizada…). Lo que Falcon trae manda sobre el Excel.
- **Excel**: lo que la API aún no entrega o Falcon no tiene: **línea de negocio**, fecha del foro,
  responsable de productos, visita, muestras, preguntas, responsable del descarte
  y motivo de no adjudicación. Las licitaciones que están solo en el Excel se mantienen.

**Etiquetas**: la línea de negocio sale de `extension.tags` (la primera etiqueta que coincida con una
línea conocida del Excel) y la fecha del foro, de `enquiryPeriod`. Ambas vienen solo en el detalle, así que se
guardan en `data.json` (`falcon_linea`, `falcon_foro`). Si Falcon no las trae, se usa el Excel.

**Adjudicada** sale del resultado de GEMCO en Falcon: Adjudicada = SI, No Adjudicada = NO; "No Participada"
queda vacío. El listado de la API no trae "No Adjudicada": solo viene en el detalle.

Para respetar el límite de 12 consultas por minuto, el detalle se pide una vez por licitación (también las
eliminadas) y de nuevo solo si cambió en Falcon, si está abierta y le falta la etiqueta o el foro, o si se
adjudicó y falta el resultado.
Si Falcon falla, el panel se actualiza con el Excel y lo último que se trajo de Falcon.

En el panel, la columna **Estado** muestra la Condición de Falcon: las cotizadas en verde, con la alerta de
cierre sin parpadear; el KPI "Cierran en ≤2 días" dice cuántas faltan por cotizar
(qué cuenta como cotizada: `falconListo` en `CFG` de `index.html`).

Secrets necesarios: `FALCON_EMAIL`, `FALCON_PASSWORD` y `FALCON_TENANT` (la "Empresa" del login).
Pruebas manuales (preguntan las credenciales): `python scripts/falcon.py 948354-182-LP26` (condición) y
`python scripts/falcon.py --revisar 948354-182-LP26` (¿llegan etiquetas y fecha del foro?).

**Comparar Excel vs Falcon** (para ver qué columnas podría llenar Falcon solo):
`python scripts/comparar_falcon.py --meses 6` deja `falcon_comparacion/reporte.md` y `falcon_crudo.json`.
Esa carpeta tiene datos internos y está en `.gitignore`: no se publica.

Reglas del panel: **Confirmadas** = estado "Confirmada" con cierre en ≤20 días; **Por confirmar** =
"Sin confirmar" con cierre futuro; **Cierran en ≤2 días** = no descartadas que cierran hoy, mañana o pasado.
Los parámetros están en `CFG` al inicio del `<script>` de `index.html`.

## Alternativa sin Actions: PC con OneDrive sincronizado (desactivada)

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

## Actualización actual: GitHub Actions
`.github/workflows/actualizar-datos.yml` descarga el Excel por Microsoft Graph
(`scripts/descargar_sharepoint.py`) cada 2 horas, a las 08:13, 10:13 ... 20:13 (lun-vie, hora Chile), y publica `data.json`. Todo corre en GitHub (no depende de ningún PC): cada ejecución espera al siguiente horario y lanza la próxima (job `siguiente`), porque el `schedule` de GitHub se atrasa o se salta; de noche y fin de semana la cadena sigue viva con ejecuciones "solo esperar" (tramos de hasta 5 h 50 min, sin descargar ni publicar) hasta las 08:13 del día hábil siguiente; el `schedule` queda solo de respaldo para retomarla si se cortó. Para actualizar a mano: Actions → *Actualizar datos desde SharePoint* → *Run workflow*.
Corre en `Gemco-DN/Panel-Licitaciones` con los secrets de la app de Azure del panel anterior
(`SP_TENANT_ID`, `SP_CLIENT_ID`, `SP_CLIENT_SECRET`) más `SP_FILE_URL_NUEVO`, el enlace para
compartir del Excel nuevo. `SP_FILE_URL` se conserva para el panel anterior.

Volver al panel anterior: está respaldado en la rama `respaldo-panel-anterior` y el tag
`panel-anterior-2026-12-01` de `Gemco-DN/Panel-Licitaciones`.

## Prueba local

```bash
python scripts/build_data.py "DN-PL-Licitaciones 2027-1.0.xlsx" data/data.json
python -m http.server 8000     # abrir http://localhost:8000
```
(Abrir `index.html` con doble clic no funciona: el navegador bloquea la lectura de `data.json`.)
