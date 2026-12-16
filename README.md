# Panel de Licitaciones GEMCO

Panel web estático (GitHub Pages) que muestra el estado de las licitaciones gestionadas en **Falcon**.

```
Falcon (API) ─► GitHub Actions cada 2 h ─► data/data.json ─► index.html (GitHub Pages)
                     build_data.py                            datos cada 5 min; página nueva en ≤2 min
```

## Archivos

| Archivo | Qué hace |
|---|---|
| `index.html` | El panel. Vista **Seguimiento** (TV, rota pantallas) y vista **Análisis** (`?vista=analisis`). |
| `data/data.json` | Datos que lee el panel. Lo genera el script; no se edita a mano. |
| `scripts/build_data.py` | Descarga las licitaciones de Falcon y escribe `data.json`. |
| `scripts/falcon.py` | Cliente de la API de Falcon (inicio de sesión, búsqueda, detalle, límite de consultas). |
| `scripts/explorar_falcon.py` | Inventario de lo que entrega la API, para revisar a mano. |
| `scripts/generar_demo.py` | Genera `data/demo.json`, los datos ficticios de `?demo=1`. |
| `.github/workflows/actualizar-datos.yml` | Actualización automática. |

## De dónde sale cada dato

| Panel | Falcon |
|---|---|
| Línea de negocio | Etiqueta de la licitación |
| Estado Confirmada / Sin confirmar | Situación de la última actividad |
| Gestionada en MP (gráfico de estado) | Actividad "Oferta gestionada en Mercado Público" en el historial |
| Descartada y su motivo | Licitación eliminada y motivo de eliminación (sin "Error asignación") |
| Columna **Estado** (En proceso, Cotizada…) | Condición |
| Cliente | Organismo comprador |
| Vendedor | Vendedores asignados |
| Adjudicación | Resultado de GEMCO: Adjudicada o No Adjudicada ("No Participada" no se cuenta) |

La API no entrega el motivo de no adjudicación, así que ese gráfico los muestra "Sin motivo".

**Para que una licitación se vea bien en el panel, en Falcon debe tener etiqueta de línea de negocio y
vendedor.** Las que no tienen etiqueta aparecen en el registro de la actualización ("sin etiqueta de línea
de negocio").

Qué licitaciones entran: las incorporadas a Falcon desde `DESDE` (01-12-2026) y las anteriores que ese día
seguían vigentes, es decir, que se cerraron o eliminaron después. Los nombres de las líneas están en `LINEAS`, en `build_data.py`.

Para respetar el límite de 12 consultas por minuto, el detalle se pide una vez por licitación y de nuevo solo
si cambió en Falcon, si está abierta y le falta la etiqueta o el foro, o si se adjudicó y falta el resultado.

Reglas del panel: **Confirmadas** = estado "Confirmada" con cierre en ≤20 días; **Por confirmar** =
"Sin confirmar" con cierre futuro; **Cierran en ≤2 días** = no descartadas que cierran hoy, mañana o pasado
(el indicador dice cuántas faltan por cotizar). Los parámetros están en `CFG` al inicio del `<script>` de
`index.html`.

## Actualización automática

El workflow corre cada 2 horas, a las 08:13, 10:13 ... 20:13 (lun-vie, hora Chile). Todo corre en GitHub (no
depende de ningún PC): cada ejecución espera al siguiente horario y lanza la próxima (job `siguiente`), porque
el `schedule` de GitHub se atrasa o se salta; de noche y fin de semana la cadena sigue viva con ejecuciones
"solo esperar". El `schedule` queda solo de respaldo para retomarla si se cortó.

Para actualizar a mano: Actions → *Actualizar datos desde Falcon* → *Run workflow*.

Secrets necesarios: `FALCON_EMAIL`, `FALCON_PASSWORD` y `FALCON_TENANT` (la "Empresa" del login).

**Si Falcon no responde** (3 intentos), la ejecución termina con error y no publica nada: el panel mantiene los
últimos datos y la hora de esa publicación. La siguiente ejecución lo vuelve a intentar.

## Versiones anteriores

Hasta el 15-12-2026 el panel combinaba Falcon con un Excel de SharePoint. El último commit con el Excel es
`85f3ff3`. El panel anterior está en la rama `respaldo-panel-anterior` y el tag `panel-anterior-2026-12-01`.

## Pruebas manuales

Preguntan las credenciales si no están definidas:

```bash
python scripts/build_data.py prueba.json                 # genera los datos sin tocar data/data.json
python scripts/falcon.py 948354-182-LP26                 # Condición de una licitación
python scripts/falcon.py --revisar 948354-182-LP26       # ¿llegan etiquetas y fecha del foro?
python scripts/explorar_falcon.py                        # inventario en falcon_comparacion/ (no se publica)
```

`index.html` necesita un servidor web (`python -m http.server 8000`): con doble clic, el navegador bloquea la
lectura de `data.json`.
