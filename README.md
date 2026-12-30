# papito-data

Datos públicos de la SBS (Perú) para consumo de la app **Apalancate** (y uso propio), en formato JSON.

## Qué contiene

`data/sbs_data_salud.json` con datos extraídos de los reportes oficiales publicados por la SBS (Perú).

### 1) Resultado neto (utilidad/pérdida) — Estado de Ganancias y Pérdidas

| Sistema | Código reporte | Hoja | Ejemplo (oct-2026) |
|---|---|---:|---|
| Banca Múltiple | `B-2201` | `2` | <https://intranet2.sbs.gob.pe/estadistica/financiera/2026/Octubre/B-2201-oc2026.XLS> |
| Empresas Financieras | `B-3101` | `2` | <https://intranet2.sbs.gob.pe/estadistica/financiera/2026/Octubre/B-3101-oc2026.XLS> |
| Cajas Municipales | `C-1101` | `gyp_cm` | <https://intranet2.sbs.gob.pe/estadistica/financiera/2026/Octubre/C-1101-oc2026.XLS> |
| Cajas Rurales | `C-2101` | `gyp_cr` | <https://intranet2.sbs.gob.pe/estadistica/financiera/2026/Octubre/C-2101-oc2026.XLS> |

- Campo extraído: fila **`RESULTADO NETO DEL EJERCICIO`** (MN / ME / TOTAL).
- Unidad: **miles de S/** (según el propio reporte SBS).

### 2) Indicadores financieros (todos los indicadores del reporte)

| Sistema | Código reporte | Hoja | Ejemplo (oct-2026) |
|---|---|---:|---|
| Banca Múltiple | `B-2401` | `3` | <https://intranet2.sbs.gob.pe/estadistica/financiera/2026/Octubre/B-2401-oc2026.XLS> |
| Empresas Financieras | `B-3301` | `3` | <https://intranet2.sbs.gob.pe/estadistica/financiera/2026/Octubre/B-3301-oc2026.XLS> |
| Cajas Municipales | `C-1301` | `Indic-CM` | <https://intranet2.sbs.gob.pe/estadistica/financiera/2026/Octubre/C-1301-oc2026.XLS> |
| Cajas Rurales | `C-2301` | `Indic-CR` | <https://intranet2.sbs.gob.pe/estadistica/financiera/2026/Octubre/C-2301-oc2026.XLS> |

- Se extraen **todos** los indicadores presentes en la hoja (ROE, ROA, morosidad, calidad, solvencia, liquidez, eficiencia, etc., según lo publicado por SBS).
- Cada indicador queda como una serie por entidad para que la app elija cuál graficar.

Cada reporte en el JSON incluye su `source_url` exacto.

Fuentes oficiales:
- Portal SBS: <https://www.sbs.gob.pe/estadisticas-y-publicaciones/estadisticas->
- Archivos estadísticos: `https://intranet2.sbs.gob.pe/estadistica/financiera/{AÑO}/{Mes}/{CODIGO}-{mm}{aaaa}.XLS`

> Nota: los datos son públicos de la SBS. Verifica los términos de uso en el portal de la SBS antes de redistribución masiva.

## Estructura del JSON

- `schema_version`: versión del esquema (`2`).
- `source`: proveedor y URLs base.
- `cutoff`: año/mes/corte.
- `unit` / `currency`: unidad y moneda.
- `systems.<sistema>.reports.resultado_neto.items[]`: `{ entidad, mn_miles_s, me_miles_s, total_miles_s }`.
- `systems.<sistema>.reports.indicadores.catalog[]`: lista de indicadores, cada uno:
  - `key`: identificador **canónico/estable entre sistemas** para el mismo concepto (normalizado; no depende de la fecha del reporte ni de pequeñas variaciones de redacción). Ejemplos: `solvencia_ratio_capital_global`, `calidad_mora_sbs_sobre_directos`, `rentabilidad_roa`, `liquidez_ratio_mn`, `rentabilidad_roe`.
  - `label`: nombre del indicador **tal como aparece** en el reporte SBS (fuente de verdad para mostrar al usuario).
  - `group`: grupo/sección (ej. `SOLVENCIA`, `CALIDAD DE ACTIVOS`, `RENTABILIDAD`, etc., cuando existe).
  - `items[]`: `{ entidad, valor, es_total }` (`valor` numérico según el reporte; `es_total` marca filas agregadas tipo "TOTAL ...").
- Campos opcionales (carry-over) a nivel de reporte (`systems.<sistema>.reports.resultado_neto` / `systems.<sistema>.reports.indicadores`), cuando un XLS oficial no estuvo disponible en el corte (faltante, error de descarga o parseo) y existía data previa: `carried_over: true`, `carried_over_from_cutoff` (`year`, `month`, `label`), `missing_source_url`, `missing_reason`. En ese caso `source_url` se mantiene como la URL del dato conservado (no se inventan cifras). Si no existe data previa para ese reporte, el script falla.

## Actualizar datos

Requiere Python 3.10+.

```bash
pip install -r requirements.txt
# Corte explícito (ej. Octubre 2026 = mes 10)
python scripts/sbs_update_salud.py --year 2026 --month 10

# O detectar el último corte disponible (prueba meses hacia atrás)
python scripts/sbs_update_salud.py --latest
```

El script descarga los XLS oficiales de la SBS, extrae los valores y reescribe `data/sbs_data_salud.json`.

Si un reporte esperado no está disponible en la SBS para el corte (por ejemplo, el XLS responde 404 o falla su parseo) y existe un `data/sbs_data_salud.json` previo, el script conserva el último dato disponible de ese reporte y lo marca con `carried_over=true` (sin inventar cifras). Si no hay dato previo para ese reporte, el script se detiene con error.

## Actualización automática (GitHub Actions)

El workflow `.github/workflows/sbs_workflow_salud.yml` permite:
- Ejecución manual (**Actions → Update SBS Salud Financiera → Run workflow**) con `year`/`month` opcionales.
- Ejecución programada (cron mensual) que intenta detectar el último corte con `--latest`.

Si hay cambios, el workflow hace commit de `data/sbs_data_salud.json`.

## Uso desde la app

La app puede leer el JSON crudo (raw) desde GitHub:
`https://raw.githubusercontent.com/<OWNER>/papito-data/main/data/sbs_data_salud.json`

(Reemplaza `<OWNER>` por tu usuario/organización de GitHub.)
