# papito-data

Datos públicos de la SBS (Perú) para consumo de la app **Apalancate** (y uso propio), en formato JSON.

## Qué contiene

`data/sbs_financials.json` con el resultado neto (utilidad/pérdida) por entidad financiera, extraído de los **Estados de Ganancias y Pérdidas** publicados por la SBS:

| Sistema | Código reporte | Hoja | URL base (corte ejemplo oct-2026) |
|---|---|---:|---|
| Banca Múltiple | `B-2201` | `2` | <https://intranet2.sbs.gob.pe/estadistica/financiera/2026/Octubre/B-2201-oc2026.XLS> |
| Empresas Financieras | `B-3101` | `2` | <https://intranet2.sbs.gob.pe/estadistica/financiera/2026/Octubre/B-3101-oc2026.XLS> |
| Cajas Municipales | `C-1101` | `gyp_cm` | <https://intranet2.sbs.gob.pe/estadistica/financiera/2026/Octubre/C-1101-oc2026.XLS> |
| Cajas Rurales | `C-2101` | `gyp_cr` | <https://intranet2.sbs.gob.pe/estadistica/financiera/2026/Octubre/C-2101-oc2026.XLS> |

- Campo extraído: fila **`RESULTADO NETO DEL EJERCICIO`** (MN / ME / TOTAL).
- Unidad: **miles de S/** (según el propio reporte SBS).
- Cada reporte en el JSON incluye su `source_url` exacto.

Fuentes oficiales:
- Portal SBS: <https://www.sbs.gob.pe/estadisticas-y-publicaciones/estadisticas->
- Archivos estadísticos: `https://intranet2.sbs.gob.pe/estadistica/financiera/{AÑO}/{Mes}/{CODIGO}-{mm}{aaaa}.XLS`

> Nota: los datos son públicos de la SBS. Verifica los términos de uso en el portal de la SBS antes de redistribución masiva.

## Estructura del JSON

- `schema_version`: versión del esquema.
- `source`: proveedor y URLs base.
- `cutoff`: año/mes/corte.
- `unit` / `currency`: unidad y moneda.
- `systems.<sistema>.reports.resultado_neto.items[]`: `{ entidad, mn_miles_s, me_miles_s, total_miles_s }`.
- `systems.<sistema>.reports.indicadores`: **reservado** para futuros indicadores (ROE, ROA, morosidad, calidad, etc.). Por ahora `status: "pendiente_extraccion"`. Los reportes de indicadores por sistema son: `B-2401` (banca), `B-3301` (financieras), `C-1301` (CMAC), `C-2301` (CRAC).

## Actualizar datos

Requiere Python 3.10+.

```bash
pip install -r requirements.txt
# Corte explícito (ej. Octubre 2026 = mes 10)
python scripts/update_sbs.py --year 2026 --month 10

# O detectar el último corte disponible (prueba meses hacia atrás)
python scripts/update_sbs.py --latest
```

El script descarga los XLS oficiales de la SBS, extrae los valores y reescribe `data/sbs_financials.json`.

## Actualización automática (GitHub Actions)

El workflow `.github/workflows/update-sbs-data.yml` permite:
- Ejecución manual (**Actions → Update SBS data → Run workflow**) con `year`/`month` opcionales.
- Ejecución programada (cron mensual) que intenta detectar el último corte con `--latest`.

Si hay cambios, el workflow hace commit de `data/sbs_financials.json`.

## Uso desde la app

La app puede leer el JSON crudo (raw) desde GitHub:
`https://raw.githubusercontent.com/<OWNER>/papito-data/main/data/sbs_financials.json`

(Reemplaza `<OWNER>` por tu usuario/organización de GitHub.)
