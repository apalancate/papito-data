#!/usr/bin/env python3
"""Descarga reportes XLS de la SBS (Perú) y genera data/sbs_financials.json.

Fuente oficial (portal): https://www.sbs.gob.pe/estadisticas-y-publicaciones/estadisticas-
Archivos estadísticos (mensual): https://intranet2.sbs.gob.pe/estadistica/financiera/{AÑO}/{Mes}/

Extrae la fila "RESULTADO NETO DEL EJERCICIO" (utilidad neta, en miles de S/)
de los Estados de Ganancias y Pérdidas por sistema:
  - Banca Múltiple        -> B-2201  (hoja "2")
  - Empresas Financieras  -> B-3101  (hoja "2")
  - Cajas Municipales     -> C-1101  (hoja "gyp_cm")
  - Cajas Rurales         -> C-2101  (hoja "gyp_cr")

No inventa cifras: todo valor proviene del XLS oficial indicado en source_url.
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import math
import re
import sys
import urllib.request
from pathlib import Path

from python_calamine import CalamineWorkbook

BASE_URL = "https://intranet2.sbs.gob.pe/estadistica/financiera"
PORTAL_URL = "https://www.sbs.gob.pe/estadisticas-y-publicaciones/estadisticas-"

MONTHS = {
    1: ("Enero", "en"),
    2: ("Febrero", "fe"),
    3: ("Marzo", "ma"),
    4: ("Abril", "ab"),
    5: ("Mayo", "my"),
    6: ("Junio", "jn"),
    7: ("Julio", "jl"),
    8: ("Agosto", "ag"),
    9: ("Setiembre", "se"),  # SBS usa "Setiembre" en las URLs observadas
    10: ("Octubre", "oc"),
    11: ("Noviembre", "no"),
    12: ("Diciembre", "di"),
}

# Definición por sistema. "pnl_sheet": nombre de hoja con el Estado de Ganancias y Pérdidas.
SYSTEMS = {
    "banca_multiple": {
        "label": "Banca Múltiple",
        "resultado_neto": {
            "report_code": "B-2201",
            "pnl_sheet": "2",
            "label": "Estado de Ganancias y Pérdidas por Empresa Bancaria",
        },
        "indicadores": {
            "report_code": "B-2401",
            "label": "Indicadores Financieros por Empresa Bancaria",
            "source": "SBS (por implementar extracción detallada)",
        },
    },
    "empresas_financieras": {
        "label": "Empresas Financieras",
        "resultado_neto": {
            "report_code": "B-3101",
            "pnl_sheet": "2",
            "label": "Estado de Ganancias y Pérdidas por Empresa Financiera",
        },
        "indicadores": {
            "report_code": "B-3301",
            "label": "Indicadores Financieros por Empresa Financiera",
            "source": "SBS (por implementar extracción detallada)",
        },
    },
    "cajas_municipales": {
        "label": "Cajas Municipales",
        "resultado_neto": {
            "report_code": "C-1101",
            "pnl_sheet": "gyp_cm",
            "label": "Estado de Ganancias y Pérdidas por Caja Municipal",
        },
        "indicadores": {
            "report_code": "C-1301",
            "label": "Indicadores Financieros por Caja Municipal",
            "source": "SBS (por implementar extracción detallada)",
        },
    },
    "cajas_rurales": {
        "label": "Cajas Rurales",
        "resultado_neto": {
            "report_code": "C-2101",
            "pnl_sheet": "gyp_cr",
            "label": "Estado de Ganancias y Pérdidas por Caja Rural de Ahorro y Crédito",
        },
        "indicadores": {
            "report_code": "C-2301",
            "label": "Indicadores Financieros por Caja Rural de Ahorro y Crédito",
            "source": "SBS (por implementar extracción detallada)",
        },
    },
}

RESULT_ROW = "RESULTADO NETO DEL EJERCICIO"
SKIP_NAME_SUBSTRINGS = ["TOTAL"]  # filas agregadas, no entidad individual


def month_folder(year: int, month: int) -> str:
    name, _ = MONTHS[month]
    # Para setiembre, la SBS históricamente ha usado "Setiembre"; mantenemos el nombre observado.
    return name


def month_abbr(month: int) -> str:
    return MONTHS[month][1]


def report_filename(report_code: str, year: int, month: int) -> str:
    return f"{report_code}-{month_abbr(month)}{year}.XLS"


def report_url(report_code: str, year: int, month: int) -> str:
    return f"{BASE_URL}/{year}/{month_folder(year, month)}/{report_filename(report_code, year, month)}"


def download(url: str, dest: Path) -> Path:
    dest.parent.mkdir(parents=True, exist_ok=True)
    req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"})
    with urllib.request.urlopen(req, timeout=60) as resp:  # noqa: S310 (URL oficial conocida)
        data = resp.read()
    dest.write_bytes(data)
    return dest


def _norm_text(value) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def _is_number(value) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value)


def parse_resultado_neto(xls_path: Path, sheet_name: str) -> list[dict]:
    """Extrae entidades y su resultado neto (MN/ME/TOTAL) de la hoja de GyP."""
    wb = CalamineWorkbook.from_path(str(xls_path))
    names = wb.sheet_names
    if sheet_name not in names:
        raise ValueError(f"Hoja '{sheet_name}' no existe en {xls_path.name}. Hojas: {names}")
    ws = wb.get_sheet_by_name(sheet_name)
    rows = ws.to_python(skip_empty_area=False)

    # Ubicar fila de encabezado de entidades (la que contiene 'MN' como subheader)
    name_row_idx = None
    sub_row_idx = None
    for i, row in enumerate(rows[:20]):
        cells = [_norm_text(c) for c in row[:80]]
        if "MN" in cells and "ME" in cells and "TOTAL" in cells:
            sub_row_idx = i
            name_row_idx = i - 1
            break
    if sub_row_idx is None or name_row_idx is None:
        raise ValueError(f"No se encontró fila de encabezados MN/ME/TOTAL en {xls_path.name}:{sheet_name}")

    # Ubicar fila RESULTADO NETO DEL EJERCICIO
    result_idx = None
    for i, row in enumerate(rows):
        if not row:
            continue
        if _norm_text(row[0]) == RESULT_ROW:
            result_idx = i
            break
    if result_idx is None:
        raise ValueError(f"No se encontró fila '{RESULT_ROW}' en {xls_path.name}:{sheet_name}")

    name_row = rows[name_row_idx]
    sub_row = rows[sub_row_idx]
    result_row = rows[result_idx]

    # Mapear bloques: nombre de entidad aparece en la columna MN (o cerca) y se repite el patrón MN/ME/TOTAL
    items: list[dict] = []
    col = 0
    max_col = max(len(name_row), len(sub_row), len(result_row))
    while col < max_col:
        sub = _norm_text(sub_row[col]) if col < len(sub_row) else ""
        name = _norm_text(name_row[col]) if col < len(name_row) else ""
        if sub == "MN":
            # nombre puede estar en misma col o en la col del bloque (a veces desplazado)
            entity = name
            if not entity:
                # buscar hacia atrás en la misma fila de nombres dentro del bloque
                for k in range(col, max(-1, col - 4), -1):
                    candidate = _norm_text(name_row[k]) if k < len(name_row) else ""
                    if candidate and candidate.upper() not in {"MN", "ME", "TOTAL", "ACTIVO"}:
                        entity = candidate
                        break
            mn = result_row[col] if col < len(result_row) else None
            me = result_row[col + 1] if col + 1 < len(result_row) else None
            total = result_row[col + 2] if col + 2 < len(result_row) else None

            def to_num(v):
                if _is_number(v):
                    # redondeo suave para flotantes binarios del XLS; la fuente real es el XLS.
                    return round(float(v), 6)
                s = _norm_text(v)
                if not s or s == "-":
                    return None
                # formato "1 234" o "( 1 234)" o "1,234"
                s2 = s.replace(" ", "").replace(",", "")
                s2 = s2.replace("(", "-").replace(")", "")
                try:
                    return round(float(s2), 6)
                except ValueError:
                    return s  # conservar como texto si no es numérico (no inventar)

            if entity and not any(tag.lower() in entity.lower() for tag in SKIP_NAME_SUBSTRINGS):
                items.append(
                    {
                        "entidad": entity,
                        "mn_miles_s": to_num(mn),
                        "me_miles_s": to_num(me),
                        "total_miles_s": to_num(total),
                    }
                )
            col += 3
            continue
        col += 1

    if not items:
        raise ValueError(f"No se extrajeron entidades de {xls_path.name}:{sheet_name}")
    return items


def build_dataset(year: int, month: int, cache_dir: Path) -> dict:
    systems_out = {}
    for key, sysdef in SYSTEMS.items():
        reports_out = {}
        for report_key in ("resultado_neto",):  # indicadores: estructura preparada, extracción futura
            rdef = sysdef[report_key]
            code = rdef["report_code"]
            url = report_url(code, year, month)
            filename = report_filename(code, year, month)
            local = cache_dir / filename
            print(f"Descargando {url}")
            download(url, local)
            items = parse_resultado_neto(local, rdef["pnl_sheet"])
            reports_out[report_key] = {
                "label": rdef["label"],
                "report_code": code,
                "sheet": rdef["pnl_sheet"],
                "row": RESULT_ROW,
                "source_url": url,
                "items": items,
            }
        # indicador: declarar fuente (sin extraer aún) para soportar incorporación futura
        ind = sysdef["indicadores"]
        reports_out["indicadores"] = {
            "label": ind["label"],
            "report_code": ind["report_code"],
            "source_url": report_url(ind["report_code"], year, month),
            "status": "pendiente_extraccion",
            "items": [],
            "note": "Estructura reservada para ROE/ROA/morosidad/calidad etc. Extraer desde el XLS fuente.",
        }
        systems_out[key] = {"label": sysdef["label"], "reports": reports_out}

    return {
        "schema_version": 1,
        "generated_at_utc": dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat(),
        "source": {
            "provider": "Superintendencia de Banca, Seguros y AFP (SBS Perú)",
            "portal_url": PORTAL_URL,
            "files_base_url": f"{BASE_URL}/{year}/{month_folder(year, month)}/",
            "terms_note": "Datos públicos SBS. Verificar términos de uso en el portal SBS antes de redistribución masiva.",
        },
        "cutoff": {
            "year": year,
            "month": month,
            "month_name": month_folder(year, month),
            "label": f"{month_folder(year, month)} {year}",
        },
        "currency": "PEN",
        "unit": "miles_de_soles",
        "systems": systems_out,
    }


def detect_latest_year_month(today: dt.date | None = None) -> tuple[int, int]:
    """Heurística: prueba desde el mes anterior hacia atrás hasta encontrar C-1101."""
    today = today or dt.date.today()
    # empezar en mes anterior al actual
    y, m = today.year, today.month
    # retroceder hasta 18 meses
    for _ in range(18):
        m -= 1
        if m == 0:
            m = 12
            y -= 1
        url = report_url("C-1101", y, m)
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0"}, method="HEAD")
            with urllib.request.urlopen(req, timeout=20):  # noqa: S310
                return y, m
        except Exception:
            continue
    raise RuntimeError("No se pudo detectar un corte disponible en SBS (probados 18 meses hacia atrás).")


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(description="Genera JSON de utilidades SBS")
    parser.add_argument("--year", type=int, help="Año del corte (ej. 2026)")
    parser.add_argument("--month", type=int, help="Mes del corte 1-12 (ej. 10)")
    parser.add_argument("--latest", action="store_true", help="Detectar último corte disponible")
    parser.add_argument(
        "--output",
        default=str(Path(__file__).resolve().parents[1] / "data" / "sbs_financials.json"),
        help="Ruta de salida del JSON",
    )
    parser.add_argument(
        "--cache-dir",
        default=str(Path(__file__).resolve().parents[1] / ".cache-xls"),
        help="Directorio temporal para XLS descargados",
    )
    args = parser.parse_args(argv)

    if args.latest:
        year, month = detect_latest_year_month()
        print(f"Corte detectado: {year}-{month:02d}")
    elif args.year and args.month:
        year, month = args.year, args.month
    else:
        parser.error("Indica --year y --month, o usa --latest")

    if month not in MONTHS:
        parser.error("month debe estar entre 1 y 12")

    cache_dir = Path(args.cache_dir)
    data = build_dataset(year, month, cache_dir)
    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"OK -> {out}")
    # resumen
    for k, v in data["systems"].items():
        n = len(v["reports"]["resultado_neto"]["items"])
        print(f"  {k}: {n} entidades")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
