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
            "sheet": "3",
            "label": "Indicadores Financieros por Empresa Bancaria",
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
            "sheet": "3",
            "label": "Indicadores Financieros por Empresa Financiera",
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
            "sheet": "Indic-CM",
            "label": "Indicadores Financieros por Caja Municipal",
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
            "sheet": "Indic-CR",
            "label": "Indicadores Financieros por Caja Rural de Ahorro y Crédito",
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


def _to_num(v):
    """Convierte valor de celda a número (o None/texto si no aplica). No inventa valores."""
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


def _slugify(text: str) -> str:
    # Normaliza a ascii simple para key estable
    import unicodedata

    t = unicodedata.normalize("NFKD", text)
    t = t.encode("ascii", "ignore").decode("ascii")
    t = t.lower()
    t = re.sub(r"[^a-z0-9]+", "_", t).strip("_")
    return t[:120] or "indicador"


def _norm_label(label: str) -> str:
    """Normaliza label para matching de reglas (sin acentos, minusculas, espacios compactos)."""
    import unicodedata

    t = unicodedata.normalize("NFKD", label)
    t = t.encode("ascii", "ignore").decode("ascii").lower()
    t = t.replace("º", "o").replace("°", "o")
    t = re.sub(r"\s+", " ", t).strip()
    return t


# Reglas de key canónica (orden importa: más específico primero).
# El key se mantiene estable entre sistemas para el mismo concepto, aunque el label SBS varíe.
_CANONICAL_KEY_RULES: list[tuple[str, str]] = [
    # Solvencia
    (r"ratio de capital global", "solvencia_ratio_capital_global"),
    (r"pasivo total\s*/\s*capital social y reservas", "solvencia_pasivo_total_sobre_patrimonio"),
    # Calidad de activos
    (r"creditos atrasados con mas de 90 dias de atraso\s*/\s*creditos directos", "calidad_mora_90d_sobre_directos"),
    (r"creditos atrasados mn \(criterio sbs\)\**\s*/\s*creditos directos mn", "calidad_mora_sbs_mn_sobre_directos_mn"),
    (r"creditos atrasados me \(criterio sbs\)\**\s*/\s*creditos directos me", "calidad_mora_sbs_me_sobre_directos_me"),
    (r"creditos atrasados \(criterio sbs\)\**\s*/\s*creditos directos$", "calidad_mora_sbs_sobre_directos"),
    (r"creditos refinanciados y reestructurados\s*/\s*creditos directos", "calidad_refinanciados_reestructurados_sobre_directos"),
    (r"provisiones\s*/\s*creditos atrasados", "calidad_cobertura_provisiones_sobre_atrasados"),
    (r"cartera de alto riesgo\s*/\s*creditos directos", "calidad_cartera_alto_riesgo_sobre_directos"),
    (r"cartera atrasada ajustada", "calidad_cartera_atrasada_ajustada"),
    (r"cartera de alto riesgo ajustada", "calidad_cartera_alto_riesgo_ajustada"),
    # Eficiencia / gestión
    (r"gastos de administracion anualizad.*creditos directos e indirectos promedio", "eficiencia_gastos_administracion_sobre_creditos_directos_indirectos"),
    (r"gastos de administracion anualizad.*activo productivo promedio", "eficiencia_gastos_administracion_sobre_activo_productivo"),
    (r"gastos de operacion.*margen financiero total", "eficiencia_gastos_operacion_sobre_margen_financiero"),
    (r"ingresos financieros anualizad.*activo productivo promedio", "eficiencia_ingresos_financieros_sobre_activo_productivo"),
    (r"ingresos financieros\s*/\s*ingresos totales", "eficiencia_ingresos_financieros_sobre_ingresos_totales"),
    (r"creditos directos\s*/\s*personal", "eficiencia_creditos_directos_por_personal_miles_s"),
    (r"creditos directos\s*/\s*empleados", "eficiencia_creditos_directos_por_empleado_miles_s"),
    (r"creditos directos\s*/\s*n(umero|o)\s*de oficinas", "eficiencia_creditos_directos_por_oficina_miles_s"),
    (r"depositos\s*/\s*n(umero|o)\s*de oficinas", "eficiencia_depositos_por_oficina_miles_s"),
    (r"depositos\s*/\s*creditos directos", "eficiencia_depositos_sobre_creditos_directos"),
    # Rentabilidad
    (r"utilidad.*patrimonio promedio", "rentabilidad_roe"),
    (r"utilidad.*activo promedio", "rentabilidad_roa"),
    # Liquidez
    (r"ratio de liquidez.*m\.?\s*n\.?", "liquidez_ratio_mn"),
    (r"ratio de liquidez.*m\.?\s*e\.?", "liquidez_ratio_me"),
    (r"caja y bancos\s*mn\s*/\s*obligaciones a la vista\s*mn", "liquidez_caja_bancos_mn_sobre_obligaciones_vista_mn"),
    (r"caja y bancos.*me\s*/\s*obligaciones a la vista\s*me", "liquidez_caja_bancos_me_sobre_obligaciones_vista_me"),
    (r"adeudos\s*/\s*pasivo total", "liquidez_adeudos_sobre_pasivo_total"),
    # Tipo de cambio / posición
    (r"posicion global en m\.?\s*e\.?.*patrimonio efectivo", "tipo_cambio_posicion_global_me_sobre_patrimonio_efectivo"),
]


def canonical_indicator_key(label: str) -> str:
    """Devuelve key canónica estable entre sistemas para un indicador SBS.

    - Mantiene un key fijo para conceptos equivalentes aunque el label varíe
      (fechas, redacción, "Nº"/"No", "sobre"/"/", etc.).
    - Fallback: slug del label sin fechas.
    """
    norm = _norm_label(label)
    # quitar fechas tipo "(al 31/08/2026)" para matching y fallback
    norm_no_date = re.sub(r"\(al\s+\d{1,2}/\d{1,2}/\d{4}\)", "", norm).strip()
    norm_no_date = re.sub(r"\s+", " ", norm_no_date)

    for pattern, key in _CANONICAL_KEY_RULES:
        if re.search(pattern, norm_no_date):
            return key

    # Fallback: slug sin fecha
    cleaned = re.sub(r"\(al\s+\d{1,2}/\d{1,2}/\d{4}\)", "", label, flags=re.IGNORECASE).strip()
    return _slugify(cleaned)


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
        cells = [_norm_text(c) for c in row[:120]]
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

            if entity and not any(tag.lower() in entity.lower() for tag in SKIP_NAME_SUBSTRINGS):
                items.append(
                    {
                        "entidad": entity,
                        "mn_miles_s": _to_num(mn),
                        "me_miles_s": _to_num(me),
                        "total_miles_s": _to_num(total),
                    }
                )
            col += 3
            continue
        col += 1

    if not items:
        raise ValueError(f"No se extrajeron entidades de {xls_path.name}:{sheet_name}")
    return items


def parse_indicadores(xls_path: Path, sheet_name: str) -> list[dict]:
    """Extrae TODOS los indicadores de una hoja de indicadores SBS.

    Devuelve un catalogo: [{key,label,group,items:[{entidad,valor,es_total}]}].
    Soporta layouts con entidades en columnas (una o varias bandas horizontales).
    """
    wb = CalamineWorkbook.from_path(str(xls_path))
    names = wb.sheet_names
    if sheet_name not in names:
        raise ValueError(f"Hoja '{sheet_name}' no existe en {xls_path.name}. Hojas: {names}")
    ws = wb.get_sheet_by_name(sheet_name)
    rows = ws.to_python(skip_empty_area=False)
    if not rows:
        return []

    max_col = max((len(r) for r in rows), default=0)

    # 1) Detectar fila(s) de nombres de entidad: filas con >=3 textos no numéricos (excl. cabeceras)
    header_rows: list[int] = []
    for i, row in enumerate(rows[:30]):
        text_count = 0
        for c in row[1:]:
            s = _norm_text(c)
            if s and not _is_number(c):
                # descartar etiquetas de cabecera típicas
                if s.lower() in {"( en porcentaje )", "en porcentaje"}:
                    continue
                text_count += 1
        if text_count >= 3:
            header_rows.append(i)
    # dedup por cercanía (quedarse con la primera de un bloque cercano)
    filtered_headers: list[int] = []
    for i in header_rows:
        if not filtered_headers or i - filtered_headers[-1] > 2:
            filtered_headers.append(i)
    header_rows = filtered_headers

    # 2) Construir mapa col -> entidad
    col_entity: dict[int, str] = {}
    for hr in header_rows:
        for c in range(1, max_col):
            name = _norm_text(rows[hr][c]) if c < len(rows[hr]) else ""
            if not name:
                continue
            if name.lower() in {"( en porcentaje )", "en porcentaje"}:
                continue
            col_entity[c] = name

    # Si no se detectó por el método anterior, fallback: usar fila con más celdas de texto en zona superior
    if not col_entity:
        best_i, best_n = 0, 0
        for i in range(min(20, len(rows))):
            n = sum(1 for c in rows[i][1:] if _norm_text(c) and not _is_number(c))
            if n > best_n:
                best_i, best_n = i, n
        for c in range(1, max_col):
            name = _norm_text(rows[best_i][c]) if c < len(rows[best_i]) else ""
            if name:
                col_entity[c] = name
        header_rows = [best_i]

    entity_cols = sorted(col_entity.keys())
    if not entity_cols:
        raise ValueError(f"No se detectaron entidades en {xls_path.name}:{sheet_name}")

    # 3) Recorrer filas: grupo (sección) vs indicador
    data_start = max(header_rows) + 1 if header_rows else 0
    group = None
    catalog: list[dict] = []
    seen_keys: dict[str, int] = {}

    for row in rows[data_start:]:
        if not row:
            continue
        label = _norm_text(row[0])
        if not label:
            continue
        # saltar notas/pies
        if label.startswith("*") or label.lower().startswith("nota") or label.lower().startswith("1/") or label.lower().startswith("2/"):
            continue
        # recoger valores numéricos en columnas de entidad
        values: list[tuple[int, object]] = []
        for c in entity_cols:
            v = row[c] if c < len(row) else None
            if v is None:
                continue
            if _is_number(v):
                values.append((c, v))
            else:
                sv = _norm_text(v)
                if sv and sv not in {"-", "..."}:
                    # podría ser número en texto
                    num = _to_num(v)
                    if isinstance(num, (int, float)):
                        values.append((c, num))
        if not values:
            # fila de grupo/sección (ej. "SOLVENCIA") si es corta y sin números
            # evitar confundir con indicadores que no tienen datos
            if len(label) <= 60 and not any(ch.isdigit() for ch in label[:3]):
                group = label
            continue

        key = canonical_indicator_key(label)
        seen_keys[key] = seen_keys.get(key, 0) + 1
        if seen_keys[key] > 1:
            key = f"{key}_{seen_keys[key]}"

        items = []
        for c, v in values:
            ent = col_entity.get(c, f"col_{c}")
            es_total = "total" in ent.lower()
            num = _to_num(v)
            items.append({"entidad": ent, "valor": num, "es_total": es_total})

        catalog.append(
            {
                "key": key,
                "label": label,
                "group": group,
                "items": items,
            }
        )

    return catalog


def load_previous(output_path: Path) -> dict | None:
    if not output_path.exists():
        return None
    try:
        return json.loads(output_path.read_text(encoding="utf-8"))
    except Exception:
        return None


def get_previous_report(previous: dict | None, system_key: str, report_key: str) -> dict | None:
    if not previous:
        return None
    try:
        return previous["systems"][system_key]["reports"][report_key]
    except Exception:
        return None


def build_dataset(year: int, month: int, cache_dir: Path, previous: dict | None = None) -> dict:
    systems_out = {}
    for key, sysdef in SYSTEMS.items():
        reports_out = {}

        # Resultado neto (Estado de Ganancias y Pérdidas)
        rdef = sysdef["resultado_neto"]
        code = rdef["report_code"]
        url = report_url(code, year, month)
        filename = report_filename(code, year, month)
        local = cache_dir / filename
        try:
            print(f"Descargando {url}")
            download(url, local)
            items = parse_resultado_neto(local, rdef["pnl_sheet"])
            reports_out["resultado_neto"] = {
                "label": rdef["label"],
                "report_code": code,
                "sheet": rdef["pnl_sheet"],
                "row": RESULT_ROW,
                "source_url": url,
                "items": items,
            }
        except Exception as e:
            prev = get_previous_report(previous, key, "resultado_neto")
            if not prev:
                raise
            carried = dict(prev)
            carried["carried_over"] = True
            carried["carried_over_from_cutoff"] = (previous or {}).get("cutoff")
            carried["missing_source_url"] = url
            carried["missing_reason"] = str(e)
            reports_out["resultado_neto"] = carried
            print(
                f"AVISO: no se pudo obtener {url} ({e}). "
                f"Se conserva data previa de {carried.get('source_url')}"
            )

        # Indicadores financieros (todos los indicadores de la hoja)
        ind = sysdef["indicadores"]
        ind_code = ind["report_code"]
        ind_url = report_url(ind_code, year, month)
        ind_filename = report_filename(ind_code, year, month)
        ind_local = cache_dir / ind_filename
        try:
            print(f"Descargando {ind_url}")
            download(ind_url, ind_local)
            catalog = parse_indicadores(ind_local, ind["sheet"])
            reports_out["indicadores"] = {
                "label": ind["label"],
                "report_code": ind_code,
                "sheet": ind["sheet"],
                "source_url": ind_url,
                "catalog": catalog,
            }
        except Exception as e:
            prev = get_previous_report(previous, key, "indicadores")
            if not prev:
                raise
            carried = dict(prev)
            carried["carried_over"] = True
            carried["carried_over_from_cutoff"] = (previous or {}).get("cutoff")
            carried["missing_source_url"] = ind_url
            carried["missing_reason"] = str(e)
            reports_out["indicadores"] = carried
            print(
                f"AVISO: no se pudo obtener {ind_url} ({e}). "
                f"Se conserva data previa de {carried.get('source_url')}"
            )

        systems_out[key] = {"label": sysdef["label"], "reports": reports_out}

    return {
        "schema_version": 2,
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
    out = Path(args.output)
    previous = load_previous(out)
    data = build_dataset(year, month, cache_dir, previous)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"OK -> {out}")
    # resumen
    for k, v in data["systems"].items():
        n = len(v["reports"]["resultado_neto"]["items"])
        ni = len(v["reports"]["indicadores"].get("catalog", []))
        carried = []
        for rk, rv in v["reports"].items():
            if rv.get("carried_over"):
                carried.append(rk)
        suffix = f" (carry-over: {', '.join(carried)})" if carried else ""
        print(f"  {k}: {n} entidades, {ni} indicadores{suffix}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
