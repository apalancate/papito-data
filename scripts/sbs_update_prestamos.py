#!/usr/bin/env python3
"""Genera data/sbs_data_prestamos.json a partir de Excel exportados del portal SBS.

Fuente oficial (SBS Perú) — "Tasas Activas Anuales de las Operaciones en Moneda Nacional
Realizadas..." por tipo de crédito y por empresa (portal SAEE):
  - Banca Múltiple:        tip=B  https://www.sbs.gob.pe/app/pp/EstadisticasSAEEPortal/Paginas/TIActivaTipoCreditoEmpresa.aspx?tip=B
  - Cajas Municipales:     tip=C  https://www.sbs.gob.pe/app/pp/EstadisticasSAEEPortal/Paginas/TIActivaTipoCreditoEmpresa.aspx?tip=C
  - Empresas Financieras:  tip=F  https://www.sbs.gob.pe/app/pp/EstadisticasSAEEPortal/Paginas/TIActivaTipoCreditoEmpresa.aspx?tip=F
  - Cajas Rurales:         tip=R  https://www.sbs.gob.pe/app/pp/EstadisticasSAEEPortal/Paginas/TIActivaTipoCreditoEmpresa.aspx?tip=R
Portal tasas: https://www.sbs.gob.pe/estadisticas-y-publicaciones/estadisticas-/sistema-financiero/estadisticas-de-tasas-de-interes

Este script NO descarga de la web (el portal SBS bloquea acceso automatizado/Incapsula).
Lee los Excel (.xlsx) exportados manualmente desde el portal ("Exportar") y guardados
en la carpeta de datos.

Filtro (persona de a pie, no empresas): solo grupos CONSUMO e HIPOTECARIOS.
  - Incluye: Consumo (agregado), Tarjetas de Crédito (consumo), Préstamos Revolventes
    (consumo), Préstamos no Revolventes para automóviles, Préstamos no Revolventes para
    libre disponibilidad hasta 360 días, Préstamos no Revolventes para libre disponibilidad
    a más de 360 días, Créditos pignoraticios, Hipotecarios (agregado),
    Préstamos hipotecarios para vivienda.
  - Excluye: Corporativos, Grandes/Medianas/Pequeñas Empresas, Microempresas.

No inventa cifras: cada valor proviene del Excel exportado del portal SBS.
Los cortes se registran por sistema tal como aparecen en cada archivo (pueden diferir).
"""
from __future__ import annotations

import argparse
import datetime as dt
import json
import math
import re
import sys
import unicodedata
from pathlib import Path

from python_calamine import CalamineWorkbook

PORTAL_URL = "https://www.sbs.gob.pe/estadisticas-y-publicaciones/estadisticas-/sistema-financiero/estadisticas-de-tasas-de-interes"
BASE_TIP_URL = "https://www.sbs.gob.pe/app/pp/EstadisticasSAEEPortal/Paginas/TIActivaTipoCreditoEmpresa.aspx?tip={tip}"

# Configuración por sistema. "file_glob" localiza el Excel exportado en la carpeta de datos.
SYSTEMS = {
    "banca_multiple": {
        "label": "Banca Múltiple",
        "tip": "B",
        "file_glob": "B_TIActivaTipoCreditoEmpresaMN*.xlsx",
    },
    "cajas_municipales": {
        "label": "Cajas Municipales",
        "tip": "C",
        "file_glob": "C_TIActivaTipoCreditoEmpresaMN*.xlsx",
    },
    "empresas_financieras": {
        "label": "Empresas Financieras",
        "tip": "F",
        "file_glob": "F_TIActivaTipoCreditoEmpresaMN*.xlsx",
    },
    "cajas_rurales": {
        "label": "Cajas Rurales",
        "tip": "R",
        "file_glob": "R_TIActivaTipoCreditoEmpresaMN*.xlsx",
    },
}

# Grupos incluidos (persona de a pie). Cualquier otro grupo se excluye.
INCLUDED_GROUPS = {"CONSUMO", "HIPOTECARIOS"}

# Encabezados de grupo conocidos (para detectar cambios de grupo).
GROUP_HEADERS = {
    "corporativos": "CORPORATIVOS",
    "grandes empresas": "GRANDES_EMPRESAS",
    "medianas empresas": "MEDIANAS_EMPRESAS",
    "pequenas empresas": "PEQUENAS_EMPRESAS",
    "microempresas": "MICROEMPRESAS",
    "consumo": "CONSUMO",
    "hipotecarios": "HIPOTECARIOS",
}


def _norm_text(value) -> str:
    if value is None:
        return ""
    return re.sub(r"\s+", " ", str(value)).strip()


def _strip_accents(text: str) -> str:
    t = unicodedata.normalize("NFKD", text)
    t = t.encode("ascii", "ignore").decode("ascii")
    return t


def _norm_label(label: str) -> str:
    t = _strip_accents(label).lower()
    t = t.replace("º", "o").replace("°", "o")
    t = re.sub(r"\s+", " ", t).strip()
    return t


def _slugify(text: str) -> str:
    t = _norm_label(text)
    t = re.sub(r"[^a-z0-9]+", "_", t).strip("_")
    return t[:140] or "item"


def _is_number(value) -> bool:
    return isinstance(value, (int, float)) and not isinstance(value, bool) and math.isfinite(value)


def _to_num(v):
    """Convierte valor de celda a número (o None si no hay dato). No inventa valores."""
    if v is None:
        return None
    if _is_number(v):
        return round(float(v), 6)
    s = _norm_text(v)
    if not s or s == "-":
        return None
    s2 = s.replace(" ", "").replace(",", "")
    s2 = s2.replace("(", "-").replace(")", "")
    try:
        return round(float(s2), 6)
    except ValueError:
        return None


def _is_promedio(entity: str) -> bool:
    n = _norm_label(entity)
    return n == "promedio" or n.startswith("promedio ")


def _detect_group(label: str) -> str | None:
    n = _norm_label(label)
    # normalizar variantes con encoding roto comunes (pequeñas/más/días) por si acaso
    n = n.replace("pequenas", "pequenas")
    return GROUP_HEADERS.get(n)


def canonical_key(label: str, group: str) -> str:
    """Key estable para una fila del catálogo dentro del grupo."""
    n = _norm_label(label)
    # claves explícitas para las filas conocidas del cuadro SBS
    mapping = {
        "consumo": "consumo",
        "tarjetas de credito": "consumo_tarjetas_credito",
        "prestamos revolventes": "consumo_prestamos_revolventes",
        "prestamos no revolventes para automoviles": "consumo_no_revolvente_automoviles",
        "prestamos no revolventes para libre disponibilidad hasta 360 dias": "consumo_no_revolvente_libre_disponibilidad_hasta_360_dias",
        "prestamos no revolventes para libre disponibilidad a mas de 360 dias": "consumo_no_revolvente_libre_disponibilidad_mas_360_dias",
        "creditos pignoraticios": "consumo_creditos_pignoraticios",
        "hipotecarios": "hipotecarios",
        "prestamos hipotecarios para vivienda": "hipotecario_vivienda",
    }
    # tolerar variantes de espacios/encoding ya normalizadas
    if n in mapping:
        base = mapping[n]
    else:
        base = _slugify(label)
    # prefijar grupo cuando no está ya prefijado de forma clara
    if group == "CONSUMO" and not base.startswith("consumo"):
        base = f"consumo_{base}"
    if group == "HIPOTECARIOS" and not base.startswith("hipotec"):
        base = f"hipotecario_{base}"
    return base


def parse_excel(xlsx_path: Path, system_key: str, system_def: dict) -> dict:
    wb = CalamineWorkbook.from_path(str(xlsx_path))
    names = wb.sheet_names
    sheet_name = "Reporte" if "Reporte" in names else names[0]
    ws = wb.get_sheet_by_name(sheet_name)
    rows = ws.to_python(skip_empty_area=False)

    # Título y corte (tal como vienen en el Excel exportado de SBS)
    title = _norm_text(rows[1][1]) if len(rows) > 1 and len(rows[1]) > 1 else ""
    cutoff_label = _norm_text(rows[3][1]) if len(rows) > 3 and len(rows[3]) > 1 else ""

    # Entidades desde la fila de encabezado (row 6): col 1 = "Tasa Anual (%)", col 2.. = entidades
    header_row = rows[6] if len(rows) > 6 else []
    entities: list[tuple[int, str]] = []
    for idx, cell in enumerate(header_row):
        if idx < 2:
            continue
        name = _norm_text(cell)
        if not name:
            continue
        entities.append((idx, name))

    if not entities:
        raise ValueError(f"No se detectaron entidades en {xlsx_path.name}")

    # Recorrer filas y capturar solo grupos incluidos (CONSUMO, HIPOTECARIOS)
    current_group: str | None = None
    catalog: list[dict] = []
    seen: dict[str, int] = {}

    for row in rows[7:]:
        if len(row) < 2:
            continue
        label = _norm_text(row[1])
        if not label:
            continue
        nlabel = _norm_label(label)
        if nlabel.startswith("nota") or nlabel.startswith("*"):
            break

        detected = _detect_group(label)
        if detected is not None:
            current_group = detected
            # Los encabezados "Consumo" e "Hipotecarios" también traen valores (agregado): incluirlos.
            if current_group not in INCLUDED_GROUPS:
                continue
            # incluir el encabezado mismo como fila de datos
        else:
            if current_group not in INCLUDED_GROUPS:
                continue

        # Estamos en un grupo incluido: extraer valores
        items = []
        has_any = False
        for col_idx, ent_name in entities:
            raw = row[col_idx] if col_idx < len(row) else None
            val = _to_num(raw)
            if val is not None:
                has_any = True
            items.append({
                "entidad": ent_name,
                "tasa_anual_pct": val,
                "es_promedio": _is_promedio(ent_name),
            })

        # Incluir fila aunque todos sean null? Sí, si la fila existe en la fuente (fidelidad);
        # pero sólo si pertenece a grupo incluido. (Mantiene estructura visible.)
        key = canonical_key(label, current_group)
        seen[key] = seen.get(key, 0) + 1
        if seen[key] > 1:
            key = f"{key}_{seen[key]}"

        catalog.append({
            "key": key,
            "label": label,
            "group": current_group,
            "items": items,
        })

    if not catalog:
        raise ValueError(f"No se extrajeron filas de Consumo/Hipotecarios en {xlsx_path.name}")

    return {
        "label": system_def["label"],
        "reports": {
            "tasas_activas_persona": {
                "label": title or "Tasas activas anuales - créditos persona (Consumo + Hipotecario)",
                "source_url": BASE_TIP_URL.format(tip=system_def["tip"]),
                "source_file": xlsx_path.name,
                "cutoff": {
                    "label": cutoff_label,
                },
                "currency": "PEN",
                "unit": "porcentaje_tasa_anual",
                "filter": {
                    "incluye_grupos": ["Consumo", "Hipotecarios"],
                    "incluye_nota": "Incluye Créditos pignoraticios (bloque Consumo en el cuadro SBS).",
                    "excluye": [
                        "Corporativos",
                        "Grandes Empresas",
                        "Medianas Empresas",
                        "Pequeñas Empresas",
                        "Microempresas",
                    ],
                },
                "catalog": catalog,
            }
        },
    }


def find_file(data_dir: Path, pattern: str) -> Path:
    matches = sorted(data_dir.glob(pattern))
    if not matches:
        raise FileNotFoundError(f"No se encontró archivo con patrón {pattern} en {data_dir}")
    # si hay varios, tomar el más reciente (por nombre/mtime)
    return max(matches, key=lambda p: p.stat().st_mtime)


def build_dataset(data_dir: Path) -> dict:
    systems_out = {}
    for key, sysdef in SYSTEMS.items():
        xlsx = find_file(data_dir, sysdef["file_glob"])
        print(f"Leyendo {xlsx.name} ({sysdef['label']})")
        systems_out[key] = parse_excel(xlsx, key, sysdef)

    return {
        "schema_version": 1,
        "generated_at_utc": dt.datetime.now(dt.timezone.utc).replace(microsecond=0).isoformat(),
        "source": {
            "provider": "Superintendencia de Banca, Seguros y AFP (SBS Perú)",
            "portal_url": PORTAL_URL,
            "saee_base_url": "https://www.sbs.gob.pe/app/pp/EstadisticasSAEEPortal/Paginas/TIActivaTipoCreditoEmpresa.aspx",
            "terms_note": "Datos públicos SBS. Verificar términos de uso en el portal SBS antes de redistribución masiva.",
        },
        "currency": "PEN",
        "unit": "porcentaje_tasa_anual",
        "filter": {
            "scope": "persona_de_a_pie",
            "incluye_grupos": ["Consumo", "Hipotecarios"],
            "incluye_detalle": [
                "Consumo (agregado)",
                "Tarjetas de Crédito (consumo)",
                "Préstamos Revolventes (consumo)",
                "Préstamos no Revolventes para automóviles",
                "Préstamos no Revolventes para libre disponibilidad hasta 360 días",
                "Préstamos no Revolventes para libre disponibilidad a más de 360 días",
                "Créditos pignoraticios",
                "Hipotecarios (agregado)",
                "Préstamos hipotecarios para vivienda",
            ],
            "excluye": [
                "Corporativos",
                "Grandes Empresas",
                "Medianas Empresas",
                "Pequeñas Empresas",
                "Microempresas",
            ],
        },
        "systems": systems_out,
    }


def main(argv: list[str]) -> int:
    parser = argparse.ArgumentParser(description="Genera JSON de tasas SBS (persona de a pie) desde Excel exportados")
    parser.add_argument(
        "--data-dir",
        default=str(Path(__file__).resolve().parents[1] / "data"),
        help="Carpeta con los Excel exportados del portal SBS",
    )
    parser.add_argument(
        "--output",
        default=str(Path(__file__).resolve().parents[1] / "data" / "sbs_data_prestamos.json"),
        help="Ruta de salida del JSON",
    )
    args = parser.parse_args(argv)

    data_dir = Path(args.data_dir)
    data = build_dataset(data_dir)
    out = Path(args.output)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(data, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")
    print(f"OK -> {out}")
    for k, v in data["systems"].items():
        rep = v["reports"]["tasas_activas_persona"]
        n = len(rep["catalog"])
        ents = len(rep["catalog"][0]["items"]) if rep["catalog"] else 0
        print(f"  {k}: {n} filas, {ents} entidades, corte={rep['cutoff']['label'][:80]}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
