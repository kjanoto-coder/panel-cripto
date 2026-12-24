#!/usr/bin/env python3
"""
Supervisor / Auditor Independiente (Gatekeeper) - Trader IA Beta v1.3
Audita cadenas Excel/JSON/manifest sin modificar archivos de trabajo.
"""

from __future__ import annotations

import argparse
import hashlib
import json
import re
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

try:
    import openpyxl
except ImportError:  # pragma: no cover
    openpyxl = None

ART_TZ = ZoneInfo("America/Argentina/Buenos_Aires")

EXCEL_ERRORS = {
    "#REF!",
    "#DIV/0!",
    "#VALUE!",
    "#NAME?",
    "#N/A",
    "#NUM!",
    "#NULL!",
}

CANONICAL_FILES = {
    "cazador_excel": "HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx",
    "pre_explosion_excel": "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v13_MATRIZ_CENTRAL.xlsx",
    "ganadoras_excel": "AUDITORIA_VERDE_GANADORAS_UNIFICADA_COMPLETA.xlsx",
    "matriz_excel": "MATRIZ_CENTRAL_MAESTRA.xlsx",
    "estado_alertas": "estado_alertas_cripto.json",
    "estado_matriz": "estado_matriz_central.json",
    "pase_trader": "pase_trader_ia.json",
    "historial_ganadoras": "historial_ganadoras.json",
    "reporte_tactico": "reporte_ia_tactico.json",
    "manifest": "manifest_ciclo.json",
}

PRE_EXPLOSION_CORE_SHEETS = {
    "0_DASHBOARD_EJECUTIVO",
    "1_MOTOR_PATRONES_ACUMULATIVO",
    "2_HISTORIAL_DIARIO_OCT_DIC",
    "3_VERDES_ANALISIS",
    "4_AMARILLAS_ANALISIS",
    "5_ROJAS_Y_COMPRIMIDAS",
    "5B_COMPRIMIDAS_TRADER",
    "6_PREGATILLO_5M_CARRIL2",
    "10_CAZADOR_Y_EMBUDO",
    "10B_ESPEJO_CAZADOR_TACTICO",
}


def normalize_coin(ticker: Any) -> str:
    """Ley 2: normalizacion universal de tickers."""
    if not ticker:
        return ""
    s = str(ticker).strip().upper()
    s = re.sub(r"(USDT|BUSD|FDUSD)$", "", s)
    return re.sub(r"[^A-Z0-9]", "", s)


def sha256_file(path: Path) -> str | None:
    if not path.exists() or not path.is_file():
        return None
    h = hashlib.sha256()
    with path.open("rb") as fh:
        for chunk in iter(lambda: fh.read(65536), b""):
            h.update(chunk)
    return h.hexdigest()[:16]


def load_json_safe(path: Path) -> tuple[dict[str, Any] | list[Any] | None, str | None]:
    if not path.exists():
        return None, "missing"
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
        return data, None
    except Exception as exc:
        return None, f"json_error:{exc}"


def audit_excel(path: Path, max_cells_per_sheet: int = 25000) -> dict[str, Any]:
    info: dict[str, Any] = {
        "file": path.name,
        "exists": path.exists(),
        "sha256_16": sha256_file(path),
        "sheets_count": 0,
        "sheets": [],
        "error_cells": [],
        "xlfn_formulas": [],
        "status": "MISSING",
    }
    if not path.exists():
        return info
    if openpyxl is None:
        info["status"] = "WARN_NO_OPENPYXL"
        return info

    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
    except Exception as exc:
        info["status"] = "FAIL_OPEN"
        info["open_error"] = str(exc)
        return info

    try:
        info["sheets_count"] = len(wb.sheetnames)
        info["sheets"] = list(wb.sheetnames)

        for name in wb.sheetnames:
            ws = wb[name]
            scanned = 0
            for r_idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
                for c_idx, val in enumerate(row, start=1):
                    scanned += 1
                    if scanned > max_cells_per_sheet:
                        break
                    if isinstance(val, str):
                        upper = val.strip().upper()
                        if upper in EXCEL_ERRORS:
                            if len(info["error_cells"]) < 50:
                                info["error_cells"].append(
                                    {"sheet": name, "cell": f"R{r_idx}C{c_idx}", "value": val}
                                )
                        if "_XLFN." in upper:
                            if len(info["xlfn_formulas"]) < 50:
                                info["xlfn_formulas"].append(
                                    {"sheet": name, "cell": f"R{r_idx}C{c_idx}", "formula": val[:120]}
                                )
                if scanned > max_cells_per_sheet:
                    break
    finally:
        wb.close()

    if info["error_cells"] or info["xlfn_formulas"]:
        info["status"] = "FAIL_INTEGRITY"
    else:
        info["status"] = "OK"
    return info


def build_manifest(repo_dir: Path, now_art: datetime, source_used: str) -> dict[str, Any]:
    existing, _ = load_json_safe(repo_dir / CANONICAL_FILES["manifest"])
    estado_alertas, _ = load_json_safe(repo_dir / CANONICAL_FILES["estado_alertas"])
    estado_matriz, _ = load_json_safe(repo_dir / CANONICAL_FILES["estado_matriz"])

    id_ciclo = None
    if isinstance(estado_alertas, dict):
        id_ciclo = estado_alertas.get("id_ciclo")
    if not id_ciclo and isinstance(estado_matriz, dict):
        id_ciclo = estado_matriz.get("id_ciclo")
    if not id_ciclo and isinstance(existing, dict):
        id_ciclo = existing.get("id_ciclo")
    if not id_ciclo:
        id_ciclo = f"CICLO_{now_art.strftime('%Y%m%d_%H%M')}_ART"

    hashes = {
        key: sha256_file(repo_dir / fname)
        for key, fname in CANONICAL_FILES.items()
        if key != "manifest"
    }

    return {
        "schema_version": "1.3",
        "id_ciclo": id_ciclo,
        "fecha_corte_art": now_art.strftime("%Y-%m-%d"),
        "timestamp_art": now_art.isoformat(),
        "timestamp_utc": now_art.astimezone(timezone.utc).isoformat(),
        "fuente_usada": source_used,
        "hashes_16": hashes,
    }


def build_eleven_questions(
    now_iso: str,
    excel_audits: dict[str, dict[str, Any]],
    json_statuses: dict[str, str | None],
    source_used: str,
    pase_data: Any,
) -> list[dict[str, Any]]:
    empty_note = f"0 casos verificados (sin fuente viva cargada @ {now_iso})"

    pase_coins: list[str] = []
    if isinstance(pase_data, dict):
        raw_list = pase_data.get("monedas") or pase_data.get("candidatas") or pase_data.get("senales") or []
        if isinstance(raw_list, list):
            for item in raw_list:
                if isinstance(item, dict):
                    c = normalize_coin(item.get("coin") or item.get("symbol") or item.get("ticker"))
                    if c:
                        pase_coins.append(c)

    q7_fails = [
        k
        for k, v in excel_audits.items()
        if v.get("status") not in ("OK", "MISSING", "WARN_NO_OPENPYXL")
    ]
    q7_json_errs = {k: err for k, err in json_statuses.items() if err and err != "missing"}

    return [
        {
            "id": 1,
            "pregunta": "Rojas comprimidas de hoy y cuales estan en PRE-GATILLO",
            "fuente_primaria": "MATRIZ_CENTRAL_MAESTRA.xlsx (4_ETAPA4_ROJAS_PREGATILLO, 15_COMPRIMIDAS_SEG_CONTINUO)",
            "estado": "WARN_PENDIENTE_PARSEO",
            "respuesta": empty_note,
        },
        {
            "id": 2,
            "pregunta": "Pre-Explosion de dias anteriores evolucionadas hacia Pre-Gatillo",
            "fuente_primaria": "MATRIZ_CENTRAL_MAESTRA.xlsx (6_PRE_EXPLOSION_PROCESO)",
            "estado": "WARN_PENDIENTE_PARSEO",
            "respuesta": empty_note,
        },
        {
            "id": 3,
            "pregunta": "Conteo y nomina de monedas V->R hoy en Pre-Explosion",
            "fuente_primaria": "MATRIZ_CENTRAL_MAESTRA.xlsx (5_CARRIL_VERDE_A_ROJA)",
            "estado": "WARN_PENDIENTE_PARSEO",
            "respuesta": empty_note,
        },
        {
            "id": 4,
            "pregunta": "Ruido actual de Binance en vivo vs. informacion del sistema",
            "fuente_primaria": "estado_alertas_cripto.json + snapshot Binance Spot",
            "estado": "WARN_PENDIENTE_PARSEO",
            "respuesta": empty_note,
        },
        {
            "id": 5,
            "pregunta": "Pre-Gatillo con patron de ganadoras listas para entrar",
            "fuente_primaria": "pase_trader_ia.json + 7_AUTOPSIA_GANADORAS",
            "estado": "OK" if pase_coins else "WARN_SIN_PASE",
            "respuesta": f"Tickers en pase: {sorted(set(pase_coins))}" if pase_coins else empty_note,
        },
        {
            "id": 6,
            "pregunta": "Monedas caidas con rebote / re-compresion",
            "fuente_primaria": "MATRIZ_CENTRAL_MAESTRA.xlsx (2_ETAPA2_AMARILLAS_SEGUIMIENTO)",
            "estado": "WARN_PENDIENTE_PARSEO",
            "respuesta": empty_note,
        },
        {
            "id": 7,
            "pregunta": "Integridad de 3 Excel + JSON + corte + FUENTE_USADA",
            "fuente_primaria": "Todos los .xlsx y .json canonicos",
            "estado": "FAIL" if (q7_fails or q7_json_errs) else "OK",
            "respuesta": (
                f"FUENTE_USADA={source_used} | excel_fails={q7_fails} | json_errs={q7_json_errs}"
            ),
        },
        {
            "id": 8,
            "pregunta": "Ranking por prioridad para Trader Verde / Trader Rojo y relevos",
            "fuente_primaria": "pase_trader_ia.json + MATRIZ_CENTRAL_MAESTRA.xlsx",
            "estado": "WARN_PENDIENTE_PARSEO",
            "respuesta": empty_note,
        },
        {
            "id": 9,
            "pregunta": "Ganadoras de hoy y ayer + datos reales de piso y ajustes",
            "fuente_primaria": "AUDITORIA_VERDE_GANADORAS_UNIFICADA_COMPLETA.xlsx",
            "estado": "WARN_PENDIENTE_PARSEO",
            "respuesta": empty_note,
        },
        {
            "id": 10,
            "pregunta": "Ganadoras recientes que vuelven a Pre-Explosion (re-compresion)",
            "fuente_primaria": "8_AUTOPSIA_ROJAS_MENSUAL + 5E_TESOROS_CICLO_COMPLETO",
            "estado": "WARN_PENDIENTE_PARSEO",
            "respuesta": empty_note,
        },
        {
            "id": 11,
            "pregunta": "Explosiones externas fuera del radar y catalogacion",
            "fuente_primaria": "Top 24h Binance vs. HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx",
            "estado": "WARN_PENDIENTE_PARSEO",
            "respuesta": empty_note,
        },
    ]


def main() -> int:
    parser = argparse.ArgumentParser(description="Supervisor Gatekeeper Trader IA Beta v1.3")
    parser.add_argument("--repo-dir", default=".", help="Ruta raiz del repositorio")
    parser.add_argument("--out", default="reporte_auditoria.json", help="Archivo de salida JSON")
    parser.add_argument("--write-manifest", action="store_true", help="Actualiza manifest_ciclo.json")
    parser.add_argument(
        "--fuente-usada",
        default="MATRIZ_CENTRAL",
        choices=["MATRIZ_CENTRAL", "VERIFICACION_ETAPAS_1_3"],
        help="Ley 6: registra si se uso Matriz Central o verificacion roja",
    )
    parser.add_argument("--strict", action="store_true", help="Sale con codigo 1 si hay FAIL")
    args = parser.parse_args()

    repo_dir = Path(args.repo_dir).resolve()
    now_art = datetime.now(ART_TZ)
    manifest = build_manifest(repo_dir, now_art, args.fuente_usada)

    if args.write_manifest:
        (repo_dir / CANONICAL_FILES["manifest"]).write_text(
            json.dumps(manifest, indent=2, ensure_ascii=False) + "\n",
            encoding="utf-8",
        )

    excel_keys = [
        "cazador_excel",
        "pre_explosion_excel",
        "ganadoras_excel",
        "matriz_excel",
    ]
    excel_audits = {
        k: audit_excel(repo_dir / CANONICAL_FILES[k]) for k in excel_keys
    }

    pre_sheets = set(excel_audits["pre_explosion_excel"].get("sheets", []))
    missing_core = sorted(PRE_EXPLOSION_CORE_SHEETS - pre_sheets) if pre_sheets else sorted(PRE_EXPLOSION_CORE_SHEETS)
    excel_audits["pre_explosion_excel"]["missing_core_sheets"] = missing_core

    json_keys = [
        "estado_alertas",
        "estado_matriz",
        "pase_trader",
        "historial_ganadoras",
        "reporte_tactico",
    ]
    json_statuses: dict[str, str | None] = {}
    pase_data: Any = None
    for k in json_keys:
        data, err = load_json_safe(repo_dir / CANONICAL_FILES[k])
        json_statuses[k] = err
        if k == "pase_trader":
            pase_data = data

    preguntas = build_eleven_questions(
        now_art.isoformat(),
        excel_audits,
        json_statuses,
        args.fuente_usada,
        pase_data,
    )

    fail_count = sum(1 for q in preguntas if q["estado"] == "FAIL")
    warn_count = sum(1 for q in preguntas if str(q["estado"]).startswith("WARN"))
    overall_status = "FAIL" if fail_count > 0 else ("WARN" if warn_count > 0 else "OK")

    report = {
        "schema_version": "1.3",
        "overall_status": overall_status,
        "fail_count": fail_count,
        "warn_count": warn_count,
        "manifest": manifest,
        "excel_audits": excel_audits,
        "json_statuses": json_statuses,
        "preguntas_11": preguntas,
    }

    (repo_dir / args.out).write_text(
        json.dumps(report, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )

    print(
        f"[SUPERVISOR] status={overall_status} | ciclo={manifest['id_ciclo']} "
        f"| fuente={args.fuente_usada} | fails={fail_count} | warns={warn_count}"
    )
    for k, info in excel_audits.items():
        print(
            f"  - {info['file']}: {info['status']} (hojas={info['sheets_count']}, "
            f"err={len(info['error_cells'])}, xlfn={len(info['xlfn_formulas'])})"
        )

    if args.strict and fail_count > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
