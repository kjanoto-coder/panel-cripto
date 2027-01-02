#!/usr/bin/env python3
"""
Supervisor / Auditor Independiente (Gatekeeper) - Trader IA Beta v1.9
Audita cadenas Excel/JSON/manifest con parseo real de etapas + Puente en doble via con Carril Rapido Beta.
Incluye:
- F-33: base de comparacion en autopsia_rojas_mensual
- F-34 / F-36: duplicados entre carriles, listas espejo y coherencia de muestra
- F-35: trazabilidad de HTTP 451 y taker_buy_pct == 0.0
- F-37 / F-39: filtro de tickers con soporte de prefijos numericos y sin vaciar hojas con datos
- F-38: deteccion de solapamiento Verde/Rojo en pase_trader_ia.json
- F-40: bloqueo de tokens descriptivos residuales (BLOQUEORIGEN, AHOY, BLOQUE, CARRILVR, PRECIO)
- F-41: deteccion dinamica de encabezado (primeras 6 filas) y soporte de columna NOMBRE para Q09
- Puente v1.9 (doble via):
    LEE     -> supervisor_beta_status.json (telemetria exclusiva de Carril Rapido Beta)
    ESCRIBE -> supervisor_general_orden.json (veto global de nuevas entradas para Beta)
"""

from __future__ import annotations

import argparse
import hashlib
import json
import os
import re
import sys
import uuid
from datetime import datetime, timezone
from pathlib import Path
from typing import Any
from zoneinfo import ZoneInfo

try:
    import openpyxl
except ImportError:  # pragma: no cover
    openpyxl = None

ART_TZ = ZoneInfo("America/Argentina/Buenos_Aires")
SCHEMA_VERSION = "1.9"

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
    # Puente en doble via v1.9
    "beta_status": "supervisor_beta_status.json",
    "orden_general": "supervisor_general_orden.json",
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

COIN_KEYS = ("coin", "symbol", "ticker", "par", "pair", "asset", "moneda", "nombre")
HEADER_COIN_TOKENS = ("coin", "symbol", "ticker", "moneda", "nombre", "par", "activo")
LIST_KEYS = (
    "monedas",
    "candidatas",
    "senales",
    "señales",
    "items",
    "activos",
    "pool",
    "data",
    "entries",
    "registros",
)

TICKER_RE = re.compile(r"^[A-Z0-9]{2,12}$")
BLOCKED_COIN_TOKENS = {
    "COIN",
    "SYMBOL",
    "TICKER",
    "MONEDA",
    "NOMBRE",
    "TOTAL",
    "PROMEDIO",
    "CICLO",
    "CORTE",
    "FECHA",
    "SPOT",
    "LIVE",
    "ACTIVO",
    "BLOQUEORIGEN",
    "AHOY",
    "BLOQUE",
    "CARRILVR",
    "PRECIO",
}
NOISE_SUBSTRINGS = (
    "DICIEMBRE",
    "NOVIEMBRE",
    "OCTUBRE",
    "ENERO",
    "FEBRERO",
    "MARZO",
    "LUNES",
    "MARTES",
    "MIERCOLES",
    "JUEVES",
    "VIERNES",
    "SABADO",
    "DOMINGO",
    "CICLOPE",
    "CORTE",
    "ACTUALIZADO",
    "SPOT",
    "LIVE",
    "RESUMEN",
    "AUTOPSIA",
    "BLOQUEORIGEN",
    "CARRILVR",
    "PRECIO",
)


def write_json_atomic(path: Path, payload: dict[str, Any]) -> None:
    tmp = path.with_name(f"{path.name}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp")
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp.write_text(json.dumps(payload, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    os.replace(tmp, path)


def normalize_coin(ticker: Any) -> str:
    """Ley 2: normalizacion universal de tickers."""
    if not ticker:
        return ""
    s = str(ticker).strip().upper()
    s = re.sub(r"(USDT|BUSD|FDUSD|USDC)$", "", s)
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
        data = json.loads(path.read_text(encoding="utf-8-sig"))
        return data, None
    except Exception as exc:
        return None, f"json_error:{exc}"


def parse_timestamp_safe(value: Any) -> datetime | None:
    if not value:
        return None
    if isinstance(value, (int, float)):
        try:
            ts = float(value)
            if ts > 1e12:
                ts /= 1000.0
            return datetime.fromtimestamp(ts, tz=timezone.utc).astimezone(ART_TZ)
        except Exception:
            return None
    s = str(value).strip()
    if not s:
        return None
    s_clean = re.sub(r"\s+ART$", "", s, flags=re.IGNORECASE).strip()
    try:
        dt = datetime.fromisoformat(s_clean.replace("Z", "+00:00"))
        if dt.tzinfo is None:
            dt = dt.replace(tzinfo=ART_TZ)
        return dt.astimezone(ART_TZ)
    except Exception:
        pass
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(s_clean, fmt).replace(tzinfo=ART_TZ)
        except Exception:
            continue
    return None


def is_valid_ticker_candidate(raw: Any) -> str:
    if raw is None or isinstance(raw, (int, float)):
        return ""
    raw_upper = str(raw).strip().upper()
    if not raw_upper or any(bad in raw_upper for bad in NOISE_SUBSTRINGS):
        return ""
    c = normalize_coin(raw_upper)
    if (
        not c
        or c.isdigit()
        or c.startswith("CICLO")
        or c in BLOCKED_COIN_TOKENS
        or not TICKER_RE.match(c)
    ):
        return ""
    return c


def extract_coins_from_json(data: Any, depth: int = 0) -> list[str]:
    coins: list[str] = []
    if depth > 4 or data is None:
        return coins
    if isinstance(data, list):
        for item in data:
            coins.extend(extract_coins_from_json(item, depth + 1))
        return coins
    if isinstance(data, dict):
        for k in COIN_KEYS:
            if k in data and isinstance(data[k], str):
                c = is_valid_ticker_candidate(data[k])
                if c:
                    coins.append(c)
        for k, v in data.items():
            if isinstance(v, (dict, list)) and (k.lower() in LIST_KEYS or depth < 2):
                coins.extend(extract_coins_from_json(v, depth + 1))
    return coins


def _find_header_row_index(rows: list[list[Any]], max_probe: int = 6) -> int:
    """F-41: detecta la fila de encabezado real si la fila 1 es un banner/titulo."""
    probe_len = min(len(rows), max_probe)
    for idx in range(probe_len):
        normalized = [str(c).strip().lower() for c in rows[idx] if c is not None]
        if any(any(tok in cell for tok in HEADER_COIN_TOKENS) for cell in normalized):
            return idx
    return 0


def read_sheet_rows(
    path: Path, sheet_name: str, max_rows: int = 2000
) -> tuple[list[str], list[list[Any]], str | None]:
    if openpyxl is None or not path.exists():
        return [], [], "missing_or_no_openpyxl"
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except Exception as exc:
        return [], [], f"open_error:{exc}"
    try:
        if sheet_name not in wb.sheetnames:
            return [], [], "sheet_missing"
        ws = wb[sheet_name]
        rows: list[list[Any]] = []
        for idx, row in enumerate(ws.iter_rows(values_only=True), start=1):
            if idx > max_rows:
                break
            if any(v is not None and str(v).strip() != "" for v in row):
                rows.append(list(row))
        if not rows:
            return [], [], None
        header_idx = _find_header_row_index(rows)
        headers = [
            str(h).strip() if h is not None else f"col_{i}"
            for i, h in enumerate(rows[header_idx])
        ]
        body = rows[header_idx + 1 :] if len(rows) > header_idx + 1 else []
        return headers, body, None
    finally:
        wb.close()


def extract_coins_from_rows(headers: list[str], body: list[list[Any]]) -> tuple[list[str], int]:
    """F-37 / F-39 / F-41: prioriza columnas de ticker (incluyendo NOMBRE) con fallback seguro."""
    coin_cols = [
        i
        for i, h in enumerate(headers)
        if any(tok in h.lower() for tok in HEADER_COIN_TOKENS)
    ]
    cols_to_check = coin_cols or list(range(min(len(headers), 6)))
    found: list[str] = []
    for row in body:
        for ci in cols_to_check:
            if ci < len(row):
                c = is_valid_ticker_candidate(row[ci])
                if c:
                    found.append(c)
                    break
    return found, len(body)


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
                        if upper in EXCEL_ERRORS and len(info["error_cells"]) < 50:
                            info["error_cells"].append(
                                {"sheet": name, "cell": f"R{r_idx}C{c_idx}", "value": val}
                            )
                        if "_XLFN." in upper and len(info["xlfn_formulas"]) < 50:
                            info["xlfn_formulas"].append(
                                {"sheet": name, "cell": f"R{r_idx}C{c_idx}", "formula": val[:120]}
                            )
                if scanned > max_cells_per_sheet:
                    break
    finally:
        wb.close()

    info["status"] = "FAIL_INTEGRITY" if (info["error_cells"] or info["xlfn_formulas"]) else "OK"
    return info


def audit_cycle_sync(
    now_art: datetime,
    manifest: dict[str, Any],
    json_payloads: dict[str, Any],
) -> dict[str, Any]:
    manifest_id = str(manifest.get("id_ciclo") or "")
    mismatches: list[str] = []
    stale_sources: list[str] = []
    seen_ids: dict[str, str] = {}

    for key in ("estado_alertas", "estado_matriz", "pase_trader"):
        payload = json_payloads.get(key)
        if not isinstance(payload, dict):
            continue
        cid = payload.get("id_ciclo") or payload.get("ciclo_id")
        if cid:
            seen_ids[key] = str(cid)
            if manifest_id and str(cid) != manifest_id:
                mismatches.append(f"{key}:{cid} != manifest:{manifest_id}")

        ts_raw = (
            payload.get("timestamp_art")
            or payload.get("updated_at")
            or payload.get("fecha_actualizacion")
            or payload.get("timestamp")
        )
        dt = parse_timestamp_safe(ts_raw)
        if dt is not None:
            age_min = (now_art - dt).total_seconds() / 60.0
            if age_min > 180:
                stale_sources.append(f"{key}({int(age_min)}m)")

    return {
        "manifest_id_ciclo": manifest_id,
        "json_id_ciclos": seen_ids,
        "mismatches": mismatches,
        "stale_sources": stale_sources,
        "status": "FAIL" if mismatches else ("WARN" if stale_sources else "OK"),
    }


def split_trader_lanes(pase_data: Any) -> tuple[list[str], list[str], list[str]]:
    verde: list[str] = []
    rojo: list[str] = []
    general: list[str] = []

    if isinstance(pase_data, dict):
        for lane_key, target in (
            ("trader_verde", verde),
            ("carril_rapido", verde),
            ("rapido", verde),
        ):
            target.extend(extract_coins_from_json(pase_data.get(lane_key)))
        for lane_key, target in (
            ("trader_rojo", rojo),
            ("carril_lento", rojo),
            ("lento", rojo),
            ("swing", rojo),
        ):
            target.extend(extract_coins_from_json(pase_data.get(lane_key)))

        def walk_lanes(node: Any) -> None:
            if isinstance(node, list):
                for item in node:
                    walk_lanes(item)
            elif isinstance(node, dict):
                lane = str(node.get("carril") or node.get("lane") or node.get("trader") or "").lower()
                coin = is_valid_ticker_candidate(
                    node.get("coin") or node.get("symbol") or node.get("ticker")
                )
                if coin:
                    if "lento" in lane or "rojo" in lane or "swing" in lane:
                        rojo.append(coin)
                    elif "rapido" in lane or "verde" in lane or "beta" in lane:
                        verde.append(coin)
                    else:
                        general.append(coin)
                for v in node.values():
                    if isinstance(v, (list, dict)):
                        walk_lanes(v)

        walk_lanes(pase_data)

    return (
        sorted(set(verde)),
        sorted(set(rojo)),
        sorted(set(general)),
    )


def audit_json_salud(json_payloads: dict[str, Any]) -> dict[str, Any]:
    """Audita F-33 (autopsia), F-34/F-36 (carriles/espejo/muestra), F-35 (HTTP 451/taker 0) y F-38 (pase VR)."""
    ea = json_payloads.get("estado_alertas")
    ea = ea if isinstance(ea, dict) else {}

    live_cov = ea.get("live_coverage") or {}
    net_errs = live_cov.get("net_errors") or {}
    http_451_count = int(net_errs.get("http_451") or 0)

    taker_cero_coins: list[str] = []
    datos_parciales_excluidos: list[str] = []

    def _scan_taker(node: Any) -> None:
        if isinstance(node, list):
            for item in node:
                _scan_taker(item)
        elif isinstance(node, dict):
            coin = is_valid_ticker_candidate(
                node.get("coin") or node.get("symbol") or node.get("ticker")
            )
            if coin and "taker_buy_pct" in node:
                try:
                    if float(node["taker_buy_pct"]) == 0.0:
                        taker_cero_coins.append(coin)
                        if str(node.get("estado_dato") or "").upper() == "DATO_PARCIAL":
                            datos_parciales_excluidos.append(coin)
                except (TypeError, ValueError):
                    pass
            for v in node.values():
                if isinstance(v, (list, dict)):
                    _scan_taker(v)

    _scan_taker(ea)
    taker_cero_set = sorted(set(taker_cero_coins))
    excluidos_set = sorted(set(datos_parciales_excluidos))

    def _lane_set(key: str) -> set[str]:
        return set(extract_coins_from_json(ea.get(key)))

    activas = _lane_set("lista_trader_entrada_activa") | _lane_set("entrada_activa")
    lento = _lane_set("pool_verde_carril_lento")
    verde_a_roja = _lane_set("carril_verde_a_roja_pregatillo")
    relevos = _lane_set("relevos_urgentes_explotar")
    ordenes_verdes = _lane_set("ordenes_verdes")

    opuestos = sorted((activas & (lento | verde_a_roja)) | (relevos & ordenes_verdes))
    espejo_duplicado = bool(ordenes_verdes and lento and ordenes_verdes == lento)

    pase_verde, pase_rojo, _ = split_trader_lanes(json_payloads.get("pase_trader"))
    pase_overlap_coins = sorted(set(pase_verde) & set(pase_rojo))

    autopsia = ea.get("autopsia_rojas_mensual")
    autopsia_base_unificada = True
    if isinstance(autopsia, list) and autopsia:
        tiene_corte = all(
            isinstance(x, dict) and ("pct_vs_corte_ciclo" in x or "id_ciclo" in x)
            for x in autopsia[:20]
        )
        autopsia_base_unificada = tiene_corte

    stats = ea.get("autopsia_stats") or {}
    muestra_n = int(stats.get("muestra_autopsia") or 0)
    mes_count = int(
        ea.get("autopsia_rojas_mes_count") or (len(autopsia) if isinstance(autopsia, list) else 0)
    )
    muestra_autopsia_ok = not (mes_count > 0 and muestra_n == 0)

    has_fail = (
        (not autopsia_base_unificada)
        or (not muestra_autopsia_ok)
        or len(opuestos) > 0
        or espejo_duplicado
    )
    has_warn = (
        http_451_count > 0
        or len(taker_cero_set) > 0
        or len(pase_overlap_coins) > 0
    )

    return {
        "http_451_count": http_451_count,
        "taker_cero_count": len(taker_cero_set),
        "taker_cero_coins": taker_cero_set[:15],
        "datos_parciales_excluidos": len(excluidos_set),
        "duplicados_carril": len(opuestos),
        "duplicados_carril_coins": opuestos[:15],
        "pase_overlap_vr": len(pase_overlap_coins),
        "pase_overlap_coins": pase_overlap_coins[:15],
        "espejo_ordenes_verdes_duplicado": espejo_duplicado,
        "autopsia_base_unificada": autopsia_base_unificada,
        "muestra_autopsia_ok": muestra_autopsia_ok,
        "muestra_autopsia": muestra_n,
        "autopsia_rojas_mes_count": mes_count,
        "status": "FAIL" if has_fail else ("WARN" if has_warn else "OK"),
    }


def audit_beta_bridge(now_art: datetime, repo_dir: Path) -> dict[str, Any]:
    """
    Puente v1.9 (lectura): inspecciona supervisor_beta_status.json escrito por
    el workflow Carril Rapido Beta sin modificar ningun archivo de Beta.
    """
    path = repo_dir / CANONICAL_FILES["beta_status"]
    data, err = load_json_safe(path)
    if err == "missing":
        return {
            "exists": False,
            "status": "WARN_MISSING",
            "id_ciclo": "",
            "timestamp_art": "",
            "age_min": None,
            "modo_operacion": "",
            "kill_switch_activo": None,
            "excel_sync_ok": None,
            "last_update_id": None,
            "posiciones_abiertas_count": None,
            "excel_archivo": "",
            "motivos": ["NO_EXISTE_SUPERVISOR_BETA_STATUS_JSON"],
        }
    if err or not isinstance(data, dict):
        return {
            "exists": True,
            "status": "WARN_CORRUPT",
            "id_ciclo": "",
            "timestamp_art": "",
            "age_min": None,
            "modo_operacion": "",
            "kill_switch_activo": None,
            "excel_sync_ok": None,
            "last_update_id": None,
            "posiciones_abiertas_count": None,
            "excel_archivo": "",
            "motivos": [str(err or "JSON_INVALIDO")],
        }

    ts_raw = str(data.get("timestamp_art") or "")
    dt = parse_timestamp_safe(ts_raw)
    age_min = round((now_art - dt).total_seconds() / 60.0, 1) if dt is not None else None
    motivos: list[str] = []
    if age_min is not None and age_min > 45:
        motivos.append(f"BETA_STALE_{int(age_min)}m")
    if data.get("excel_sync_ok") is False:
        motivos.append("BETA_EXCEL_SYNC_FAIL")
    if str(data.get("excel_archivo") or "").lower().find("v7") >= 0:
        motivos.append("BETA_USANDO_EXCEL_V7")
    if data.get("kill_switch_activo") is True:
        motivos.append("BETA_KILL_SWITCH_ACTIVO")

    return {
        "exists": True,
        "status": "WARN" if motivos else "OK",
        "version": str(data.get("version") or ""),
        "id_ciclo": str(data.get("id_ciclo") or ""),
        "timestamp_art": ts_raw,
        "age_min": age_min,
        "modo_operacion": str(data.get("modo_operacion") or ""),
        "kill_switch_activo": data.get("kill_switch_activo"),
        "autorizado_global_jefe": data.get("autorizado_global_jefe"),
        "excel_sync_ok": data.get("excel_sync_ok"),
        "excel_archivo": str(data.get("excel_archivo") or ""),
        "last_update_id": data.get("last_update_id"),
        "posiciones_abiertas_count": data.get("posiciones_abiertas_count"),
        "posiciones_abiertas": data.get("posiciones_abiertas") or [],
        "meta_semanal_usd": data.get("meta_semanal_usd"),
        "pnl_semanal_usd": data.get("pnl_semanal_usd"),
        "accion": str(data.get("accion") or ""),
        "motivos": motivos,
    }


def build_orden_general(
    now_art: datetime,
    id_ciclo: str,
    overall_status: str,
    fail_count: int,
    warn_count: int,
    sync_audit: dict[str, Any],
    json_salud: dict[str, Any],
    beta_bridge: dict[str, Any],
    source_used: str,
) -> dict[str, Any]:
    """
    Puente v1.9 (escritura): emite supervisor_general_orden.json.
    Si hay FAIL global (overall_status == 'FAIL'), bloquea SOLO nuevas entradas
    en Carril Rapido Beta (permitir_nuevas_entradas = False).
    """
    veto_motivos: list[str] = []
    if overall_status == "FAIL":
        if sync_audit.get("status") == "FAIL":
            veto_motivos.append("SYNC_FAIL")
        if json_salud.get("status") == "FAIL":
            veto_motivos.append("JSON_SALUD_FAIL")
        if not veto_motivos:
            veto_motivos.append(f"AUDITORIA_FAIL({fail_count})")

    permitir = len(veto_motivos) == 0
    return {
        "schema_version": SCHEMA_VERSION,
        "id_ciclo": id_ciclo,
        "updated_at_art": now_art.strftime("%Y-%m-%d %H:%M:%S ART"),
        "timestamp_utc": now_art.astimezone(timezone.utc).isoformat(),
        "fuente_usada": source_used,
        "overall_status": overall_status,
        "fail_count": fail_count,
        "warn_count": warn_count,
        "permitir_nuevas_entradas": permitir,
        "estado": "AUTORIZADO" if permitir else "VETO_GLOBAL",
        "motivo": "" if permitir else " | ".join(veto_motivos),
        "beta_status_observado": beta_bridge.get("status"),
    }


def build_manifest(
    repo_dir: Path,
    now_art: datetime,
    source_used: str,
    json_payloads: dict[str, Any],
    json_salud: dict[str, Any],
    beta_bridge: dict[str, Any],
) -> dict[str, Any]:
    existing, _ = load_json_safe(repo_dir / CANONICAL_FILES["manifest"])
    estado_alertas = json_payloads.get("estado_alertas")
    estado_matriz = json_payloads.get("estado_matriz")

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
        if key not in ("manifest", "orden_general")
    }

    return {
        "schema_version": SCHEMA_VERSION,
        "version_contrato": "1.2",
        "id_ciclo": id_ciclo,
        "fecha_corte_art": now_art.strftime("%Y-%m-%d"),
        "timestamp_art": now_art.isoformat(),
        "timestamp_utc": now_art.astimezone(timezone.utc).isoformat(),
        "fuente_usada": source_used,
        "hashes_16": hashes,
        "salud": {
            "errores_excel": 0,
            "formulas_xlfn": 0,
            "desfase_fechas": False,
            "http_451_count": json_salud["http_451_count"],
            "taker_cero_count": json_salud["taker_cero_count"],
            "datos_parciales_excluidos": json_salud["datos_parciales_excluidos"],
            "duplicados_carril": json_salud["duplicados_carril"],
            "pase_overlap_vr": json_salud["pase_overlap_vr"],
            "autopsia_base_unificada": json_salud["autopsia_base_unificada"],
            "muestra_autopsia_ok": json_salud["muestra_autopsia_ok"],
            "beta_bridge_status": beta_bridge["status"],
            "veredicto_supervisor": "PENDIENTE",
        },
    }


def build_eleven_questions(
    now_iso: str,
    repo_dir: Path,
    excel_audits: dict[str, dict[str, Any]],
    json_statuses: dict[str, str | None],
    json_payloads: dict[str, Any],
    sync_audit: dict[str, Any],
    json_salud: dict[str, Any],
    beta_bridge: dict[str, Any],
    source_used: str,
) -> list[dict[str, Any]]:
    empty_note = f"0 casos verificados (sin filas activas @ {now_iso})"
    matriz_path = repo_dir / CANONICAL_FILES["matriz_excel"]
    ganadoras_path = repo_dir / CANONICAL_FILES["ganadoras_excel"]
    cazador_path = repo_dir / CANONICAL_FILES["cazador_excel"]

    def sheet_summary(sheet_name: str, limit: int = 12) -> tuple[list[str], int, str | None]:
        headers, body, err = read_sheet_rows(matriz_path, sheet_name)
        if err:
            return [], 0, err
        coins, rows_n = extract_coins_from_rows(headers, body)
        uniq = sorted(set(coins))
        return uniq[:limit], rows_n, None

    q1_coins, q1_rows, q1_err = sheet_summary("4_ETAPA4_ROJAS_PREGATILLO")
    q15_coins, q15_rows, _ = sheet_summary("15_COMPRIMIDAS_SEG_CONTINUO")
    q1_all = sorted(set(q1_coins + q15_coins))

    q2_coins, q2_rows, q2_err = sheet_summary("6_PRE_EXPLOSION_PROCESO")
    q3_coins, q3_rows, q3_err = sheet_summary("5_CARRIL_VERDE_A_ROJA")

    ea = json_payloads.get("estado_alertas")
    if isinstance(ea, dict):
        btc = ea.get("btc_vivo") or {}
        btc_px = btc.get("btc_precio_vivo") or ea.get("btc_precio")
        radar_n = ea.get("total_radar_vivo_binance", ea.get("total_activos", 0))
        vr_n = ea.get("total_saltos_verde_a_rojo", 0)
        q4_state = "OK"
        q4_text = (
            f"BTC={btc_px} | radar_vivo={radar_n} | saltos_VR={vr_n} "
            f"| http_451={json_salud['http_451_count']} | taker0={json_salud['taker_cero_count']}"
        )
    else:
        q4_state = "WARN_SIN_DATOS"
        q4_text = empty_note

    pase_data = json_payloads.get("pase_trader")
    verde_coins, rojo_coins, general_coins = split_trader_lanes(pase_data)
    pase_all = sorted(set(verde_coins + rojo_coins + general_coins))
    q5_state = "OK" if pase_all else "WARN_SIN_PASE"
    q5_text = f"Pase total={len(pase_all)} ({pase_all[:12]})" if pase_all else empty_note

    q6_coins, q6_rows, q6_err = sheet_summary("2_ETAPA2_AMARILLAS_SEGUIMIENTO")

    q7_fails = [
        k
        for k, v in excel_audits.items()
        if v.get("status") not in ("OK", "MISSING", "WARN_NO_OPENPYXL")
    ]
    q7_json_errs = {k: err for k, err in json_statuses.items() if err and err != "missing"}
    if q7_fails or q7_json_errs or sync_audit["status"] == "FAIL" or json_salud["status"] == "FAIL":
        q7_state = "FAIL"
    elif (
        sync_audit["status"] == "WARN"
        or json_salud["status"] == "WARN"
        or beta_bridge["status"] != "OK"
    ):
        q7_state = "WARN_SYNC"
    else:
        q7_state = "OK"
    q7_text = (
        f"FUENTE_USADA={source_used} | sync={sync_audit['status']} | json_salud={json_salud['status']} "
        f"| beta_bridge={beta_bridge['status']}({beta_bridge['motivos']}) "
        f"| mismatches={sync_audit['mismatches']} | stale={sync_audit['stale_sources']} "
        f"| dup_carril={json_salud['duplicados_carril']} | pase_overlap_vr={json_salud['pase_overlap_vr']} "
        f"| autopsia_ok={json_salud['autopsia_base_unificada']} | muestra_ok={json_salud['muestra_autopsia_ok']} "
        f"| http_451={json_salud['http_451_count']} | excel_fails={q7_fails} | json_errs={q7_json_errs}"
    )

    if verde_coins or rojo_coins or general_coins:
        q8_state = "OK"
        q8_text = (
            f"Verde={verde_coins[:8]} | Rojo={rojo_coins[:8]} | General={general_coins[:8]} "
            f"| overlap_VR={json_salud['pase_overlap_coins']}"
        )
    else:
        q8_state = "WARN_SIN_PASE"
        q8_text = empty_note

    # F-41: Q09 lee DICIEMBRE 2026 (columna NOMBRE en fila 4) y hace fallback
    g_coins: list[str] = []
    g_rows = 0
    for g_sheet in ("DICIEMBRE 2026", "ASISTENTE_IA_GANADORAS", "AUTOPSIA_VIVA_GANADORAS"):
        g_headers, g_body, g_err = read_sheet_rows(ganadoras_path, g_sheet)
        if g_err:
            continue
        coins_try, rows_try = extract_coins_from_rows(g_headers, g_body)
        if rows_try > g_rows:
            g_rows = rows_try
        if coins_try:
            g_coins = coins_try
            g_rows = rows_try
            break

    hist_g = json_payloads.get("historial_ganadoras")
    hist_g_coins = sorted(set(extract_coins_from_json(hist_g)))
    q9_state = "OK" if (g_rows > 0 or hist_g_coins) else "WARN_SIN_DATOS"
    q9_text = (
        f"Excel_filas={g_rows} (muestra={sorted(set(g_coins))[:8]}) "
        f"| hist_json_coins={len(hist_g_coins)}"
        if (g_rows > 0 or hist_g_coins)
        else empty_note
    )

    q10_coins, q10_rows, _ = sheet_summary("8_AUTOPSIA_ROJAS_MENSUAL")
    overlap_10 = sorted(set(q10_coins) & set(q1_all + q2_coins))
    q10_state = "OK" if overlap_10 else "WARN_SIN_DATOS"
    q10_text = (
        f"Re-compresion_cruce={overlap_10} (autopsia_filas={q10_rows})"
        if overlap_10
        else f"0 casos verificados (autopsia_filas={q10_rows} @ {now_iso})"
    )

    c_headers, c_body, c_err = read_sheet_rows(cazador_path, "2_RADAR_ACTIVO_IA")
    c_coins, c_rows = (extract_coins_from_rows(c_headers, c_body) if not c_err else ([], 0))
    c_set = set(c_coins)
    ext_candidates = sorted(set(pase_all + q1_all) - c_set) if c_set else []
    q11_state = "OK" if c_rows > 0 else "WARN_SIN_DATOS"
    q11_text = (
        f"Cazador_filas={c_rows} | fuera_radar_estimados={ext_candidates[:10]}"
        if c_rows > 0
        else empty_note
    )

    return [
        {
            "id": 1,
            "pregunta": "Rojas comprimidas de hoy y cuales estan en PRE-GATILLO",
            "fuente_primaria": "MATRIZ_CENTRAL_MAESTRA.xlsx (4_ETAPA4_ROJAS_PREGATILLO, 15_COMPRIMIDAS_SEG_CONTINUO)",
            "estado": "FAIL" if q1_err == "open_error" else ("OK" if q1_rows > 0 else "WARN_SIN_DATOS"),
            "respuesta": f"filas_4={q1_rows}, filas_15={q15_rows}, coins={q1_all[:12]}" if (q1_rows or q15_rows) else empty_note,
        },
        {
            "id": 2,
            "pregunta": "Pre-Explosion de dias anteriores evolucionadas hacia Pre-Gatillo",
            "fuente_primaria": "MATRIZ_CENTRAL_MAESTRA.xlsx (6_PRE_EXPLOSION_PROCESO)",
            "estado": "OK" if q2_rows > 0 else "WARN_SIN_DATOS",
            "respuesta": f"filas={q2_rows}, coins={q2_coins}" if q2_rows > 0 else empty_note,
        },
        {
            "id": 3,
            "pregunta": "Conteo y nomina de monedas V->R hoy en Pre-Explosion",
            "fuente_primaria": "MATRIZ_CENTRAL_MAESTRA.xlsx (5_CARRIL_VERDE_A_ROJA)",
            "estado": "OK" if q3_rows > 0 else "WARN_SIN_DATOS",
            "respuesta": f"filas={q3_rows}, coins={q3_coins}" if q3_rows > 0 else empty_note,
        },
        {
            "id": 4,
            "pregunta": "Ruido actual de Binance en vivo vs. informacion del sistema",
            "fuente_primaria": "estado_alertas_cripto.json + snapshot Binance Spot",
            "estado": q4_state,
            "respuesta": q4_text,
        },
        {
            "id": 5,
            "pregunta": "Pre-Gatillo con patron de ganadoras listas para entrar",
            "fuente_primaria": "pase_trader_ia.json + 7_AUTOPSIA_GANADORAS",
            "estado": q5_state,
            "respuesta": q5_text,
        },
        {
            "id": 6,
            "pregunta": "Monedas caidas con rebote / re-compresion",
            "fuente_primaria": "MATRIZ_CENTRAL_MAESTRA.xlsx (2_ETAPA2_AMARILLAS_SEGUIMIENTO)",
            "estado": "OK" if q6_rows > 0 else "WARN_SIN_DATOS",
            "respuesta": f"filas={q6_rows}, coins={q6_coins}" if q6_rows > 0 else empty_note,
        },
        {
            "id": 7,
            "pregunta": "Integridad de 3 Excel + JSON + corte + FUENTE_USADA + puente Beta",
            "fuente_primaria": "Todos los .xlsx y .json canonicos + supervisor_beta_status.json",
            "estado": q7_state,
            "respuesta": q7_text,
        },
        {
            "id": 8,
            "pregunta": "Ranking por prioridad para Trader Verde / Trader Rojo y relevos",
            "fuente_primaria": "pase_trader_ia.json + MATRIZ_CENTRAL_MAESTRA.xlsx",
            "estado": q8_state,
            "respuesta": q8_text,
        },
        {
            "id": 9,
            "pregunta": "Ganadoras de hoy y ayer + datos reales de piso y ajustes",
            "fuente_primaria": "AUDITORIA_VERDE_GANADORAS_UNIFICADA_COMPLETA.xlsx",
            "estado": q9_state,
            "respuesta": q9_text,
        },
        {
            "id": 10,
            "pregunta": "Ganadoras recientes que vuelven a Pre-Explosion (re-compresion)",
            "fuente_primaria": "8_AUTOPSIA_ROJAS_MENSUAL + 5E_TESOROS_CICLO_COMPLETO",
            "estado": q10_state,
            "respuesta": q10_text,
        },
        {
            "id": 11,
            "pregunta": "Explosiones externas fuera del radar y catalogacion",
            "fuente_primaria": "Top 24h Binance vs. HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx",
            "estado": q11_state,
            "respuesta": q11_text,
        },
    ]


def main() -> int:
    parser = argparse.ArgumentParser(description=f"Supervisor Gatekeeper Trader IA Beta v{SCHEMA_VERSION}")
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

    json_keys = [
        "estado_alertas",
        "estado_matriz",
        "pase_trader",
        "historial_ganadoras",
        "reporte_tactico",
    ]
    json_statuses: dict[str, str | None] = {}
    json_payloads: dict[str, Any] = {}
    for k in json_keys:
        data, err = load_json_safe(repo_dir / CANONICAL_FILES[k])
        json_statuses[k] = err
        json_payloads[k] = data

    json_salud = audit_json_salud(json_payloads)
    beta_bridge = audit_beta_bridge(now_art, repo_dir)
    manifest = build_manifest(repo_dir, now_art, args.fuente_usada, json_payloads, json_salud, beta_bridge)

    excel_keys = [
        "cazador_excel",
        "pre_explosion_excel",
        "ganadoras_excel",
        "matriz_excel",
    ]
    excel_audits = {k: audit_excel(repo_dir / CANONICAL_FILES[k]) for k in excel_keys}
    pre_sheets = set(excel_audits["pre_explosion_excel"].get("sheets", []))
    excel_audits["pre_explosion_excel"]["missing_core_sheets"] = (
        sorted(PRE_EXPLOSION_CORE_SHEETS - pre_sheets) if pre_sheets else sorted(PRE_EXPLOSION_CORE_SHEETS)
    )

    total_excel_errors = sum(len(v.get("error_cells", [])) for v in excel_audits.values())
    total_xlfn = sum(len(v.get("xlfn_formulas", [])) for v in excel_audits.values())
    manifest["salud"]["errores_excel"] = total_excel_errors
    manifest["salud"]["formulas_xlfn"] = total_xlfn

    sync_audit = audit_cycle_sync(now_art, manifest, json_payloads)
    manifest["salud"]["desfase_fechas"] = bool(sync_audit["mismatches"] or sync_audit["stale_sources"])

    preguntas = build_eleven_questions(
        now_art.isoformat(),
        repo_dir,
        excel_audits,
        json_statuses,
        json_payloads,
        sync_audit,
        json_salud,
        beta_bridge,
        args.fuente_usada,
    )

    fail_count = sum(1 for q in preguntas if q["estado"] == "FAIL")
    warn_count = sum(1 for q in preguntas if str(q["estado"]).startswith("WARN"))
    overall_status = "FAIL" if fail_count > 0 else ("WARN" if warn_count > 0 else "OK")
    manifest["salud"]["veredicto_supervisor"] = overall_status

    orden_general = build_orden_general(
        now_art,
        manifest["id_ciclo"],
        overall_status,
        fail_count,
        warn_count,
        sync_audit,
        json_salud,
        beta_bridge,
        args.fuente_usada,
    )

    # Escritura atomica de archivos exclusivos del Supervisor General
    write_json_atomic(repo_dir / CANONICAL_FILES["orden_general"], orden_general)
    if args.write_manifest:
        write_json_atomic(repo_dir / CANONICAL_FILES["manifest"], manifest)

    report = {
        "schema_version": SCHEMA_VERSION,
        "overall_status": overall_status,
        "fail_count": fail_count,
        "warn_count": warn_count,
        "manifest": manifest,
        "sync_audit": sync_audit,
        "json_salud": json_salud,
        "beta_bridge": beta_bridge,
        "orden_general": orden_general,
        "excel_audits": excel_audits,
        "json_statuses": json_statuses,
        "preguntas_11": preguntas,
    }

    write_json_atomic(repo_dir / args.out, report)

    print(
        f"[SUPERVISOR v{SCHEMA_VERSION}] status={overall_status} | ciclo={manifest['id_ciclo']} "
        f"| fuente={args.fuente_usada} | sync={sync_audit['status']} "
        f"| json_salud={json_salud['status']} | beta={beta_bridge['status']} "
        f"| orden={orden_general['estado']} | fails={fail_count} | warns={warn_count}"
    )
    print(
        f"  - JSON salud: {json_salud['status']} | http_451={json_salud['http_451_count']} "
        f"| taker0={json_salud['taker_cero_count']} | dup_carril={json_salud['duplicados_carril']} "
        f"| pase_overlap_vr={json_salud['pase_overlap_vr']} | autopsia_ok={json_salud['autopsia_base_unificada']} "
        f"| muestra_ok={json_salud['muestra_autopsia_ok']}"
    )
    print(
        f"  - Beta bridge: {beta_bridge['status']} | excel={beta_bridge.get('excel_archivo')} "
        f"| sync_ok={beta_bridge.get('excel_sync_ok')} | last_uid={beta_bridge.get('last_update_id')} "
        f"| abiertas={beta_bridge.get('posiciones_abiertas_count')} | motivos={beta_bridge.get('motivos')}"
    )
    for k, info in excel_audits.items():
        print(
            f"  - {info['file']}: {info['status']} (hojas={info['sheets_count']}, "
            f"err={len(info['error_cells'])}, xlfn={len(info['xlfn_formulas'])})"
        )
    for q in preguntas:
        if q["estado"] != "OK":
            print(f"  [Q{q['id']:02d} {q['estado']}] {q['respuesta']}")

    if args.strict and fail_count > 0:
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
