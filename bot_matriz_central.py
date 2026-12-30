#!/usr/bin/env python3
"""
bot_matriz_central.py (v6.7 - SYNC ALINEADO v5.27 + 17 HOJAS + CRUCE 3.3 / 4 / 6 / 15)
--------------------------------------------------------------------------------------
Sincroniza en vivo las 17 hojas oficiales de MATRIZ_CENTRAL_MAESTRA.xlsx:
1.  0_RESUMEN_EJECUTIVO
2.  1_POOL_VERDE_ACUMULATIVO
3.  1.1_ESPEJO_PASE_CAZADOR       (espejo de 12_PASE_PREEXPLOSION_DIA en Cazador V6)
4.  1.2_ANALISIS_VERDE            (espejo de 3_VERDES_ANALISIS en Auditoría v13)
5.  1.3_CARRIL_VERDE_A_ROJO       (renombrada desde 5_CARRIL_VERDE_A_ROJA)
6.  2_ETAPA2_AMARILLAS_SEGUIMIENTO
7.  2.1_AMARILLAS_POR_DIA         (espejo de 13_AMARILLAS_POR_DIA en Cazador V6)
8.  2.2_AMARILLAS_ANALISIS        (espejo de 4_AMARILLAS_ANALISIS en Auditoría v13)
9.  3_ETAPA3_ROJAS_EXPANSION
10. 3.1_ROJAS_POR_DIA             (espejo de 14_ROJAS_POR_DIA en Cazador V6)
11. 3.2_ROJAS_Y_COMPRIMIDAS       (espejo de 5_ROJAS_Y_COMPRIMIDAS en Auditoría v13)
12. 3.3_COMPRIMIDAS_TRADER        (espejo de 5B_COMPRIMIDAS_TRADER deduplicado + lectura por encabezado)
13. 15_COMPRIMIDAS_SEG_CONTINUO   (actualiza F:L vivo + col M '¿En Pre-Gatillo Hoy?' + A2 dinámico real)
14. 4_ETAPA4_ROJAS_PREGATILLO     (inyecta GATILLO_CONFIRMADO/PROMOVIDO faltantes de 3.3/6 y degrada vencidas)
15. 6_PRE_EXPLOSION_PROCESO       (unificada por día: 6_PREGATILLO_5M_CARRIL2 A:P sin corrimiento + 5D + 5E)
16. 7_AUTOPSIA_GANADORAS
17. 8_AUTOPSIA_ROJAS_MENSUAL
"""

from __future__ import annotations

import argparse
import concurrent.futures
from copy import copy
import json
import logging
import math
import os
import re
import shutil
import tempfile
import threading
import time
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple, overload
from urllib.error import HTTPError
from urllib.parse import quote

import openpyxl
from openpyxl.cell.cell import MergedCell
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

try:
    from zoneinfo import ZoneInfo
    ART_TZ = ZoneInfo("America/Argentina/Buenos_Aires")
except Exception:
    ART_TZ = timezone(timedelta(hours=-3))

BOT_NAME = "MATRIZ CENTRAL v6.7 SYNC-ALINEADO-v5.27"

# Separación estricta: Matriz Central NUNCA usa AUDIT_EXCEL_PATH como archivo propio
DEFAULT_EXCEL_FILE = os.getenv("MATRIZ_EXCEL_PATH", "MATRIZ_CENTRAL_MAESTRA.xlsx").strip()
DEFAULT_CAZADOR_FILE = os.getenv("CAZADOR_EXCEL_PATH", "HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx").strip()
DEFAULT_AUDITORIA_FILE = os.getenv(
    "AUDIT_EXCEL_PATH",
    "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v13_MATRIZ_CENTRAL.xlsx",
).strip()
DEFAULT_REPORTE_IA_FILE = os.getenv("REPORTE_IA_TACTICO_PATH", "reporte_ia_tactico.json").strip()
DEFAULT_SIGNALS_FILE = os.getenv("SIGNALS_JSON_PATH", "senales_en_vivo.json").strip()
_raw_state_json = (
    os.getenv("ESTADO_MATRIZ_JSON_PATH", "").strip()
    or os.getenv("STATE_JSON_PATH", "").strip()
    or "estado_matriz_central.json"
)
DEFAULT_STATE_JSON_FILE = (
    "estado_matriz_central.json"
    if Path(_raw_state_json).name.lower() == "estado_alertas_cripto.json"
    else _raw_state_json
)
DEFAULT_INTERVAL_MIN = float(os.getenv("REPORT_INTERVAL_MIN", "15"))
DEFAULT_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "-1003937091631").strip() or "-1003937091631"
_raw_tid = os.getenv("TELEGRAM_THREAD_ID", os.getenv("TELEGRAM_TOPIC_ID", "33812")).strip()
DEFAULT_THREAD_ID: Optional[int] = int(_raw_tid) if _raw_tid.isdigit() else 33812
DASHBOARD_BASE_URL = os.getenv("DASHBOARD_BASE_URL", "https://gregarious-frangollo-0346c5.netlify.app/").strip()

# Estados activos compatibles con Pre-Explosión v5.27 (2 escalones) + legacy
ESTADOS_GATILLO_ACTIVOS: Set[str] = {"GATILLO_CONFIRMADO", "PROMOVIDO_PRE_GATILLO"}
ESTADOS_VIGILANCIA: Set[str] = {"ARMADA_VIGILANCIA", "VIGILANCIA_CERCANA"}

# Nombres y orden oficial de las 17 pestañas
SHEET_ESPEJO_CAZADOR = "1.1_ESPEJO_PASE_CAZADOR"
SHEET_ANALISIS_VERDE = "1.2_ANALISIS_VERDE"
SHEET_CARRIL_VR = "1.3_CARRIL_VERDE_A_ROJO"
SHEET_CARRIL_VR_LEGACY = "5_CARRIL_VERDE_A_ROJA"

SHEET_AMARILLAS_DIA = "2.1_AMARILLAS_POR_DIA"
SHEET_AMARILLAS_ANALISIS = "2.2_AMARILLAS_ANALISIS"

SHEET_ROJAS_DIA = "3.1_ROJAS_POR_DIA"
SHEET_ROJAS_COMPRIMIDAS = "3.2_ROJAS_Y_COMPRIMIDAS"
SHEET_COMPRIMIDAS_TRADER = "3.3_COMPRIMIDAS_TRADER"

DESIRED_SHEET_ORDER: List[str] = [
    "0_RESUMEN_EJECUTIVO",
    "1_POOL_VERDE_ACUMULATIVO",
    SHEET_ESPEJO_CAZADOR,
    SHEET_ANALISIS_VERDE,
    SHEET_CARRIL_VR,
    "2_ETAPA2_AMARILLAS_SEGUIMIENTO",
    SHEET_AMARILLAS_DIA,
    SHEET_AMARILLAS_ANALISIS,
    "3_ETAPA3_ROJAS_EXPANSION",
    SHEET_ROJAS_DIA,
    SHEET_ROJAS_COMPRIMIDAS,
    SHEET_COMPRIMIDAS_TRADER,
    "15_COMPRIMIDAS_SEG_CONTINUO",
    "4_ETAPA4_ROJAS_PREGATILLO",
    "6_PRE_EXPLOSION_PROCESO",
    "7_AUTOPSIA_GANADORAS",
    "8_AUTOPSIA_ROJAS_MENSUAL",
]

EXCLUDED_HIGH_CAP: Set[str] = {
    "BTC", "ETH", "BNB", "SOL", "QNT", "COMP",
    "XRP", "ADA", "DOGE", "TRX",
    "USDT", "USDC", "FDUSD", "TUSD", "BUSD", "DAI", "USDE", "XUSD",
    "USDP", "USD1", "AEUR", "EURI", "RLUSD", "RWUSD", "BFUSD", "U",
    "USDG", "USDS", "PYUSD", "GBP", "TRY", "BRL", "ARS", "EUR",
    "PAXG", "XAUT", "WBTC", "WETH", "CBBTC", "WBETH", "WSTETH",
    "STETH", "RETH", "CBETH", "BNSOL",
}

WHITELIST_BX_REALES: Set[str] = {
    "BGB", "SCB", "ARB", "TRB", "CKB", "STX", "IMX",
}

EXCLUDED_SYNTHETIC_B: Set[str] = {
    "SOXLB", "SOXSB", "AXTIB", "BABAB", "BMNRB", "BNCB", "BOTB", "BRKBB",
    "CBRSB", "COHRB", "COINB", "CRCLB", "CRDOB", "CRWDB", "CRWVB", "CYPHB",
    "DELLB", "DJTB", "DRAMB", "FLNCB", "FRHCB", "FWDIB", "GLWB", "HOODB",
    "HPEB", "IBMB", "INTCB", "INTWB", "IRENB", "KORUB", "LITEB", "LLYB",
    "MINIMAXB", "MRNAB", "MRVLB", "MSTRB", "MUB", "MUUB", "MVLLB", "NBISB",
    "NVDAB", "POPMARTB", "SKDDB", "SKHYB", "SNDKB", "SNXXB", "AVGOB", "BEB",
    "QQQB", "TSLAB", "TSMB", "EWYB", "ANTB", "AAPLB", "AMZNB", "GOOGLB",
    "METAB", "MSFTB", "SQQQB", "TQQQB", "USARB", "SECZB", "AGPUB", "USDEB",
    "BBB", "ZHIPUB", "SHAZB", "ASTSB", "UVXYB", "STXB", "QNTB", "SKUUB",
}

EXCLUDED_FROZEN_DELISTED: Set[str] = {
    "CLV", "CREAM", "ELF", "ERN", "FLM", "HIFI", "HOOK", "KDA", "REN",
}

EXCLUDED_ALL: Set[str] = EXCLUDED_HIGH_CAP | EXCLUDED_SYNTHETIC_B | EXCLUDED_FROZEN_DELISTED

TIMEFRAMES = ["5m", "15m", "1h", "4h", "1d"]

WIN_THRESHOLD_PCT = float(os.getenv("WIN_THRESHOLD_PCT", "8.0"))
SL_PCT_DEFAULT = float(os.getenv("SL_PCT_DEFAULT", "0.035"))
TP1_PCT_DEFAULT = float(os.getenv("TP1_PCT_DEFAULT", "0.155"))
TP2_PCT_DEFAULT = float(os.getenv("TP2_PCT_DEFAULT", "0.235"))
MAX_BB_1H_COMPRESION_PCT = float(os.getenv("MAX_BB_1H_COMPRESION_PCT", "6.5"))
MAX_BB_WIDTH_OUTLIER_PCT = float(os.getenv("MAX_BB_WIDTH_OUTLIER_PCT", "50.0"))
MIN_VOL_24H_RADAR_VIVO = float(os.getenv("MIN_VOL_24H_RADAR_VIVO", "1500000.0"))
ORDERBOOK_WALL_MULTIPLIER = float(os.getenv("ORDERBOOK_WALL_MULTIPLIER", "4.0"))
MAX_TECH_SCAN_COINS = int(os.getenv("MAX_TECH_SCAN_COINS", "60"))
TECH_SCAN_WORKERS = max(1, min(6, int(os.getenv("TECH_SCAN_WORKERS", "4"))))

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] [matriz_central_v6] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("matriz_central_v6")


# ==============================================================================
# UTILIDADES BASE
# ==============================================================================
def ahora_art() -> datetime:
    return datetime.now(ART_TZ)


def _es_gatillo_activo(estado: Any) -> bool:
    return str(estado or "").strip().upper() in ESTADOS_GATILLO_ACTIVOS


def _mapear_columnas_fila(ws: openpyxl.worksheet.worksheet.Worksheet, header_row: int = 5) -> Dict[str, int]:
    """Mapea nombre_encabezado_normalizado -> índice 1-based para evitar corrimientos."""
    out: Dict[str, int] = {}
    for c in range(1, ws.max_column + 1):
        val = str(ws.cell(header_row, c).value or "").strip().lower()
        if val:
            out[val] = c
    return out


def _get_col(col_map: Dict[str, int], candidatos: Tuple[str, ...], fallback: int) -> int:
    for cand in candidatos:
        key = cand.lower()
        if key in col_map:
            return col_map[key]
    return fallback


def _set_cell_safe(ws: openpyxl.worksheet.worksheet.Worksheet, row: int, col: int, value: Any) -> None:
    cell = ws.cell(row, col)
    if isinstance(cell, MergedCell):
        return
    cell.value = value


def _first_not_none(*vals: Any) -> Any:
    for v in vals:
        if v is not None:
            return v
    return None


@overload
def safe_float(val: Any, default: float = 0.0) -> float: ...


@overload
def safe_float(val: Any, default: None) -> Optional[float]: ...


def safe_float(val: Any, default: Optional[float] = 0.0) -> Optional[float]:
    if val is None:
        return default
    if isinstance(val, (int, float)):
        fval = float(val)
        return fval if not (math.isnan(fval) or math.isinf(fval)) else default
    s = str(val).strip()
    if not s or s in ("-", "N/A", "N/D", "NAN", "None", "null", "—"):
        return default
    if "/" in s:
        try:
            return float(s.split("/")[0].strip())
        except Exception:
            return default
    s = s.replace(",", "").replace("%", "").replace("$", "").strip()
    try:
        fval = float(s)
        return fval if not (math.isnan(fval) or math.isinf(fval)) else default
    except Exception:
        return default


def _fmt_fecha_10(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    s = str(val).strip()
    return s[:10] if len(s) >= 10 else s


def _fmt_opt_metric(val: Any, fmt: str, suffix: str = "") -> str:
    if val is None:
        return "N/D"
    fval = safe_float(val, None)
    if fval is None:
        return "N/D"
    return f"{fval:{fmt}}{suffix}"


def _fmt_signed_pct(val: Any) -> str:
    fval = safe_float(val, None)
    if fval is None:
        return "N/D"
    return f"{fval:+.2f}%"


def normalizar_max_subida_pct(val: Any, es_ratio: bool = False) -> float:
    if val is None:
        return 0.0
    if isinstance(val, str):
        s = val.strip()
        if not s or s in ("-", "N/A", "N/D", "NAN", "None", "null", "—"):
            return 0.0
        has_pct = "%" in s
        fval = safe_float(s, 0.0)
        if has_pct:
            return fval
        return fval * 100.0 if es_ratio else fval
    fval = safe_float(val, 0.0)
    if fval == 0.0:
        return 0.0
    return fval * 100.0 if es_ratio else fval


def es_relleno_neutro_5m(bb_1h: Optional[float], vol_5m_mult: Optional[float], taker_buy_pct: Optional[float]) -> bool:
    return bool((bb_1h in (None, 0.0)) and (vol_5m_mult in (None, 1.0)) and (taker_buy_pct in (None, 50.0)))


def normalize_coin(raw: Any) -> str:
    s = str(raw or "").strip().upper()
    if not s or s in ("NAN", "NONE", "NULL", "-", "0", "MONEDA", "TICKER", "SYMBOL", "NOMBRE"):
        return ""
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    s = s.strip()
    if not s.isascii() or not re.fullmatch(r"[A-Z0-9]+", s):
        return ""
    if s.isdigit():
        return ""
    if s in EXCLUDED_ALL:
        return ""
    if len(s) >= 5 and s.endswith("B") and s[:-1].isalpha() and s not in WHITELIST_BX_REALES:
        if s in EXCLUDED_SYNTHETIC_B or s.endswith(("XB", "LB", "SB", "AB", "DB", "KB", "TB", "NB", "MB", "RB")):
            return ""
    return s


def calcular_niveles_spot(precio_actual: float, sl_pct: float = SL_PCT_DEFAULT, tp1_pct: float = TP1_PCT_DEFAULT, tp2_pct: float = TP2_PCT_DEFAULT) -> Tuple[float, float, float]:
    if precio_actual <= 0:
        return 0.0, 0.0, 0.0
    return (
        round(precio_actual * (1.0 - sl_pct), 8),
        round(precio_actual * (1.0 + tp1_pct), 8),
        round(precio_actual * (1.0 + tp2_pct), 8),
    )


def _regenerar_consejo_entrada(
    prev_text: str,
    precio: float,
    ob_ratio: Optional[float],
    sl_val: float,
    tp1_val: float,
    es_disparo: bool = False,
) -> str:
    if precio <= 0:
        return prev_text
    ob_txt = f"{ob_ratio:.2f}" if ob_ratio is not None else "N/D"
    sl_txt = f"${sl_val:.5f}" if sl_val > 0 else "N/D"
    tp1_txt = f"${tp1_val:.5f}" if tp1_val > 0 else "N/D"
    if es_disparo or "DISPARO" in (prev_text or "").upper():
        cebo = precio * 0.985
        return f"🎯 DISPARO VIVO: 50% mercado (${precio:.5f}) + 50% cebo -1.5% (${cebo:.5f}) | OB {ob_txt} | SL {sl_txt} -> TP1 {tp1_txt}"
    cebo = precio * 0.98
    prefix = prev_text.split("| Cebo")[0].strip() if "| Cebo" in (prev_text or "") else "⏳ RELEVO"
    return f"{prefix} | Cebo Limit -2.0% (${cebo:.5f}) | OB {ob_txt} | SL {sl_txt} -> TP1 {tp1_txt}"


def construir_url_dashboard(symbol: str, price: float, change_24h: float) -> str:
    coin = symbol.replace("USDT", "") if symbol.endswith("USDT") else symbol
    base = DASHBOARD_BASE_URL if DASHBOARD_BASE_URL.endswith("/") else f"{DASHBOARD_BASE_URL}/"
    return f"{base}?coin={quote(coin)}&price={price}&change={change_24h}"


def parse_telegram_target(raw_target: str, raw_topic: Optional[int] = None) -> Tuple[str, Optional[int]]:
    s = (raw_target or DEFAULT_CHAT_ID).strip()
    m = re.search(r"t\.me/c/(\d+)(?:/(\d+))?", s)
    if m:
        cid = f"-100{m.group(1)}"
        tid = raw_topic if raw_topic is not None else (int(m.group(2)) if m.group(2) else DEFAULT_THREAD_ID)
        return cid, tid
    return s, (raw_topic if raw_topic is not None else DEFAULT_THREAD_ID)


def escribir_json_atomico(target_path: Path, payload: Dict[str, Any]) -> None:
    target_path.parent.mkdir(parents=True, exist_ok=True)
    serialized = json.dumps(payload, ensure_ascii=False, indent=2)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{target_path.name}.", suffix=".tmp", dir=str(target_path.parent))
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            fh.write(serialized)
            fh.flush()
            os.fsync(fh.fileno())
        if tmp_path.stat().st_size <= 0:
            raise IOError(f"Archivo JSON temporal vacío: {tmp_path.name}")
        os.replace(str(tmp_path), str(target_path))
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except Exception:
                pass
        raise


def guardar_excel_atomico(wb: openpyxl.Workbook, target_path: Path) -> None:
    target_path.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{target_path.name}.", suffix=".tmp.xlsx", dir=str(target_path.parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        wb.save(tmp_path)
        if not tmp_path.exists() or tmp_path.stat().st_size <= 0:
            raise IOError(f"Archivo Excel temporal vacío: {tmp_path.name}")
        os.replace(str(tmp_path), str(target_path))
    except Exception:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except Exception:
                pass
        raise


# ==============================================================================
# CLONADO ESPEJO, DEDUPLICACIÓN 3.3 Y RECONSTRUCCIÓN DE 6_PRE_EXPLOSION_PROCESO
# ==============================================================================
def clonar_hoja_espejo(
    wb_dst: openpyxl.Workbook,
    src_excel_path: Optional[Path],
    src_sheet_name: str,
    dst_sheet_name: str,
    tab_color: Optional[str] = None,
) -> bool:
    """Clona exactamente una hoja desde otro Excel (valores, estilos, filtros y tamaños)."""
    if not src_excel_path or not src_excel_path.exists():
        logger.warning("Espejo omitido (%s): no existe %s", dst_sheet_name, src_excel_path)
        return False

    wb_src_f: Optional[openpyxl.Workbook] = None
    wb_src_v: Optional[openpyxl.Workbook] = None
    try:
        wb_src_f = openpyxl.load_workbook(src_excel_path, data_only=False)
        if src_sheet_name not in wb_src_f.sheetnames:
            logger.warning("Espejo omitido (%s): falta hoja %s en %s", dst_sheet_name, src_sheet_name, src_excel_path.name)
            return False

        ws_src_f = wb_src_f[src_sheet_name]
        wb_src_v = openpyxl.load_workbook(src_excel_path, data_only=True)
        ws_src_v = wb_src_v[src_sheet_name]

        if dst_sheet_name in wb_dst.sheetnames:
            del wb_dst[dst_sheet_name]

        ws_dst = wb_dst.create_sheet(title=dst_sheet_name)
        if tab_color:
            ws_dst.sheet_properties.tabColor = tab_color
        ws_dst.views.sheetView[0].showGridLines = ws_src_f.views.sheetView[0].showGridLines

        formulas_conv = 0
        for row in ws_src_f.iter_rows():
            for cell in row:
                val = cell.value
                if isinstance(val, str) and val.startswith("=") and "!" in val:
                    val = ws_src_v.cell(cell.row, cell.column).value
                    formulas_conv += 1
                nc = ws_dst.cell(row=cell.row, column=cell.column, value=val)
                if cell.has_style:
                    nc.font = copy(cell.font)
                    nc.fill = copy(cell.fill)
                    nc.border = copy(cell.border)
                    nc.alignment = copy(cell.alignment)
                    nc.number_format = cell.number_format

        for rng in ws_src_f.merged_cells.ranges:
            ws_dst.merge_cells(str(rng))

        for col_letter, dim in ws_src_f.column_dimensions.items():
            if dim.width is not None:
                ws_dst.column_dimensions[col_letter].width = dim.width
            ws_dst.column_dimensions[col_letter].hidden = dim.hidden

        for row_idx, dim in ws_src_f.row_dimensions.items():
            if dim.height is not None:
                ws_dst.row_dimensions[row_idx].height = dim.height

        if ws_src_f.auto_filter and ws_src_f.auto_filter.ref:
            ws_dst.auto_filter.ref = ws_src_f.auto_filter.ref

        logger.info(
            "Espejo actualizado: %s <- %s!%s (%dx%d | formulas_ext=%d)",
            dst_sheet_name, src_excel_path.name, src_sheet_name,
            ws_src_f.max_row, ws_src_f.max_column, formulas_conv,
        )
        return True
    except Exception as exc:
        logger.warning("Error clonando espejo %s desde %s: %s", dst_sheet_name, src_excel_path.name, exc)
        return False
    finally:
        if wb_src_f is not None:
            wb_src_f.close()
        if wb_src_v is not None:
            wb_src_v.close()


def deduplicar_hoja_33(wb: openpyxl.Workbook) -> int:
    """Elimina filas duplicadas por moneda en 3.3_COMPRIMIDAS_TRADER y renumera Rank_Urgencia."""
    if SHEET_COMPRIMIDAS_TRADER not in wb.sheetnames:
        return 0
    ws = wb[SHEET_COMPRIMIDAS_TRADER]
    vistos: Set[str] = set()
    rows_to_delete: List[int] = []

    for r in range(5, ws.max_row + 1):
        mon_raw = ws.cell(r, 2).value
        if mon_raw is None or not str(mon_raw).strip():
            continue
        mon = str(mon_raw).strip().upper()
        if mon in vistos:
            rows_to_delete.append(r)
        else:
            vistos.add(mon)

    for r in reversed(rows_to_delete):
        ws.delete_rows(r, 1)

    rank = 1
    for r in range(5, ws.max_row + 1):
        mon_raw = ws.cell(r, 2).value
        if mon_raw is None or not str(mon_raw).strip():
            continue
        _set_cell_safe(ws, r, 1, rank)
        rank += 1

    if ws.auto_filter and ws.auto_filter.ref and (rank - 1) > 0:
        last_col = get_column_letter(ws.max_column)
        ws.auto_filter.ref = f"A4:{last_col}{4 + rank - 1}"

    if rows_to_delete:
        logger.info("3.3_COMPRIMIDAS_TRADER deduplicada: %d fila(s) repetida(s) eliminada(s) (%d únicas).", len(rows_to_delete), rank - 1)
    return len(rows_to_delete)


def leer_mapa_pregatillo_desde_33(wb: openpyxl.Workbook) -> Dict[str, Dict[str, Any]]:
    """Respaldo: lee mapa de monedas activas desde 3.3_COMPRIMIDAS_TRADER por encabezado."""
    out: Dict[str, Dict[str, Any]] = {}
    if SHEET_COMPRIMIDAS_TRADER not in wb.sheetnames:
        return out
    ws = wb[SHEET_COMPRIMIDAS_TRADER]
    cmap = _mapear_columnas_fila(ws, header_row=4)

    c_rank = _get_col(cmap, ("rank_urgencia", "rank"), 1)
    c_mon = _get_col(cmap, ("moneda",), 2)
    c_carril = _get_col(cmap, ("carril_origen", "carril origen"), 3)
    c_estado = _get_col(cmap, ("estado_pase_pregatillo", "estado_pase", "estado pase"), 5)
    c_urg = _get_col(cmap, ("urg_efectiva", "urg. efect."), 6)
    c_bb = _get_col(cmap, ("bb_width_1h_pct", "bb width 1h %", "bb 1h (%)", "bb_width_1h"), 8)
    c_precio = _get_col(cmap, ("precio_actual", "precio actual", "precio actual ($)"), 10)
    c_chk15 = _get_col(cmap, ("checks_15m", "checks 15m"), 11)
    c_ob = _get_col(cmap, ("ob_ratio", "ob ratio"), 12)
    c_al5m = _get_col(cmap, ("alineacion_5m", "alineación 5m", "alin. 5m"), 13)
    c_flags = _get_col(cmap, ("flags_calidad", "flags"), 19)

    for r in range(5, ws.max_row + 1):
        mon_raw = ws.cell(r, c_mon).value
        if not mon_raw:
            continue
        mon = normalize_coin(mon_raw)
        if not mon or mon in out:
            continue
        flags_txt = str(ws.cell(r, c_flags).value or "").strip().upper()
        estado_pase = str(ws.cell(r, c_estado).value or "").strip()
        if _es_gatillo_activo(estado_pase) and "SL_TOCADO_HOY" in flags_txt:
            estado_pase = "ARMADA_VIGILANCIA"
        out[mon] = {
            "Rank": int(safe_float(ws.cell(r, c_rank).value, len(out) + 1)),
            "Moneda": mon,
            "Carril_Origen": ws.cell(r, c_carril).value,
            "Estado_Pase": estado_pase,
            "Urg_Efectiva": safe_float(ws.cell(r, c_urg).value, 0.0),
            "BB_Width_1h": safe_float(ws.cell(r, c_bb).value, None),
            "Precio_Actual": safe_float(ws.cell(r, c_precio).value, 0.0),
            "Checks_15m": ws.cell(r, c_chk15).value,
            "OB_Ratio": safe_float(ws.cell(r, c_ob).value, None),
            "Alineacion_5m": str(ws.cell(r, c_al5m).value or "").strip(),
            "Flags": flags_txt,
        }
    return out


def construir_hoja_6_unificada_por_dia(
    wb_dst: openpyxl.Workbook,
    auditoria_path: Optional[Path],
    header_tag: str,
    tickers_24h: Dict[str, Dict[str, float]],
) -> Tuple[int, Dict[str, Dict[str, Any]]]:
    """
    Construye 6_PRE_EXPLOSION_PROCESO unificando desde Auditoría v13 (sin recalcular):
    - 6_PREGATILLO_5M_CARRIL2 (bloque superior A:P por nombre de columna, deduplicado)
    - 5D_SEGUIMIENTO_ROJAS_DIARIO (registro diario ordenado más reciente arriba)
    - 5E_TESOROS_CICLO_COMPLETO (enriquecimiento Días Roja->Win, Máx. Hist., Fase)
    Retorna (cantidad_registros, pregat_map).
    """
    if not auditoria_path or not auditoria_path.exists():
        return 0, {}

    wb_aud: Optional[openpyxl.Workbook] = None
    try:
        wb_aud = openpyxl.load_workbook(auditoria_path, data_only=True)
        req_sheets = ("6_PREGATILLO_5M_CARRIL2", "5D_SEGUIMIENTO_ROJAS_DIARIO", "5E_TESOROS_CICLO_COMPLETO")
        if not all(s in wb_aud.sheetnames for s in req_sheets):
            logger.warning("Faltan hojas para reconstruir 6_PRE_EXPLOSION_PROCESO desde %s", auditoria_path.name)
            return 0, {}

        # 1) Bloque superior: activas en 6_PREGATILLO_5M_CARRIL2 (lectura por encabezado, sin corrimientos)
        ws6p = wb_aud["6_PREGATILLO_5M_CARRIL2"]
        cmap = _mapear_columnas_fila(ws6p, header_row=5)

        c_rank = _get_col(cmap, ("rank",), 1)
        c_mon = _get_col(cmap, ("moneda",), 2)
        c_carril = _get_col(cmap, ("carril_origen", "carril origen"), 3)
        c_estado = _get_col(cmap, ("estado_pase", "estado pase"), 4)
        c_urg = _get_col(cmap, ("urg_efectiva", "urg. efect."), 5)
        c_precio = _get_col(cmap, ("precio actual", "precio actual ($)"), 6)
        c_chk15 = _get_col(cmap, ("checks 15m",), 7)
        c_ob = _get_col(cmap, ("ob ratio",), 8)
        c_bb = _get_col(cmap, ("bb width 1h %", "bb 1h (%)"), 9)
        c_bbtend = _get_col(cmap, ("bb tend",), 10)
        c_al5m = _get_col(cmap, ("alineación 5m", "alineacion 5m", "alin. 5m"), 11)
        c_ema5m = _get_col(cmap, ("emas 5m",), 12)
        c_macd = _get_col(cmap, ("macd 5m",), 13)
        c_vol5m = _get_col(cmap, ("vol pico 5m", "vol surge 5m"), 14)
        c_taker = _get_col(cmap, ("taker buy %",), 15)
        c_rsi1h = _get_col(cmap, ("rsi 1h",), 16)
        c_flags = _get_col(cmap, ("flags",), 18)

        pregat_rows: List[Dict[str, Any]] = []
        vistos_pg: Set[str] = set()
        for r in range(6, ws6p.max_row + 1):
            rank = ws6p.cell(r, c_rank).value
            mon = ws6p.cell(r, c_mon).value
            if str(rank or "").strip().upper().startswith(("2.", "3.", "CALIBRACIÓN", "HISTORIAL_APPEND_ONLY")):
                break
            if isinstance(rank, (int, float)) and mon:
                mon_norm = str(mon).strip().upper()
                if mon_norm in vistos_pg:
                    continue
                vistos_pg.add(mon_norm)
                p_live = safe_float(tickers_24h.get(mon_norm, {}).get("lastPrice"), 0.0)
                flags_pg = str(ws6p.cell(r, c_flags).value or "").strip().upper()
                est_pg = str(ws6p.cell(r, c_estado).value or "").strip()
                if _es_gatillo_activo(est_pg) and "SL_TOCADO_HOY" in flags_pg:
                    est_pg = "ARMADA_VIGILANCIA"
                pregat_rows.append({
                    "Rank": len(pregat_rows) + 1,
                    "Moneda": mon_norm,
                    "Carril_Origen": ws6p.cell(r, c_carril).value,
                    "Estado_Pase": est_pg,
                    "Urg_Efectiva": ws6p.cell(r, c_urg).value,
                    "Precio_Actual": p_live if p_live > 0 else ws6p.cell(r, c_precio).value,
                    "Checks_15m": ws6p.cell(r, c_chk15).value,
                    "OB_Ratio": ws6p.cell(r, c_ob).value,
                    "BB_Width_1h": ws6p.cell(r, c_bb).value,
                    "BB_Tend": ws6p.cell(r, c_bbtend).value,
                    "Alineacion_5m": ws6p.cell(r, c_al5m).value,
                    "EMAs_5m": ws6p.cell(r, c_ema5m).value,
                    "MACD_5m": ws6p.cell(r, c_macd).value,
                    "Vol_Surge_5m": ws6p.cell(r, c_vol5m).value,
                    "Taker_Buy_Pct": ws6p.cell(r, c_taker).value,
                    "RSI_1H": ws6p.cell(r, c_rsi1h).value,
                    "Flags": flags_pg,
                })
        pregat_map = {x["Moneda"]: x for x in pregat_rows}
        wb_aud.close()
        wb_aud = None

        # 2) Base diaria 5D y enriquecimiento 5E
        df_5d = pd.read_excel(auditoria_path, sheet_name="5D_SEGUIMIENTO_ROJAS_DIARIO", header=3)
        df_5d["Fecha_Roja"] = df_5d["Fecha_Roja"].astype(str).str[:10]
        df_5d = df_5d[df_5d["Fecha_Roja"].str.match(r"^\d{4}-\d{2}-\d{2}$")].copy()
        df_5d["Moneda_Norm"] = df_5d["Moneda"].astype(str).str.strip().str.upper()
        df_5d = df_5d.sort_values(by=["Fecha_Roja", "Moneda_Norm"], ascending=[False, True]).reset_index(drop=True)

        df_5e = pd.read_excel(auditoria_path, sheet_name="5E_TESOROS_CICLO_COMPLETO", header=3)
        df_5e["Moneda_Norm"] = df_5e["Moneda"].astype(str).str.strip().str.upper()
        tesoros_map = df_5e.drop_duplicates("Moneda_Norm").set_index("Moneda_Norm").to_dict("index")

        # 3) Crear hoja 6_PRE_EXPLOSION_PROCESO limpia y estilizada (A:P arriba, A:M abajo)
        target_name = "6_PRE_EXPLOSION_PROCESO"
        if target_name in wb_dst.sheetnames:
            del wb_dst[target_name]
        ws = wb_dst.create_sheet(title=target_name)
        ws.sheet_properties.tabColor = "0284C7"
        ws.views.sheetView[0].showGridLines = True

        title_fill = PatternFill("solid", fgColor="0F172A")
        sub_fill = PatternFill("solid", fgColor="0284C7")
        sec_fill = PatternFill("solid", fgColor="1E3A8A")
        hdr_fill = PatternFill("solid", fgColor="1E293B")
        day_fill = PatternFill("solid", fgColor="E0F2FE")
        win_fill = PatternFill("solid", fgColor="DCFCE7")
        warn_fill = PatternFill("solid", fgColor="FEF9C3")
        loss_fill = PatternFill("solid", fgColor="FEE2E2")
        thin = Side(style="thin", color="CBD5E1")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        f_title = Font(name="Arial", size=12, bold=True, color="FFFFFF")
        f_sub = Font(name="Arial", size=9, italic=True, color="FFFFFF")
        f_sec = Font(name="Arial", size=10, bold=True, color="FFFFFF")
        f_hdr = Font(name="Arial", size=9, bold=True, color="FFFFFF")
        f_data = Font(name="Arial", size=9, color="0F172A")
        f_day = Font(name="Arial", size=9, bold=True, color="0369A1")

        ws.merge_cells("A1:P1")
        ws["A1"] = "ETAPA 6 • PRE-EXPLOSIÓN PROCESO UNIFICADO POR DÍA (PRE-GATILLO 5M + ROJAS DIARIAS + TESOROS)"
        ws["A1"].fill = title_fill
        ws["A1"].font = f_title
        ws["A1"].alignment = Alignment(vertical="center", horizontal="left", indent=1)
        ws.row_dimensions[1].height = 26

        ws.merge_cells("A2:P2")
        ws["A2"] = f"{header_tag} | {len(pregat_rows)} activas Pre-Gatillo • {len(df_5d)} eventos ({df_5d['Fecha_Roja'].nunique()} días)"
        ws["A2"].fill = sub_fill
        ws["A2"].font = f_sub
        ws["A2"].alignment = Alignment(vertical="center", horizontal="left", indent=1)
        ws.row_dimensions[2].height = 18

        ws.merge_cells("A4:P4")
        ws["A4"] = f"1. ACTIVAS EN PRE-GATILLO 5M ({len(pregat_rows)} MONEDAS ÚNICAS • SYNC 6_PREGATILLO_5M_CARRIL2 v5.27)"
        ws["A4"].fill = sec_fill
        ws["A4"].font = f_sec
        ws["A4"].alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[4].height = 21

        hdr1 = [
            "Rank", "Moneda", "Carril Origen", "Estado Pase", "Urg. Efect.", "Precio Actual ($)",
            "Checks 15m", "OB Ratio", "BB 1h (%)", "BB Tend", "Alin. 5m", "EMAs 5m",
            "MACD 5m", "Vol Pico 5m", "Taker Buy %", "RSI 1H",
        ]
        for c, h in enumerate(hdr1, 1):
            cell = ws.cell(5, c, h)
            cell.fill = hdr_fill
            cell.font = f_hdr
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
        ws.row_dimensions[5].height = 20

        r_cur = 6
        for item in pregat_rows:
            vals = [
                item["Rank"], item["Moneda"], item["Carril_Origen"], item["Estado_Pase"],
                item["Urg_Efectiva"], item["Precio_Actual"], item["Checks_15m"], item["OB_Ratio"],
                item["BB_Width_1h"], item["BB_Tend"], item["Alineacion_5m"], item["EMAs_5m"],
                item["MACD_5m"], item["Vol_Surge_5m"], item["Taker_Buy_Pct"], item["RSI_1H"],
            ]
            for c, v in enumerate(vals, 1):
                cell = ws.cell(r_cur, c, v)
                cell.font = f_data
                cell.border = border
                cell.alignment = Alignment(horizontal="center" if c not in (3, 4, 12, 13) else "left", vertical="center")
                if c == 6:
                    cell.number_format = "$0.000000"
                if c == 4:
                    est_up = str(item["Estado_Pase"]).upper()
                    if _es_gatillo_activo(est_up):
                        cell.fill = win_fill
                    elif est_up in ESTADOS_VIGILANCIA:
                        cell.fill = warn_fill
            r_cur += 1

        r_cur += 1
        ws.merge_cells(start_row=r_cur, start_column=1, end_row=r_cur, end_column=13)
        ws.cell(r_cur, 1, "2. REGISTRO DIARIO UNIFICADO DE ROJAS Y PROCESO (5D + ENRIQUECIDO CON 5E TESOROS Y 6 PRE-GATILLO 5M)")
        ws.cell(r_cur, 1).fill = sec_fill
        ws.cell(r_cur, 1).font = f_sec
        ws.cell(r_cur, 1).alignment = Alignment(vertical="center", indent=1)
        ws.row_dimensions[r_cur].height = 21
        r_cur += 1

        hdr2 = [
            "Fecha", "Moneda", "Veces Roja", "Precio Detec. ($)", "Máx. Sub. Día (%)",
            "Estado Ganadora", "Diagnóstico", "Pasa Pre-Gatillo 5m",
            "En 6_PreGatillo (Rank)", "Días Roja→Win (5E)", "Máx. Hist. % (5E)",
            "Fase / Experiencia (5E)", "Estado Gráfico Hoy",
        ]
        for c, h in enumerate(hdr2, 1):
            cell = ws.cell(r_cur, c, h)
            cell.fill = hdr_fill
            cell.font = f_hdr
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = border
        ws.row_dimensions[r_cur].height = 22
        r_cur += 1

        counts_by_date = df_5d["Fecha_Roja"].value_counts().to_dict()
        last_date = None
        for _, row in df_5d.iterrows():
            f_str = row["Fecha_Roja"]
            mon = row["Moneda_Norm"]
            if f_str != last_date:
                cnt = int(counts_by_date.get(f_str, 0))
                ws.merge_cells(start_row=r_cur, start_column=1, end_row=r_cur, end_column=13)
                dc = ws.cell(r_cur, 1, f"📅 {f_str}  ({cnt} monedas)")
                dc.fill = day_fill
                dc.font = f_day
                dc.alignment = Alignment(vertical="center", indent=1)
                ws.row_dimensions[r_cur].height = 18
                r_cur += 1
                last_date = f_str

            pg = pregat_map.get(mon)
            pg_txt = f"#{pg['Rank']} • {pg['Alineacion_5m']}" if pg else "-"
            ts = tesoros_map.get(mon, {})
            vals = [
                f_str, mon, row["Veces_Roja_Hist"], row["Precio_Deteccion ($)"], row["Max_Subida_Pct"],
                row["Estado_Ganadora"], row["Diagnostico_Falso_Rojo"], row["Pasa_A_Pre_Gatillo_5m"],
                pg_txt, ts.get("Dias_Roja_A_Win", "-"), ts.get("Max_Subida_Hist_Pct", "-"),
                ts.get("Fase_Y_Experiencia", "-"), row["Estado_Grafico_Hoy"],
            ]
            for c, v in enumerate(vals, 1):
                cell = ws.cell(r_cur, c, v)
                cell.font = f_data
                cell.border = border
                cell.alignment = Alignment(horizontal="center" if c in (1, 2, 3, 4, 5, 9, 10, 11) else "left", vertical="center")
                if c == 4 and pd.notna(v):
                    cell.number_format = "$0.000000"
                if c == 6:
                    est_g = str(row["Estado_Ganadora"] or "").upper()
                    if "GANADORA" in est_g:
                        cell.fill = win_fill
                    elif "FALSO ROJO" in est_g:
                        cell.fill = loss_fill
                if c == 9 and pg is not None:
                    cell.fill = warn_fill
            r_cur += 1

        widths = [13, 12, 16, 18, 13, 24, 24, 22, 18, 16, 15, 32, 30, 14, 13, 10]
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w

        logger.info(
            "6_PRE_EXPLOSION_PROCESO unificada (A:P): %d activas Pre-Gatillo (únicas) + %d eventos diarios (%d días).",
            len(pregat_rows), len(df_5d), df_5d["Fecha_Roja"].nunique(),
        )
        return len(pregat_rows) + len(df_5d), pregat_map
    except Exception as exc:
        logger.warning("No se pudo reconstruir 6_PRE_EXPLOSION_PROCESO unificada: %s", exc)
        return 0, {}
    finally:
        if wb_aud is not None:
            wb_aud.close()


def asegurar_nombre_y_orden_pestanas(wb: openpyxl.Workbook) -> None:
    """Garantiza el renombre 5_CARRIL_VERDE_A_ROJA -> 1.3_CARRIL_VERDE_A_ROJO y el orden oficial de 17 hojas."""
    if SHEET_CARRIL_VR_LEGACY in wb.sheetnames and SHEET_CARRIL_VR not in wb.sheetnames:
        wb[SHEET_CARRIL_VR_LEGACY].title = SHEET_CARRIL_VR
        logger.info("Hoja renombrada: %s -> %s", SHEET_CARRIL_VR_LEGACY, SHEET_CARRIL_VR)

    ordered = [wb[n] for n in DESIRED_SHEET_ORDER if n in wb.sheetnames]
    for s in wb.worksheets:
        if s.title not in DESIRED_SHEET_ORDER:
            ordered.append(s)
    wb._sheets = ordered


def _resolver_ruta_auditoria(auditoria_path: Optional[Path]) -> Optional[Path]:
    for cand in (
        auditoria_path,
        Path(DEFAULT_AUDITORIA_FILE),
        Path("AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v13_MATRIZ_CENTRAL.xlsx"),
    ):
        if cand and cand.exists():
            return cand
    cands = sorted(Path(".").glob("AUDITORIA_MAESTRA_UNIFICADA_*v13_MATRIZ_CENTRAL*.xlsx"))
    return cands[-1] if cands else None


# ==============================================================================
# INDICADORES TÉCNICOS
# ==============================================================================
def sma(values: List[float], period: int) -> Optional[float]:
    if len(values) < period or period <= 0:
        return None
    return sum(values[-period:]) / period


def ema_series(values: List[float], period: int) -> List[Optional[float]]:
    if not values or period <= 0 or len(values) < period:
        return [None] * len(values)
    k = 2.0 / (period + 1.0)
    seed = sum(values[:period]) / period
    out: List[Optional[float]] = [None] * (period - 1) + [seed]
    prev = seed
    for price in values[period:]:
        curr = (price - prev) * k + prev
        out.append(curr)
        prev = curr
    return out


def rsi_latest(closes: List[float], period: int = 14) -> Optional[float]:
    if len(closes) <= period:
        return None
    gains = [max(closes[i] - closes[i - 1], 0.0) for i in range(1, len(closes))]
    losses = [max(closes[i - 1] - closes[i], 0.0) for i in range(1, len(closes))]
    avg_gain = sum(gains[:period]) / period
    avg_loss = sum(losses[:period]) / period
    for i in range(period, len(gains)):
        avg_gain = (avg_gain * (period - 1) + gains[i]) / period
        avg_loss = (avg_loss * (period - 1) + losses[i]) / period
    if avg_loss == 0.0:
        return 100.0 if avg_gain > 0 else 50.0
    return 100.0 - (100.0 / (1.0 + (avg_gain / avg_loss)))


def bollinger_latest(values: List[float], period: int = 20, mult: float = 2.0) -> Dict[str, Optional[float]]:
    if len(values) < period or period <= 1:
        return {"width_pct": None, "percent_b": None}
    win = values[-period:]
    mid = sum(win) / period
    if mid <= 0:
        return {"width_pct": None, "percent_b": None}
    std = math.sqrt(sum((x - mid) ** 2 for x in win) / period)
    upper = mid + mult * std
    lower = mid - mult * std
    width_pct = (upper - lower) / mid * 100.0
    if width_pct < 0 or width_pct > MAX_BB_WIDTH_OUTLIER_PCT:
        width_pct = None
    span = upper - lower
    pct_b = ((values[-1] - lower) / span) if span > 0 else None
    return {
        "width_pct": round(width_pct, 2) if width_pct is not None else None,
        "percent_b": round(pct_b, 3) if pct_b is not None else None,
    }


def supertrend_latest(highs: List[float], lows: List[float], closes: List[float], period: int = 10, multiplier: float = 3.0) -> Optional[str]:
    n = len(closes)
    if n < period + 1 or not (len(highs) == len(lows) == n):
        return None
    trs = [max(highs[i] - lows[i], abs(highs[i] - closes[i - 1]), abs(lows[i] - closes[i - 1])) for i in range(1, n)]
    if len(trs) < period:
        return None
    atr = sum(trs[-period:]) / period
    hl2 = (highs[-1] + lows[-1]) / 2.0
    if closes[-1] > hl2 + multiplier * atr:
        return "ALCISTA"
    if closes[-1] < hl2 - multiplier * atr:
        return "BAJISTA"
    return "ALCISTA" if closes[-1] >= hl2 else "BAJISTA"


def analizar_libro_ordenes(orderbook: Dict[str, Any], current_price: float) -> Dict[str, Any]:
    bids = orderbook.get("bids", [])
    asks = orderbook.get("asks", [])
    bid_qtys = [float(b[1]) for b in bids if len(b) >= 2]
    ask_qtys = [float(a[1]) for a in asks if len(a) >= 2]
    total_bid = sum(bid_qtys[:20])
    total_ask = sum(ask_qtys[:20])
    imb = (total_bid / total_ask) if total_ask > 0 else 1.0
    denom = total_bid + total_ask
    taker_buy_pct: Optional[float] = round((total_bid / denom) * 100.0, 1) if denom > 0 else None
    return {
        "imbalance_bid_ask": round(imb, 2),
        "taker_buy_pct": taker_buy_pct,
        "precio_referencia": current_price,
    }


def calcular_alineacion_5m(precio: float, cambio_24h: float, tf_data: Dict[str, Dict[str, Any]], ob: Dict[str, Any]) -> Tuple[int, str]:
    puntos = 0
    tf15 = tf_data.get("15m", {})
    tf1h = tf_data.get("1h", {})
    tf4h = tf_data.get("4h", {})

    ma7_15, ma25_15 = tf15.get("ma7"), tf15.get("ma25")
    if precio > 0 and ma7_15 is not None and ma25_15 is not None:
        if precio >= ma7_15 and ma7_15 >= ma25_15:
            puntos += 1
    elif cambio_24h > 0:
        puntos += 1

    rsi15, rsi1h = tf15.get("rsi14"), tf1h.get("rsi14")
    if (rsi15 is not None and 45.0 <= float(rsi15) <= 75.0) or (rsi1h is not None and 42.0 <= float(rsi1h) <= 72.0):
        puntos += 1

    if safe_float(tf15.get("vol_ratio"), 0.0) >= 1.20 or safe_float(tf1h.get("vol_ratio"), 0.0) >= 1.25:
        puntos += 1

    if tf4h.get("supertrend") == "ALCISTA" or safe_float(ob.get("imbalance_bid_ask"), 1.0) >= 1.15:
        puntos += 1

    puntos = max(0, min(4, puntos))
    return puntos, f"{puntos}/4"


# ==============================================================================
# CLIENTE BINANCE SPOT (data-api.binance.vision primero para evitar HTTP 451)
# ==============================================================================
class BinanceSpotClient:
    def __init__(self, base_url: str = "https://data-api.binance.vision", retries: int = 2, backoff: float = 0.4, timeout: int = 8):
        endpoints = [base_url.strip().rstrip("/"), "https://data-api.binance.vision", "https://api1.binance.com", "https://api.binance.com"]
        self.endpoints = list(dict.fromkeys([ep for ep in endpoints if ep]))
        self.retries = retries
        self.backoff = backoff
        self.timeout = timeout
        self._lock = threading.Lock()
        self.error_stats: Dict[str, int] = {
            "http_429": 0, "http_451": 0, "http_403": 0,
            "http_other": 0, "timeout": 0, "network_err": 0,
        }

    def _inc_err(self, key: str) -> None:
        with self._lock:
            self.error_stats[key] = self.error_stats.get(key, 0) + 1

    def _get_json(self, path: str, params: Optional[Dict[str, Any]] = None) -> Any:
        query = f"?{urllib.parse.urlencode(params)}" if params else ""
        last_exc: Optional[Exception] = None
        for ep in self.endpoints:
            url = f"{ep}{path}{query}"
            for attempt in range(1, self.retries + 1):
                try:
                    req = urllib.request.Request(url, headers={"User-Agent": "matriz_central/6.7", "Accept": "application/json"})
                    with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                        return json.loads(resp.read().decode("utf-8"))
                except HTTPError as exc:
                    last_exc = exc
                    if exc.code == 451:
                        self._inc_err("http_451")
                        break
                    if exc.code == 403:
                        self._inc_err("http_403")
                        break
                    if exc.code == 429:
                        self._inc_err("http_429")
                    else:
                        self._inc_err("http_other")
                    if attempt < self.retries:
                        wait_s = self.backoff * attempt * (2.0 if exc.code == 429 else 1.0)
                        time.sleep(wait_s)
                except TimeoutError as exc:
                    last_exc = exc
                    self._inc_err("timeout")
                    if attempt < self.retries:
                        time.sleep(self.backoff * attempt)
                except Exception as exc:
                    last_exc = exc
                    if "timed out" in str(exc).lower():
                        self._inc_err("timeout")
                    else:
                        self._inc_err("network_err")
                    if attempt < self.retries:
                        time.sleep(self.backoff * attempt)
        assert last_exc is not None
        raise last_exc

    def get_all_24h_tickers(self) -> Dict[str, Dict[str, float]]:
        data = self._get_json("/api/v3/ticker/24hr")
        out: Dict[str, Dict[str, float]] = {}
        for item in data:
            sym = str(item.get("symbol", "")).upper()
            if sym.endswith("USDT"):
                base = sym[:-4]
                last_p = safe_float(item.get("lastPrice"), 0.0)
                if last_p <= 0:
                    continue
                out[base] = {
                    "symbol": sym,
                    "lastPrice": last_p,
                    "priceChangePercent": safe_float(item.get("priceChangePercent"), 0.0),
                    "quoteVolume": safe_float(item.get("quoteVolume"), 0.0),
                    "highPrice": safe_float(item.get("highPrice"), last_p),
                }
        return out

    def get_klines(self, symbol: str, interval: str, limit: int = 100) -> List[List[Any]]:
        return self._get_json("/api/v3/klines", {"symbol": symbol, "interval": interval, "limit": limit})

    def get_orderbook(self, symbol: str, limit: int = 30) -> Dict[str, Any]:
        return self._get_json("/api/v3/depth", {"symbol": symbol, "limit": limit})


def obtener_estado_btc_vivo(tickers_24h: Dict[str, Dict[str, float]], client: Optional[BinanceSpotClient] = None) -> Dict[str, Any]:
    btc_t = tickers_24h.get("BTC", {})
    precio = safe_float(btc_t.get("lastPrice"), 0.0)
    var_24h = round(safe_float(btc_t.get("priceChangePercent"), 0.0), 2) if btc_t else None
    if precio <= 0:
        return {"btc_live_ok": False, "btc_status": "ERROR_API_TICKER", "btc_precio_vivo": None, "btc_var_24h_pct": None}
    status = "OK"
    if client is not None:
        try:
            kl = client.get_klines("BTCUSDT", "5m", limit=3)
            if len(kl) >= 2:
                close_time_ms = int(kl[-1][6])
                vela_dt = datetime.fromtimestamp(close_time_ms / 1000.0, tz=timezone.utc)
                lag_s = (datetime.now(timezone.utc) - vela_dt).total_seconds()
                status = "STALE_DATA" if lag_s > 600 else "OK"
        except Exception:
            status = "OK_24H_ONLY"
    return {"btc_live_ok": status == "OK", "btc_status": status, "btc_precio_vivo": precio, "btc_var_24h_pct": var_24h}


def analizar_simbolo_tecnico(client: BinanceSpotClient, symbol: str, ticker_24h: Optional[Dict[str, float]] = None) -> Dict[str, Any]:
    t = ticker_24h or {}
    precio_actual = safe_float(t.get("lastPrice"), 0.0)
    cambio_24h = safe_float(t.get("priceChangePercent"), 0.0)
    tf_data: Dict[str, Dict[str, Any]] = {}
    taker_buy_5m_real_pct: Optional[float] = None

    for tf in TIMEFRAMES:
        klines = client.get_klines(symbol, tf, limit=100)
        if not klines:
            tf_data[tf] = {"ma7": None, "ma25": None, "rsi14": None, "bollinger": {"width_pct": None}, "supertrend": None, "vol_ratio": None}
            continue
        klines_closed = klines[:-1] if len(klines) > 25 else klines
        closes = [float(k[4]) for k in klines_closed]
        highs = [float(k[2]) for k in klines_closed]
        lows = [float(k[3]) for k in klines_closed]
        vols = [float(k[5]) for k in klines_closed]
        avg_vol = (sum(vols[:-1]) / len(vols[:-1])) if len(vols) > 10 else 0.0
        vol_ratio = (vols[-1] / avg_vol) if (vols and avg_vol > 0) else None
        if tf == "5m" and klines_closed and len(klines_closed[-1]) >= 10:
            base_vol = safe_float(klines_closed[-1][5], 0.0)
            taker_base = safe_float(klines_closed[-1][9], 0.0)
            if base_vol > 0:
                taker_buy_5m_real_pct = round(max(0.0, min(100.0, (taker_base / base_vol) * 100.0)), 1)
        if precio_actual <= 0 and closes:
            precio_actual = closes[-1]
        tf_data[tf] = {
            "ma7": sma(closes, 7), "ma25": sma(closes, 25),
            "rsi14": rsi_latest(closes, 14),
            "bollinger": bollinger_latest(closes, 20, 2.0),
            "supertrend": supertrend_latest(highs, lows, closes),
            "vol_ratio": round(vol_ratio, 2) if vol_ratio is not None else None,
        }

    try:
        ob = analizar_libro_ordenes(client.get_orderbook(symbol, limit=30), precio_actual)
    except Exception:
        ob = {"imbalance_bid_ask": None, "taker_buy_pct": None, "precio_referencia": precio_actual}

    _, al_txt = calcular_alineacion_5m(precio_actual, cambio_24h, tf_data, ob)
    bb_1h_raw = tf_data.get("1h", {}).get("bollinger", {}).get("width_pct")
    vol_5m_raw = tf_data.get("5m", {}).get("vol_ratio")
    taker_raw = taker_buy_5m_real_pct if taker_buy_5m_real_pct is not None else ob.get("taker_buy_pct")
    dato_5m_ok = (bb_1h_raw is not None) and (vol_5m_raw is not None) and (taker_raw is not None) and (not es_relleno_neutro_5m(bb_1h_raw, vol_5m_raw, taker_raw))

    return {
        "coin": symbol.replace("USDT", ""),
        "symbol": symbol,
        "precio": precio_actual,
        "cambio_24h_pct": round(cambio_24h, 2),
        "dato_5m_valido": dato_5m_ok,
        "alineacion_5m": al_txt if dato_5m_ok else "N/D",
        "bb_1h": bb_1h_raw,
        "vol_5m_mult": round(vol_5m_raw, 2) if vol_5m_raw is not None else None,
        "taker_buy_pct": taker_raw,
        "ob_ratio": ob.get("imbalance_bid_ask"),
        "dashboard_url": construir_url_dashboard(symbol, precio_actual, cambio_24h),
    }


# ==============================================================================
# LECTURA SOLO-LECTURA DE JSONs Y CAZADOR TÁCTICO
# ==============================================================================
def cargar_jsons_en_vivo(primary_signals: Path, state_json: Path, extra_jsons: Optional[List[Path]] = None) -> Dict[str, Any]:
    exclude_self = {state_json.name.lower(), "estado_matriz_central.json"}
    candidates: List[Path] = []
    for p in ([primary_signals, Path(DEFAULT_REPORTE_IA_FILE)] + (extra_jsons or [])) + [
        Path("senales_en_vivo.json"),
        Path("reporte_ia_tactico.json"),
        Path("estado_alertas_cripto.json"),
        Path("alertas_cripto.json"),
    ]:
        if p and p.exists() and p.name.lower() not in exclude_self:
            candidates.append(p)
    seen: Set[str] = set()
    loaded: List[str] = []
    por_moneda: Dict[str, Dict[str, Any]] = {}
    traza: Dict[str, Any] = {
        "id_ciclo_cazador": None,
        "estado_cadena_cazador": None,
        "id_ciclo_pre_explosion": None,
    }

    for jf in candidates:
        rp = str(jf.resolve())
        if rp in seen:
            continue
        seen.add(rp)
        try:
            data = json.loads(jf.read_text(encoding="utf-8"))
            loaded.append(jf.name)
            items = []
            if isinstance(data, dict):
                name_low = jf.name.lower()
                if "reporte_ia_tactico" in name_low:
                    traza["id_ciclo_cazador"] = data.get("id_ciclo") or traza["id_ciclo_cazador"]
                    traza["estado_cadena_cazador"] = data.get("estado_cadena") or traza["estado_cadena_cazador"]
                if "estado_alertas_cripto" in name_low:
                    traza["id_ciclo_pre_explosion"] = data.get("id_ciclo") or traza["id_ciclo_pre_explosion"]
                    traza["id_ciclo_cazador"] = data.get("id_ciclo_cazador") or traza["id_ciclo_cazador"]
                    diag = data.get("diagnostico_cadena") or {}
                    traza["estado_cadena_cazador"] = diag.get("estado_cadena_cazador") or traza["estado_cadena_cazador"]

                for k in (
                    "activos", "senales", "alertas", "saltos_verde_a_rojo",
                    "senales_activas_evaluadas", "rojas_pase_preexplosion",
                ):
                    if isinstance(data.get(k), list):
                        items.extend(data[k])
                c12 = data.get("cadena_v12")
                if isinstance(c12, dict):
                    for k in ("pregatillo_5m", "comprimidas", "saltos_verde_a_rojo", "ganadoras_hoy"):
                        if isinstance(c12.get(k), list):
                            items.extend(c12[k])
            elif isinstance(data, list):
                items = data
            for it in items:
                if not isinstance(it, dict):
                    continue
                m = normalize_coin(it.get("coin") or it.get("moneda") or it.get("symbol"))
                if not m:
                    continue
                prev = por_moneda.get(m)
                if prev and prev.get("dato_5m_valido") and not it.get("dato_5m_valido"):
                    continue
                por_moneda[m] = it
        except Exception as exc:
            logger.warning("No se pudo leer JSON %s: %s", jf.name, exc)
    return {"archivos_json": loaded, "por_moneda": por_moneda, "trazabilidad": traza}


def _detectar_columna_max_sub_es_ratio(xlsx_path: Path, sheet_name: str = "3_REGISTRO_MAESTRO", header_row: int = 4) -> bool:
    """Inspecciona el number_format en openpyxl para saber si 'Máx. Subida (%)' se almacena como ratio (0.15 -> 15%)."""
    wb_fmt: Optional[openpyxl.Workbook] = None
    try:
        wb_fmt = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
        if sheet_name not in wb_fmt.sheetnames:
            return False
        ws = wb_fmt[sheet_name]
        col_idx: Optional[int] = None
        for cell in next(ws.iter_rows(min_row=header_row, max_row=header_row)):
            if str(cell.value or "").strip() == "Máx. Subida (%)":
                col_idx = cell.column
                break
        if col_idx is None:
            return False
        total_num = 0
        pct_fmt = 0
        for row in ws.iter_rows(min_row=header_row + 1, max_row=header_row + 80, min_col=col_idx, max_col=col_idx):
            c = row[0]
            if isinstance(c.value, (int, float)):
                total_num += 1
                if "%" in str(c.number_format or ""):
                    pct_fmt += 1
        return total_num > 0 and (pct_fmt / total_num) >= 0.5
    except Exception:
        return False
    finally:
        if wb_fmt is not None:
            wb_fmt.close()


def cargar_cazador_solo_lectura(cazador_xlsx: Optional[Path]) -> Tuple[Set[str], pd.DataFrame, str, Optional[Path]]:
    empty_df = pd.DataFrame()
    for cand in [cazador_xlsx, Path("HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx"), Path("HISTORICO_CAZADOR_TACTICO.xlsx")]:
        if cand and cand.exists():
            try:
                es_ratio = _detectar_columna_max_sub_es_ratio(cand, sheet_name="3_REGISTRO_MAESTRO", header_row=4)
                df_reg = pd.read_excel(cand, sheet_name="3_REGISTRO_MAESTRO", header=3)
                df_reg["Moneda_Norm"] = df_reg["Moneda"].apply(normalize_coin)
                df_reg["Cat_Norm"] = df_reg["Catalogación"].astype(str).str.strip().str.upper()
                df_reg["Fecha_dt"] = pd.to_datetime(df_reg["Fecha"], errors="coerce")
                if "Máx. Subida (%)" in df_reg.columns:
                    df_reg["Max_Sub_Pct"] = df_reg["Máx. Subida (%)"].apply(
                        lambda v: normalizar_max_subida_pct(v, es_ratio=es_ratio)
                    ).fillna(0.0)
                else:
                    df_reg["Max_Sub_Pct"] = 0.0
                valid = df_reg[df_reg["Moneda_Norm"] != ""]
                corte_str = valid["Fecha_dt"].max().strftime("%Y-%m-%d") if valid["Fecha_dt"].notna().any() else ""
                return set(valid["Moneda_Norm"].unique()), valid, corte_str, cand
            except Exception as exc:
                logger.warning("Error leyendo Cazador externo (%s): %s", cand.name, exc)
    return set(), empty_df, "", None


# ==============================================================================
# ACTUALIZACIÓN DE LAS 17 HOJAS OFICIALES DE MATRIZ_CENTRAL_MAESTRA.xlsx
# ==============================================================================
def _evaluar_calce_autopsia(bb_1h: Optional[float], vol_5m: Optional[float], taker_pct: Optional[float], ob_ratio: Optional[float], al_5m: str, bb_max: float = 6.2, vol_min: float = 1.8, tk_min: float = 60.0, ob_min: float = 1.25) -> Tuple[str, str]:
    faltas = []
    al_pts = int(safe_float(al_5m, 0))
    if al_pts < 2:
        faltas.append("Al<2/4")
    if bb_1h is not None and bb_1h > bb_max:
        faltas.append(f"BB>{bb_max:.1f}%")
    if vol_5m is not None and vol_5m < vol_min:
        faltas.append(f"Vol<{vol_min:.1f}x")
    if taker_pct is not None and taker_pct < tk_min:
        faltas.append(f"Tk<{tk_min:.0f}%")
    if ob_ratio is not None and ob_ratio < ob_min:
        faltas.append(f"OB<{ob_min:.2f}")
    if not faltas:
        return "COMPLETO", "Calza regla de referencia"
    if len(faltas) <= 2:
        return "PARCIAL", f"Falta: {', '.join(faltas)}"
    return "BAJO", f"Falta: {', '.join(faltas)}"


def _get_live_metrics(mon: str, tickers_24h: Dict[str, Dict[str, float]], tech_map: Dict[str, Dict[str, Any]], json_by_coin: Dict[str, Dict[str, Any]]) -> Dict[str, Any]:
    tk = tickers_24h.get(mon, {})
    tm = tech_map.get(mon, {})
    jm = json_by_coin.get(mon, {})
    p_live = safe_float(tk.get("lastPrice"), 0.0) or safe_float(tm.get("precio"), 0.0) or safe_float(jm.get("precio"), 0.0)
    var24 = safe_float(tk.get("priceChangePercent"), None)
    if var24 is None:
        var24 = safe_float(tm.get("cambio_24h_pct"), safe_float(jm.get("cambio_24h_pct"), None))
    bb_1h = tm.get("bb_1h") if tm.get("bb_1h") is not None else safe_float(jm.get("bb_1h"), None)
    vol_5m = tm.get("vol_5m_mult") if tm.get("vol_5m_mult") is not None else safe_float(jm.get("vol_5m_mult"), None)
    taker = tm.get("taker_buy_pct") if tm.get("taker_buy_pct") is not None else safe_float(jm.get("taker_buy_pct"), None)
    ob_r = tm.get("ob_ratio") if tm.get("ob_ratio") is not None else safe_float(jm.get("ob_ratio"), None)
    al_5m = str(tm.get("alineacion_5m") or jm.get("alineacion_5m") or "").strip()
    if al_5m in ("", "N/D", "-"):
        al_5m = ""
    return {
        "precio": p_live, "var_24h": round(var24, 2) if var24 is not None else None,
        "bb_1h": round(bb_1h, 2) if bb_1h is not None else None,
        "vol_5m": round(vol_5m, 2) if vol_5m is not None else None,
        "taker": round(taker, 1) if taker is not None else None,
        "ob_ratio": round(ob_r, 2) if ob_r is not None else None,
        "al_5m": al_5m,
        "url": construir_url_dashboard(f"{mon}USDT", p_live, round(var24 or 0.0, 2)) if p_live > 0 else "",
    }


def _es_celda_ratio_pct(cell: openpyxl.cell.cell.Cell) -> bool:
    return "%" in str(cell.number_format or "")


def actualizar_seguimiento_continuo_15_vivo(
    wb: openpyxl.Workbook,
    tickers_24h: Dict[str, Dict[str, float]],
    tech_map: Dict[str, Dict[str, Any]],
    pregat_map: Optional[Dict[str, Dict[str, Any]]] = None,
    e4_ready_set: Optional[Set[str]] = None,
) -> int:
    sheet_name = "15_COMPRIMIDAS_SEG_CONTINUO"
    if sheet_name not in wb.sheetnames or wb[sheet_name].max_row <= 4:
        return 0
    ws15 = wb[sheet_name]
    hoy_dt = ahora_art().date()
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    date_re = re.compile(r"\[(\d{4}-\d{2}-\d{2})\]")
    current_date = ""
    actualizadas = 0

    fechas_bloques: Set[str] = set()
    monedas_unicas: Set[str] = set()
    total_registros = 0

    pg_map = pregat_map or {}
    ready_set = e4_ready_set or set()

    hdr_fill = PatternFill("solid", fgColor="0F766E")
    hdr_font = Font(name="Calibri", size=9, bold=True, color="FFFFFF")
    win_fill = PatternFill("solid", fgColor="DCFCE7")
    warn_fill = PatternFill("solid", fgColor="FEF9C3")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    for r in range(1, ws15.max_row + 1):
        c1 = str(ws15.cell(r, 1).value or "").strip()
        m_dt = date_re.search(c1)
        if m_dt:
            current_date = m_dt.group(1)
            fechas_bloques.add(current_date)
            continue

        # Encabezado de cada bloque diario -> asegurar columna M sin romper MergedCell
        if c1 in ("N°", "Nº", "N"):
            h_cell = ws15.cell(r, 13)
            if not isinstance(h_cell, MergedCell):
                h_cell.value = "¿En Pre-Gatillo Hoy?"
                h_cell.fill = hdr_fill
                h_cell.font = hdr_font
                h_cell.alignment = Alignment(horizontal="center", vertical="center")
                h_cell.border = border
            continue

        if not (current_date and c1.isdigit()):
            continue

        mon = normalize_coin(ws15.cell(r, 2).value)
        if not mon:
            continue

        # Contabilizar siempre para A2, aunque la moneda no esté hoy en tickers_24h
        monedas_unicas.add(mon)
        total_registros += 1

        if mon not in tickers_24h:
            continue
        p_vivo = safe_float(tickers_24h[mon].get("lastPrice"), 0.0)
        base_p = safe_float(ws15.cell(r, 3).value, 0.0)
        if p_vivo <= 0 or base_p <= 0:
            continue

        pct_hoy = ((p_vivo - base_p) / base_p) * 100.0
        cell_max = ws15.cell(r, 8)
        cell_min = ws15.cell(r, 9)
        prev_max = normalizar_max_subida_pct(cell_max.value, es_ratio=_es_celda_ratio_pct(cell_max))
        prev_min = normalizar_max_subida_pct(cell_min.value, es_ratio=_es_celda_ratio_pct(cell_min)) if cell_min.value not in (None, "-") else pct_hoy
        pct_max = round(max(prev_max, pct_hoy), 1)
        pct_min = round(min(prev_min, pct_hoy), 1)

        tm = tech_map.get(mon, {})
        bb_1h_v = tm.get("bb_1h")
        dias_trans = max(1, (hoy_dt - datetime.strptime(current_date, "%Y-%m-%d").date()).days + 1)
        estado_vivo = (
            "TP1 HIT (+15.5%)" if pct_max >= 15.5
            else "GANADORA (>=+8%)" if pct_max >= 8.0
            else "SL TOCADO (-3.5%)" if pct_hoy <= -3.5
            else "EN SEGUIMIENTO"
        )

        # Cruce directo contra Pre-Gatillo v5.27 (3.3/6 y 4_ETAPA4)
        pg_info = pg_map.get(mon)
        if pg_info is not None:
            est_p = str(pg_info.get("Estado_Pase") or "").strip().upper()
            rk = pg_info.get("Rank", "?")
            if _es_gatillo_activo(est_p):
                cruce_txt = f"SÍ • #{rk} GATILLO"
                cruce_fill = win_fill
            elif est_p in ESTADOS_VIGILANCIA:
                cruce_txt = f"VIGILANCIA • #{rk}"
                cruce_fill = warn_fill
            else:
                cruce_txt = f"EN ESPERA • #{rk}"
                cruce_fill = None
        elif mon in ready_set:
            cruce_txt = "SÍ • E4 LISTA TRADER"
            cruce_fill = win_fill
        else:
            cruce_txt = "NO"
            cruce_fill = None

        _set_cell_safe(ws15, r, 6, p_vivo)
        _set_cell_safe(ws15, r, 7, round(pct_hoy / 100.0, 4))
        _set_cell_safe(ws15, r, 8, round(pct_max / 100.0, 4))
        _set_cell_safe(ws15, r, 9, round(pct_min / 100.0, 4))
        if bb_1h_v is not None:
            _set_cell_safe(ws15, r, 10, round(safe_float(bb_1h_v, 0.0), 1))
        _set_cell_safe(ws15, r, 11, dias_trans)
        _set_cell_safe(ws15, r, 12, estado_vivo)

        c_m = ws15.cell(r, 13)
        if not isinstance(c_m, MergedCell):
            c_m.value = cruce_txt
            c_m.alignment = Alignment(horizontal="center", vertical="center")
            c_m.border = border
            if cruce_fill is not None:
                c_m.fill = cruce_fill
        actualizadas += 1

    ws15.column_dimensions["M"].width = 24

    # Reconstruir A2 dinámicamente (rango real de fechas + Únicas reales)
    if fechas_bloques:
        f_min = min(fechas_bloques)
        f_max = max(fechas_bloques)
        a2_txt = (
            f"Rango: {f_min} al {f_max} ({len(fechas_bloques)} días) | "
            f"Registros: {total_registros} | Únicas: {len(monedas_unicas)} | "
            f"Actualizado: {ts_art}"
        )
        _set_cell_safe(ws15, 2, 1, a2_txt)
    else:
        sub_prev = str(ws15.cell(2, 1).value or "").strip()
        sub_base = sub_prev.split("Actualizado:")[0].rstrip(" |")
        _set_cell_safe(ws15, 2, 1, f"{sub_base} | Actualizado: {ts_art}" if sub_base else f"Actualizado: {ts_art}")

    logger.info(
        "Actualizadas %d filas vivas (F:M) en %s (%d registros / %d únicas).",
        actualizadas, sheet_name, total_registros, len(monedas_unicas),
    )
    return actualizadas


def actualizar_matriz_central(
    wb: openpyxl.Workbook,
    id_ciclo: str,
    corte_rojas: str,
    tickers_24h: Dict[str, Dict[str, float]],
    tech_map: Dict[str, Dict[str, Any]],
    json_ctx: Dict[str, Any],
    df_caz: pd.DataFrame,
    btc_vivo: Dict[str, Any],
    err_stats: Dict[str, int],
    cazador_xlsx_resolved: Optional[Path] = None,
    auditoria_xlsx_resolved: Optional[Path] = None,
) -> Dict[str, Any]:
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    json_by_coin = json_ctx.get("por_moneda", {})
    traza = json_ctx.get("trazabilidad", {})
    header_tag = f"Ciclo: {id_ciclo} | Corte Rojas: {corte_rojas or ahora_art().strftime('%Y-%m-%d')} | Actualizado: {ts_art} | SPOT SIN APALANCAMIENTO | FULL LIVE"

    stats: Dict[str, Any] = {
        "hojas_actualizadas": 0,
        "e1_act": 0, "e2_act": 0, "e3_act": 0, "e4_act": 0, "e5_act": 0,
        "e6_act": 0, "e7_act": 0, "e8_act": 0, "seg15_act": 0,
        "e33_dedup": 0, "e4_inyectadas": 0, "lista_trader_total": 0,
        "espejo_11_ok": False, "espejo_12_ok": False,
        "espejo_21_ok": False, "espejo_22_ok": False,
        "espejo_31_ok": False, "espejo_32_ok": False, "espejo_33_ok": False,
        "e6_mode": "FALLBACK",
        "muestra_ganadoras": 0, "top_e4": [], "promovidas_33": [],
    }
    e4_universe: Set[str] = set()
    e4_ready_set: Set[str] = set()
    e4_bb_ok = 0
    e4_5m_ok = 0
    e4_ob_ok = 0

    def _refrescar_subtitulo(ws: openpyxl.worksheet.worksheet.Worksheet) -> None:
        _set_cell_safe(ws, 2, 1, header_tag)

    # Garantizar renombre 5_CARRIL_VERDE_A_ROJA -> 1.3_CARRIL_VERDE_A_ROJO antes de actualizar
    if SHEET_CARRIL_VR_LEGACY in wb.sheetnames and SHEET_CARRIL_VR not in wb.sheetnames:
        wb[SHEET_CARRIL_VR_LEGACY].title = SHEET_CARRIL_VR

    # --- BLOQUE VERDE (Espejos 1.1 y 1.2) ---
    if clonar_hoja_espejo(wb, cazador_xlsx_resolved, "12_PASE_PREEXPLOSION_DIA", SHEET_ESPEJO_CAZADOR, tab_color="2E7D32"):
        stats["espejo_11_ok"] = True
        stats["hojas_actualizadas"] += 1

    if clonar_hoja_espejo(wb, auditoria_xlsx_resolved, "3_VERDES_ANALISIS", SHEET_ANALISIS_VERDE, tab_color="1B5E20"):
        stats["espejo_12_ok"] = True
        stats["hojas_actualizadas"] += 1

    # --- BLOQUE AMARILLO (Espejos 2.1 y 2.2) ---
    if clonar_hoja_espejo(wb, cazador_xlsx_resolved, "13_AMARILLAS_POR_DIA", SHEET_AMARILLAS_DIA, tab_color="D97706"):
        stats["espejo_21_ok"] = True
        stats["hojas_actualizadas"] += 1

    if clonar_hoja_espejo(wb, auditoria_xlsx_resolved, "4_AMARILLAS_ANALISIS", SHEET_AMARILLAS_ANALISIS, tab_color="B45309"):
        stats["espejo_22_ok"] = True
        stats["hojas_actualizadas"] += 1

    # --- BLOQUE ROJO Y COMPRIMIDAS (Espejos 3.1, 3.2 y 3.3 deduplicado) ---
    if clonar_hoja_espejo(wb, cazador_xlsx_resolved, "14_ROJAS_POR_DIA", SHEET_ROJAS_DIA, tab_color="DC2626"):
        stats["espejo_31_ok"] = True
        stats["hojas_actualizadas"] += 1

    if clonar_hoja_espejo(wb, auditoria_xlsx_resolved, "5_ROJAS_Y_COMPRIMIDAS", SHEET_ROJAS_COMPRIMIDAS, tab_color="B91C1C"):
        stats["espejo_32_ok"] = True
        stats["hojas_actualizadas"] += 1

    if clonar_hoja_espejo(wb, auditoria_xlsx_resolved, "5B_COMPRIMIDAS_TRADER", SHEET_COMPRIMIDAS_TRADER, tab_color="7F1D1D"):
        stats["espejo_33_ok"] = True
        stats["e33_dedup"] = deduplicar_hoja_33(wb)
        stats["hojas_actualizadas"] += 1

    # --- RECONSTRUIR 6_PRE_EXPLOSION_PROCESO ANTES DE E4 Y 15 PARA COMPARTIR pregat_map ---
    e6_unif_cnt, pregat_map = construir_hoja_6_unificada_por_dia(wb, auditoria_xlsx_resolved, header_tag, tickers_24h)
    if not pregat_map:
        pregat_map = leer_mapa_pregatillo_desde_33(wb)

    for mon_p, info_p in pregat_map.items():
        if _es_gatillo_activo(info_p.get("Estado_Pase")):
            stats["promovidas_33"].append(f"#{info_p.get('Rank', '?')} {mon_p}")

    # 1_POOL_VERDE_ACUMULATIVO y 2_ETAPA2_AMARILLAS_SEGUIMIENTO (mismo esquema 11 cols)
    for sh_name, stat_key in (("1_POOL_VERDE_ACUMULATIVO", "e1_act"), ("2_ETAPA2_AMARILLAS_SEGUIMIENTO", "e2_act")):
        if sh_name not in wb.sheetnames:
            continue
        ws = wb[sh_name]
        _refrescar_subtitulo(ws)
        for r in range(5, ws.max_row + 1):
            mon = normalize_coin(ws.cell(r, 2).value)
            if not mon:
                continue
            lm = _get_live_metrics(mon, tickers_24h, tech_map, json_by_coin)
            if lm["precio"] > 0:
                _set_cell_safe(ws, r, 5, lm["precio"])
                _set_cell_safe(ws, r, 11, lm["url"])
                stats[stat_key] += 1
            if lm["var_24h"] is not None:
                _set_cell_safe(ws, r, 6, lm["var_24h"])
            if lm["al_5m"]:
                _set_cell_safe(ws, r, 7, lm["al_5m"])
            if lm["bb_1h"] is not None:
                _set_cell_safe(ws, r, 8, lm["bb_1h"])
            if lm["vol_5m"] is not None:
                _set_cell_safe(ws, r, 9, lm["vol_5m"])
            if lm["taker"] is not None:
                _set_cell_safe(ws, r, 10, lm["taker"])
        stats["hojas_actualizadas"] += 1

    # 3_ETAPA3_ROJAS_EXPANSION (15 cols)
    if "3_ETAPA3_ROJAS_EXPANSION" in wb.sheetnames:
        ws = wb["3_ETAPA3_ROJAS_EXPANSION"]
        _refrescar_subtitulo(ws)
        for r in range(5, ws.max_row + 1):
            mon = normalize_coin(ws.cell(r, 2).value)
            if not mon:
                continue
            lm = _get_live_metrics(mon, tickers_24h, tech_map, json_by_coin)
            if lm["precio"] > 0:
                sl_v, tp1_v, _ = calcular_niveles_spot(lm["precio"])
                _set_cell_safe(ws, r, 8, lm["precio"])
                _set_cell_safe(ws, r, 15, lm["url"])
                prev_c = str(ws.cell(r, 14).value or "")
                _set_cell_safe(ws, r, 14, _regenerar_consejo_entrada(prev_c, lm["precio"], lm["ob_ratio"], sl_v, tp1_v, es_disparo=False))
                stats["e3_act"] += 1
            if lm["var_24h"] is not None:
                _set_cell_safe(ws, r, 9, lm["var_24h"])
            if lm["al_5m"]:
                _set_cell_safe(ws, r, 10, lm["al_5m"])
            if lm["bb_1h"] is not None:
                _set_cell_safe(ws, r, 11, lm["bb_1h"])
            if lm["vol_5m"] is not None:
                _set_cell_safe(ws, r, 12, lm["vol_5m"])
            if lm["taker"] is not None:
                _set_cell_safe(ws, r, 13, lm["taker"])
        stats["hojas_actualizadas"] += 1

    # 4_ETAPA4_ROJAS_PREGATILLO (21 cols) + degradación de vencidas + inyección de GATILLO_CONFIRMADO / PROMOVIDO_PRE_GATILLO
    if "4_ETAPA4_ROJAS_PREGATILLO" in wb.sheetnames:
        ws = wb["4_ETAPA4_ROJAS_PREGATILLO"]
        _refrescar_subtitulo(ws)
        last_e4_row = 4
        max_e4_idx = 0
        promovidas_hoy_set = {
            normalize_coin(m) for m, v in pregat_map.items()
            if _es_gatillo_activo(v.get("Estado_Pase"))
        }
        top_e4_existentes: List[Dict[str, Any]] = []
        top_e4_promovidas: List[Dict[str, Any]] = []

        for r in range(5, ws.max_row + 1):
            mon = normalize_coin(ws.cell(r, 2).value)
            if not mon:
                continue
            last_e4_row = r
            max_e4_idx = max(max_e4_idx, int(safe_float(ws.cell(r, 1).value, max_e4_idx + 1)))
            e4_universe.add(mon)

            origen_txt = str(ws.cell(r, 3).value or "").strip().upper()
            rol_txt = str(ws.cell(r, 4).value or "").strip()
            es_fila_33 = origen_txt == "COMPRIMIDA 3.3/6"

            # Si vino de 3.3/6 y hoy ya NO está GATILLO_CONFIRMADO/PROMOVIDO, degradar para no dejarla fija
            if es_fila_33 and mon not in promovidas_hoy_set:
                rol_txt = "EN SEGUIMIENTO • BAJÓ DE 3.3/6"
                _set_cell_safe(ws, r, 4, rol_txt)
                _set_cell_safe(ws, r, 20, "NO_ACTIVA_HOY")
            elif es_fila_33 and mon in promovidas_hoy_set:
                rk_now = pregat_map[mon].get("Rank", "?")
                est_now = str(pregat_map[mon].get("Estado_Pase") or "GATILLO_CONFIRMADO").strip().upper()
                rol_txt = f"LISTA TRADER • {est_now} 3.3/6 (#{rk_now})"
                _set_cell_safe(ws, r, 4, rol_txt)
                _set_cell_safe(ws, r, 20, est_now)
                e4_ready_set.add(mon)
            elif "LISTA TRADER" in rol_txt.upper():
                e4_ready_set.add(mon)

            lm = _get_live_metrics(mon, tickers_24h, tech_map, json_by_coin)
            sl_v, tp1_v = 0.0, 0.0
            if lm["precio"] > 0:
                sl_v, tp1_v, _ = calcular_niveles_spot(lm["precio"])
                _set_cell_safe(ws, r, 11, lm["precio"])
                _set_cell_safe(ws, r, 18, sl_v)
                _set_cell_safe(ws, r, 19, tp1_v)
                _set_cell_safe(ws, r, 21, lm["url"])
                stats["e4_act"] += 1
            if lm["var_24h"] is not None:
                _set_cell_safe(ws, r, 12, lm["var_24h"])
            if lm["al_5m"]:
                _set_cell_safe(ws, r, 13, lm["al_5m"])
                e4_5m_ok += 1
            if lm["bb_1h"] is not None:
                _set_cell_safe(ws, r, 14, lm["bb_1h"])
                e4_bb_ok += 1
            if lm["vol_5m"] is not None:
                _set_cell_safe(ws, r, 15, lm["vol_5m"])
            if lm["taker"] is not None:
                _set_cell_safe(ws, r, 16, lm["taker"])
            if lm["ob_ratio"] is not None:
                _set_cell_safe(ws, r, 17, lm["ob_ratio"])
                e4_ob_ok += 1

            if not es_fila_33 and lm["precio"] > 0:
                prev_c = str(ws.cell(r, 20).value or "")
                es_disp = "ENTRADA ACTIVA" in rol_txt.upper() or "DISPARO" in prev_c.upper()
                _set_cell_safe(ws, r, 20, _regenerar_consejo_entrada(prev_c, lm["precio"], lm["ob_ratio"], sl_v, tp1_v, es_disparo=es_disp))

            entry_top = {
                "coin": mon,
                "rol": rol_txt,
                "precio": lm["precio"],
                "al_5m": lm["al_5m"] or str(ws.cell(r, 13).value or "N/D"),
                "bb_1h": lm["bb_1h"],
                "vol_5m": lm["vol_5m"],
            }
            if mon in promovidas_hoy_set:
                top_e4_promovidas.append(entry_top)
            else:
                top_e4_existentes.append(entry_top)

        # Inyectar monedas GATILLO_CONFIRMADO / PROMOVIDO_PRE_GATILLO de 3.3/6 que falten en 4_ETAPA4
        win_fill = PatternFill("solid", fgColor="DCFCE7")
        f_data = Font(name="Calibri", size=9, color="0F172A")
        thin = Side(style="thin", color="CBD5E1")
        border = Border(left=thin, right=thin, top=thin, bottom=thin)

        promovidas_ordenadas = sorted(
            [v for v in pregat_map.values() if _es_gatillo_activo(v.get("Estado_Pase"))],
            key=lambda x: safe_float(x.get("Rank"), 999),
        )
        for info_p in promovidas_ordenadas:
            mon = normalize_coin(info_p.get("Moneda"))
            if not mon or mon in e4_universe:
                continue
            lm = _get_live_metrics(mon, tickers_24h, tech_map, json_by_coin)
            p_use = lm["precio"] if lm["precio"] > 0 else safe_float(info_p.get("Precio_Actual"), 0.0)
            sl_v, tp1_v, _ = calcular_niveles_spot(p_use)
            bb_use = lm["bb_1h"] if lm["bb_1h"] is not None else safe_float(info_p.get("BB_Width_1h"), None)
            ob_use = lm["ob_ratio"] if lm["ob_ratio"] is not None else safe_float(info_p.get("OB_Ratio"), None)
            al_use = lm["al_5m"] or str(info_p.get("Alineacion_5m") or "N/D")
            urg_use = round(safe_float(info_p.get("Urg_Efectiva"), 0.0), 1)
            est_now = str(info_p.get("Estado_Pase") or "GATILLO_CONFIRMADO").strip().upper()
            calce, diag = _evaluar_calce_autopsia(bb_use, lm["vol_5m"], lm["taker"], ob_use, al_use)

            last_e4_row += 1
            max_e4_idx += 1
            rk_pg = info_p.get("Rank", "?")
            vals_new = [
                max_e4_idx,
                mon,
                "COMPRIMIDA 3.3/6",
                f"LISTA TRADER • {est_now} 3.3/6 (#{rk_pg})",
                str(info_p.get("Carril_Origen") or "CARRIL"),
                diag,
                calce,
                urg_use,
                urg_use,
                urg_use,
                p_use if p_use > 0 else None,
                lm["var_24h"],
                al_use,
                bb_use,
                lm["vol_5m"],
                lm["taker"],
                ob_use,
                sl_v if sl_v > 0 else None,
                tp1_v if tp1_v > 0 else None,
                est_now,
                lm["url"] or (construir_url_dashboard(f"{mon}USDT", p_use, lm["var_24h"] or 0.0) if p_use > 0 else ""),
            ]
            for c, val in enumerate(vals_new, 1):
                cell = ws.cell(last_e4_row, c, val)
                if isinstance(cell, MergedCell):
                    continue
                cell.font = f_data
                cell.border = border
                if c in (3, 4):
                    cell.fill = win_fill
                if c in (11, 18, 19) and val is not None:
                    cell.number_format = "$0.00000"
            e4_universe.add(mon)
            e4_ready_set.add(mon)
            stats["e4_inyectadas"] += 1
            stats["e4_act"] += 1
            if bb_use is not None:
                e4_bb_ok += 1
            if al_use not in ("", "N/D"):
                e4_5m_ok += 1
            if ob_use is not None:
                e4_ob_ok += 1
            top_e4_promovidas.append({
                "coin": mon,
                "rol": f"{est_now} 3.3/6 (#{rk_pg})",
                "precio": p_use,
                "al_5m": al_use,
                "bb_1h": bb_use,
                "vol_5m": lm["vol_5m"],
            })

        stats["lista_trader_total"] = len(e4_ready_set)
        stats["top_e4"] = (top_e4_promovidas + top_e4_existentes)[:8]

        if stats["e4_inyectadas"] > 0:
            logger.info("4_ETAPA4_ROJAS_PREGATILLO: inyectadas %d moneda(s) activa(s) desde 3.3/6.", stats["e4_inyectadas"])
        stats["hojas_actualizadas"] += 1

    # 1.3_CARRIL_VERDE_A_ROJO (antes 5_CARRIL_VERDE_A_ROJA, 18 cols)
    if SHEET_CARRIL_VR in wb.sheetnames:
        ws = wb[SHEET_CARRIL_VR]
        _refrescar_subtitulo(ws)
        for r in range(5, ws.max_row + 1):
            mon = normalize_coin(ws.cell(r, 2).value)
            if not mon:
                continue
            lm = _get_live_metrics(mon, tickers_24h, tech_map, json_by_coin)
            if lm["precio"] > 0:
                _set_cell_safe(ws, r, 10, lm["precio"])
                _set_cell_safe(ws, r, 18, lm["url"])
                stats["e5_act"] += 1
            if lm["var_24h"] is not None:
                _set_cell_safe(ws, r, 11, lm["var_24h"])
            if lm["al_5m"]:
                _set_cell_safe(ws, r, 12, lm["al_5m"])
            if lm["bb_1h"] is not None:
                _set_cell_safe(ws, r, 13, lm["bb_1h"])
            if lm["vol_5m"] is not None:
                _set_cell_safe(ws, r, 14, lm["vol_5m"])
            if lm["taker"] is not None:
                _set_cell_safe(ws, r, 15, lm["taker"])
            if lm["ob_ratio"] is not None:
                _set_cell_safe(ws, r, 16, lm["ob_ratio"])
        stats["hojas_actualizadas"] += 1

    # Finalizar contabilidad de 6_PRE_EXPLOSION_PROCESO (o respaldo si no existía v13)
    if e6_unif_cnt > 0:
        stats["e6_act"] = e6_unif_cnt
        stats["e6_mode"] = "UNIFICADA_V13"
        stats["hojas_actualizadas"] += 1
    elif "6_PRE_EXPLOSION_PROCESO" in wb.sheetnames:
        ws = wb["6_PRE_EXPLOSION_PROCESO"]
        _refrescar_subtitulo(ws)
        hoy_dt = ahora_art().date()
        hoy_str = hoy_dt.strftime("%Y-%m-%d")
        existentes_e6: Set[str] = set()
        next_num = 1
        last_data_row = 4

        for r in range(5, ws.max_row + 1):
            mon = normalize_coin(ws.cell(r, 3).value)
            if not mon:
                continue
            existentes_e6.add(mon)
            last_data_row = r
            idx_val = int(safe_float(ws.cell(r, 1).value, next_num))
            next_num = max(next_num, idx_val + 1)

            f_det_str = _fmt_fecha_10(ws.cell(r, 4).value)
            if re.match(r"^\d{4}-\d{2}-\d{2}$", f_det_str):
                try:
                    f_det_dt = datetime.strptime(f_det_str, "%Y-%m-%d").date()
                    dias_real = max(1, (hoy_dt - f_det_dt).days + 1)
                    _set_cell_safe(ws, r, 5, dias_real)
                    _set_cell_safe(ws, r, 2, "A • HOY" if f_det_str == hoy_str else "B • DÍAS ANTERIORES")
                except Exception:
                    pass

            p_ent = safe_float(ws.cell(r, 8).value, 0.0)
            p_vivo = safe_float(tickers_24h.get(mon, {}).get("lastPrice"), 0.0)
            if p_ent > 0 and p_vivo > 0:
                pct_act = round(((p_vivo - p_ent) / p_ent) * 100.0, 2)
                prev_max = safe_float(ws.cell(r, 11).value, pct_act)
                prev_min = safe_float(ws.cell(r, 12).value, pct_act)
                p_max = round(max(prev_max, pct_act), 2)
                p_min = round(min(prev_min, pct_act), 2)
                estado = "GANADORA (>=+8%)" if p_max >= WIN_THRESHOLD_PCT else ("SL TOCADO (-3.5%)" if pct_act <= -3.5 else "EN CAJA")
                _set_cell_safe(ws, r, 9, p_vivo)
                _set_cell_safe(ws, r, 10, pct_act)
                _set_cell_safe(ws, r, 11, p_max)
                _set_cell_safe(ws, r, 12, p_min)
                _set_cell_safe(ws, r, 13, estado)
                stats["e6_act"] += 1

        if "4_ETAPA4_ROJAS_PREGATILLO" in wb.sheetnames:
            ws4 = wb["4_ETAPA4_ROJAS_PREGATILLO"]
            for r4 in range(5, ws4.max_row + 1):
                mon = normalize_coin(ws4.cell(r4, 2).value)
                if not mon or mon in existentes_e6:
                    continue
                lm = _get_live_metrics(mon, tickers_24h, tech_map, json_by_coin)
                if lm["precio"] <= 0:
                    continue
                origen_e4 = str(ws4.cell(r4, 3).value or "ROJA HOY").strip()
                last_data_row += 1
                _set_cell_safe(ws, last_data_row, 1, next_num)
                _set_cell_safe(ws, last_data_row, 2, "A • HOY")
                _set_cell_safe(ws, last_data_row, 3, mon)
                _set_cell_safe(ws, last_data_row, 4, hoy_str)
                _set_cell_safe(ws, last_data_row, 5, 1)
                _set_cell_safe(ws, last_data_row, 6, "ROJO")
                _set_cell_safe(ws, last_data_row, 7, origen_e4)
                _set_cell_safe(ws, last_data_row, 8, lm["precio"])
                _set_cell_safe(ws, last_data_row, 9, lm["precio"])
                _set_cell_safe(ws, last_data_row, 10, 0.0)
                _set_cell_safe(ws, last_data_row, 11, 0.0)
                _set_cell_safe(ws, last_data_row, 12, 0.0)
                _set_cell_safe(ws, last_data_row, 13, "EN CAJA")
                existentes_e6.add(mon)
                next_num += 1
                stats["e6_act"] += 1
        stats["hojas_actualizadas"] += 1

    # 8_AUTOPSIA_ROJAS_MENSUAL (23 cols) + conteo de ganadoras reales
    ganadoras_8_set: Set[str] = set()
    if df_caz is not None and not df_caz.empty and "Max_Sub_Pct" in df_caz.columns:
        ganadoras_8_set = set(df_caz.loc[df_caz["Max_Sub_Pct"] >= WIN_THRESHOLD_PCT, "Moneda_Norm"].unique())

    if "8_AUTOPSIA_ROJAS_MENSUAL" in wb.sheetnames:
        ws = wb["8_AUTOPSIA_ROJAS_MENSUAL"]
        _refrescar_subtitulo(ws)
        for r in range(5, ws.max_row + 1):
            mon = normalize_coin(ws.cell(r, 3).value)
            if not mon:
                continue
            lm = _get_live_metrics(mon, tickers_24h, tech_map, json_by_coin)
            p_1ra = safe_float(ws.cell(r, 8).value, 0.0)
            if lm["precio"] > 0 and p_1ra > 0:
                pct_act = round(((lm["precio"] - p_1ra) / p_1ra) * 100.0, 2)
                prev_max = safe_float(ws.cell(r, 11).value, pct_act)
                prev_dd = safe_float(ws.cell(r, 13).value, min(0.0, pct_act))
                p_max = round(max(prev_max, pct_act), 2)
                p_dd = round(min(prev_dd, pct_act), 2)
                _set_cell_safe(ws, r, 9, lm["precio"])
                _set_cell_safe(ws, r, 10, pct_act)
                _set_cell_safe(ws, r, 11, p_max)
                _set_cell_safe(ws, r, 12, "SÍ" if p_max >= WIN_THRESHOLD_PCT else "NO")
                _set_cell_safe(ws, r, 13, p_dd)
                if p_max >= WIN_THRESHOLD_PCT:
                    ganadoras_8_set.add(mon)
                stats["e8_act"] += 1
            if lm["bb_1h"] is not None:
                _set_cell_safe(ws, r, 17, lm["bb_1h"])
            if lm["vol_5m"] is not None:
                _set_cell_safe(ws, r, 18, lm["vol_5m"])
            if lm["taker"] is not None:
                _set_cell_safe(ws, r, 19, lm["taker"])
            if lm["ob_ratio"] is not None:
                _set_cell_safe(ws, r, 20, lm["ob_ratio"])
            if lm["al_5m"]:
                _set_cell_safe(ws, r, 21, lm["al_5m"])
        stats["hojas_actualizadas"] += 1

    # 7_AUTOPSIA_GANADORAS
    stats["muestra_ganadoras"] = len(ganadoras_8_set)
    if "7_AUTOPSIA_GANADORAS" in wb.sheetnames:
        ws = wb["7_AUTOPSIA_GANADORAS"]
        _refrescar_subtitulo(ws)
        fuente_txt = "Cazador V6 + 8_AUTOPSIA_ROJAS_MENSUAL" if (df_caz is not None and not df_caz.empty) else "8_AUTOPSIA_ROJAS_MENSUAL (espejo)"
        _set_cell_safe(ws, 5, 3, fuente_txt)
        _set_cell_safe(ws, 5, 4, f"Muestra real (>=+8%): {len(ganadoras_8_set)}")
        for r in range(7, ws.max_row + 1):
            mon = normalize_coin(ws.cell(r, 2).value)
            if not mon:
                continue
            lm = _get_live_metrics(mon, tickers_24h, tech_map, json_by_coin)
            if lm["bb_1h"] is not None:
                _set_cell_safe(ws, r, 5, lm["bb_1h"])
            if lm["vol_5m"] is not None:
                _set_cell_safe(ws, r, 6, lm["vol_5m"])
            if lm["taker"] is not None:
                _set_cell_safe(ws, r, 7, lm["taker"])
            if lm["ob_ratio"] is not None:
                _set_cell_safe(ws, r, 8, lm["ob_ratio"])
            if lm["al_5m"]:
                _set_cell_safe(ws, r, 9, lm["al_5m"])
            calce, diag = _evaluar_calce_autopsia(
                safe_float(ws.cell(r, 5).value, None),
                safe_float(ws.cell(r, 6).value, None),
                safe_float(ws.cell(r, 7).value, None),
                safe_float(ws.cell(r, 8).value, None),
                str(ws.cell(r, 9).value or ""),
            )
            _set_cell_safe(ws, r, 3, calce)
            _set_cell_safe(ws, r, 4, diag)
            stats["e7_act"] += 1
        stats["hojas_actualizadas"] += 1

    # 15_COMPRIMIDAS_SEG_CONTINUO (actualiza F:L vivo + col M '¿En Pre-Gatillo Hoy?' + A2 dinámico)
    stats["seg15_act"] = actualizar_seguimiento_continuo_15_vivo(
        wb, tickers_24h, tech_map, pregat_map=pregat_map, e4_ready_set=e4_ready_set,
    )
    if stats["seg15_act"] > 0:
        stats["hojas_actualizadas"] += 1

    # 0_RESUMEN_EJECUTIVO
    if "0_RESUMEN_EJECUTIVO" in wb.sheetnames:
        ws0 = wb["0_RESUMEN_EJECUTIVO"]
        _set_cell_safe(ws0, 1, 1, f"{BOT_NAME} — RESUMEN EJECUTIVO")
        _set_cell_safe(ws0, 2, 1, header_tag)
        total_e4 = max(1, len(e4_universe))
        btc_str = (
            f"${float(btc_vivo['btc_precio_vivo']):,.2f} ({btc_vivo.get('btc_status')} {_fmt_signed_pct(btc_vivo.get('btc_var_24h_pct'))} 24h)"
            if btc_vivo.get("btc_precio_vivo") else f"SIN DATO ({btc_vivo.get('btc_status')})"
        )
        cov_str = (
            f"5m: {e4_5m_ok}/{len(e4_universe)} ({round(e4_5m_ok/total_e4*100)}%) | "
            f"BB1H: {e4_bb_ok}/{len(e4_universe)} ({round(e4_bb_ok/total_e4*100)}%) | "
            f"OB: {e4_ob_ok}/{len(e4_universe)} ({round(e4_ob_ok/total_e4*100)}%)"
        )
        ciclo_str = id_ciclo
        if traza.get("id_ciclo_cazador"):
            ciclo_str = f"{id_ciclo} | Cazador: {traza['id_ciclo_cazador']}"
        for r in range(5, ws0.max_row + 1):
            label = str(ws0.cell(r, 1).value or "").strip().lower()
            if "id ciclo" in label:
                _set_cell_safe(ws0, r, 2, ciclo_str)
            elif "fecha corte rojas" in label and corte_rojas:
                _set_cell_safe(ws0, r, 2, corte_rojas)
            elif "btc vivo" in label:
                _set_cell_safe(ws0, r, 2, btc_str)
            elif "cobertura en vivo" in label:
                _set_cell_safe(ws0, r, 2, cov_str)
            elif "errores red binance" in label:
                _set_cell_safe(ws0, r, 2, json.dumps(err_stats, ensure_ascii=False))
            elif "listas trader" in label:
                _set_cell_safe(ws0, r, 2, stats["lista_trader_total"])
            elif "muestra autopsia ganadoras" in label:
                _set_cell_safe(ws0, r, 2, len(ganadoras_8_set))
        stats["hojas_actualizadas"] += 1

    # Ordenar todas las pestañas antes de guardar
    asegurar_nombre_y_orden_pestanas(wb)
    return stats


# ==============================================================================
# TELEGRAM NOTIFIER
# ==============================================================================
class TelegramNotifier:
    def __init__(self, token: str, chat_id: str, thread_id: Optional[int] = DEFAULT_THREAD_ID, timeout: int = 30, max_retries: int = 4):
        self.token = token.strip()
        self.chat_id = chat_id.strip()
        self.thread_id = thread_id
        self.timeout = timeout
        self.max_retries = max_retries

    @property
    def enabled(self) -> bool:
        return bool(self.token and self.chat_id)

    def _base_payload(self) -> Dict[str, Any]:
        p: Dict[str, Any] = {"chat_id": self.chat_id}
        if self.thread_id is not None:
            p["message_thread_id"] = int(self.thread_id)
        return p

    def _request(self, method: str, data: bytes, content_type: str) -> bool:
        url = f"https://api.telegram.org/bot{self.token}/{method}"
        for attempt in range(1, self.max_retries + 1):
            req = urllib.request.Request(url, data=data, headers={"Content-Type": content_type}, method="POST")
            try:
                with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                    resp.read()
                return True
            except HTTPError as exc:
                err_body = exc.read().decode("utf-8", errors="replace")
                if exc.code == 429 and attempt < self.max_retries:
                    time.sleep(10)
                    continue
                logger.warning("Telegram %s HTTP %s: %s", method, exc.code, err_body)
                return False
            except Exception as exc:
                if attempt < self.max_retries:
                    time.sleep(4)
                    continue
                logger.warning("Telegram %s error: %s", method, exc)
                return False
        return False

    def send_document(self, file_path: Path, caption: str = "") -> bool:
        if not self.enabled or not file_path.exists():
            return False
        boundary = f"----MatrizCentral{int(time.time()*1000)}"
        body = bytearray()
        fields = self._base_payload()
        if caption:
            fields["caption"] = caption[:1024]
        for k, v in fields.items():
            body.extend(f'--{boundary}\r\nContent-Disposition: form-data; name="{k}"\r\n\r\n{v}\r\n'.encode("utf-8"))
        body.extend(
            f'--{boundary}\r\nContent-Disposition: form-data; name="document"; filename="{file_path.name}"\r\n'
            f'Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n'.encode("utf-8")
        )
        body.extend(file_path.read_bytes())
        body.extend(f"\r\n--{boundary}--\r\n".encode("utf-8"))
        return self._request("sendDocument", bytes(body), f"multipart/form-data; boundary={boundary}")

    def send_message(self, text: str) -> bool:
        if not self.enabled or not text:
            return False
        ok = True
        for i in range(0, len(text), 3900):
            payload = self._base_payload()
            payload["text"] = text[i:i + 3900]
            payload["disable_web_page_preview"] = True
            if not self._request("sendMessage", json.dumps(payload).encode("utf-8"), "application/json"):
                ok = False
        return ok


def construir_resumen_telegram(
    id_ciclo: str,
    excel_name: str,
    btc_vivo: Dict[str, Any],
    stats: Dict[str, Any],
    json_files: List[str],
    traza: Optional[Dict[str, Any]] = None,
) -> str:
    ts = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    btc_txt = (
        f"${float(btc_vivo['btc_precio_vivo']):,.2f} ({_fmt_signed_pct(btc_vivo.get('btc_var_24h_pct'))} 24h | {btc_vivo.get('btc_status')})"
        if btc_vivo.get("btc_precio_vivo") else "SIN DATO VIVO"
    )
    espejo_txt = (
        f"1.1={'OK' if stats.get('espejo_11_ok') else 'OMIT'} | "
        f"1.2={'OK' if stats.get('espejo_12_ok') else 'OMIT'} | "
        f"2.1={'OK' if stats.get('espejo_21_ok') else 'OMIT'} | "
        f"2.2={'OK' if stats.get('espejo_22_ok') else 'OMIT'} | "
        f"3.1={'OK' if stats.get('espejo_31_ok') else 'OMIT'} | "
        f"3.2={'OK' if stats.get('espejo_32_ok') else 'OMIT'} | "
        f"3.3={'OK' if stats.get('espejo_33_ok') else 'OMIT'}"
    )
    lines = [
        f"📘 {BOT_NAME} • {ts}",
        f"🆔 Ciclo: {id_ciclo} | BTC: {btc_txt}",
    ]
    if traza and (traza.get("id_ciclo_cazador") or traza.get("estado_cadena_cazador")):
        lines.append(
            f"🔗 Cazador: {traza.get('id_ciclo_cazador') or 'N/D'} "
            f"({traza.get('estado_cadena_cazador') or 'N/D'})"
        )
    lines.extend([
        f"📂 Excel: {excel_name} ({stats['hojas_actualizadas']} hojas sincronizadas)",
        f"🪞 Espejos: {espejo_txt}",
        f"🧹 Dedup 3.3: {stats.get('e33_dedup', 0)} | ➕ Inyectadas E4: {stats.get('e4_inyectadas', 0)} | 🎯 Lista Trader: {stats.get('lista_trader_total', 0)}",
        f"🔌 JSONs: {', '.join(json_files) or 'ninguno'}",
        f"📊 Actualizadas: E1={stats['e1_act']} | 1.3={stats['e5_act']} | E2={stats['e2_act']} | E3={stats['e3_act']} | E4={stats['e4_act']} | E6={stats['e6_act']} ({stats.get('e6_mode')}) | E8={stats['e8_act']} | 15={stats['seg15_act']}",
        f"🏆 Muestra Autopsia Ganadoras (>=+8%): {stats['muestra_ganadoras']}",
    ])
    if stats.get("promovidas_33"):
        lines.append(f"🚦 GATILLO CONFIRMADO 3.3/6: {', '.join(stats['promovidas_33'])}")
    if stats.get("top_e4"):
        lines.append("\n🎯 TOP ETAPA 4 (PRE-GATILLO ALINEADO):")
        for it in stats["top_e4"][:8]:
            lines.append(
                f"  • {it['coin']} ({it['rol']}) | ${it['precio']:.6f} | Al {it['al_5m']} | "
                f"BB1H {_fmt_opt_metric(it['bb_1h'], '.1f', '%')} | Vol {_fmt_opt_metric(it['vol_5m'], '.2f', 'x')}"
            )
    return "\n".join(lines)


# ==============================================================================
# RESOLUCIÓN DE EXCEL Y SELECCIÓN DE MONEDAS PARA TECH SCAN
# ==============================================================================
def _resolver_excel_matriz(excel_path: Path) -> Tuple[Path, openpyxl.Workbook]:
    if excel_path.exists():
        return excel_path, openpyxl.load_workbook(excel_path)
    for patron in ("*MATRIZ_CENTRAL_MAESTRA*.xlsx", "*MATRIZ_CENTRAL*.xlsx"):
        cands = sorted(Path(".").glob(patron))
        if cands:
            logger.info("Usando Excel encontrado: %s", cands[-1].name)
            return cands[-1], openpyxl.load_workbook(cands[-1])
    raise FileNotFoundError(f"No se encontró {excel_path.name}. Abortando para no crear un archivo vacío.")


def _seleccionar_candidatas_scan(wb: openpyxl.Workbook, tickers_24h: Dict[str, Dict[str, float]], max_coins: int = MAX_TECH_SCAN_COINS) -> List[str]:
    prioridad: List[str] = []
    seen: Set[str] = set()

    def add(raw: Any) -> None:
        c = normalize_coin(raw)
        if c and c not in seen and (not tickers_24h or c in tickers_24h):
            seen.add(c)
            prioridad.append(c)

    for sh_name, col_idx in (
        ("4_ETAPA4_ROJAS_PREGATILLO", 2),
        (SHEET_COMPRIMIDAS_TRADER, 2),
        (SHEET_CARRIL_VR, 2),
        (SHEET_CARRIL_VR_LEGACY, 2),
        ("3_ETAPA3_ROJAS_EXPANSION", 2),
        ("6_PRE_EXPLOSION_PROCESO", 2),
        ("2_ETAPA2_AMARILLAS_SEGUIMIENTO", 2),
    ):
        if sh_name in wb.sheetnames:
            ws = wb[sh_name]
            for r in range(5, ws.max_row + 1):
                add(ws.cell(r, col_idx).value)
                if len(prioridad) >= max_coins:
                    return prioridad
    return prioridad[:max_coins]


# ==============================================================================
# EJECUCIÓN PRINCIPAL DEL CICLO
# ==============================================================================
def ejecutar_ciclo(
    excel_path: Path,
    cazador_path: Path,
    auditoria_path: Optional[Path],
    signals_json: Path,
    state_json: Path = Path(DEFAULT_STATE_JSON_FILE),
    extra_jsons: Optional[List[Path]] = None,
    output_path: Optional[Path] = None,
    use_binance: bool = True,
    use_telegram: bool = True,
    use_tech_scan: bool = True,
    chat_id: str = DEFAULT_CHAT_ID,
    thread_id: Optional[int] = DEFAULT_THREAD_ID,
    dry_run: bool = False,
) -> Path:
    now_art = ahora_art()
    id_ciclo_local = f"MC-{now_art.strftime('%Y%m%d-%H%M%S')}"
    target_excel, wb = _resolver_excel_matriz(excel_path)
    save_target = output_path or target_excel

    json_ctx = cargar_jsons_en_vivo(signals_json, state_json, extra_jsons)
    id_ciclo = str(json_ctx.get("trazabilidad", {}).get("id_ciclo_pre_explosion") or "").strip() or id_ciclo_local
    caz_coins, df_caz, corte_caz, caz_xlsx_resolved = cargar_cazador_solo_lectura(cazador_path)
    aud_xlsx_resolved = _resolver_ruta_auditoria(auditoria_path)

    tickers_24h: Dict[str, Dict[str, float]] = {}
    tech_map: Dict[str, Dict[str, Any]] = {}
    err_stats: Dict[str, int] = {"http_429": 0, "http_451": 0, "http_403": 0, "http_other": 0, "timeout": 0, "network_err": 0}
    client: Optional[BinanceSpotClient] = None

    if use_binance:
        client = BinanceSpotClient()
        try:
            tickers_24h = client.get_all_24h_tickers()
            logger.info("Tickers 24h descargados: %d pares USDT.", len(tickers_24h))
        except Exception as exc:
            logger.warning("No se pudieron descargar tickers 24h (%s).", exc)
        if use_tech_scan and tickers_24h:
            candidatas = _seleccionar_candidatas_scan(wb, tickers_24h, MAX_TECH_SCAN_COINS)
            with concurrent.futures.ThreadPoolExecutor(max_workers=TECH_SCAN_WORKERS) as pool:
                futs = {pool.submit(analizar_simbolo_tecnico, client, f"{c}USDT", tickers_24h.get(c)): c for c in candidatas}
                for fut in concurrent.futures.as_completed(futs):
                    c = futs[fut]
                    try:
                        tech_map[c] = fut.result()
                    except Exception as exc:
                        logger.warning("Fallo tech scan en %sUSDT: %s", c, exc)
            logger.info("Tech scan completado: %d/%d monedas.", len(tech_map), len(candidatas))
        err_stats = dict(client.error_stats)

    btc_vivo = obtener_estado_btc_vivo(tickers_24h, client=client if use_binance else None)
    stats = actualizar_matriz_central(
        wb, id_ciclo, corte_caz, tickers_24h, tech_map, json_ctx, df_caz, btc_vivo, err_stats,
        cazador_xlsx_resolved=caz_xlsx_resolved,
        auditoria_xlsx_resolved=aud_xlsx_resolved,
    )

    if not dry_run:
        if save_target.exists():
            backup_path = Path(tempfile.gettempdir()) / f"{save_target.stem}.BACKUP_SEGURIDAD{save_target.suffix}"
            shutil.copy2(save_target, backup_path)
            logger.info("Backup creado en temp: %s", backup_path)
        guardar_excel_atomico(wb, save_target)

        traza = json_ctx.get("trazabilidad", {})
        payload = {
            "id_ciclo": id_ciclo,
            "id_ciclo_matriz": id_ciclo_local,
            "id_ciclo_cazador": traza.get("id_ciclo_cazador"),
            "estado_cadena_cazador": traza.get("estado_cadena_cazador"),
            "id_ciclo_pre_explosion": traza.get("id_ciclo_pre_explosion"),
            "motor": BOT_NAME,
            "actualizado_art": now_art.strftime("%Y-%m-%d %H:%M:%S ART"),
            "actualizado_utc": datetime.now(timezone.utc).isoformat(),
            "excel_objetivo": save_target.name,
            "orden_pestanas": [s.title for s in wb.worksheets],
            "corte_rojas_cazador": corte_caz,
            "universo_cazador": len(caz_coins),
            "btc_vivo": btc_vivo,
            "errores_red_binance": err_stats,
            "jsons_conectados": json_ctx.get("archivos_json", []),
            "metricas_hojas": stats,
            "activos_escaneados": list(tech_map.values()),
        }
        escribir_json_atomico(state_json, payload)
        logger.info("Estado aislado guardado en %s", state_json.name)

    if use_telegram and not dry_run:
        token = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
        cid, tid = parse_telegram_target(chat_id, thread_id)
        notifier = TelegramNotifier(token=token, chat_id=cid, thread_id=tid)
        if notifier.enabled:
            resumen = construir_resumen_telegram(
                id_ciclo, save_target.name, btc_vivo, stats,
                json_ctx.get("archivos_json", []),
                traza=json_ctx.get("trazabilidad", {}),
            )
            if save_target.exists():
                notifier.send_document(save_target, caption=f"📘 {save_target.name} • {now_art.strftime('%Y-%m-%d %H:%M ART')}")
                time.sleep(1.0)
            notifier.send_message(resumen)

    return save_target


def main() -> None:
    parser = argparse.ArgumentParser(description="Matriz Central v6.7 Sync-Alineado-v5.27")
    parser.add_argument("--once", action="store_true")
    parser.add_argument("--no-tech-scan", action="store_true")
    parser.add_argument("--thread-id", type=int, default=DEFAULT_THREAD_ID)
    parser.add_argument("--chat-id", type=str, default=DEFAULT_CHAT_ID)
    parser.add_argument("--excel", type=str, default=DEFAULT_EXCEL_FILE)
    parser.add_argument("--cazador", type=str, default=DEFAULT_CAZADOR_FILE)
    parser.add_argument("--auditoria", type=str, default=DEFAULT_AUDITORIA_FILE)
    parser.add_argument("--signals", type=str, default=DEFAULT_SIGNALS_FILE)
    parser.add_argument("--state-json", type=str, default=DEFAULT_STATE_JSON_FILE)
    parser.add_argument("--extra-json", action="append", default=[])
    parser.add_argument("--output", type=str, default="")
    parser.add_argument("--no-binance", action="store_true")
    parser.add_argument("--no-telegram", action="store_true")
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--interval", type=float, default=DEFAULT_INTERVAL_MIN)
    args = parser.parse_args()

    common = dict(
        excel_path=Path(args.excel),
        cazador_path=Path(args.cazador),
        auditoria_path=Path(args.auditoria) if args.auditoria.strip() else None,
        signals_json=Path(args.signals),
        state_json=Path(args.state_json),
        extra_jsons=[Path(x) for x in args.extra_json if x],
        output_path=Path(args.output) if args.output.strip() else None,
        use_binance=not args.no_binance,
        use_telegram=not args.no_telegram,
        use_tech_scan=not args.no_tech_scan,
        chat_id=args.chat_id,
        thread_id=args.thread_id,
        dry_run=args.dry_run,
    )
    if args.once:
        ejecutar_ciclo(**common)
        return
    sleep_secs = max(60, int(args.interval * 60))
    while True:
        try:
            ejecutar_ciclo(**common)
        except Exception as exc:
            logger.exception("Error inesperado en ciclo continuo: %s", exc)
        time.sleep(sleep_secs)


if __name__ == "__main__":
    main()
