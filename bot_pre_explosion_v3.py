#!/usr/bin/env python3
"""
bot_pre_explosion_v3_sincronizado.py (v5.22 - Cadena Trazable SPOT PURO + Sync Integral v13 + Carriles 5B/6/15)
------------------------------------------------------------------------------------------------------------------------------------------
Ejecución en cadena 100% sincronizada y depurada contra el universo oficial de Cazador Táctico y Monedas Ganadoras:
  1) Eslabón 1 (JSONs -> Contexto en vivo; Cazador V6 en modo solo lectura como fuente única):
- Lee senales_en_vivo.json, reporte_ia_tactico.json y demás *.json externos (sin auto-ingerir estado_alertas_cripto.json).
- Excluye estrictamente High-Caps, sintéticos *B (incluye SQQQB y TQQQB), congelados/delistados y tickers no-ASCII.
- No modifica HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx.
  2) Eslabón 2 (Reparación y Sincronización Hojas 1, 2, 3, 4, 5, 5C y 5D):
- Corrige las 7 fórmulas de mediana en 1_MOTOR_PATRONES_ACUMULATIVO (H7:H13) con _xlfn.AGGREGATE.
- Purga monedas excluidas/congeladas históricas en 2_HISTORIAL_DIARIO_OCT_DIC y hace UPSERT/ESPEJO del corte vivo
       desde AUTOPSIA_VIVA_GANADORAS (sin dejar faltantes ni extras frente a 8 y 9).
- Sincroniza Spot puro desde 3_REGISTRO_MAESTRO hacia 3_VERDES_ANALISIS y actualiza el encabezado/corte de 5, 5C y 5D.
- Refresca 5D_SEGUIMIENTO_ROJAS_DIARIO para evitar Max_Subida_Pct en 0 cuando ya hay pico o subida en 5C/2/8.
  3) Eslabón 3 (Binance Spot Vivo + Carriles 5B/6/15 + Etiquetado Bloque_Corte + Dashboard Dinámico):
- Espejo triple 2_HISTORIAL_DIARIO_OCT_DIC <-> 8_AUTOPSIA_2_GANADORAS_HOY <-> 9_AUTOPSIA_3_FORENSE_24H (Bloque A).
- Reconstruye y ordena 5B_COMPRIMIDAS_TRADER por Urg_Efectiva (Carril 1 V->R vs Carril 2 V->A->R, Ciclo_Registro,
       Flags de liquidez/BB>10/SL_TOCADO y Estado_Pase_PreGatillo) y sincroniza 1:1 con 6_PREGATILLO_5M_CARRIL2
       (limpiando filas residuales debajo de las monedas activas).
- Mantiene el registro continuo en 15_COMPRIMIDAS_SEG_CONTINUO (incrementando ciclos sin borrar historial).
- Refresca 7_AUTOPSIA_1_CORTE_345 al timestamp vivo (ART) y actualiza 0_DASHBOARD_EJECUTIVO dinámicamente.
  4) Eslabón 4 (BTC Vivo Blindado + Validación 5m Estricta + Diagnóstico de Cadena + Transiciones V->A->R en Telegram Topic 2464).
"""

from __future__ import annotations

import argparse
import concurrent.futures
import json
import logging
import math
import os
import re
import tempfile
import time
import urllib.parse
import urllib.request
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple, overload
from urllib.error import HTTPError
from urllib.parse import quote

import openpyxl
from openpyxl.styles import Border, PatternFill
import pandas as pd

try:
    from zoneinfo import ZoneInfo
    ART_TZ = ZoneInfo("America/Argentina/Buenos_Aires")
except Exception:
    ART_TZ = timezone(timedelta(hours=-3))

BOT_NAME = "bot_pre_explosion_v3_sincronizado.py (v5.22-CADENA-CARRILES-5B6-V13)"
DEFAULT_EXCEL_FILE = os.getenv(
    "AUDIT_EXCEL_PATH",
    "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v13_MATRIZ_CENTRAL.xlsx",
).strip()
DEFAULT_CAZADOR_FILE = os.getenv("CAZADOR_EXCEL_PATH", "HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx").strip()
DEFAULT_GANADORAS_FILE = os.getenv("GANADORAS_EXCEL_PATH", "AUDITORIA_VERDE_GANADORAS_UNIFICADA_COMPLETA.xlsx").strip()
DEFAULT_REPORTE_IA_FILE = os.getenv("REPORTE_IA_TACTICO_PATH", "reporte_ia_tactico.json").strip()
DEFAULT_SIGNALS_FILE = os.getenv("SIGNALS_JSON_PATH", "senales_en_vivo.json").strip()
DEFAULT_STATE_JSON_FILE = os.getenv("STATE_JSON_PATH", "estado_alertas_cripto.json").strip()
DEFAULT_INTERVAL_MIN = float(os.getenv("REPORT_INTERVAL_MIN", "15"))
DEFAULT_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "-1003937091631").strip() or "-1003937091631"
_raw_tid = os.getenv("TELEGRAM_THREAD_ID", os.getenv("TELEGRAM_TOPIC_ID", "2464")).strip()
DEFAULT_THREAD_ID: Optional[int] = int(_raw_tid) if _raw_tid.isdigit() else 2464
DASHBOARD_BASE_URL = os.getenv("DASHBOARD_BASE_URL", "https://gregarious-frangollo-0346c5.netlify.app/").strip()

EXCLUDED_HIGH_CAP: Set[str] = {
    "BTC", "ETH", "BNB", "SOL", "QNT", "COMP",
    "XRP", "ADA", "DOGE", "TRX",
    "USDT", "USDC", "FDUSD", "TUSD", "BUSD", "DAI", "USDE", "XUSD",
    "EUR", "PAXG", "WBTC", "WETH",
}

WHITELIST_BX_REALES: Set[str] = {
    "BNB", "BGB", "SCB",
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
}

EXCLUDED_FROZEN_DELISTED: Set[str] = {
    "CLV", "CREAM", "ELF", "ERN", "FLM", "HIFI", "HOOK", "KDA", "REN",
}

EXCLUDED_ALL: Set[str] = EXCLUDED_HIGH_CAP | EXCLUDED_SYNTHETIC_B | EXCLUDED_FROZEN_DELISTED

REQUIRED_CORE_SHEETS: Set[str] = {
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

TIMEFRAMES = ["5m", "15m", "1h", "4h", "1d"]

ORDERBOOK_WALL_MULTIPLIER = float(os.getenv("ORDERBOOK_WALL_MULTIPLIER", "4.0"))
WIN_THRESHOLD_PCT = float(os.getenv("WIN_THRESHOLD_PCT", "8.0"))
MAX_BB_1H_COMPRESION_PCT = float(os.getenv("MAX_BB_1H_COMPRESION_PCT", "6.5"))
MAX_BB_WIDTH_OUTLIER_PCT = float(os.getenv("MAX_BB_WIDTH_OUTLIER_PCT", "50.0"))
MIN_VOL_24H_RADAR_VIVO = float(os.getenv("MIN_VOL_24H_RADAR_VIVO", "1500000.0"))
MAX_TECH_SCAN_COINS = int(os.getenv("MAX_TECH_SCAN_COINS", "24"))
TECH_SCAN_WORKERS = max(1, min(6, int(os.getenv("TECH_SCAN_WORKERS", "4"))))
DEPURAR_VERDES_SIN_PASE = os.getenv("DEPURAR_VERDES_SIN_PASE", "1").strip().lower() not in ("0", "false", "no")
PREGATILLO_URG_MIN = float(os.getenv("PREGATILLO_URG_MIN", "65.0"))
VIGILANCIA_URG_MIN = float(os.getenv("VIGILANCIA_URG_MIN", "50.0"))

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] [bot_pre_explosion_v3_sync] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("bot_pre_explosion_v3_sync")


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


def ahora_art() -> datetime:
    return datetime.now(ART_TZ)


def _fmt_fecha_10(val: Any) -> str:
    if val is None:
        return ""
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    s = str(val).strip()
    return s[:10] if len(s) >= 10 else s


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


def normalizar_prob_ia_pct(val: Any, default: float = 75.0) -> float:
    fval = safe_float(val, None)
    if fval is None or fval <= 0:
        return default
    if fval <= 1.0:
        return round(fval * 100.0, 1)
    if fval <= 10.0:
        return round(fval * 10.0, 1)
    return round(min(100.0, fval), 1)


def es_relleno_neutro_5m(bb_1h: Optional[float], vol_5m_mult: Optional[float], taker_buy_pct: Optional[float]) -> bool:
    bb_n = bb_1h in (None, 0.0)
    vol_n = vol_5m_mult in (None, 1.0)
    tk_n = taker_buy_pct in (None, 50.0)
    return bool(bb_n and vol_n and tk_n)


def normalize_coin(raw: Any) -> str:
    s = str(raw or "").strip().upper()
    if not s or s in ("NAN", "NONE", "NULL", "-", "0", "MONEDA", "TICKER", "SYMBOL", "MONEDA SPOT", "FECHA_EVEN", "RANK BINAN"):
        return ""
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    s = s.strip()
    if not s.isascii() or not re.fullmatch(r"[A-Z0-9]+", s):
        return ""
    if s in EXCLUDED_ALL:
        return ""
    if len(s) >= 5 and s.endswith("B") and s[:-1].isalpha() and s not in WHITELIST_BX_REALES:
        if s in EXCLUDED_SYNTHETIC_B or s.endswith(("XB", "LB", "SB", "AB", "DB", "KB", "TB", "NB", "MB", "RB")):
            return ""
    return s


def calcular_niveles_spot(precio_actual: float, sl_pct: float = 0.035, tp1_pct: float = 0.155, tp2_pct: float = 0.235) -> Tuple[float, float, float]:
    if precio_actual <= 0:
        return 0.0, 0.0, 0.0
    return (
        round(precio_actual * (1.0 - sl_pct), 8),
        round(precio_actual * (1.0 + tp1_pct), 8),
        round(precio_actual * (1.0 + tp2_pct), 8),
    )


def calcular_compresion_y_urgencia_5b(
    bb_1h: Optional[float],
    checks_15m: Any,
    vol_5m: Optional[float],
    alineacion_5m: Any,
) -> Tuple[float, float]:
    bb = safe_float(bb_1h, None)
    ind_comp = round(max(5.0, min(100.0, ((12.0 - bb) / 10.5) * 100.0)), 1) if (bb is not None and bb > 0) else 0.0

    s_c15 = str(checks_15m or "").strip()
    c15 = safe_float(s_c15.split("/")[0], 0.0) if "/" in s_c15 else safe_float(s_c15, 0.0)
    pts_c15 = max(0.0, min(4.0, c15)) * 6.25

    s_al5 = str(alineacion_5m or "").strip()
    al5 = safe_float(s_al5.split("/")[0], 0.0) if "/" in s_al5 else safe_float(s_al5, 0.0)
    pts_al5 = max(0.0, min(4.0, al5)) * 6.25

    vm = safe_float(vol_5m, 0.0)
    pts_vol = max(0.0, min(15.0, (vm / 2.0) * 15.0)) if vm > 0 else 0.0

    urg = round(max(0.0, min(100.0, (ind_comp * 0.35) + pts_c15 + pts_al5 + pts_vol)), 1)
    return ind_comp, urg


def _calcular_campos_5m_unificados(t_info: Dict[str, Any]) -> Dict[str, Any]:
    tf5 = (t_info.get("timeframes") or {}).get("5m", {})
    tf15 = (t_info.get("timeframes") or {}).get("15m", {})
    ma7_5, ma25_5, ma99_5 = tf5.get("ma7"), tf5.get("ma25"), tf5.get("ma99")
    if ma7_5 is not None and ma25_5 is not None and ma99_5 is not None:
        emas_5m = "ALINEADA" if (ma7_5 > ma25_5 > ma99_5) else "NUDO COMPRIMIDO"
    elif ma7_5 is not None and ma25_5 is not None:
        emas_5m = "ALINEADA" if ma7_5 >= ma25_5 else "NUDO COMPRIMIDO"
    else:
        emas_5m = "SIN DATO 5M"

    macd_h = (tf5.get("macd") or {}).get("histogram")
    macd_5m = "HISTOGRAMA +" if (macd_h is not None and macd_h > 0) else "NEUTRO / BAJISTA"
    rsi_5m = round(float(tf5["rsi14"]), 1) if tf5.get("rsi14") is not None else None

    c15 = 0
    if tf15.get("ma7") is not None and tf15.get("ma25") is not None and tf15["ma7"] >= tf15["ma25"]:
        c15 += 1
    if tf15.get("rsi14") is not None and 40.0 <= float(tf15["rsi14"]) <= 75.0:
        c15 += 1
    if safe_float(tf15.get("vol_ratio"), 0.0) >= 1.2:
        c15 += 1
    macd15_h = (tf15.get("macd") or {}).get("histogram")
    if macd15_h is not None and float(macd15_h) > 0:
        c15 += 1

    return {
        "checks_15m": f"{c15}/4",
        "emas_5m": emas_5m,
        "macd_5m": macd_5m,
        "rsi_5m": rsi_5m,
    }


def _limpiar_rango_celdas(ws: openpyxl.worksheet.worksheet.Worksheet, r_start: int, r_end: int, c_max: int) -> None:
    empty_fill, empty_border = PatternFill(fill_type=None), Border()
    for r in range(r_start, r_end + 1):
        for c in range(1, c_max + 1):
            cell = ws.cell(r, c)
            cell.value, cell.fill, cell.border = None, empty_fill, empty_border


def _escribir_bloque_a_protegido(
    ws: openpyxl.worksheet.worksheet.Worksheet,
    start_row: int,
    rows_data: List[List[Any]],
    cols_to_write: List[int],
) -> None:
    bloque_b_row = next(
        (r for r in range(start_row, ws.max_row + 1) if str(ws.cell(r, 1).value or "").strip().upper().startswith("BLOQUE")),
        None,
    )
    need = len(rows_data)
    if bloque_b_row is not None:
        avail = max(0, bloque_b_row - start_row)
        if need > avail:
            ws.insert_rows(bloque_b_row, amount=(need - avail))
            bloque_b_row += (need - avail)
    for idx, vals in enumerate(rows_data):
        for col_i, val in zip(cols_to_write, vals):
            ws.cell(start_row + idx, col_i, val)
    end_clear = (bloque_b_row - 1) if bloque_b_row is not None else ws.max_row
    for r_clr in range(start_row + need, end_clear + 1):
        for col_i in cols_to_write:
            ws.cell(r_clr, col_i).value = None


def _cargar_mapa_ganadoras_historial(wb: openpyxl.Workbook) -> Tuple[Dict[str, float], Dict[str, str]]:
    max_sub_coin: Dict[str, float] = {}
    first_win_date: Dict[str, str] = {}
    if "2_HISTORIAL_DIARIO_OCT_DIC" not in wb.sheetnames:
        return max_sub_coin, first_win_date
    ws2 = wb["2_HISTORIAL_DIARIO_OCT_DIC"]
    for r in range(5, ws2.max_row + 1):
        mon = normalize_coin(ws2.cell(r, 3).value)
        if not mon:
            continue
        f_ev = _fmt_fecha_10(ws2.cell(r, 1).value)
        cell_sub = ws2.cell(r, 7)
        es_ratio = "%" in str(cell_sub.number_format or "")
        sub_pct = normalizar_max_subida_pct(cell_sub.value, es_ratio=es_ratio)
        if sub_pct > max_sub_coin.get(mon, -999.0):
            max_sub_coin[mon] = round(sub_pct, 2)
        if sub_pct >= WIN_THRESHOLD_PCT and f_ev:
            prev_f = first_win_date.get(mon)
            if not prev_f or f_ev < prev_f:
                first_win_date[mon] = f_ev
    return max_sub_coin, first_win_date


def _leer_autopsia_viva_canonica(ganadoras_xlsx: Optional[Path]) -> Tuple[str, List[Dict[str, Any]]]:
    cand = next((p for p in (ganadoras_xlsx, Path(DEFAULT_GANADORAS_FILE)) if p and p.exists()), None)
    if cand is None:
        return "", []
    try:
        wb_g = openpyxl.load_workbook(cand, read_only=True, data_only=True)
        if "AUTOPSIA_VIVA_GANADORAS" not in wb_g.sheetnames:
            wb_g.close()
            return "", []
        ws_av = wb_g["AUTOPSIA_VIVA_GANADORAS"]
        rows_raw = list(ws_av.iter_rows(min_row=4, max_col=18, values_only=True))
        wb_g.close()
    except Exception as exc:
        logger.warning("No se pudo leer AUTOPSIA_VIVA_GANADORAS de %s: %s", cand.name, exc)
        return "", []

    fechas = [
        _fmt_fecha_10(r[0]) for r in rows_raw
        if r and re.match(r"^\d{4}-\d{2}-\d{2}$", _fmt_fecha_10(r[0]))
    ]
    if not fechas:
        return "", []
    fecha_max = max(fechas)

    seen: Set[str] = set()
    items: List[Dict[str, Any]] = []
    for r in rows_raw:
        if not r or len(r) < 10 or _fmt_fecha_10(r[0]) != fecha_max:
            continue
        mon = normalize_coin(r[1])
        if not mon or mon in seen:
            continue
        seen.add(mon)
        base_24h = safe_float(r[6], 0.0)
        pico_24h = safe_float(r[7], 0.0)
        actual_vivo = safe_float(r[8], base_24h)
        pct_vivo = safe_float(r[9], 0.0)
        max_pct = round(((pico_24h - base_24h) / base_24h) * 100.0, 2) if base_24h > 0 else round(pct_vivo, 2)
        diag = str((r[17] if len(r) > 17 else "") or f"SUBIDA_DIA: +{max_pct:.2f}%").strip()
        items.append({
            "fecha": fecha_max,
            "moneda": mon,
            "hora_comp": str(r[2] or "-").strip(),
            "hora_8": str(r[3] or "-").strip(),
            "base_24h": base_24h,
            "pico_24h": pico_24h,
            "actual_vivo": actual_vivo,
            "pct_vivo": round(pct_vivo, 2),
            "max_pct": max_pct,
            "diag": diag,
        })
    items.sort(key=lambda x: (-safe_float(x["pct_vivo"], 0.0), x["moneda"]))
    return fecha_max, items


def sincronizar_historial_ganadoras_2(
    wb: openpyxl.Workbook,
    ganadoras_xlsx: Optional[Path] = None,
    tickers_24h: Optional[Dict[str, Dict[str, float]]] = None,
) -> int:
    if "2_HISTORIAL_DIARIO_OCT_DIC" not in wb.sheetnames:
        return 0
    ws2 = wb["2_HISTORIAL_DIARIO_OCT_DIC"]
    max_c2 = max(14, ws2.max_column)
    tk_map = tickers_24h or {}

    fecha_max, items_vivos = _leer_autopsia_viva_canonica(ganadoras_xlsx)

    kept_rows: List[List[Any]] = []
    purged = 0
    for r in range(5, ws2.max_row + 1):
        c1 = ws2.cell(r, 1).value
        c3 = ws2.cell(r, 3).value
        if c1 in (None, "") and c3 in (None, ""):
            continue
        f_s = _fmt_fecha_10(c1)
        mon = normalize_coin(c3)
        if not mon:
            purged += 1
            continue
        if fecha_max and f_s == fecha_max:
            continue
        kept_rows.append([ws2.cell(r, c).value for c in range(1, max_c2 + 1)])

    live_rows: List[List[Any]] = []
    for it in items_vivos:
        mon = it["moneda"]
        f_ev = it["fecha"]
        base_24h = it["base_24h"]
        p_vivo = tk_map[mon]["lastPrice"] if (mon in tk_map and tk_map[mon]["lastPrice"] > 0) else it["actual_vivo"]
        sub_pct = round(((p_vivo - base_24h) / base_24h) * 100.0, 2) if (base_24h > 0 and p_vivo > 0) else it["pct_vivo"]
        live_rows.append([
            f_ev, f_ev[:7], mon, "SPOT_PURO", base_24h, it["pico_24h"], sub_pct,
            "SI" if sub_pct >= WIN_THRESHOLD_PCT else "NO",
            "SI" if sub_pct >= 15.5 else "NO",
            f_ev, mon, 1, "AUTOPSIA_VIVA", "ESPEJO_GANADORAS_VIVA",
        ])

    merged_rows = live_rows + kept_rows
    old_cnt = max(0, ws2.max_row - 4)
    for idx, rvals in enumerate(merged_rows):
        for c, val in enumerate(rvals[:max_c2], start=1):
            ws2.cell(5 + idx, c, val)
    if old_cnt > len(merged_rows):
        _limpiar_rango_celdas(ws2, 5 + len(merged_rows), 5 + old_cnt - 1, max_c2)
        ws2.delete_rows(5 + len(merged_rows), old_cnt - len(merged_rows))
    if purged > 0:
        logger.info("Purgadas %d filas excluidas/congeladas en 2_HISTORIAL_DIARIO_OCT_DIC.", purged)

    existing: Set[Tuple[str, str]] = {
        (_fmt_fecha_10(ws2.cell(r, 1).value), normalize_coin(ws2.cell(r, 3).value))
        for r in range(5, ws2.max_row + 1)
        if _fmt_fecha_10(ws2.cell(r, 1).value) and normalize_coin(ws2.cell(r, 3).value)
    }

    cand = next((p for p in (ganadoras_xlsx, Path(DEFAULT_GANADORAS_FILE)) if p and p.exists()), None)
    added = 0
    if cand is not None:
        try:
            wb_g = openpyxl.load_workbook(cand, read_only=True, data_only=True)
            if "VINETAS_HISTORIAL_GANADORAS" in wb_g.sheetnames:
                ws_g = wb_g["VINETAS_HISTORIAL_GANADORAS"]
                next_r = max(5, ws2.max_row + 1)
                for row in ws_g.iter_rows(min_row=4, max_col=8, values_only=True):
                    if not row or len(row) < 5 or not row[1] or not row[2]:
                        continue
                    f_ev = _fmt_fecha_10(row[1])
                    mon = normalize_coin(row[2])
                    if not re.match(r"^\d{4}-\d{2}-\d{2}$", f_ev) or not mon:
                        continue
                    if (f_ev, mon) in existing:
                        continue
                    sub_val = safe_float(row[4], 0.0)
                    sub_pct = round(sub_val * 100.0 if abs(sub_val) <= 3.0 else sub_val, 2)
                    ws2.cell(next_r, 1, f_ev)
                    ws2.cell(next_r, 2, f_ev[:7])
                    ws2.cell(next_r, 3, mon)
                    ws2.cell(next_r, 4, "SPOT_PURO")
                    ws2.cell(next_r, 7, sub_pct)
                    ws2.cell(next_r, 8, "SI" if sub_pct >= WIN_THRESHOLD_PCT else "NO")
                    ws2.cell(next_r, 9, "SI" if sub_pct >= 15.5 else "NO")
                    ws2.cell(next_r, 14, "SYNC_VINETAS_HIST")
                    existing.add((f_ev, mon))
                    next_r += 1
                    added += 1
            wb_g.close()
        except Exception as exc:
            logger.warning("No se pudo sincronizar %s hacia hoja 2: %s", cand.name, exc)

    total_ev = sum(1 for r in range(5, ws2.max_row + 1) if ws2.cell(r, 1).value not in (None, ""))
    ws2["A1"] = f"HISTORIAL DIARIO UNIFICADO DE GANADORAS ({total_ev:,} EVENTOS VERIFICADOS • OCT – DIC 2026)"
    ws2["A2"] = f"100% espejo corte {fecha_max or 'VIVO'} ({len(live_rows)} monedas) + histórico depurado • {total_ev:,} eventos."
    return len(live_rows) + added


def sincronizar_autopsia_viva_8_y_9(
    wb: openpyxl.Workbook,
    ganadoras_xlsx: Optional[Path],
    tickers_24h: Dict[str, Dict[str, float]],
) -> Tuple[int, str]:
    fecha_max, items_vivos = _leer_autopsia_viva_canonica(ganadoras_xlsx)
    if not fecha_max or not items_vivos:
        return 0, ""

    rows_8: List[List[Any]] = []
    rows_9: List[List[Any]] = []
    for it in items_vivos:
        mon = it["moneda"]
        base_24h = it["base_24h"]
        p_vivo = tickers_24h[mon]["lastPrice"] if (mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0) else it["actual_vivo"]
        pct_hoy = round(((p_vivo - base_24h) / base_24h) * 100.0, 2) if (base_24h > 0 and p_vivo > 0) else it["pct_vivo"]
        rows_8.append([fecha_max, mon, base_24h, p_vivo, pct_hoy, "AUTOPSIA_VIVA_GANADORAS", it["max_pct"]])
        rows_9.append([fecha_max, mon, "AUTOPSIA_VIVA", "-", "-", it["diag"], it["hora_comp"]])

    rows_8.sort(key=lambda x: -safe_float(x[6], 0.0))
    order_map = {row[1]: idx for idx, row in enumerate(rows_8)}
    rows_9.sort(key=lambda x: order_map.get(x[1], 9999))

    if "8_AUTOPSIA_2_GANADORAS_HOY" in wb.sheetnames:
        ws8 = wb["8_AUTOPSIA_2_GANADORAS_HOY"]
        _escribir_bloque_a_protegido(ws8, start_row=6, rows_data=rows_8, cols_to_write=[1, 2, 3, 4, 5, 6, 7])
        ws8.cell(5, 15, "Bloque_Corte")
        for r in range(6, 6 + len(rows_8)):
            ws8.cell(r, 15, f"BLOQUE_A_{fecha_max}")
        cur_blk = "BLOQUE_B_HIST"
        for r in range(6 + len(rows_8), ws8.max_row + 1):
            v1 = str(ws8.cell(r, 1).value or "").upper()
            if "BLOQUE C" in v1:
                cur_blk = "BLOQUE_C_CONS"
            elif "BLOQUE B" in v1:
                cur_blk = "BLOQUE_B_HIST"
            ws8.cell(r, 15, cur_blk)
        ws8["A1"] = f"AUTOPSIA 2 • GANADORAS DEL DÍA {fecha_max} ({len(rows_8)} MONEDAS • ESPEJO 100%)"
        ws8["A4"] = f"BLOQUE A: AUTOPSIA GANADORAS DEL DÍA {fecha_max} ({len(rows_8)} MONEDAS AUDITADAS)"

    if "9_AUTOPSIA_3_FORENSE_24H" in wb.sheetnames:
        ws9 = wb["9_AUTOPSIA_3_FORENSE_24H"]
        _escribir_bloque_a_protegido(ws9, start_row=6, rows_data=rows_9, cols_to_write=[1, 2, 3, 4, 5, 6, 7])
        ws9.cell(5, 40, "Bloque_Corte")
        for r in range(6, 6 + len(rows_9)):
            ws9.cell(r, 40, f"BLOQUE_A_{fecha_max}")
        for r in range(6 + len(rows_9), ws9.max_row + 1):
            ws9.cell(r, 40, "BLOQUE_B_FORENSE_HIST")
        ws9["A4"] = f"BLOQUE A: AUTOPSIA FORENSE ({len(rows_9)} EVENTOS • CORTE {fecha_max} • ESPEJO 100%)"

    logger.info("Espejo triple 2/8/9 sincronizado (%d monedas • corte %s).", len(rows_8), fecha_max)
    return len(rows_8), fecha_max


def sincronizar_5_y_5d_corte_vivo(wb: openpyxl.Workbook, tickers_24h: Dict[str, Dict[str, float]]) -> int:
    """
    Sincroniza encabezados de 5/5C/5D al corte vivo y completa Max_Subida_Pct en 5D_SEGUIMIENTO_ROJAS_DIARIO
    cuando figura en 0 y existe pico/retorno en 5C_VERDE_A_ROJA o en tickers_24h.
    """
    ts_short = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    ts_full = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    fecha_hoy = ahora_art().strftime("%Y-%m-%d")

    max_5c: Dict[Tuple[str, str], float] = {}
    if "5C_VERDE_A_ROJA" in wb.sheetnames:
        ws5c = wb["5C_VERDE_A_ROJA"]
        for r in range(5, ws5c.max_row + 1):
            mon = normalize_coin(ws5c.cell(r, 2).value)
            f_s = _fmt_fecha_10(ws5c.cell(r, 3).value)
            if mon and f_s:
                val = safe_float(ws5c.cell(r, 6).value, 0.0)
                if val > max_5c.get((f_s, mon), 0.0):
                    max_5c[(f_s, mon)] = round(val, 2)
        txt_5c_a2 = str(ws5c["A2"].value or "")
        if "Actualizado:" in txt_5c_a2:
            ws5c["A2"] = re.sub(r"Actualizado:\s*.*", f"Actualizado: {ts_full}", txt_5c_a2)

    actualizadas_5d = 0
    if "5D_SEGUIMIENTO_ROJAS_DIARIO" in wb.sheetnames:
        ws5d = wb["5D_SEGUIMIENTO_ROJAS_DIARIO"]
        for r in range(5, ws5d.max_row + 1):
            f_s = _fmt_fecha_10(ws5d.cell(r, 1).value)
            mon = normalize_coin(ws5d.cell(r, 2).value)
            if not mon:
                continue
            cur_max = safe_float(ws5d.cell(r, 5).value, 0.0)
            if cur_max <= 0.0:
                cand_pct = max_5c.get((f_s, mon), 0.0)
                if cand_pct <= 0.0 and f_s == fecha_hoy and mon in tickers_24h:
                    base_p = safe_float(ws5d.cell(r, 4).value, 0.0)
                    p_vivo = safe_float(tickers_24h[mon].get("lastPrice"), 0.0)
                    if base_p > 0 and p_vivo > base_p:
                        cand_pct = round(((p_vivo - base_p) / base_p) * 100.0, 2)
                if cand_pct > 0.0:
                    ws5d.cell(r, 5, cand_pct)
                    actualizadas_5d += 1
        ws5d["A2"] = f"Actualizado: {ts_short} • Responde qué pasó cada día con cada moneda Roja (100% depurado contra Cazador V6)."

    if "5_ROJAS_Y_COMPRIMIDAS" in wb.sheetnames:
        ws5 = wb["5_ROJAS_Y_COMPRIMIDAS"]
        cnt_5b = 0
        if "5B_COMPRIMIDAS_TRADER" in wb.sheetnames:
            ws5b = wb["5B_COMPRIMIDAS_TRADER"]
            cnt_5b = sum(1 for r in range(5, ws5b.max_row + 1) if normalize_coin(ws5b.cell(r, 2).value))
        ws5["A1"] = f"ANÁLISIS SEMÁFORO 🔴 ROJO Y TRANSICIÓN A MONEDAS COMPRIMIDAS (CORTE {fecha_hoy} • {cnt_5b} ACTIVAS EN 5B)"
        ws5["A2"] = f"Sincronizado {ts_short} con 5B/5C/5D/6/15 • BB Width estrecho + Var 24h controlada antes del gatillo 5m."

    return actualizadas_5d


def _cargar_historial_15_y_rutas_2(wb: openpyxl.Workbook) -> Tuple[Dict[str, int], Dict[str, str], Dict[str, str]]:
    ciclos_15: Dict[str, int] = {}
    estado_15: Dict[str, str] = {}
    if "15_COMPRIMIDAS_SEG_CONTINUO" in wb.sheetnames:
        ws15 = wb["15_COMPRIMIDAS_SEG_CONTINUO"]
        for r in range(7, ws15.max_row + 1):
            mon = normalize_coin(ws15.cell(r, 2).value)
            if not mon:
                continue
            ciclos_15[mon] = ciclos_15.get(mon, 0) + 1
            est = str(ws15.cell(r, 12).value or "").strip()
            if est and mon not in estado_15:
                estado_15[mon] = est

    ultima_ruta_2: Dict[str, str] = {}
    if "2_HISTORIAL_DIARIO_OCT_DIC" in wb.sheetnames:
        ws2 = wb["2_HISTORIAL_DIARIO_OCT_DIC"]
        for r in range(5, ws2.max_row + 1):
            mon = normalize_coin(ws2.cell(r, 3).value)
            if not mon:
                continue
            ruta = str(ws2.cell(r, 8).value or "").strip().upper()
            if ruta and mon not in ultima_ruta_2:
                ultima_ruta_2[mon] = ruta

    return ciclos_15, estado_15, ultima_ruta_2


def sincronizar_carriles_5b_6_y_15(
    wb: openpyxl.Workbook,
    caz_stats: Dict[str, Dict[str, Any]],
    tickers_24h: Dict[str, Dict[str, float]],
    tech_map: Dict[str, Dict[str, Any]],
    json_ctx: Dict[str, Any],
) -> Tuple[int, List[Dict[str, Any]]]:
    if "5B_COMPRIMIDAS_TRADER" not in wb.sheetnames:
        return 0, []

    ws5b = wb["5B_COMPRIMIDAS_TRADER"]
    ciclos_15, estado_15, ultima_ruta_2 = _cargar_historial_15_y_rutas_2(wb)
    json_por_mon = json_ctx.get("por_moneda") or {}

    candidatas: List[Dict[str, Any]] = []
    for r in range(5, ws5b.max_row + 1):
        mon = normalize_coin(ws5b.cell(r, 2).value)
        if not mon:
            break
        proc_raw = str(ws5b.cell(r, 3).value or "")
        if "CAZADOR" not in proc_raw and ws5b.max_column >= 23:
            proc_raw = str(ws5b.cell(r, 23).value or proc_raw)

        m_cnt = re.search(r"(\d+)V/(\d+)A/(\d+)R", proc_raw)
        v_c, a_c, r_c = (int(m_cnt.group(1)), int(m_cnt.group(2)), int(m_cnt.group(3))) if m_cnt else (
            int(safe_float((caz_stats.get(mon) or {}).get("veces_verde"), 0)),
            int(safe_float((caz_stats.get(mon) or {}).get("veces_amarilla"), 0)),
            int(safe_float((caz_stats.get(mon) or {}).get("veces_roja"), 0)),
        )

        t_info = tech_map.get(mon) or {}
        tf5 = _calcular_campos_5m_unificados(t_info) if t_info else {}
        tk = tickers_24h.get(mon) or {}
        j_it = json_por_mon.get(mon) or {}

        precio_vivo = safe_float(tk.get("lastPrice"), 0.0)
        if precio_vivo <= 0:
            precio_vivo = safe_float(t_info.get("precio"), 0.0)
        if precio_vivo <= 0:
            precio_vivo = safe_float(ws5b.cell(r, 7).value, safe_float(ws5b.cell(r, 10).value, 0.0))

        bb_1h = safe_float(t_info.get("bb_1h"), None)
        if bb_1h is None:
            bb_1h = safe_float(j_it.get("bb_1h"), safe_float(ws5b.cell(r, 4).value, safe_float(ws5b.cell(r, 8).value, None)))

        vol_5m = safe_float(t_info.get("vol_5m_mult"), None)
        if vol_5m is None:
            vol_5m = safe_float(j_it.get("vol_5m_mult"), safe_float(ws5b.cell(r, 13).value, safe_float(ws5b.cell(r, 16).value, 0.0)))

        ob_ratio = safe_float((t_info.get("libro_ordenes") or {}).get("imbalance_bid_ask"), None)
        if ob_ratio is None:
            ob_ratio = safe_float(ws5b.cell(r, 9).value, safe_float(ws5b.cell(r, 12).value, 1.0))

        checks_15m = tf5.get("checks_15m") or str(ws5b.cell(r, 8).value or ws5b.cell(r, 11).value or "0/4")
        al_5m = str(t_info.get("alineacion_5m") or ws5b.cell(r, 10).value or ws5b.cell(r, 13).value or "N/D")
        emas_5m = tf5.get("emas_5m") or str(ws5b.cell(r, 11).value or ws5b.cell(r, 14).value or "SIN DATO 5M")
        macd_5m = tf5.get("macd_5m") or str(ws5b.cell(r, 12).value or ws5b.cell(r, 15).value or "NEUTRO / BAJISTA")
        rsi_5m = tf5.get("rsi_5m")
        if rsi_5m is None:
            rsi_5m = safe_float(ws5b.cell(r, 14).value, safe_float(ws5b.cell(r, 17).value, 0.0))

        ind_comp, urg_base = calcular_compresion_y_urgencia_5b(bb_1h, checks_15m, vol_5m, al_5m)

        ruta_2 = ultima_ruta_2.get(mon, "")
        if "V->R" in ruta_2 or "VERDE->ROJO" in ruta_2 or (v_c > 0 and a_c <= 2 and r_c >= v_c):
            carril = "CARRIL_1 (V->R)"
        else:
            carril = "CARRIL_2 (V->A->R)"

        est_15 = estado_15.get(mon, "EN SEGUIMIENTO")
        flags: List[str] = []
        if mon == "KGST" or (safe_float(ob_ratio, 0.0) >= 20.0 and safe_float(vol_5m, 0.0) == 0.0):
            flags.append("ANOMALIA_OB_VOL0")
        if bb_1h is not None and bb_1h > 10.0:
            flags.append("FUERA_CAJA_BB>10")
        elif bb_1h is not None and bb_1h > MAX_BB_1H_COMPRESION_PCT:
            flags.append("COMPRESION_MEDIA")
        if "SL TOCADO" in est_15.upper():
            flags.append("SL_TOCADO_HOY")
        if not t_info.get("dato_5m_valido", False) and emas_5m == "SIN DATO 5M":
            flags.append("SIN_DATO_5M")

        urg_ef = urg_base
        if "ANOMALIA_OB_VOL0" in flags:
            urg_ef -= 35.0
        if "FUERA_CAJA_BB>10" in flags:
            urg_ef -= 20.0
        if "SL_TOCADO_HOY" in flags:
            urg_ef -= 10.0
        urg_ef = round(max(0.0, urg_ef), 1)

        if "ANOMALIA_OB_VOL0" in flags:
            pase_estado = "BLOQUEADO (LIQUIDEZ)"
        elif urg_ef >= PREGATILLO_URG_MIN and (bb_1h is not None and bb_1h <= MAX_BB_1H_COMPRESION_PCT):
            pase_estado = "PROMOVIDO_PRE_GATILLO"
        elif urg_ef >= VIGILANCIA_URG_MIN:
            pase_estado = "VIGILANCIA_CERCANA"
        else:
            pase_estado = "EN_ESPERA_CAJA"

        ciclos = max(1, ciclos_15.get(mon, 1))
        ciclo_txt = f"RE-COMPRIMIDA (Ciclo {ciclos})" if ciclos > 1 else "ACTIVA (Ciclo 1)"
        sl_v, tp1_v, tp2_v = calcular_niveles_spot(precio_vivo)
        proc_txt = proc_raw or f"SÍ • CAZADOR ({v_c}V/{a_c}A/{r_c}R)"

        candidatas.append({
            "mon": mon, "carril": carril, "ciclo_txt": ciclo_txt, "pase_estado": pase_estado,
            "urg_ef": urg_ef, "urg_base": urg_base, "bb_1h": round(bb_1h, 2) if bb_1h is not None else None,
            "ind_comp": ind_comp, "precio": precio_vivo, "checks_15m": checks_15m,
            "ob_ratio": round(safe_float(ob_ratio, 0.0), 2), "al_5m": al_5m, "emas_5m": emas_5m,
            "macd_5m": macd_5m, "vol_5m": round(safe_float(vol_5m, 0.0), 2), "rsi_5m": rsi_5m,
            "estado_15": est_15, "flags": ",".join(flags) or "OK", "sl": sl_v, "tp1": tp1_v, "tp2": tp2_v,
            "proc": proc_txt,
        })

    if not candidatas:
        return 0, []

    candidatas.sort(key=lambda x: (-x["urg_ef"], x["bb_1h"] if x["bb_1h"] is not None else 999.0, x["mon"]))

    old_5b_rows = max(0, ws5b.max_row - 4)
    headers_5b = [
        "Rank_Urgencia", "Moneda", "Carril_Origen", "Ciclo_Registro", "Estado_Pase_PreGatillo",
        "Urg_Efectiva", "Urg_Base_Pct", "BB_Width_1H_Pct", "Indice_Compresion", "Precio_Actual",
        "Checks_15m", "OB_Ratio", "Alineacion_5m", "EMAs_5m", "MACD_5m", "Vol_5m_x", "RSI_5m",
        "Seguimiento_15", "Flags_Calidad", "SL_Sugerido", "TP1_15_5_Pct", "TP2_23_5_Pct", "Procesos_Validados",
    ]
    ts_short = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    ws5b["A2"] = f"{len(candidatas)} altcoins candidatas ordenadas por Urgencia Efectiva -> Pase a Pre-Gatillo 5m ({ts_short})"
    for c, h in enumerate(headers_5b, 1):
        ws5b.cell(4, c, h)

    for idx, item in enumerate(candidatas, 1):
        vals = [
            idx, item["mon"], item["carril"], item["ciclo_txt"], item["pase_estado"],
            item["urg_ef"], item["urg_base"], item["bb_1h"], item["ind_comp"], item["precio"],
            item["checks_15m"], item["ob_ratio"], item["al_5m"], item["emas_5m"], item["macd_5m"],
            item["vol_5m"], item["rsi_5m"], item["estado_15"], item["flags"],
            item["sl"], item["tp1"], item["tp2"], item["proc"],
        ]
        for c, v in enumerate(vals, 1):
            ws5b.cell(4 + idx, c, v)

    if old_5b_rows > len(candidatas):
        _limpiar_rango_celdas(ws5b, 5 + len(candidatas), 4 + old_5b_rows, max(23, ws5b.max_column))

    if "6_PREGATILLO_5M_CARRIL2" in wb.sheetnames:
        ws6 = wb["6_PREGATILLO_5M_CARRIL2"]
        ws6["A4"] = f"1. ROJAS COMPRIMIDAS ACTIVAS EN PRE-GATILLO 5M (CORTE VIVO {ts_short} • {len(candidatas)} MONEDAS • SYNC 5B)"
        headers_6 = [
            "Rank", "Moneda", "Carril_Origen", "Estado_Pase", "Urg_Efectiva", "Precio Actual",
            "Checks 15m", "OB Ratio", "BB Width 1h %", "Alineación 5m", "EMAs 5m", "MACD 5m",
            "Vol Surge 5m", "RSI 5m", "Seguimiento_15", "Flags", "Stop Loss", "TP1 (+15.5%)",
        ]
        for c, h in enumerate(headers_6, 1):
            ws6.cell(5, c, h)
        for idx, item in enumerate(candidatas, 1):
            vals6 = [
                idx, item["mon"], item["carril"], item["pase_estado"], item["urg_ef"], item["precio"],
                item["checks_15m"], item["ob_ratio"], item["bb_1h"], item["al_5m"], item["emas_5m"],
                item["macd_5m"], item["vol_5m"], item["rsi_5m"], item["estado_15"], item["flags"],
                item["sl"], item["tp1"],
            ]
            for c, v in enumerate(vals6, 1):
                ws6.cell(5 + idx, c, v)
        sec2_row = next(
            (r for r in range(6 + len(candidatas), ws6.max_row + 1) if str(ws6.cell(r, 1).value or "").strip().startswith(("2.", "3.", "CALIBRACIÓN"))),
            None,
        )
        end_clear_6 = (sec2_row - 1) if sec2_row is not None else ws6.max_row
        if end_clear_6 >= 6 + len(candidatas):
            _limpiar_rango_celdas(ws6, 6 + len(candidatas), end_clear_6, max(18, ws6.max_column))
            if sec2_row is None and ws6.max_row >= 6 + len(candidatas):
                ws6.delete_rows(6 + len(candidatas), ws6.max_row - (6 + len(candidatas)) + 1)

    if "15_COMPRIMIDAS_SEG_CONTINUO" in wb.sheetnames:
        ws15 = wb["15_COMPRIMIDAS_SEG_CONTINUO"]
        txt_a2 = str(ws15["A2"].value or "")
        if "Actualizado:" in txt_a2:
            ws15["A2"] = re.sub(r"Actualizado:\s*.*", f"Actualizado: {ahora_art().strftime('%Y-%m-%d %H:%M:%S ART')}", txt_a2)

    promovidas = [c for c in candidatas if c["pase_estado"] == "PROMOVIDO_PRE_GATILLO"]
    return len(candidatas), promovidas


def parse_telegram_target(raw_target: str, raw_topic: Optional[int] = None) -> Tuple[str, Optional[int]]:
    s = (raw_target or DEFAULT_CHAT_ID).strip()
    m = re.search(r"t\.me/c/(\d+)(?:/(\d+))?", s)
    if m:
        cid = f"-100{m.group(1)}"
        tid = raw_topic if raw_topic is not None else (int(m.group(2)) if m.group(2) else DEFAULT_THREAD_ID)
        return cid, tid
    return s, (raw_topic if raw_topic is not None else DEFAULT_THREAD_ID)


def construir_url_dashboard(symbol: str, price: float, change_24h: float) -> str:
    coin = symbol.replace("USDT", "") if symbol.endswith("USDT") else symbol
    base = DASHBOARD_BASE_URL if DASHBOARD_BASE_URL.endswith("/") else f"{DASHBOARD_BASE_URL}/"
    return f"{base}?coin={quote(coin)}&price={price}&change={change_24h}"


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


def construir_radar_vivo_binance(
    tickers_24h: Dict[str, Dict[str, float]],
    caz_coins: set,
    tech_map: Dict[str, Dict[str, Any]],
    top_n: int = 15,
) -> List[Dict[str, Any]]:
    candidatas: List[Dict[str, Any]] = []
    for raw_coin, t in tickers_24h.items():
        coin = normalize_coin(raw_coin)
        if not coin:
            continue
        p_act = safe_float(t.get("lastPrice"), 0.0)
        chg_24h = safe_float(t.get("priceChangePercent"), 0.0)
        q_vol = safe_float(t.get("quoteVolume"), 0.0)
        high_p = safe_float(t.get("highPrice"), p_act)
        if p_act <= 0 or q_vol < MIN_VOL_24H_RADAR_VIVO or not (3.5 <= chg_24h <= 18.5):
            continue
        retroceso_pico_pct = ((p_act - high_p) / high_p * 100.0) if high_p > 0 else 0.0
        if retroceso_pico_pct < -5.0:
            continue
        en_cazador = coin in caz_coins
        tm = tech_map.get(coin, {})
        dato_5m_ok = bool(tm.get("dato_5m_valido", False))
        score_radar = round(
            min(100.0, (chg_24h * 3.2) + (15.0 if en_cazador else 0.0) + min(25.0, math.log10(max(1.0, q_vol / 1e6)) * 18.0)),
            1,
        )
        candidatas.append({
            "coin": coin, "symbol": f"{coin}USDT", "precio": p_act,
            "cambio_24h_pct": round(chg_24h, 2), "volumen_24h_usdt": round(q_vol, 2),
            "retroceso_desde_max_pct": round(retroceso_pico_pct, 2),
            "en_boveda_cazador": en_cazador,
            "prioridad_radar": "PRIORIDAD_MAXIMA_CRUCE" if en_cazador else "IGNICION_EXTERNA_TEMPRANA",
            "score_radar_vivo": score_radar, "dato_5m_valido": dato_5m_ok,
            "vol_5m_mult": tm.get("vol_5m_mult") if dato_5m_ok else None,
            "taker_buy_pct": tm.get("taker_buy_pct") if dato_5m_ok
