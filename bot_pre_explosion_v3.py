#!/usr/bin/env python3
"""
bot_pre_explosion_v3_sincronizado.py (v5.19 - Cadena Trazable SPOT PURO + Sync Integral v13 + Espejo 100% Ganadoras)
------------------------------------------------------------------------------------------------------------------------------------------
Ejecución en cadena 100% sincronizada y depurada contra el universo oficial de Cazador Táctico y Monedas Ganadoras:
  1) Eslabón 1 (JSONs -> Contexto en vivo; Cazador V6 en modo solo lectura como fuente única):
     - Lee senales_en_vivo.json, reporte_ia_tactico.json y demás *.json externos (sin auto-ingerir estado_alertas_cripto.json).
     - Excluye estrictamente High-Caps, sintéticos *B (incluye SQQQB y TQQQB), congelados/delistados y tickers no-ASCII.
     - No modifica HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx.
  2) Eslabón 2 (Reparación y Sincronización Hojas 1, 2, 3, 4 y 5):
     - Corrige las 7 fórmulas de mediana en 1_MOTOR_PATRONES_ACUMULATIVO (H7:H13) con _xlfn.AGGREGATE.
     - Purga monedas excluidas/congeladas históricas en 2_HISTORIAL_DIARIO_OCT_DIC y hace UPSERT/ESPEJO del corte vivo
       desde AUTOPSIA_VIVA_GANADORAS (sin dejar faltantes ni extras frente a 8 y 9).
     - Sincroniza Spot puro desde 3_REGISTRO_MAESTRO hacia 3_VERDES_ANALISIS, 4_AMARILLAS_ANALISIS y 5_ROJAS_Y_COMPRIMIDAS.
  3) Eslabón 3 (Binance Spot Vivo + Sync Real 5B/5C/5D/5E/6/7/8/9/10/10B/15 + Etiquetado Bloque_Corte + Dashboard Dinámico):
     - Espejo triple 2_HISTORIAL_DIARIO_OCT_DIC <-> 8_AUTOPSIA_2_GANADORAS_HOY <-> 9_AUTOPSIA_3_FORENSE_24H (Bloque A).
     - Agrega columna Bloque_Corte en 8 (col 15) y 9 (col 40) para evitar contaminación de sub-bloques históricos.
     - Refresca 7_AUTOPSIA_1_CORTE_345 al timestamp vivo (ART) y actualiza precios/variaciones de ganadoras del día.
     - Mantiene 5B_COMPRIMIDAS_TRADER <-> 6_PREGATILLO_5M_CARRIL2 1:1 y actualiza 0_DASHBOARD_EJECUTIVO dinámicamente.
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
from copy import copy
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple, overload
from urllib.error import HTTPError
from urllib.parse import quote

import openpyxl
from openpyxl.comments import Comment
from openpyxl.styles import Border, Font, PatternFill
import pandas as pd

try:
    from zoneinfo import ZoneInfo
    ART_TZ = ZoneInfo("America/Argentina/Buenos_Aires")
except Exception:
    ART_TZ = timezone(timedelta(hours=-3))

BOT_NAME = "bot_pre_explosion_v3_sincronizado.py (v5.19-CADENA-TRAZABLE-ESPEJO-V13)"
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
GEMINI_API_KEY = os.getenv("GEMINI_API_KEY", "").strip()
GEMINI_MODEL = os.getenv("GEMINI_MODEL", "gemini-2.5-flash").strip()

EXCLUDED_HIGH_CAP: Set[str] = {
    "BTC", "ETH", "BNB", "SOL", "QNT", "COMP",
    "XRP", "ADA", "DOGE", "TRX",
    "USDT", "USDC", "FDUSD", "TUSD", "BUSD", "DAI", "USDE", "XUSD",
    "EUR", "PAXG", "WBTC", "WETH",
}

EXCLUDED_SYNTHETIC_B: Set[str] = {
    "SOXLB", "SOXSB", "AXTIB", "BABAB", "BMNRB", "BNCB", "BOTB", "BRKBB",
    "CBRSB", "COHRB", "COINB", "CRCLB", "CRDOB", "CRWDB", "CRWVB", "CYPHB",
    "DELLB", "DJTB", "DRAMB", "FLNCB", "FRHCB", "FWDIB", "GLWB", "HOODB",
    "HPEB", "IBMB", "INTCB", "INTWB", "IRENB", "KORUB", "LITEB", "LLYB",
    "MINIMAXB", "MRNAB", "MRVLB", "MSTRB", "MUB", "MUUB", "MVLLB", "NBISB",
    "NVDAB", "POPMARTB", "SKDDB", "SKHYB", "SNDKB", "SNXXB", "AVGOB", "BEB",
    "QQQB", "TSLAB", "TSMB", "EWYB", "ANTB", "AAPLB", "AMZNB", "GOOGLB",
    "METAB", "MSFTB", "SQQQB", "TQQQB", "USARB",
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

WATCHLIST_DEFAULT = [
    "LUNCUSDT", "HMSTRUSDT", "ONDOUSDT", "STOUSDT", "TOWNSUSDT",
    "ACEUSDT", "NEIROUSDT", "PUMPUSDT", "ZAMAUSDT", "COSUSDT", "TUTUSDT",
]
TIMEFRAMES = ["5m", "15m", "1h", "4h", "1d"]

RSI_OVERSOLD = float(os.getenv("RSI_OVERSOLD", "32.0"))
SURGE_24H_THRESHOLD = float(os.getenv("SURGE_24H_THRESHOLD", "20.0"))
VOLUME_SPIKE_RATIO = float(os.getenv("VOLUME_SPIKE_RATIO", "2.2"))
ORDERBOOK_WALL_MULTIPLIER = float(os.getenv("ORDERBOOK_WALL_MULTIPLIER", "4.0"))
WIN_THRESHOLD_PCT = float(os.getenv("WIN_THRESHOLD_PCT", "8.0"))
MAX_BB_1H_COMPRESION_PCT = float(os.getenv("MAX_BB_1H_COMPRESION_PCT", "6.5"))
MAX_BB_WIDTH_OUTLIER_PCT = float(os.getenv("MAX_BB_WIDTH_OUTLIER_PCT", "50.0"))
MIN_VOL_SALTO_VR = float(os.getenv("MIN_VOL_SALTO_VR", "1.65"))
MIN_TAKER_SALTO_VR = float(os.getenv("MIN_TAKER_SALTO_VR", "55.0"))
MIN_VOL_24H_RADAR_VIVO = float(os.getenv("MIN_VOL_24H_RADAR_VIVO", "1500000.0"))
MAX_TECH_SCAN_COINS = int(os.getenv("MAX_TECH_SCAN_COINS", "18"))
TECH_SCAN_WORKERS = max(1, min(6, int(os.getenv("TECH_SCAN_WORKERS", "4"))))
DEPURAR_VERDES_SIN_PASE = os.getenv("DEPURAR_VERDES_SIN_PASE", "1").strip().lower() not in ("0", "false", "no")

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
    if len(s) >= 5 and s.endswith("B") and s[:-1].isalpha() and s not in {"BNB", "BGB", "SCB"}:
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
    if bb is not None and bb > 0:
        ind_comp = round(max(5.0, min(100.0, ((12.0 - bb) / 10.5) * 100.0)), 1)
    else:
        ind_comp = 0.0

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


def _calcular_estado_pregatillo_5m(
    tiene_vivo: bool,
    al_5m: Any,
    emas_5m: Any,
    macd_5m: Any,
    vol_5m: Any,
) -> str:
    if not tiene_vivo:
        return "⚪ SIN DATO 5M EN VIVO"
    al_pts = int(safe_float(al_5m, 0))
    vm = safe_float(vol_5m, 0.0)
    ema_ok = "ALINEADA" in str(emas_5m or "").upper()
    macd_ok = "HISTOGRAMA +" in str(macd_5m or "").upper()
    if al_pts >= 4 and ema_ok and macd_ok and vm >= 1.5:
        return "🟢 GATILLO 5M ACTIVO"
    if al_pts >= 3 or (ema_ok and macd_ok) or (al_pts >= 2 and vm >= 1.8):
        return "🟡 PRE-GATILLO 5M (VIGILAR CRUCE)"
    return "🔴 EN CAJA 5M (ESPERAR VOLUMEN)"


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
    """Lee la fuente canónica del día desde AUTOPSIA_VIVA_GANADORAS (sin filtrar por +8% si el libro espejo tiene 45)."""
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
    """
    Purga monedas excluidas/congeladas y hace UPSERT/ESPEJO del corte vivo desde AUTOPSIA_VIVA_GANADORAS
    en 2_HISTORIAL_DIARIO_OCT_DIC (y complementa con VINETAS_HISTORIAL_GANADORAS para fechas históricas).
    """
    if "2_HISTORIAL_DIARIO_OCT_DIC" not in wb.sheetnames:
        return 0
    ws2 = wb["2_HISTORIAL_DIARIO_OCT_DIC"]
    max_c2 = max(14, ws2.max_column)
    tk_map = tickers_24h or {}

    fecha_max, items_vivos = _leer_autopsia_viva_canonica(ganadoras_xlsx)

    # 1) Purga excluidas/congeladas y, si hay corte vivo canónico, reemplaza el bloque de fecha_max para espejo 1:1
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

    # 2) Agregar filas históricas nuevas desde VINETAS_HISTORIAL_GANADORAS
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
    """Conecta AUTOPSIA_VIVA_GANADORAS en vivo con 8_AUTOPSIA_2_GANADORAS_HOY y 9_AUTOPSIA_3_FORENSE_24H + Bloque_Corte."""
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


def ahora_art() -> datetime:
    return datetime.now(ART_TZ)


def _fmt_dia_es(dt: datetime) -> str:
    dias = ["LUNES", "MARTES", "MIÉRCOLES", "JUEVES", "VIERNES", "SÁBADO", "DOMINGO"]
    meses = [
        "", "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
        "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE",
    ]
    return f"{dt.day:02d} {meses[dt.month]} - {dias[dt.weekday()]}"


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


def sanear_payload_estado(payload: Dict[str, Any]) -> Dict[str, Any]:
    activos = payload.get("activos") or []
    idx: Dict[str, Dict[str, Any]] = {}
    for a in activos:
        c = normalize_coin(a.get("coin"))
        if c:
            a["coin"] = c
            idx[c] = a

    cadena = payload.setdefault("cadena_v12", {})
    saltos_raw = payload.get("saltos_verde_a_rojo") or []
    saltos_cadena = cadena.get("saltos_verde_a_rojo") or []
    saltos_coins = {
        normalize_coin(x.get("coin"))
        for x in (saltos_raw + saltos_cadena)
        if isinstance(x, dict) and normalize_coin(x.get("coin"))
    }

    for c in saltos_coins:
        if c in idx:
            idx[c]["salto_verde_rojo"] = True
            idx[c]["carril"] = "SALTO_VERDE_ROJO"

    for lista_key in ("pregatillo_5m", "comprimidas", "saltos_verde_a_rojo", "ganadoras_hoy"):
        items = cadena.get(lista_key) or []
        for item in items:
            if not isinstance(item, dict):
                continue
            c = normalize_coin(item.get("coin"))
            if not c or c not in idx:
                continue
            base = idx[c]
            if base.get("dato_5m_valido") and base.get("alineacion_5m") not in (None, "N/D"):
                item["alineacion_5m"] = base["alineacion_5m"]
            if lista_key == "saltos_verde_a_rojo" or c in saltos_coins:
                item["salto_verde_rojo"] = True
                item["carril"] = "SALTO_VERDE_ROJO"

    saltos_canon: List[Dict[str, Any]] = []
    seen_saltos: Set[str] = set()
    for s_obj in (saltos_cadena + saltos_raw):
        if not isinstance(s_obj, dict):
            continue
        c = normalize_coin(s_obj.get("coin"))
        if not c or c in seen_saltos:
            continue
        seen_saltos.add(c)
        s_copy = dict(s_obj)
        s_copy["coin"] = c
        s_copy["salto_verde_rojo"] = True
        s_copy["carril"] = "SALTO_VERDE_ROJO"
        saltos_canon.append(s_copy)

    cadena["saltos_verde_a_rojo"] = saltos_canon
    payload["saltos_verde_a_rojo"] = saltos_canon
    payload["total_saltos_verde_a_rojo"] = len(saltos_canon)

    metricas = payload.setdefault("metricas_cadena_excel", {})
    pre_v12 = len(cadena.get("pregatillo_5m") or [])
    if metricas.get("pregatillo_act", 0) != pre_v12:
        metricas["pregatillo_act_excel_raw"] = metricas.get("pregatillo_act", 0)
        metricas["pregatillo_act"] = pre_v12

    payload["total_activos"] = len(activos)
    return payload


def detectar_salto_verde_a_rojo(
    catalogacion: str,
    bb_1h: float,
    vol_mult: float,
    taker_buy_pct: float,
    var_24h: float,
    alineacion_pts: int,
    historial_cazador: Optional[Dict[str, Any]] = None,
    texto_senales: str = "",
) -> bool:
    cat_u = str(catalogacion or "").strip().upper()
    txt_u = str(texto_senales or "").strip().upper()
    if any(k in (cat_u + " " + txt_u) for k in ("SALTO_VERDE_ROJO", "VERDE_A_ROJO", "VERDE_ROJO", "SALTO_DIRECTO", "IGNICION_DIRECTA")):
        return True
    st = historial_cazador or {}
    v_cnt = int(safe_float(st.get("veces_verde"), 0))
    a_cnt = int(safe_float(st.get("veces_amarilla"), 0))
    r_cnt = int(safe_float(st.get("veces_roja"), 0))
    viene_de_verde_directo = ("VERDE" in cat_u) or (v_cnt > 0 and a_cnt == 0) or (r_cnt > 0 and a_cnt == 0 and v_cnt > 0)
    esta_comprimida = (0.0 < bb_1h <= MAX_BB_1H_COMPRESION_PCT)
    ignicion_fuerte = (
        vol_mult >= MIN_VOL_SALTO_VR
        and taker_buy_pct >= MIN_TAKER_SALTO_VR
        and alineacion_pts >= 3
        and (-2.0 <= var_24h <= 18.0)
    )
    return bool((viene_de_verde_directo or esta_comprimida) and ignicion_fuerte)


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
            "taker_buy_pct": tm.get("taker_buy_pct") if dato_5m_ok else None,
            "taker_buy_5m_real_pct": tm.get("taker_buy_5m_real_pct") if dato_5m_ok else None,
            "stop_loss": round(p_act * 0.965, 8), "tp1": round(p_act * 1.155, 8),
            "dashboard_url": construir_url_dashboard(f"{coin}USDT", p_act, chg_24h),
        })
    candidatas.sort(key=lambda x: (-int(x["en_boveda_cazador"]), -x["score_radar_vivo"], -x["volumen_24h_usdt"]))
    return candidatas[:top_n]


def sma(values: List[float], period: int) -> Optional[float]:
    return (sum(values[-period:]) / period) if (len(values) >= period and period > 0) else None


def ema_series(values: List[float], period: int) -> List[Optional[float]]:
    if not values or period <= 0:
        return []
    if len(values) < period:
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


def ema_latest(values: List[float], period: int) -> Optional[float]:
    s = ema_series(values, period)
    return s[-1] if s else None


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


def macd_latest(closes: List[float], fast: int = 12, slow: int = 26, signal: int = 9) -> Dict[str, Optional[float]]:
    if len(closes) < slow + signal:
        return {"macd": None, "signal": None, "histogram": None}
    ef = ema_series(closes, fast)
    es = ema_series(closes, slow)
    line = [f - s for f, s in zip(ef, es) if f is not None and s is not None]
    if len(line) < signal:
        return {"macd": None, "signal": None, "histogram": None}
    sig = ema_series(line, signal)
    m_val, s_val = line[-1], sig[-1]
    return {"macd": m_val, "signal": s_val, "histogram": (m_val - s_val) if (m_val is not None and s_val is not None) else None}


def bollinger_latest(values: List[float], period: int = 20, mult: float = 2.0, max_width_pct: float = MAX_BB_WIDTH_OUTLIER_PCT) -> Dict[str, Optional[float]]:
    if len(values) < period or period <= 1:
        return {"mid": None, "upper": None, "lower": None, "width_pct": None, "percent_b": None}
    win = values[-period:]
    mid = sum(win) / period
    if mid <= 0:
        return {"mid": None, "upper": None, "lower": None, "width_pct": None, "percent_b": None}
    std = math.sqrt(sum((x - mid) ** 2 for x in win) / period)
    upper, lower = mid + mult * std, mid - mult * std
    width_pct = (upper - lower) / mid * 100.0
    if width_pct < 0 or width_pct > max_width_pct:
        width_pct = None
    span = upper - lower
    pct_b = ((values[-1] - lower) / span) if span > 0 else None
    return {"mid": mid, "upper": upper, "lower": lower, "width_pct": round(width_pct, 2) if width_pct is not None else None, "percent_b": round(pct_b, 3) if pct_b is not None else None}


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
    bids, asks = orderbook.get("bids", []), orderbook.get("asks", [])
    bid_qtys = [float(b[1]) for b in bids if len(b) >= 2]
    ask_qtys = [float(a[1]) for a in asks if len(a) >= 2]
    avg_bid = (sum(bid_qtys) / len(bid_qtys)) if bid_qtys else 0.0
    avg_ask = (sum(ask_qtys) / len(ask_qtys)) if ask_qtys else 0.0
    muro_soporte = next(({"precio": float(b[0]), "cantidad": float(b[1]), "ratio_promedio": round(float(b[1]) / avg_bid, 2)} for b in bids if len(b) >= 2 and avg_bid > 0 and float(b[1]) >= avg_bid * ORDERBOOK_WALL_MULTIPLIER), None)
    muro_resistencia = next(({"precio": float(a[0]), "cantidad": float(a[1]), "ratio_promedio": round(float(a[1]) / avg_ask, 2)} for a in asks if len(a) >= 2 and avg_ask > 0 and float(a[1]) >= avg_ask * ORDERBOOK_WALL_MULTIPLIER), None)
    total_bid, total_ask = sum(bid_qtys[:20]), sum(ask_qtys[:20])
    imb = (total_bid / total_ask) if total_ask > 0 else 1.0
    denom = total_bid + total_ask
    return {"muro_soporte": muro_soporte, "muro_resistencia": muro_resistencia, "imbalance_bid_ask": round(imb, 2), "taker_buy_pct": round((total_bid / denom) * 100.0, 1) if denom > 0 else None, "precio_referencia": current_price}


def calcular_niveles_escalonados(precio_actual: float, soporte_cercano: Optional[float] = None) -> List[Dict[str, Any]]:
    base = soporte_cercano if (soporte_cercano and 0 < soporte_cercano < precio_actual) else precio_actual
    return [{"tramo": f"Cebo {i}", "precio_limite": base * (1.0 - d), "descuento_pct": round(d * 100.0, 1), "asignacion_pct": int(w * 100)} for i, (d, w) in enumerate(zip([0.02, 0.05, 0.09, 0.14], [0.20, 0.25, 0.25, 0.30]), start=1)]


def evaluar_candidata_ia_spot(analisis: Dict[str, Any]) -> Dict[str, Any]:
    tf1h = analisis.get("timeframes", {}).get("1h", {})
    tf15m = analisis.get("timeframes", {}).get("15m", {})
    bb1h, bb15m = tf1h.get("bollinger", {}), tf15m.get("bollinger", {})
    ob = analisis.get("libro_ordenes", {})
    faltantes = []
    if not analisis.get("precio") or float(analisis["precio"]) <= 0:
        faltantes.append("precio")
    if tf1h.get("rsi14") is None:
        faltantes.append("rsi14_1h")
    if tf1h.get("vol_ratio") is None or float(tf1h.get("vol_ratio") or 0) <= 0:
        faltantes.append("vol_ratio_1h")
    if bb1h.get("width_pct") is None or bb1h.get("percent_b") is None:
        faltantes.append("bollinger_1h")
    if faltantes:
        return {"datos_completos": "NO", "faltantes": ", ".join(faltantes), "estado_candidata": "DATOS_INCOMPLETOS", "score_seleccion": 0.0, "salto_verde_rojo": False, "que_falta_gatillo": f"Completar: {','.join(faltantes)}"}
    chg24 = float(analisis.get("cambio_24h_pct", 0.0))
    rsi1h, vol1h, vol15m = float(tf1h.get("rsi14", 50.0)), float(tf1h.get("vol_ratio") or 0.0), float(tf15m.get("vol_ratio") or 0.0)
    imb = float(ob.get("imbalance_bid_ask", 1.0))
    taker_raw = analisis.get("taker_buy_5m_real_pct") if analisis.get("taker_buy_5m_real_pct") is not None else ob.get("taker_buy_pct")
    taker_pct = safe_float(taker_raw, 0.0) if taker_raw is not None else 0.0
    width1h, pct_b1h, pct_b15m = float(bb1h.get("width_pct", 99.0)), float(bb1h.get("percent_b", 0.5)), float(bb15m.get("percent_b", 0.5))
    al_pts = int(safe_float(analisis.get("alineacion_5m_pts"), 0))
    if chg24 >= SURGE_24H_THRESHOLD or pct_b1h > 1.05:
        return {"datos_completos": "SÍ", "faltantes": "-", "estado_candidata": "DESCARTADA_EXTENDIDA", "score_seleccion": 15.0, "salto_verde_rojo": False, "que_falta_gatillo": "Subida extendida; evitar persecución"}
    score, faltas = 0.0, []
    score += 30.0 if width1h <= 8.0 else (18.0 if width1h <= 14.0 else 0.0)
    if width1h > 14.0:
        faltas.append(f"BB Width 1H ({width1h:.1f}% <= 8%)")
    score += 20.0 if 0.15 <= pct_b1h <= 0.85 else 0.0
    score += 20.0 if 33.0 <= rsi1h <= 68.0 else 0.0
    score += 15.0 if vol1h >= 1.25 else 0.0
    score += 15.0 if vol15m >= 1.35 else 0.0
    if imb >= 1.20:
        score += 5.0
    salto_vr = detectar_salto_verde_a_rojo("VERDE_COMPRIMIDA" if width1h <= MAX_BB_1H_COMPRESION_PCT else "ROJA", width1h, max(vol15m, vol1h), taker_pct, chg24, al_pts)
    if salto_vr:
        score += 12.0
    score = round(min(score, 100.0), 1)
    estado = "SALTO_VERDE_ROJO_LISTA_GATILLO" if (salto_vr and taker_pct >= 58.0 and al_pts >= 3) else ("ELEGIDA_LISTA_GATILLO" if (score >= 75.0 and pct_b15m >= 0.70 and vol15m >= 1.35 and taker_pct >= 58.0 and al_pts >= 3) else ("ELEGIDA_VIGILAR_COMPRESION" if (score >= 60.0 and taker_pct >= 55.0) else "EN_ESPERA_CONDICION"))
    return {"datos_completos": "SÍ", "faltantes": "-", "estado_candidata": estado, "score_seleccion": score, "salto_verde_rojo": salto_vr, "que_falta_gatillo": "Salto directo Verde->Rojo detectado" if salto_vr else ("Lista para gatillo" if not faltas else " | ".join(faltas))}


def calcular_alineacion_5m(precio: float, cambio_24h: float, tf_data: Dict[str, Dict[str, Any]], ob: Dict[str, Any]) -> Tuple[int, str]:
    puntos = 0
    tf15, tf1h, tf4h = tf_data.get("15m", {}), tf_data.get("1h", {}), tf_data.get("4h", {})
    if precio > 0 and tf15.get("ma7") is not None and tf15.get("ma25") is not None and precio >= tf15["ma7"] >= tf15["ma25"]:
        puntos += 1
    elif cambio_24h > 0:
        puntos += 1
    if tf15.get("rsi14") is not None and 45.0 <= float(tf15["rsi14"]) <= 75.0:
        puntos += 1
    elif tf1h.get("rsi14") is not None and 42.0 <= float(tf1h["rsi14"]) <= 72.0:
        puntos += 1
    if safe_float(tf15.get("vol_ratio"), 0.0) >= 1.20 or safe_float(tf1h.get("vol_ratio"), 0.0) >= 1.25:
        puntos += 1
    if tf4h.get("supertrend") == "ALCISTA" or safe_float(ob.get("imbalance_bid_ask"), 1.0) >= 1.15:
        puntos += 1
    puntos = max(0, min(4, puntos))
    return puntos, f"{puntos}/4"


_GEMINI_RESOLVED_ENDPOINT: Optional[str] = None
_GEMINI_DISABLED_FOR_RUN: bool = False


def _descubrir_endpoint_gemini() -> Optional[str]:
    global _GEMINI_RESOLVED_ENDPOINT, _GEMINI_DISABLED_FOR_RUN
    if _GEMINI_DISABLED_FOR_RUN:
        return None
    if _GEMINI_RESOLVED_ENDPOINT:
        return _GEMINI_RESOLVED_ENDPOINT
    if not GEMINI_API_KEY:
        _GEMINI_DISABLED_FOR_RUN = True
        return None
    preferidos = [GEMINI_MODEL.replace("models/", "").strip(), "gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-2.0-flash"]
    for api_ver in ("v1beta", "v1"):
        list_url = f"https://generativelanguage.googleapis.com/{api_ver}/models?key={quote(GEMINI_API_KEY)}"
        try:
            with urllib.request.urlopen(urllib.request.Request(list_url), timeout=5) as resp:
                data = json.loads(resp.read().decode("utf-8"))
                avail = [f"{api_ver}/{m.get('name')}" for m in data.get("models", []) if "generateContent" in m.get("supportedGenerationMethods", [])]
                for pref in preferidos:
                    for ep in avail:
                        if pref and ep.endswith(f"/{pref}"):
                            _GEMINI_RESOLVED_ENDPOINT = f"https://generativelanguage.googleapis.com/{ep}:generateContent"
                            return _GEMINI_RESOLVED_ENDPOINT
        except Exception:
            continue
    _GEMINI_DISABLED_FOR_RUN = True
    return None


def generar_lectura_gemini(analisis: Dict[str, Any]) -> str:
    fallback = f"{analisis.get('coin', '?')}: alerta {analisis.get('tipo_alerta', 'MONITOREO')} ({safe_float(analisis.get('cambio_24h_pct')):+.2f}% 24h)."
    ep = _descubrir_endpoint_gemini()
    if not ep:
        return fallback
    payload = {"contents": [{"parts": [{"text": f"Resume en 1 frase objetiva spot: {json.dumps(analisis, ensure_ascii=False)}"}]}]}
    try:
        req = urllib.request.Request(f"{ep}?key={quote(GEMINI_API_KEY)}", data=json.dumps(payload).encode("utf-8"), headers={"Content-Type": "application/json"}, method="POST")
        with urllib.request.urlopen(req, timeout=6) as resp:
            parts = json.loads(resp.read().decode("utf-8")).get("candidates", [{}])[0].get("content", {}).get("parts", [])
            if parts and parts[0].get("text"):
                return parts[0]["text"].strip()
    except Exception:
        pass
    return fallback


def descubrir_archivos_json(primary_signals: Path, state_json: Path, extra_jsons: Optional[List[Path]] = None) -> List[Path]:
    exclude_self = {state_json.name.lower(), "estado_alertas_cripto.json"}
    candidates = [p for p in ([primary_signals, Path(DEFAULT_REPORTE_IA_FILE)] + (extra_jsons or [])) if p and p.exists() and p.name.lower() not in exclude_self]
    for p in sorted(Path(".").glob("*.json")):
        name_l = p.name.lower()
        if name_l not in exclude_self and any(k in name_l for k in ("senal", "señal", "alerta", "estado", "cripto", "crypto", "cazador", "pre_explosion", "explosion", "matriz", "trader", "aprendizaje", "tactico")):
            candidates.append(p)
    seen, ordered = set(), []
    for c in candidates:
        rp = str(c.resolve())
        if rp not in seen:
            seen.add(rp)
            ordered.append(c)
    return ordered


def _extraer_items_desde_json(obj: Any, source_name: str) -> List[Dict[str, Any]]:
    rows, raw_list = [], []
    if isinstance(obj, list):
        raw_list = obj
    elif isinstance(obj, dict):
        for key in ("activos", "senales", "señales", "senales_activas_evaluadas", "alertas", "items", "data", "monedas", "resultados", "candidatas", "saltos_verde_a_rojo", "top_candidatas"):
            if isinstance(obj.get(key), list):
                raw_list.extend(obj[key])
        if not raw_list and any(k in obj for k in ("moneda", "symbol", "coin", "ticker")):
            raw_list = [obj]
    for item in raw_list:
        if not isinstance(item, dict):
            continue
        mon = normalize_coin(item.get("moneda") or item.get("coin") or item.get("symbol") or item.get("ticker"))
        if not mon:
            continue
        cat_raw = str(item.get("catalogacion") or item.get("catalogación") or item.get("color") or "").strip().upper()
        if cat_raw in ("ROJO", "AMARILLO"):
            cat_raw = cat_raw + "A"
        ts_raw = str(item.get("timestamp_utc") or item.get("fecha") or "")
        fecha_s = ts_raw[:10] if len(ts_raw) >= 10 and re.match(r"^\d{4}-\d{2}-\d{2}$", ts_raw[:10]) else ahora_art().strftime("%Y-%m-%d")
        p_ini = safe_float(item.get("precio_inicial") if item.get("precio_inicial") is not None else item.get("precio_actual") or item.get("precio"), 0.0)
        var24 = safe_float(item.get("var_24h") if item.get("var_24h") is not None else item.get("cambio_24h_pct"), 0.0)
        vol1h = safe_float(item.get("vol_1h") or item.get("vol_5m_mult"), None)
        bb_1h = safe_float(item.get("bb_1h"), None)
        if bb_1h is not None and (bb_1h < 0 or bb_1h > MAX_BB_WIDTH_OUTLIER_PCT):
            bb_1h = None
        taker_buy_pct = safe_float(item.get("taker_buy_pct") if item.get("taker_buy_pct") is not None else item.get("taker_buy"), None)
        es_neutro = es_relleno_neutro_5m(bb_1h, vol1h, taker_buy_pct)
        dato_5m_valido = bool(item.get("dato_5m_valido", False) and vol1h is not None and taker_buy_pct is not None and not es_neutro)
        rows.append({
            "moneda": mon, "catalogacion": cat_raw or "AMARILLA", "salto_verde_rojo": bool(item.get("salto_verde_rojo")),
            "fecha": fecha_s, "precio_inicial": p_ini, "var_24h": var24, "vol_1h": vol1h, "vol_5m_mult": vol1h,
            "bb_1h": bb_1h if dato_5m_valido else None, "taker_buy_pct": taker_buy_pct if dato_5m_valido else None,
            "alineacion_5m": str(item.get("alineacion_5m") or "N/D").strip() if dato_5m_valido else "N/D",
            "dato_5m_valido": dato_5m_valido, "prob_ia": normalizar_prob_ia_pct(item.get("prob_ia"), 75.0),
            "origen_json": source_name,
        })
    return rows


def cargar_y_sincronizar_jsons(primary_signals: Path, state_json: Path, cazador_xlsx: Optional[Path] = None, extra_jsons: Optional[List[Path]] = None, dry_run: bool = False) -> Dict[str, Any]:
    json_files = descubrir_archivos_json(primary_signals, state_json, extra_jsons)
    collected_items, loaded_names, json_by_coin = [], [], {}
    corte_cazador_art = ""
    for jf in json_files:
        try:
            parsed = json.loads(jf.read_text(encoding="utf-8"))
            if isinstance(parsed, dict) and jf.name == "reporte_ia_tactico.json":
                corte_cazador_art = str(parsed.get("corte_vivo_art") or parsed.get("fecha_actualizacion") or "").strip()
            items = _extraer_items_desde_json(parsed, jf.name)
            collected_items.extend(items)
            loaded_names.append(jf.name)
            for it in items:
                json_by_coin[it["moneda"]] = it
        except Exception as exc:
            logger.warning("No se pudo leer JSON %s: %s", jf.name, exc)
    return {"archivos_json": loaded_names, "total_items_json": len(collected_items), "items_lista": collected_items, "corte_cazador_art": corte_cazador_art, "por_moneda": json_by_coin}


def depurar_espejo_cazador_v12(wb: openpyxl.Workbook, caz_coins: Optional[set] = None) -> int:
    if "10B_ESPEJO_CAZADOR_TACTICO" not in wb.sheetnames:
        return 0
    ws10b = wb["10B_ESPEJO_CAZADOR_TACTICO"]
    max_c, kept_rows, removed = ws10b.max_column, [], 0
    for r in range(5, ws10b.max_row + 1):
        mon = normalize_coin(ws10b.cell(r, 2).value)
        if not mon or (caz_coins and mon not in caz_coins):
            removed += 1
            continue
        vals = [ws10b.cell(r, c).value for c in range(1, max_c + 1)]
        vals[0], vals[1] = len(kept_rows) + 1, mon
        kept_rows.append(vals)
    old_count = max(0, ws10b.max_row - 4)
    if removed > 0:
        for idx, vals in enumerate(kept_rows):
            for c, v in enumerate(vals, start=1):
                ws10b.cell(5 + idx, c, v)
        if old_count > len(kept_rows):
            ws10b.delete_rows(5 + len(kept_rows), old_count - len(kept_rows))
    ws10b["A1"].value = f"ESPEJO Y LEY DEL BOT CAZADOR TÁCTICO ({len(kept_rows)} MONEDAS OFICIALES — SIN INVENTAR)"
    return removed


def reconstruir_10_y_10b_desde_cazador(wb: openpyxl.Workbook, df_reg: pd.DataFrame, hist_max_win: Optional[Dict[str, float]] = None) -> Tuple[int, int]:
    if df_reg is None or df_reg.empty:
        return 0, 0
    hist_map = hist_max_win or {}
    df = df_reg.copy()
    if "Moneda_Norm" not in df.columns:
        df["Moneda_Norm"] = df["Moneda"].apply(normalize_coin)
    df = df[df["Moneda_Norm"] != ""].copy()
    if df.empty:
        return 0, 0
    df["Cat_Norm"] = df["Cat_Norm"].astype(str).str.strip().str.upper()
    df["Fecha_dt"] = pd.to_datetime(df["Fecha_dt"], errors="coerce")
    df["Fecha_S"] = df["Fecha_dt"].dt.strftime("%Y-%m-%d").fillna("")
    df = df[df["Fecha_S"].str.match(r"^\d{4}-\d{2}-\d{2}$", na=False)].copy()
    df["Precio_Ini"] = pd.to_numeric(df["Precio Inicial ($)"], errors="coerce").fillna(0.0) if "Precio Inicial ($)" in df.columns else 0.0
    df["Max_Sub_Pct"] = df["Máx. Subida (%)"].apply(normalizar_max_subida_pct).fillna(0.0) if "Máx. Subida (%)" in df.columns else 0.0
    df = df.sort_values(["Fecha_dt", "Max_Sub_Pct", "Moneda_Norm"], ascending=[False, False, True]).drop_duplicates(subset=["Fecha_S", "Moneda_Norm", "Cat_Norm"], keep="first")
    fecha_max = df["Fecha_S"].max()
    total_10 = total_10b = 0

    if "10_CAZADOR_Y_EMBUDO" in wb.sheetnames:
        ws10 = wb["10_CAZADOR_Y_EMBUDO"]
        old_cnt = max(0, ws10.max_row - 4)
        rows_10 = []
        for _, rr in df.iterrows():
            f_s, mon, cat = str(rr["Fecha_S"])[:10], str(rr["Moneda_Norm"]), str(rr["Cat_Norm"])
            sub_pct = round(max(safe_float(rr["Max_Sub_Pct"], 0.0), safe_float(hist_map.get(mon, 0.0), 0.0)), 2)
            rows_10.append([f_s, mon, cat, 75.0, safe_float(rr["Precio_Ini"], 0.0), "1d", "ENVIADA_PRE_EXPLOSION" if cat == "ROJA" else "NO_APLICA_ETAPA", "REBOTE_EXITOSO (>=+8%)" if sub_pct >= WIN_THRESHOLD_PCT else "EN_SEGUIMIENTO", f"Sync 1:1 Cazador V6 ({fecha_max})", 1 if sub_pct >= WIN_THRESHOLD_PCT else 0])
        for idx, vals in enumerate(rows_10):
            for c, v in enumerate(vals, start=1):
                ws10.cell(5 + idx, c, v)
        if old_cnt > len(rows_10):
            ws10.delete_rows(5 + len(rows_10), old_cnt - len(rows_10))
        total_10 = len(rows_10)
        ws10["A1"] = f"PUENTE CAZADOR TÁCTICO (ETAPA 1) -> PRE-EXPLOSIÓN ({total_10:,} REGISTROS • HASTA {fecha_max})"

    if "10B_ESPEJO_CAZADOR_TACTICO" in wb.sheetnames:
        ws10b = wb["10B_ESPEJO_CAZADOR_TACTICO"]
        old_cnt = max(0, ws10b.max_row - 4)
        rows_10b = []
        for mon, grp in df.groupby("Moneda_Norm"):
            sub = grp.sort_values("Fecha_dt")
            v_c, a_c, r_c = int((sub["Cat_Norm"] == "VERDE").sum()), int((sub["Cat_Norm"] == "AMARILLA").sum()), int((sub["Cat_Norm"] == "ROJA").sum())
            f1, f2 = str(sub["Fecha_S"].iloc[0])[:10], str(sub["Fecha_S"].iloc[-1])[:10]
            try:
                dias = max(0, (datetime.strptime(f2, "%Y-%m-%d") - datetime.strptime(f1, "%Y-%m-%d")).days)
            except Exception:
                dias = 0
            max_sub = round(max(safe_float(sub["Max_Sub_Pct"].max(), 0.0), safe_float(hist_map.get(mon, 0.0), 0.0)), 2)
            rows_10b.append([0, mon, v_c + a_c + r_c, v_c, a_c, r_c, f1, f2, dias, max_sub, "CAZADOR_V6_OFICIAL"])
        rows_10b.sort(key=lambda x: (-x[5], -x[2], x[1]))
        for idx, vals in enumerate(rows_10b):
            vals[0] = idx + 1
            for c, v in enumerate(vals, start=1):
                ws10b.cell(5 + idx, c, v)
        if old_cnt > len(rows_10b):
            ws10b.delete_rows(5 + len(rows_10b), old_cnt - len(rows_10b))
        total_10b = len(rows_10b)
        ws10b["A1"] = f"ESPEJO Y LEY DEL BOT CAZADOR TÁCTICO ({total_10b} MONEDAS OFICIALES — SIN INVENTAR)"
    return total_10, total_10b


def reparar_formulas_motor_patrones(wb: openpyxl.Workbook) -> int:
    if "1_MOTOR_PATRONES_ACUMULATIVO" not in wb.sheetnames:
        return 0
    ws = wb["1_MOTOR_PATRONES_ACUMULATIVO"]
    last_data_row = max(32, ws.max_row)
    specs = {7: ("N", "P3: STOP_HUNT_Y_REBOTE_5M"), 8: ("N", "P2: COMPRESION_BB_EXTREMA"), 9: ("N", "P6: IGNICION_VOLUMEN_5M"), 10: ("J", "SÍ"), 11: ("J", "NO"), 12: ("K", "3_PROCESOS"), 13: ("K", "ROJA_DIRECTA")}
    fixed = 0
    for row_idx, (col_letter, needle) in specs.items():
        cell = ws.cell(row_idx, 8)
        target_formula = f'=IF(B{row_idx}>0, _xlfn.AGGREGATE(16, 6, $V$32:$V${last_data_row}/ISNUMBER(SEARCH("{needle}", ${col_letter}$32:${col_letter}${last_data_row})), 0.5), 0)'
        if cell.value != target_formula:
            cell.value = target_formula
            fixed += 1
    return fixed


def sincronizar_hojas_3_4_5_desde_cazador(wb: openpyxl.Workbook, df_reg: pd.DataFrame, depurar_verdes_sin_pase: bool = DEPURAR_VERDES_SIN_PASE) -> Dict[str, int]:
    res = {"agregadas_3": 0, "depuradas_3": 0, "agregadas_4a": 0, "agregadas_5a": 0}
    if df_reg is None or df_reg.empty:
        return res
    df = df_reg.copy()
    if "Moneda_Norm" not in df.columns:
        df["Moneda_Norm"] = df["Moneda"].apply(normalize_coin)
    df = df[df["Moneda_Norm"] != ""]
    if df.empty:
        return res
    df["Cat_Norm"] = df.get("Cat_Norm", df.get("Catalogación", "")).astype(str).str.strip().str.upper()
    df["Fecha_dt"] = pd.to_datetime(df.get("Fecha_dt", df.get("Fecha")), errors="coerce")
    df["Fecha_S"] = df["Fecha_dt"].dt.strftime("%Y-%m-%d").fillna("")
    pase_col = "¿Pasó a Pre-Exp / Gan?"
    df["Pase_SI"] = df[pase_col].astype(str).str.upper().str.startswith(("SÍ", "SI")) if pase_col in df.columns else False
    df["Max_Sub_Pct"] = df["Máx. Subida (%)"].apply(normalizar_max_subida_pct).fillna(0.0) if "Máx. Subida (%)" in df.columns else 0.0
    df["Precio_Ini"] = pd.to_numeric(df["Precio Inicial ($)"], errors="coerce").fillna(0.0) if "Precio Inicial ($)" in df.columns else 0.0

    if "3_VERDES_ANALISIS" in wb.sheetnames and pase_col in df.columns:
        ws3 = wb["3_VERDES_ANALISIS"]
        pase_si_set = {m for m in df[df["Pase_SI"]]["Moneda_Norm"].unique() if m}
        max_c3 = ws3.max_column
        existing_3 = {normalize_coin(ws3.cell(r, 1).value) for r in range(14, ws3.max_row + 1)} - {""}
        missing_3 = sorted([m for m in pase_si_set if m not in existing_3])
        r_next = max(14, ws3.max_row + 1)
        for m in missing_3:
            sub = df[df["Moneda_Norm"] == m].sort_values("Fecha_dt")
            p_ini = safe_float(sub["Precio_Ini"].iloc[0], 0.0)
            max_sub = round(safe_float(sub["Max_Sub_Pct"].max(), 0.0), 2)
            vals = [m, "VERDE", sub["Fecha_S"].iloc[0], "GANADORA" if max_sub >= 8.0 else "PENDIENTE", p_ini, p_ini, 0.0, 0.0, None, None, None, len(sub), 1 if max_sub >= 8.0 else 0, "Sincronizado Cazador Táctico", None, None, None, "NUEVA_SYNC_CAZADOR", sub["Cat_Norm"].iloc[-1], None, int((sub["Cat_Norm"] == "VERDE").sum()), int((sub["Cat_Norm"] == "AMARILLA").sum()), int((sub["Cat_Norm"] == "ROJA").sum()), max_sub, "SÍ", "SÍ", sub["Fecha_S"].iloc[0], 0]
            for c, v in enumerate(vals, start=1):
                ws3.cell(r_next, c, v)
            r_next += 1
        res["agregadas_3"] = len(missing_3)
        if depurar_verdes_sin_pase and pase_si_set:
            kept_3, removed_3 = [], 0
            for r in range(14, ws3.max_row + 1):
                m = normalize_coin(ws3.cell(r, 1).value)
                if m and m in pase_si_set:
                    kept_3.append([ws3.cell(r, c).value for c in range(1, max_c3 + 1)])
                elif ws3.cell(r, 1).value not in (None, ""):
                    removed_3 += 1
            if removed_3 > 0:
                old_cnt = max(0, ws3.max_row - 13)
                for idx, rvals in enumerate(kept_3):
                    for c, v in enumerate(rvals, start=1):
                        ws3.cell(14 + idx, c, v)
                if old_cnt > len(kept_3):
                    ws3.delete_rows(14 + len(kept_3), old_cnt - len(kept_3))
                res["depuradas_3"] = removed_3
        last_3 = max(14, ws3.max_row)
        ws3["B6"] = f"=COUNTA(A14:A{last_3})"
        ws3["A1"] = f"ANÁLISIS SEMÁFORO 🟢 VERDE • ESPEJO CAZADOR TÁCTICO ({max(0, last_3 - 13)} MONEDAS SPOT PURAS DEPURADAS)"
    return res


def obtener_rojas_ultimo_corte(df_reg: pd.DataFrame, caz_coins: set) -> Tuple[str, List[str]]:
    if df_reg is None or df_reg.empty or "Cat_Norm" not in df_reg.columns:
        return "", []
    df_r = df_reg[df_reg["Cat_Norm"] == "ROJA"].copy()
    if caz_coins:
        df_r = df_r[df_r["Moneda_Norm"].isin(caz_coins)]
    if df_r.empty:
        return "", []
    df_r["Fecha_dt"] = pd.to_datetime(df_r["Fecha_dt"], errors="coerce")
    df_valid = df_r[df_r["Fecha_dt"].notna()]
    if df_valid.empty:
        return "", []
    max_dt = df_valid["Fecha_dt"].max()
    corte_str = max_dt.strftime("%Y-%m-%d")
    sub_hoy = df_valid[df_valid["Fecha_dt"].dt.strftime("%Y-%m-%d") == corte_str]
    coins, seen = [], set()
    for m in sub_hoy["Moneda_Norm"].tolist():
        mc = normalize_coin(m)
        if mc and mc not in seen:
            seen.add(mc)
            coins.append(mc)
    return corte_str, coins


class BinanceSpotClient:
    def __init__(self, base_url: str = "https://api.binance.com", retries: int = 2, backoff: float = 0.4, timeout: int = 8):
        self.endpoints = [ep for ep in [base_url.strip().rstrip("/"), "https://data-api.binance.vision", "https://api1.binance.com"] if ep]
        self.retries, self.backoff, self.timeout = retries, backoff, timeout

    def _get_json(self, path: str, params: Optional[Dict[str, Any]] = None) -> Any:
        query = f"?{urllib.parse.urlencode(params)}" if params else ""
        last_exc: Optional[Exception] = None
        for ep in self.endpoints:
            for attempt in range(1, self.retries + 1):
                try:
                    req = urllib.request.Request(f"{ep}{path}{query}", headers={"User-Agent": "bot_pre_explosion_v3_sync/5.19", "Accept": "application/json"})
                    with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                        return json.loads(resp.read().decode("utf-8"))
                except HTTPError as exc:
                    last_exc = exc
                    if exc.code in (451, 403):
                        break
                    if attempt < self.retries:
                        time.sleep(self.backoff * attempt * (2.0 if exc.code == 429 else 1.0))
                except Exception as exc:
                    last_exc = exc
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
                last_p = safe_float(item.get("lastPrice"), 0.0)
                if last_p > 0:
                    out[sym[:-4]] = {
                        "symbol": sym, "lastPrice": last_p,
                        "openPrice": safe_float(item.get("openPrice"), 0.0),
                        "highPrice": safe_float(item.get("highPrice"), 0.0),
                        "lowPrice": safe_float(item.get("lowPrice"), 0.0),
                        "priceChangePercent": safe_float(item.get("priceChangePercent"), 0.0),
                        "quoteVolume": safe_float(item.get("quoteVolume"), 0.0),
                    }
        return out

    def get_klines(self, symbol: str, interval: str, limit: int = 100) -> List[List[Any]]:
        return self._get_json("/api/v3/klines", {"symbol": symbol, "interval": interval, "limit": limit})

    def get_orderbook(self, symbol: str, limit: int = 30) -> Dict[str, Any]:
        return self._get_json("/api/v3/depth", {"symbol": symbol, "limit": limit})


def obtener_estado_btc_vivo(tickers_24h: Dict[str, Dict[str, float]], client: Optional[BinanceSpotClient] = None) -> Dict[str, Any]:
    btc_t = tickers_24h.get("BTC", {})
    precio = safe_float(btc_t.get("lastPrice"), 0.0)
    var_24h = round(safe_float(btc_t.get("priceChangePercent"), 0.0), 2) if btc_t.get("priceChangePercent") is not None else None
    if precio <= 0:
        return {"btc_live_ok": False, "btc_ticker_ok": False, "btc_status": "ERROR_API_TICKER", "btc_precio_vivo": None, "btc_var_24h_pct": None, "btc_var_5m_pct": None, "btc_vela_utc": None}
    var_5m, vela_utc, status, live_ok = None, None, "OK_24H_ONLY", False
    if client is not None:
        try:
            kl = client.get_klines("BTCUSDT", "5m", limit=3)
            if len(kl) >= 2:
                prev_close, curr_close = float(kl[-2][4]), float(kl[-1][4])
                vela_dt = datetime.fromtimestamp(int(kl[-1][6]) / 1000.0, tz=timezone.utc)
                vela_utc = vela_dt.isoformat()
                if prev_close > 0:
                    var_5m = round(((curr_close - prev_close) / prev_close) * 100.0, 3)
                    lag_s = (datetime.now(timezone.utc) - vela_dt).total_seconds()
                    status = "STALE_DATA" if lag_s > 600 else "OK"
                    live_ok = lag_s <= 600
        except Exception as exc:
            logger.warning("Error obteniendo BTC 5m en vivo: %s", exc)
            status = "ERROR_API_5M"
    return {"btc_live_ok": live_ok, "btc_ticker_ok": True, "btc_status": status, "btc_precio_vivo": precio, "btc_var_24h_pct": var_24h, "btc_var_5m_pct": var_5m, "btc_vela_utc": vela_utc}


def analizar_simbolo_tecnico(client: BinanceSpotClient, symbol: str, ticker_24h: Optional[Dict[str, float]] = None) -> Dict[str, Any]:
    t = ticker_24h or {}
    precio_actual = safe_float(t.get("lastPrice"), 0.0)
    cambio_24h = safe_float(t.get("priceChangePercent"), 0.0)
    vol_24h = safe_float(t.get("quoteVolume"), 0.0)
    tf_data: Dict[str, Dict[str, Any]] = {}
    taker_buy_5m_real_pct: Optional[float] = None
    for tf in TIMEFRAMES:
        klines = client.get_klines(symbol, tf, limit=105)
        if not klines:
            tf_data[tf] = {"ma7": None, "ma25": None, "ma99": None, "ema25": None, "rsi14": None, "macd": {"macd": None, "signal": None, "histogram": None}, "bollinger": {"mid": None, "upper": None, "lower": None, "width_pct": None, "percent_b": None}, "supertrend": None, "vol_ratio": None}
            continue
        klines_closed = klines[:-1] if len(klines) > 25 else klines
        closes, highs, lows, vols = [float(k[4]) for k in klines_closed], [float(k[2]) for k in klines_closed], [float(k[3]) for k in klines_closed], [float(k[5]) for k in klines_closed]
        avg_vol = (sum(vols[:-1]) / len(vols[:-1])) if len(vols) > 10 else 0.0
        vol_ratio = (vols[-1] / avg_vol) if (vols and avg_vol > 0) else None
        if tf == "5m" and klines_closed:
            for k_cand in reversed(klines_closed[-3:]):
                if len(k_cand) >= 10 and safe_float(k_cand[5], 0.0) > 0 and safe_float(k_cand[9], 0.0) > 0:
                    taker_buy_5m_real_pct = round(max(0.0, min(100.0, (safe_float(k_cand[9], 0.0) / safe_float(k_cand[5], 1.0)) * 100.0)), 1)
                    break
        if precio_actual <= 0 and closes:
            precio_actual = closes[-1]
        tf_data[tf] = {"ma7": sma(closes, 7), "ma25": sma(closes, 25), "ma99": sma(closes, 99), "ema25": ema_latest(closes, 25), "rsi14": rsi_latest(closes, 14), "macd": macd_latest(closes), "bollinger": bollinger_latest(closes, 20, 2.0), "supertrend": supertrend_latest(highs, lows, closes), "vol_ratio": round(vol_ratio, 2) if vol_ratio is not None else None}
    try:
        ob = analizar_libro_ordenes(client.get_orderbook(symbol, limit=30), precio_actual)
    except Exception:
        ob = {"muro_soporte": None, "muro_resistencia": None, "imbalance_bid_ask": 1.0, "taker_buy_pct": None, "precio_referencia": precio_actual}
    al_pts, al_txt = calcular_alineacion_5m(precio_actual, cambio_24h, tf_data, ob)
    bb_1h_raw = tf_data.get("1h", {}).get("bollinger", {}).get("width_pct")
    vol_5m_raw = tf_data.get("5m", {}).get("vol_ratio")
    taker_raw = taker_buy_5m_real_pct if taker_buy_5m_real_pct is not None else ob.get("taker_buy_pct")
    dato_5m_ok = (bb_1h_raw is not None) and (vol_5m_raw is not None) and (taker_raw is not None) and (not es_relleno_neutro_5m(bb_1h_raw, vol_5m_raw, taker_raw))
    salto_vr = detectar_salto_verde_a_rojo("VERDE_COMPRIMIDA" if (dato_5m_ok and 0.0 < safe_float(bb_1h_raw) <= MAX_BB_1H_COMPRESION_PCT) else "MONITOREO", safe_float(bb_1h_raw), safe_float(vol_5m_raw), safe_float(taker_raw), cambio_24h, al_pts if dato_5m_ok else 0) if dato_5m_ok else False
    res = {
        "timestamp_utc": datetime.now(timezone.utc).isoformat(), "symbol": symbol, "coin": symbol.replace("USDT", ""),
        "precio": precio_actual, "cambio_24h_pct": cambio_24h, "volumen_24h_usdt": vol_24h,
        "tipo_alerta": "SALTO_VERDE_ROJO" if salto_vr else "MONITOREO", "salto_verde_rojo": salto_vr,
        "dato_5m_valido": dato_5m_ok, "alineacion_5m": al_txt if dato_5m_ok else "N/D", "alineacion_5m_pts": al_pts if dato_5m_ok else 0,
        "bb_1h": bb_1h_raw if dato_5m_ok else None, "vol_5m_mult": round(safe_float(vol_5m_raw), 2) if (dato_5m_ok and vol_5m_raw is not None) else None,
        "taker_buy_pct": taker_raw if dato_5m_ok else None, "taker_buy_5m_real_pct": taker_buy_5m_real_pct if dato_5m_ok else None,
        "timeframes": tf_data, "libro_ordenes": ob, "cebos_limit": calcular_niveles_escalonados(precio_actual),
        "dashboard_url": construir_url_dashboard(symbol, precio_actual, cambio_24h),
    }
    res["evaluacion_ia"] = evaluar_candidata_ia_spot(res)
    res["lectura_ia"] = generar_lectura_gemini(res)
    return res


class TelegramNotifier:
    def __init__(self, token: str, chat_id: str, thread_id: Optional[int] = DEFAULT_THREAD_ID, timeout: int = 30, max_retries: int = 4):
        self.token, self.chat_id, self.thread_id, self.timeout, self.max_retries = token.strip(), chat_id.strip(), thread_id, timeout, max_retries

    @property
    def enabled(self) -> bool:
        return bool(self.token and self.chat_id)

    def _base_payload(self) -> Dict[str, Any]:
        p: Dict[str, Any] = {"chat_id": self.chat_id}
        if self.thread_id is not None:
            p["message_thread_id"] = int(self.thread_id)
        return p

    def _request_with_retry(self, method: str, payload_bytes: bytes, content_type: str) -> bool:
        url = f"https://api.telegram.org/bot{self.token}/{method}"
        for attempt in range(1, self.max_retries + 1):
            try:
                req = urllib.request.Request(url, data=payload_bytes, headers={"Content-Type": content_type}, method="POST")
                with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                    resp.read()
                return True
            except HTTPError as exc:
                err_body = exc.read().decode("utf-8", errors="replace")
                if exc.code == 429 and attempt < self.max_retries:
                    time.sleep(15)
                    continue
                logger.warning("Telegram %s HTTPError %s: %s", method, exc.code, err_body)
                return False
            except Exception as exc:
                if attempt < self.max_retries:
                    time.sleep(4)
                    continue
                logger.warning("Error final en Telegram %s: %s", method, exc)
                return False
        return False

    def send_document(self, file_path: Path, caption: str = "") -> bool:
        if not self.enabled or not file_path.exists():
            return False
        boundary = f"----BotPreExplosion{int(time.time()*1000)}"
        body = bytearray()
        fields = dict(self._base_payload())
        if caption:
            fields["caption"] = caption[:1024]
        for k, v in fields.items():
            body.extend(f"--{boundary}\r\nContent-Disposition: form-data; name=\"{k}\"\r\n\r\n{v}\r\n".encode("utf-8"))
        body.extend(f"--{boundary}\r\nContent-Disposition: form-data; name=\"document\"; filename=\"{file_path.name}\"\r\nContent-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n".encode("utf-8"))
        body.extend(file_path.read_bytes())
        body.extend(f"\r\n--{boundary}--\r\n".encode("utf-8"))
        return self._request_with_retry("sendDocument", bytes(body), f"multipart/form-data; boundary={boundary}")

    def send_message(self, text: str) -> bool:
        if not self.enabled or not text:
            return False
        ok_all = True
        for i in range(0, len(text), 3900):
            payload = dict(self._base_payload())
            payload["text"] = text[i:i + 3900]
            payload["disable_web_page_preview"] = True
            if not self._request_with_retry("sendMessage", json.dumps(payload).encode("utf-8"), "application/json"):
                ok_all = False
        return ok_all


def cargar_espejo_cazador(cazador_xlsx: Optional[Path], master_xlsx: Optional[Path] = None) -> Tuple[set, Dict[str, Dict[str, Any]], pd.DataFrame, bool]:
    stats: Dict[str, Dict[str, Any]] = {}
    empty_cols = ["Moneda_Norm", "Cat_Norm", "Fecha_dt", "Precio Inicial ($)", "Var. 24h Detec. (%)", "Máx. Subida (%)"]
    candidate = next((p for p in [cazador_xlsx, Path("HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx")] if p and p.exists()), None)
    if candidate:
        try:
            df_reg = pd.read_excel(candidate, sheet_name="3_REGISTRO_MAESTRO", header=3)
            df_reg["Moneda_Norm"] = df_reg["Moneda"].apply(normalize_coin)
            df_reg["Cat_Norm"] = df_reg["Catalogación"].astype(str).str.strip().str.upper()
            df_reg["Fecha_dt"] = pd.to_datetime(df_reg["Fecha"], errors="coerce")
            if "Máx. Subida (%)" not in df_reg.columns:
                df_reg["Máx. Subida (%)"] = 0.0
            valid = df_reg[df_reg["Moneda_Norm"] != ""].copy()
            for m, grp in valid.groupby("Moneda_Norm"):
                stats[m] = {"reps_cazador": int(len(grp)), "veces_verde": int((grp["Cat_Norm"] == "VERDE").sum()), "veces_amarilla": int((grp["Cat_Norm"] == "AMARILLA").sum()), "veces_roja": int((grp["Cat_Norm"] == "ROJA").sum())}
            return set(valid["Moneda_Norm"].unique()), stats, valid, True
        except Exception as exc:
            logger.warning("No se pudo leer Cazador externo (%s).", exc)
    return set(), {}, pd.DataFrame(columns=empty_cols), False


def _limpiar_rango_celdas(ws: openpyxl.worksheet.worksheet.Worksheet, r_start: int, r_end: int, c_max: int) -> None:
    empty_fill, empty_border = PatternFill(fill_type=None), Border()
    for r in range(r_start, r_end + 1):
        for c in range(1, c_max + 1):
            cell = ws.cell(r, c)
            cell.value, cell.fill, cell.border = None, empty_fill, empty_border


def _escribir_bloque_a_protegido(ws: openpyxl.worksheet.worksheet.Worksheet, start_row: int, rows_data: List[List[Any]], cols_to_write: List[int]) -> None:
    bloque_b_row = next((r for r in range(start_row, ws.max_row + 1) if str(ws.cell(r, 1).value or "").strip().upper().startswith("BLOQUE")), None)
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


def actualizar_dashboard_dinamico(wb: openpyxl.Workbook, fecha_corte: str, coins_5b_count: int) -> None:
    if "0_DASHBOARD_EJECUTIVO" not in wb.sheetnames:
        return
    ws0 = wb["0_DASHBOARD_EJECUTIVO"]

    def _last_non_empty_row(sheet_name: str, col_idx: int, start_r: int, stop_prefix: str = "") -> int:
        if sheet_name not in wb.sheetnames:
            return start_r - 1
        ws = wb[sheet_name]
        last = start_r - 1
        for r in range(start_r, ws.max_row + 1):
            v = ws.cell(r, col_idx).value
            s = str(v or "").strip().upper()
            if stop_prefix and s.startswith(stop_prefix):
                break
            if v is not None and s != "":
                last = r
        return last

    if "2_HISTORIAL_DIARIO_OCT_DIC" in wb.sheetnames:
        l_h2 = _last_non_empty_row("2_HISTORIAL_DIARIO_OCT_DIC", 1, 5)
        ws0["B7"] = f"=COUNTA('2_HISTORIAL_DIARIO_OCT_DIC'!A5:A{max(5, l_h2)})"
        ws0["C7"] = f"Pestaña 2_HISTORIAL_DIARIO_OCT_DIC ({max(0, l_h2 - 4):,} eventos verificados)"
    if coins_5b_count > 0:
        last_r6 = 6 + coins_5b_count - 1
        ws0["B11"] = f"=COUNTA('6_PREGATILLO_5M_CARRIL2'!A6:A{last_r6})"
        ws0["C11"] = f"Pestaña 6_PREGATILLO_5M_CARRIL2 ({coins_5b_count} sincronizadas con 5B)"
    if "8_AUTOPSIA_2_GANADORAS_HOY" in wb.sheetnames:
        ws8 = wb["8_AUTOPSIA_2_GANADORAS_HOY"]
        l_a8 = _last_non_empty_row("8_AUTOPSIA_2_GANADORAS_HOY", 1, 6, stop_prefix="BLOQUE")
        f_real_8 = _fmt_fecha_10(ws8["A6"].value) or fecha_corte
        ws0["A13"] = "Autopsia 2: Ganadoras del Día (AUTOPSIA_VIVA + Binance)"
        ws0["B13"] = f"=COUNTA('8_AUTOPSIA_2_GANADORAS_HOY'!A6:A{max(6, l_a8)})"
        ws0["C13"] = f"Pestaña 8_AUTOPSIA_2_GANADORAS_HOY ({max(0, l_a8 - 5)} corte {f_real_8})"
    if "9_AUTOPSIA_3_FORENSE_24H" in wb.sheetnames:
        l_a9 = _last_non_empty_row("9_AUTOPSIA_3_FORENSE_24H", 1, 6, stop_prefix="BLOQUE")
        ws0["B14"] = f"=COUNTA('9_AUTOPSIA_3_FORENSE_24H'!A6:A{max(6, l_a9)})"
        ws0["C14"] = f"Pestaña 9_AUTOPSIA_3_FORENSE_24H ({max(0, l_a9 - 5)} eventos forenses)"


def actualizar_libro_en_vivo(
    wb: openpyxl.Workbook, caz_coins: set, caz_stats: Dict[str, Dict[str, Any]], df_reg: pd.DataFrame,
    tickers_24h: Dict[str, Dict[str, float]], json_ctx: Dict[str, Any], tech_map: Dict[str, Dict[str, Any]],
    btc_vivo: Optional[Dict[str, Any]] = None, ganadoras_path: Optional[Path] = None,
) -> Dict[str, int]:
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    ts_short = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    fecha_hoy = ahora_art().strftime("%Y-%m-%d")
    metrics = {"formulas_reparadas": 0, "ganadoras_2_add": 0, "agregadas_3": 0, "depuradas_3": 0, "comprimidas_act": 0, "sl_tp_recalculados_5b": 0, "autopsia1_act": 0, "top10_act": 0}
    metrics["formulas_reparadas"] = reparar_formulas_motor_patrones(wb)
    metrics["ganadoras_2_add"] = sincronizar_historial_ganadoras_2(wb, ganadoras_path, tickers_24h=tickers_24h)
    metrics.update(sincronizar_hojas_3_4_5_desde_cazador(wb, df_reg, depurar_verdes_sin_pase=DEPURAR_VERDES_SIN_PASE))

    if "7_AUTOPSIA_1_CORTE_345" in wb.sheetnames:
        ws7 = wb["7_AUTOPSIA_1_CORTE_345"]
        ws7["A4"] = f"BLOQUE A: UNIVERSO COMPLETO EN CORTE (345 MONEDAS • ORDENADO POR FECHA DESC • CORTE VIVO {ts_short})"
        for r in range(6, ws7.max_row + 1):
            raw_m = str(ws7.cell(r, 1).value or "").strip().upper()
            if not raw_m or raw_m.startswith("BLOQUE"):
                break
            mon = normalize_coin(raw_m)
            if mon and mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0:
                p_act = tickers_24h[mon]["lastPrice"]
                p_v = safe_float(ws7.cell(r, 5).value, 0.0)
                ws7.cell(r, 6, p_act)
                if p_v > 0:
                    ws7.cell(r, 7, round((p_act - p_v) / p_v, 4))
                ws7.cell(r, 8, round(tickers_24h[mon]["priceChangePercent"] / 100.0, 4))
                metrics["autopsia1_act"] += 1

    if "0_DASHBOARD_EJECUTIVO" in wb.sheetnames:
        ws0 = wb["0_DASHBOARD_EJECUTIVO"]
        btc_tag = f" • BTC: ${float(btc_vivo['btc_precio_vivo']):,.0f} ({btc_vivo.get('btc_status')})" if (btc_vivo and btc_vivo.get("btc_precio_vivo")) else ""
        ws0["A2"] = f"Motor {BOT_NAME} • Vivo: {ts_art}{btc_tag} • JSONs: {len(json_ctx.get('archivos_json', []))} • Cazador: {len(caz_coins)}"
    return metrics


def sincronizar_y_ordenar_todo_v54(
    wb: openpyxl.Workbook, caz_coins: set, caz_stats: Dict[str, Dict[str, Any]], df_reg: pd.DataFrame,
    tickers_24h: Dict[str, Dict[str, float]], tech_map: Dict[str, Dict[str, Any]],
    has_external_cazador: bool = False, ganadoras_path: Optional[Path] = None,
) -> Dict[str, int]:
    fecha_hoy = ahora_art().strftime("%Y-%m-%d")
    out = {"pregatillo_sync_5b": 0, "autopsia2_hoy": 0, "autopsia3_hoy": 0, "embudo10_total": 0, "espejo10b_total": 0}
    cnt_av, fecha_av = sincronizar_autopsia_viva_8_y_9(wb, ganadoras_path, tickers_24h)
    out["autopsia2_hoy"] = cnt_av
    out["autopsia3_hoy"] = cnt_av
    coins_5b_cnt = 0
    if "5B_COMPRIMIDAS_TRADER" in wb.sheetnames:
        ws5b = wb["5B_COMPRIMIDAS_TRADER"]
        for r in range(5, ws5b.max_row + 1):
            if not normalize_coin(ws5b.cell(r, 2).value):
                break
            coins_5b_cnt += 1
    out["pregatillo_sync_5b"] = coins_5b_cnt
    if has_external_cazador and df_reg is not None and not df_reg.empty:
        hist_max_win, _ = _cargar_mapa_ganadoras_historial(wb)
        t10, t10b = reconstruir_10_y_10b_desde_cazador(wb, df_reg, hist_max_win=hist_max_win)
        out["embudo10_total"], out["espejo10b_total"] = t10, t10b
    actualizar_dashboard_dinamico(wb, fecha_corte=fecha_av or fecha_hoy, coins_5b_count=coins_5b_cnt)
    return out


def _extraer_cadena_v12_desde_libro(wb: openpyxl.Workbook, caz_coins: set, caz_stats: Dict[str, Dict[str, Any]], tickers_24h: Dict[str, Dict[str, float]], tech_map: Dict[str, Dict[str, Any]], json_ctx: Dict[str, Any]) -> Dict[str, Any]:
    ganadoras_hoy = []
    if "8_AUTOPSIA_2_GANADORAS_HOY" in wb.sheetnames:
        ws8 = wb["8_AUTOPSIA_2_GANADORAS_HOY"]
        for r in range(6, ws8.max_row + 1):
            c1 = str(ws8.cell(r, 1).value or "").strip().upper()
            mon = normalize_coin(ws8.cell(r, 2).value)
            if not c1 or c1.startswith("BLOQUE") or not mon:
                break
            ganadoras_hoy.append({"coin": mon, "precio_inicial": safe_float(ws8.cell(r, 3).value, 0.0), "precio": safe_float(ws8.cell(r, 4).value, 0.0), "subida_hoy_pct": round(safe_float(ws8.cell(r, 5).value, 0.0), 2), "max_subida_hoy_pct": round(safe_float(ws8.cell(r, 7).value, 0.0), 2)})
    return {"pregatillo_5m": [], "comprimidas": [], "saltos_verde_a_rojo": [], "ganadoras_hoy": ganadoras_hoy, "transiciones_corte": {"fecha": "", "v_a_r": [], "v_r_directa": []}}


def construir_diagnostico_cadena(wb: openpyxl.Workbook, caz_coins: set, cadena_v12: Dict[str, Any], chain_metrics: Dict[str, int], btc_vivo: Dict[str, Any], tech_map: Dict[str, Dict[str, Any]]) -> Dict[str, Any]:
    gan = cadena_v12.get("ganadoras_hoy") or []
    alertas = []
    if not btc_vivo.get("btc_live_ok"):
        alertas.append(f"BTC_5M={btc_vivo.get('btc_status') or 'SIN_DATO'}")
    return {"cazador_monedas": len(caz_coins), "ganadoras_hoy_8_9": len(gan), "estado_cadena": "OK" if not alertas else "CON_OBSERVACIONES", "alertas_cadena": alertas}


def construir_resumen_telegram(wb: openpyxl.Workbook, caz_coins: set, caz_stats: Dict[str, Dict[str, Any]], df_reg: pd.DataFrame, tickers_24h: Dict[str, Dict[str, float]], json_ctx: Dict[str, Any], tech_map: Dict[str, Dict[str, Any]], excel_filename: str, btc_vivo: Optional[Dict[str, Any]] = None, saltos_vr: Optional[List[Dict[str, Any]]] = None, radar_vivo: Optional[List[Dict[str, Any]]] = None, pregatillo_5m: Optional[List[Dict[str, Any]]] = None, transiciones_corte: Optional[Dict[str, Any]] = None) -> str:
    ts = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    btc = btc_vivo or {}
    btc_line = f"₿ BTC Vivo: ${float(btc['btc_precio_vivo']):,.2f} ({btc.get('btc_status')})" if btc.get("btc_precio_vivo") is not None else "₿ BTC: SIN DATO VIVO"
    return "\n".join([f"⚡ REPORTE BLINDADO EN VIVO v5.19 (SPOT PURO) • {ts}", btc_line, f"📘 Excel: {excel_filename} | Cazador: {len(caz_coins)}"])


def guardar_estado_json_vivo(state_path: Path, wb: openpyxl.Workbook, caz_coins: set, caz_stats: Dict[str, Dict[str, Any]], tickers_24h: Dict[str, Dict[str, float]], tech_map: Dict[str, Dict[str, Any]], json_ctx: Dict[str, Any], chain_metrics: Dict[str, int], btc_vivo: Dict[str, Any], dry_run: bool = False) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]], Dict[str, Any]]:
    now_art = ahora_art()
    corte_art = now_art.strftime("%Y-%m-%d %H:%M:%S ART")
    cadena_v12 = _extraer_cadena_v12_desde_libro(wb, caz_coins, caz_stats, tickers_24h, tech_map, json_ctx)
    radar_vivo = construir_radar_vivo_binance(tickers_24h, caz_coins, tech_map, top_n=15)
    diag = construir_diagnostico_cadena(wb, caz_coins, cadena_v12, chain_metrics, btc_vivo, tech_map)
    payload = {"id_ciclo": f"PE-{now_art.strftime('%Y%m%d-%H%M%S')}", "motor": BOT_NAME, "actualizado_art": corte_art, "btc_vivo": btc_vivo, "diagnostico_cadena": diag, "cadena_v12": cadena_v12}
    if not dry_run:
        escribir_json_atomico(state_path, payload)
    return [], radar_vivo, [], cadena_v12.get("transiciones_corte", {})


def _workbook_esta_completo(path: Path) -> bool:
    if not path.exists():
        return False
    try:
        wb_chk = openpyxl.load_workbook(path, read_only=True, data_only=True)
        names = set(wb_chk.sheetnames)
        wb_chk.close()
        return len(REQUIRED_CORE_SHEETS & names) >= 8 and len(names) >= 12
    except Exception:
        return False


def _resolver_o_inicializar_excel(excel_path: Path) -> Tuple[Path, openpyxl.Workbook, bool]:
    if _workbook_esta_completo(excel_path):
        return excel_path, openpyxl.load_workbook(excel_path), True
    wb = openpyxl.Workbook()
    wb.active.title = "0_DASHBOARD_EJECUTIVO"
    return excel_path, wb, False


def ejecutar_ciclo(excel_path: Path, cazador_path: Path, signals_json: Path, state_json: Path = Path(DEFAULT_STATE_JSON_FILE), ganadoras_path: Optional[Path] = None, extra_jsons: Optional[List[Path]] = None, output_path: Optional[Path] = None, use_binance: bool = True, use_telegram: bool = True, use_tech_scan: bool = False, chat_id: str = DEFAULT_CHAT_ID, thread_id: Optional[int] = DEFAULT_THREAD_ID, dry_run: bool = False) -> Path:
    target_excel, wb, existed_excel = _resolver_o_inicializar_excel(excel_path)
    save_target = output_path or target_excel
    json_ctx = cargar_y_sincronizar_jsons(signals_json, state_json, cazador_path, extra_jsons, dry_run)
    caz_coins, caz_stats, df_reg, has_ext_caz = cargar_espejo_cazador(cazador_path, master_xlsx=target_excel if existed_excel else None)
    tickers_24h: Dict[str, Dict[str, float]] = {}
    tech_map: Dict[str, Dict[str, Any]] = {}
    client: Optional[BinanceSpotClient] = None
    if use_binance:
        client = BinanceSpotClient()
        try:
            tickers_24h = client.get_all_24h_tickers()
        except Exception as exc:
            logger.warning("No se pudieron descargar tickers 24h (%s).", exc)
    btc_vivo = obtener_estado_btc_vivo(tickers_24h, client=client if use_binance else None)
    chain_metrics = actualizar_libro_en_vivo(wb, caz_coins, caz_stats, df_reg, tickers_24h, json_ctx, tech_map, btc_vivo=btc_vivo, ganadoras_path=ganadoras_path)
    chain_metrics.update(sincronizar_y_ordenar_todo_v54(wb, caz_coins, caz_stats, df_reg, tickers_24h, tech_map, has_external_cazador=has_ext_caz, ganadoras_path=ganadoras_path))
    if not dry_run:
        guardar_excel_atomico(wb, save_target)
    saltos_vr, radar_vivo, pregatillo_5m, transiciones_corte = guardar_estado_json_vivo(state_json, wb, caz_coins, caz_stats, tickers_24h, tech_map, json_ctx, chain_metrics, btc_vivo, dry_run)
    if use_telegram and not dry_run:
        token = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
        cid, tid = parse_telegram_target(chat_id, thread_id)
        notifier = TelegramNotifier(token=token, chat_id=cid, thread_id=tid)
        if notifier.enabled:
            resumen_txt = construir_resumen_telegram(wb, caz_coins, caz_stats, df_reg, tickers_24h, json_ctx, tech_map, save_target.name, btc_vivo, saltos_vr, radar_vivo, pregatillo_5m, transiciones_corte=transiciones_corte)
            if save_target.exists():
                notifier.send_document(save_target, caption=f"📘 {save_target.name} • {ahora_art().strftime('%Y-%m-%d %H:%M ART')}")
                time.sleep(1.0)
            notifier.send_message(resumen_txt)
    return save_target


def main() -> None:
    parser = argparse.ArgumentParser(description="Bot Pre-Explosión v3 Sincronizado (v5.19)")
    parser.add_argument("--once", action="store_true")
    parser.add_argument("--tech-scan", action="store_true")
    parser.add_argument("--thread-id", type=int, default=DEFAULT_THREAD_ID)
    parser.add_argument("--chat-id", type=str, default=DEFAULT_CHAT_ID)
    parser.add_argument("--excel", type=str, default=DEFAULT_EXCEL_FILE)
    parser.add_argument("--cazador", type=str, default=DEFAULT_CAZADOR_FILE)
    parser.add_argument("--ganadoras", type=str, default=DEFAULT_GANADORAS_FILE)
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
        excel_path=Path(args.excel), cazador_path=Path(args.cazador),
        ganadoras_path=Path(args.ganadoras) if args.ganadoras.strip() else None,
        signals_json=Path(args.signals), state_json=Path(args.state_json),
        extra_jsons=[Path(x) for x in args.extra_json if x],
        output_path=Path(args.output) if args.output.strip() else None,
        use_binance=not args.no_binance, use_telegram=not args.no_telegram,
        use_tech_scan=args.tech_scan, chat_id=args.chat_id, thread_id=args.thread_id, dry_run=args.dry_run,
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
