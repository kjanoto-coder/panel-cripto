#!/usr/bin/env python3
"""
bot_pre_explosion_v3_sincronizado.py (v5.18 - Cadena Trazable SPOT PURO + Sync Integral v13 + Transiciones V->A->R en Telegram)
------------------------------------------------------------------------------------------------------------------------------------------
Ejecución en cadena 100% sincronizada y depurada contra el universo oficial de Cazador Táctico:
  1) Eslabón 1 (JSONs -> Contexto en vivo; Cazador V6 en modo solo lectura como fuente única):
     - Lee senales_en_vivo.json, reporte_ia_tactico.json y demás *.json externos (sin auto-ingerir estado_alertas_cripto.json).
     - Excluye estrictamente High-Caps, sintéticos *B (incluye SQQQB y TQQQB), congelados/delistados y tickers no-ASCII.
     - No modifica HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx (evita colisiones en GitHub Actions).
     - Cuando Cazador V6 (3_REGISTRO_MAESTRO) está presente, 10_CAZADOR_Y_EMBUDO y 10B_ESPEJO_CAZADOR_TACTICO se reconstruyen 1:1 desde Cazador V6.
  2) Eslabón 2 (Reparación y Sincronización Hojas 1, 2, 3, 4 y 5):
     - Corrige las 7 fórmulas de mediana en 1_MOTOR_PATRONES_ACUMULATIVO (H7:H13) con _xlfn.AGGREGATE.
     - Purga monedas excluidas/congeladas históricas en 2_HISTORIAL_DIARIO_OCT_DIC y sincroniza filas nuevas de Ganadoras (A1/A2 dinámicos).
     - Sincroniza Spot puro desde 3_REGISTRO_MAESTRO hacia 3_VERDES_ANALISIS, 4_AMARILLAS_ANALISIS y 5_ROJAS_Y_COMPRIMIDAS (Bloque A).
     - Depura en 3_VERDES_ANALISIS monedas viejas sin pase SÍ en Cazador Táctico.
  3) Eslabón 3 (Binance Spot Vivo + Sync Real 5B/5C/5D/5E/6/7/8/9/10/10B/15 + Dashboard Dinámico):
     - Calcula Indice_Compresion y Urgencia_Pct en 5B_COMPRIMIDAS_TRADER y reordena por urgencia desc / BB1H asc.
     - Actualiza y limpia 6_PREGATILLO_5M_CARRIL2 con campos 5m/15m unificados y Estado Pre-Gatillo 5m (col L) en todas las filas.
     - Reconstruye 5C_VERDE_A_ROJA alineada 1:1 con encabezados F4:L4 desde Cazador V6 y actualiza A1/A2.
     - Deduplica y cruza contra 2_HISTORIAL_DIARIO_OCT_DIC en 5D_SEGUIMIENTO_ROJAS_DIARIO y 5E_TESOROS_CICLO_COMPLETO (sin filas fantasma).
     - Conecta 8_AUTOPSIA_2_GANADORAS_HOY y 9_AUTOPSIA_3_FORENSE_24H en vivo con AUTOPSIA_VIVA_GANADORAS (actualiza A1/A4 y limpia restos C:E en 9).
     - Reconstruye 10_CAZADOR_Y_EMBUDO y 10B_ESPEJO_CAZADOR_TACTICO (cruzando Max_Subida_Pct con 2_HISTORIAL_DIARIO_OCT_DIC).
     - Actualiza dinámicamente rangos COUNTA y textos descriptivos en 0_DASHBOARD_EJECUTIVO (A13, B6:C15).
     - Actualiza in-place 15_COMPRIMIDAS_SEG_CONTINUO con Únicas = tickers deduplicados.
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

BOT_NAME = "bot_pre_explosion_v3_sincronizado.py (v5.18-CADENA-TRAZABLE-V13)"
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

# Lista maestra unificada (sincronizada con Cazador Táctico y Ganadoras)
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
    if not s or s in ("NAN", "NONE", "NULL", "-", "0", "MONEDA", "TICKER", "SYMBOL"):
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
    """Calcula Indice_Compresion (0-100) y Urgencia_Pct (0-100) para 5B_COMPRIMIDAS_TRADER."""
    bb = safe_float(bb_1h, None)
    if bb is not None and bb > 0:
        ind_comp = round(max(5.0, min(100.0, ((12.0 - bb) / 10.5) * 100.0)), 1)
    else:
        ind_comp = 0.0

    c15 = 0.0
    s_c15 = str(checks_15m or "").strip()
    if "/" in s_c15:
        c15 = safe_float(s_c15.split("/")[0], 0.0)
    else:
        c15 = safe_float(s_c15, 0.0)
    pts_c15 = max(0.0, min(4.0, c15)) * 6.25

    al5 = 0.0
    s_al5 = str(alineacion_5m or "").strip()
    if "/" in s_al5:
        al5 = safe_float(s_al5.split("/")[0], 0.0)
    else:
        al5 = safe_float(s_al5, 0.0)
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
    """Devuelve etiqueta operativa de Estado Pre-Gatillo 5m para la columna L de hoja 6."""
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


def sincronizar_historial_ganadoras_2(wb: openpyxl.Workbook, ganadoras_xlsx: Optional[Path] = None) -> int:
    """Purga monedas excluidas/congeladas y agrega eventos nuevos desde AUDITORIA_VERDE_GANADORAS_UNIFICADA_COMPLETA.xlsx."""
    if "2_HISTORIAL_DIARIO_OCT_DIC" not in wb.sheetnames:
        return 0
    ws2 = wb["2_HISTORIAL_DIARIO_OCT_DIC"]
    max_c2 = max(14, ws2.max_column)

    # 1) Purga de monedas excluidas/congeladas en filas históricas existentes
    kept_rows: List[List[Any]] = []
    purged = 0
    for r in range(5, ws2.max_row + 1):
        c1 = ws2.cell(r, 1).value
        c3 = ws2.cell(r, 3).value
        if c1 in (None, "") and c3 in (None, ""):
            continue
        mon = normalize_coin(c3)
        if not mon:
            purged += 1
            continue
        kept_rows.append([ws2.cell(r, c).value for c in range(1, max_c2 + 1)])

    if purged > 0:
        old_cnt = max(0, ws2.max_row - 4)
        for idx, rvals in enumerate(kept_rows):
            for c, val in enumerate(rvals, start=1):
                ws2.cell(5 + idx, c, val)
        if old_cnt > len(kept_rows):
            ws2.delete_rows(5 + len(kept_rows), old_cnt - len(kept_rows))
        logger.info("Purgadas %d filas excluidas/congeladas en 2_HISTORIAL_DIARIO_OCT_DIC.", purged)

    # 2) Agregar filas nuevas desde Ganadoras
    existing: Set[Tuple[str, str]] = set()
    for r in range(5, ws2.max_row + 1):
        f_s = _fmt_fecha_10(ws2.cell(r, 1).value)
        m_s = normalize_coin(ws2.cell(r, 3).value)
        if f_s and m_s:
            existing.add((f_s, m_s))

    cand: Optional[Path] = None
    for p in [ganadoras_xlsx, Path(DEFAULT_GANADORAS_FILE)]:
        if p and p.exists():
            cand = p
            break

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
                    existing.add((f_ev, mon))
                    next_r += 1
                    added += 1
            wb_g.close()
            if added > 0:
                logger.info("Sincronizados %d eventos nuevos desde %s hacia 2_HISTORIAL_DIARIO_OCT_DIC.", added, cand.name)
        except Exception as exc:
            logger.warning("No se pudo sincronizar %s hacia hoja 2: %s", cand.name, exc)

    total_ev = sum(1 for r in range(5, ws2.max_row + 1) if ws2.cell(r, 1).value not in (None, ""))
    ws2["A1"] = f"HISTORIAL DIARIO UNIFICADO DE GANADORAS ({total_ev:,} EVENTOS VERIFICADOS • OCT – DIC 2026)"
    ws2["A2"] = f"100% completo: Fecha_1ra_Aparicion_Radar + Moneda_Ganadora + Cantidad_de_Dias • {total_ev:,} eventos verificados."
    return added


def sincronizar_autopsia_viva_8_y_9(
    wb: openpyxl.Workbook,
    ganadoras_xlsx: Optional[Path],
    tickers_24h: Dict[str, Dict[str, float]],
) -> Tuple[int, str]:
    """Conecta AUTOPSIA_VIVA_GANADORAS en vivo con 8_AUTOPSIA_2_GANADORAS_HOY y 9_AUTOPSIA_3_FORENSE_24H."""
    cand = next((p for p in (ganadoras_xlsx, Path(DEFAULT_GANADORAS_FILE)) if p and p.exists()), None)
    if cand is None:
        return 0, ""

    try:
        wb_g = openpyxl.load_workbook(cand, read_only=True, data_only=True)
        if "AUTOPSIA_VIVA_GANADORAS" not in wb_g.sheetnames:
            wb_g.close()
            return 0, ""
        ws_av = wb_g["AUTOPSIA_VIVA_GANADORAS"]
        rows_raw = list(ws_av.iter_rows(min_row=4, max_col=18, values_only=True))
        wb_g.close()
    except Exception as exc:
        logger.warning("No se pudo leer AUTOPSIA_VIVA_GANADORAS de %s: %s", cand.name, exc)
        return 0, ""

    fechas = [_fmt_fecha_10(r[0]) for r in rows_raw if r and _fmt_fecha_10(r[0]) and re.match(r"^\d{4}-\d{2}-\d{2}$", _fmt_fecha_10(r[0]))]
    if not fechas:
        return 0, ""
    fecha_max = max(fechas)

    rows_8: List[List[Any]] = []
    rows_9: List[List[Any]] = []
    seen: Set[str] = set()

    for r in rows_raw:
        if not r or len(r) < 10 or _fmt_fecha_10(r[0]) != fecha_max:
            continue
        mon = normalize_coin(r[1])
        if not mon or mon in seen:
            continue
        hora_8 = str(r[3] or "-").strip()
        base_24h = safe_float(r[6], 0.0)
        pico_24h = safe_float(r[7], 0.0)
        pct_vivo = safe_float(r[9], 0.0)
        max_pct = round(((pico_24h - base_24h) / base_24h) * 100.0, 2) if base_24h > 0 else round(pct_vivo, 2)

        if hora_8 in ("", "-", "None") and max_pct < WIN_THRESHOLD_PCT and pct_vivo < WIN_THRESHOLD_PCT:
            continue

        seen.add(mon)
        p_vivo = tickers_24h[mon]["lastPrice"] if (mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0) else safe_float(r[8], base_24h)
        pct_hoy = round(((p_vivo - base_24h) / base_24h) * 100.0, 2) if (base_24h > 0 and p_vivo > 0) else round(pct_vivo, 2)
        diag = str((r[17] if len(r) > 17 else "") or f"SUBIDA_DIA: +{max_pct:.2f}%").strip()
        hora_comp = str(r[2] or "-").strip()

        rows_8.append([fecha_max, mon, base_24h, p_vivo, pct_hoy, "AUTOPSIA_VIVA_GANADORAS", max_pct])
        rows_9.append([fecha_max, mon, "AUTOPSIA_VIVA", "-", "-", diag, hora_comp])

    if not rows_8:
        return 0, fecha_max

    rows_8.sort(key=lambda x: -safe_float(x[6], 0.0))
    order_map = {row[1]: idx for idx, row in enumerate(rows_8)}
    rows_9.sort(key=lambda x: order_map.get(x[1], 9999))

    if "8_AUTOPSIA_2_GANADORAS_HOY" in wb.sheetnames:
        ws8 = wb["8_AUTOPSIA_2_GANADORAS_HOY"]
        _escribir_bloque_a_protegido(ws8, start_row=6, rows_data=rows_8, cols_to_write=[1, 2, 3, 4, 5, 6, 7])
        ws8["A1"] = f"AUTOPSIA 2 • GANADORAS DEL DÍA {fecha_max} ({len(rows_8)} MONEDAS >= +8% • SYNC VIVA)"
        ws8["A4"] = f"BLOQUE A: AUTOPSIA GANADORAS DEL DÍA {fecha_max} ({len(rows_8)} MONEDAS AUDITADAS)"

    if "9_AUTOPSIA_3_FORENSE_24H" in wb.sheetnames:
        ws9 = wb["9_AUTOPSIA_3_FORENSE_24H"]
        _escribir_bloque_a_protegido(ws9, start_row=6, rows_data=rows_9, cols_to_write=[1, 2, 3, 4, 5, 6, 7])
        ws9["A4"] = f"BLOQUE A: AUTOPSIA FORENSE ({len(rows_9)} EVENTOS >= +8% • CORTE {fecha_max})"

    logger.info("Sincronizadas %d ganadoras en vivo (%s) desde AUTOPSIA_VIVA_GANADORAS hacia hojas 8 y 9.", len(rows_8), fecha_max)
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

        if p_act <= 0 or q_vol < MIN_VOL_24H_RADAR_VIVO:
            continue
        if not (3.5 <= chg_24h <= 18.5):
            continue
        retroceso_pico_pct = ((p_act - high_p) / high_p * 100.0) if high_p > 0 else 0.0
        if retroceso_pico_pct < -5.0:
            continue

        en_cazador = coin in caz_coins
        tm = tech_map.get(coin, {})
        dato_5m_ok = bool(tm.get("dato_5m_valido", False))
        vol_mult = tm.get("vol_5m_mult") if dato_5m_ok else None
        taker_pct = tm.get("taker_buy_pct") if dato_5m_ok else None
        taker_real_5m = tm.get("taker_buy_5m_real_pct") if dato_5m_ok else None

        score_radar = round(
            min(100.0, (chg_24h * 3.2) + (15.0 if en_cazador else 0.0) + min(25.0, math.log10(max(1.0, q_vol / 1e6)) * 18.0)),
            1,
        )
        candidatas.append({
            "coin": coin,
            "symbol": f"{coin}USDT",
            "precio": p_act,
            "cambio_24h_pct": round(chg_24h, 2),
            "volumen_24h_usdt": round(q_vol, 2),
            "retroceso_desde_max_pct": round(retroceso_pico_pct, 2),
            "en_boveda_cazador": en_cazador,
            "prioridad_radar": "PRIORIDAD_MAXIMA_CRUCE" if en_cazador else "IGNICION_EXTERNA_TEMPRANA",
            "score_radar_vivo": score_radar,
            "dato_5m_valido": dato_5m_ok,
            "vol_5m_mult": vol_mult,
            "taker_buy_pct": taker_pct,
            "taker_buy_5m_real_pct": taker_real_5m,
            "stop_loss": round(p_act * 0.965, 8),
            "tp1": round(p_act * 1.155, 8),
            "dashboard_url": construir_url_dashboard(f"{coin}USDT", p_act, chg_24h),
        })

    candidatas.sort(key=lambda x: (-int(x["en_boveda_cazador"]), -x["score_radar_vivo"], -x["volumen_24h_usdt"]))
    return candidatas[:top_n]


# ==============================================================================
# INDICADORES TECNICOS, ORDENES Y CEBOS ESCALONADOS (SPOT SIN APALANCAMIENTO)
# ==============================================================================
def sma(values: List[float], period: int) -> Optional[float]:
    if len(values) < period or period <= 0:
        return None
    return sum(values[-period:]) / period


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
    series = ema_series(values, period)
    return series[-1] if series else None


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
    m_val = line[-1]
    s_val = sig[-1]
    return {"macd": m_val, "signal": s_val, "histogram": (m_val - s_val) if (m_val is not None and s_val is not None) else None}


def bollinger_latest(
    values: List[float],
    period: int = 20,
    mult: float = 2.0,
    max_width_pct: float = MAX_BB_WIDTH_OUTLIER_PCT,
) -> Dict[str, Optional[float]]:
    if len(values) < period or period <= 1:
        return {"mid": None, "upper": None, "lower": None, "width_pct": None, "percent_b": None}
    win = values[-period:]
    mid = sum(win) / period
    if mid <= 0:
        return {"mid": None, "upper": None, "lower": None, "width_pct": None, "percent_b": None}
    std = math.sqrt(sum((x - mid) ** 2 for x in win) / period)
    upper = mid + mult * std
    lower = mid - mult * std
    width_pct = (upper - lower) / mid * 100.0
    if width_pct < 0 or width_pct > max_width_pct:
        width_pct = None
    span = upper - lower
    pct_b = ((values[-1] - lower) / span) if span > 0 else None
    return {
        "mid": mid,
        "upper": upper,
        "lower": lower,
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
    upper_band = hl2 + multiplier * atr
    lower_band = hl2 - multiplier * atr
    if closes[-1] > upper_band:
        return "ALCISTA"
    if closes[-1] < lower_band:
        return "BAJISTA"
    return "ALCISTA" if closes[-1] >= hl2 else "BAJISTA"


def analizar_libro_ordenes(orderbook: Dict[str, Any], current_price: float) -> Dict[str, Any]:
    bids = orderbook.get("bids", [])
    asks = orderbook.get("asks", [])
    bid_qtys = [float(b[1]) for b in bids if len(b) >= 2]
    ask_qtys = [float(a[1]) for a in asks if len(a) >= 2]
    avg_bid = (sum(bid_qtys) / len(bid_qtys)) if bid_qtys else 0.0
    avg_ask = (sum(ask_qtys) / len(ask_qtys)) if ask_qtys else 0.0
    muro_soporte = None
    for b in bids:
        if len(b) >= 2:
            p, q = float(b[0]), float(b[1])
            if avg_bid > 0 and q >= avg_bid * ORDERBOOK_WALL_MULTIPLIER:
                muro_soporte = {"precio": p, "cantidad": q, "ratio_promedio": round(q / avg_bid, 2)}
                break
    muro_resistencia = None
    for a in asks:
        if len(a) >= 2:
            p, q = float(a[0]), float(a[1])
            if avg_ask > 0 and q >= avg_ask * ORDERBOOK_WALL_MULTIPLIER:
                muro_resistencia = {"precio": p, "cantidad": q, "ratio_promedio": round(q / avg_ask, 2)}
                break
    total_bid = sum(bid_qtys[:20])
    total_ask = sum(ask_qtys[:20])
    imb = (total_bid / total_ask) if total_ask > 0 else 1.0
    denom = total_bid + total_ask
    taker_buy_pct: Optional[float] = round((total_bid / denom) * 100.0, 1) if denom > 0 else None
    return {
        "muro_soporte": muro_soporte,
        "muro_resistencia": muro_resistencia,
        "imbalance_bid_ask": round(imb, 2),
        "taker_buy_pct": taker_buy_pct,
        "precio_referencia": current_price,
    }


def calcular_niveles_escalonados(precio_actual: float, soporte_cercano: Optional[float] = None) -> List[Dict[str, Any]]:
    base = soporte_cercano if (soporte_cercano and 0 < soporte_cercano < precio_actual) else precio_actual
    descuentos = [0.02, 0.05, 0.09, 0.14]
    pesos = [0.20, 0.25, 0.25, 0.30]
    return [
        {"tramo": f"Cebo {i}", "precio_limite": base * (1.0 - d), "descuento_pct": round(d * 100.0, 1), "asignacion_pct": int(w * 100)}
        for i, (d, w) in enumerate(zip(descuentos, pesos), start=1)
    ]


def evaluar_candidata_ia_spot(analisis: Dict[str, Any]) -> Dict[str, Any]:
    tf1h = analisis.get("timeframes", {}).get("1h", {})
    tf15m = analisis.get("timeframes", {}).get("15m", {})
    bb1h = tf1h.get("bollinger", {})
    bb15m = tf15m.get("bollinger", {})
    ob = analisis.get("libro_ordenes", {})
    faltantes: List[str] = []
    if not analisis.get("precio") or float(analisis["precio"]) <= 0:
        faltantes.append("precio")
    if tf1h.get("rsi14") is None:
        faltantes.append("rsi14_1h")
    if tf1h.get("vol_ratio") is None or float(tf1h.get("vol_ratio") or 0) <= 0:
        faltantes.append("vol_ratio_1h")
    if bb1h.get("width_pct") is None or bb1h.get("percent_b") is None:
        faltantes.append("bollinger_1h")
    if faltantes:
        return {
            "datos_completos": "NO",
            "faltantes": ", ".join(faltantes),
            "estado_candidata": "DATOS_INCOMPLETOS",
            "score_seleccion": 0.0,
            "salto_verde_rojo": False,
            "que_falta_gatillo": f"Completar: {','.join(faltantes)}",
        }
    chg24 = float(analisis.get("cambio_24h_pct", 0.0))
    rsi1h = float(tf1h.get("rsi14", 50.0))
    vol1h = float(tf1h.get("vol_ratio") or 0.0)
    vol15m = float(tf15m.get("vol_ratio") or 0.0)
    imb = float(ob.get("imbalance_bid_ask", 1.0))
    taker_raw = analisis.get("taker_buy_5m_real_pct")
    if taker_raw is None:
        taker_raw = ob.get("taker_buy_pct")
    taker_pct = safe_float(taker_raw, 0.0) if taker_raw is not None else 0.0
    width1h = float(bb1h.get("width_pct", 99.0))
    pct_b1h = float(bb1h.get("percent_b", 0.5))
    pct_b15m = float(bb15m.get("percent_b", 0.5))
    al_pts = int(safe_float(analisis.get("alineacion_5m_pts"), 0))

    if chg24 >= SURGE_24H_THRESHOLD or pct_b1h > 1.05:
        return {
            "datos_completos": "SÍ",
            "faltantes": "-",
            "estado_candidata": "DESCARTADA_EXTENDIDA",
            "score_seleccion": 15.0,
            "salto_verde_rojo": False,
            "que_falta_gatillo": "Subida extendida; evitar persecución",
        }
    score = 0.0
    faltas: List[str] = []
    if width1h <= 8.0:
        score += 30.0
    elif width1h <= 14.0:
        score += 18.0
    else:
        faltas.append(f"BB Width 1H ({width1h:.1f}% <= 8%)")
    if 0.15 <= pct_b1h <= 0.85:
        score += 20.0
    else:
        faltas.append(f"%B 1H ({pct_b1h:.2f})")
    if 33.0 <= rsi1h <= 68.0:
        score += 20.0
    else:
        faltas.append(f"RSI 1H ({rsi1h:.1f})")
    if vol1h >= 1.25:
        score += 15.0
    else:
        faltas.append(f"Vol 1H ({vol1h:.2f}x)")
    if vol15m >= 1.35:
        score += 15.0
    else:
        faltas.append(f"Vol 15m ({vol15m:.2f}x)")
    if imb >= 1.20:
        score += 5.0
    if taker_raw is None:
        faltas.append("Taker Buy sin dato")
    elif taker_pct < 55.0:
        faltas.append(f"Taker Buy bajo ({taker_pct:.1f}% < 55%)")

    salto_vr = detectar_salto_verde_a_rojo(
        catalogacion="VERDE_COMPRIMIDA" if width1h <= MAX_BB_1H_COMPRESION_PCT else "ROJA",
        bb_1h=width1h,
        vol_mult=max(vol15m, vol1h),
        taker_buy_pct=taker_pct,
        var_24h=chg24,
        alineacion_pts=al_pts,
    )
    if salto_vr:
        score += 12.0

    score = round(min(score, 100.0), 1)
    if salto_vr and taker_pct >= 58.0 and al_pts >= 3:
        estado = "SALTO_VERDE_ROJO_LISTA_GATILLO"
    elif score >= 75.0 and pct_b15m >= 0.70 and vol15m >= 1.35 and taker_pct >= 58.0 and al_pts >= 3:
        estado = "ELEGIDA_LISTA_GATILLO"
    elif score >= 60.0 and taker_pct >= 55.0:
        estado = "ELEGIDA_VIGILAR_COMPRESION"
    else:
        estado = "EN_ESPERA_CONDICION"

    return {
        "datos_completos": "SÍ",
        "faltantes": "-",
        "estado_candidata": estado,
        "score_seleccion": score,
        "salto_verde_rojo": salto_vr,
        "que_falta_gatillo": "Salto directo Verde->Rojo detectado" if salto_vr else ("Lista para gatillo" if not faltas else " | ".join(faltas)),
    }


def calcular_alineacion_5m(
    precio: float,
    cambio_24h: float,
    tf_data: Dict[str, Dict[str, Any]],
    ob: Dict[str, Any],
) -> Tuple[int, str]:
    puntos = 0
    tf15 = tf_data.get("15m", {})
    tf1h = tf_data.get("1h", {})
    tf4h = tf_data.get("4h", {})

    ma7_15 = tf15.get("ma7")
    ma25_15 = tf15.get("ma25")
    if precio > 0 and ma7_15 is not None and ma25_15 is not None:
        if precio >= ma7_15 and ma7_15 >= ma25_15:
            puntos += 1
    elif cambio_24h > 0:
        puntos += 1

    rsi15 = tf15.get("rsi14")
    rsi1h = tf1h.get("rsi14")
    if rsi15 is not None and 45.0 <= float(rsi15) <= 75.0:
        puntos += 1
    elif rsi1h is not None and 42.0 <= float(rsi1h) <= 72.0:
        puntos += 1

    vol15 = safe_float(tf15.get("vol_ratio"), 0.0)
    vol1h = safe_float(tf1h.get("vol_ratio"), 0.0)
    if vol15 >= 1.20 or vol1h >= 1.25:
        puntos += 1

    st4h = tf4h.get("supertrend")
    imb = safe_float(ob.get("imbalance_bid_ask"), 1.0)
    if st4h == "ALCISTA" or imb >= 1.15:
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
    prompt = f"Resume en 1 frase objetiva spot (sin apalancamiento) y precaución ante entradas impulsivas: {json.dumps(analisis, ensure_ascii=False)}"
    payload = {"contents": [{"parts": [{"text": prompt}]}]}
    try:
        req = urllib.request.Request(
            f"{ep}?key={quote(GEMINI_API_KEY)}",
            data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "application/json"},
            method="POST",
        )
        with urllib.request.urlopen(req, timeout=6) as resp:
            res = json.loads(resp.read().decode("utf-8"))
            parts = res.get("candidates", [{}])[0].get("content", {}).get("parts", [])
            if parts and parts[0].get("text"):
                return parts[0]["text"].strip()
    except Exception:
        pass
    return fallback


# ==============================================================================
# ESLABON 1: CONEXION CON ARCHIVOS JSON (CAZADOR V6 SOLO LECTURA)
# ==============================================================================
def descubrir_archivos_json(primary_signals: Path, state_json: Path, extra_jsons: Optional[List[Path]] = None) -> List[Path]:
    exclude_self = {state_json.name.lower(), "estado_alertas_cripto.json"}
    candidates: List[Path] = []
    for p in ([primary_signals, Path(DEFAULT_REPORTE_IA_FILE)] + (extra_jsons or [])) + [
        Path("senales_en_vivo.json"),
        Path("reporte_ia_tactico.json"),
        Path("alertas_cripto.json"),
        Path("cazador_tactico.json"),
        Path("aprendizaje_trader_ia_beta.json"),
        Path("estado_matriz_central.json"),
        Path("estado_pre_explosion.json"),
        Path("estado_trader_ia_autonomo.json"),
        Path("estado_trader_ia_autonomo_beta.json"),
        Path("reporte_ia_pre_explosion.json"),
    ]:
        if p and p.exists() and p.name.lower() not in exclude_self:
            candidates.append(p)
    for p in sorted(Path(".").glob("*.json")):
        name_l = p.name.lower()
        if name_l in exclude_self:
            continue
        if any(k in name_l for k in ("senal", "señal", "alerta", "estado", "cripto", "crypto", "cazador", "pre_explosion", "explosion", "matriz", "trader", "aprendizaje", "tactico")):
            candidates.append(p)
    seen: Set[str] = set()
    ordered: List[Path] = []
    for c in candidates:
        rp = str(c.resolve())
        if rp not in seen:
            seen.add(rp)
            ordered.append(c)
    return ordered


def _extraer_items_desde_json(obj: Any, source_name: str) -> List[Dict[str, Any]]:
    rows: List[Dict[str, Any]] = []
    raw_list: List[Any] = []
    if isinstance(obj, list):
        raw_list = obj
    elif isinstance(obj, dict):
        for key in (
            "activos", "senales", "señales", "senales_activas_evaluadas", "alertas",
            "items", "data", "monedas", "resultados", "candidatas", "saltos_verde_a_rojo", "top_candidatas",
        ):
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
        cat_raw = str(item.get("catalogacion") or item.get("catalogación") or item.get("color") or item.get("etapa_base") or "").strip().upper()
        alerta_s = str(item.get("tipo_alerta") or item.get("estado_candidata") or item.get("etapa") or item.get("etapa_actual") or "").upper()
        salto_flag = bool(item.get("salto_verde_rojo")) or any(
            k in (cat_raw + " " + alerta_s) for k in ("SALTO_VERDE_ROJO", "VERDE_A_ROJO", "VERDE_ROJO", "SALTO_DIRECTO")
        )
        if not cat_raw:
            if "EXPLOSION" in alerta_s or "IMPULSO" in alerta_s or "ROJ" in alerta_s or salto_flag:
                cat_raw = "ROJA"
            elif "SOBREVENTA" in alerta_s or "GATILLO" in alerta_s or "VERD" in alerta_s:
                cat_raw = "VERDE"
            else:
                cat_raw = "AMARILLA"
        elif cat_raw == "ROJO":
            cat_raw = "ROJA"
        elif cat_raw == "AMARILLO":
            cat_raw = "AMARILLA"

        ts_raw = str(item.get("timestamp_utc") or item.get("actualizado_utc") or item.get("fecha") or "")
        fecha_s = ts_raw[:10] if len(ts_raw) >= 10 and re.match(r"^\d{4}-\d{2}-\d{2}$", ts_raw[:10]) else ahora_art().strftime("%Y-%m-%d")
        hora_s = str(item.get("hora") or (ts_raw[11:16] if len(ts_raw) >= 16 else ahora_art().strftime("%H:%M")))
        p_ini = safe_float(
            item.get("precio_inicial")
            if item.get("precio_inicial") is not None
            else (item.get("precio_inicio") if item.get("precio_inicio") is not None else (item.get("precio_actual") if item.get("precio_actual") is not None else item.get("precio"))),
            0.0,
        )
        var24 = safe_float(item.get("var_24h") if item.get("var_24h") is not None else item.get("cambio_24h_pct"), 0.0)
        vol1h_raw = item.get("vol_1h") or item.get("vol_5m_mult") or item.get("timeframes", {}).get("1h", {}).get("vol_ratio")
        vol1h = safe_float(vol1h_raw, None) if vol1h_raw is not None else None
        prob_ia = normalizar_prob_ia_pct(item.get("prob_ia") or item.get("blindaje_pct") or item.get("evaluacion_ia", {}).get("score_seleccion"), 75.0)
        bb_1h_raw = item.get("bb_1h") if item.get("bb_1h") is not None else item.get("timeframes", {}).get("1h", {}).get("bollinger", {}).get("width_pct")
        bb_1h = safe_float(bb_1h_raw, None) if bb_1h_raw is not None else None
        if bb_1h is not None and (bb_1h < 0 or bb_1h > MAX_BB_WIDTH_OUTLIER_PCT):
            bb_1h = None
        taker_raw = item.get("taker_buy_pct") if item.get("taker_buy_pct") is not None else (item.get("taker_buy") or item.get("libro_ordenes", {}).get("taker_buy_pct"))
        taker_buy_pct = safe_float(taker_raw, None) if taker_raw is not None else None
        alineacion_5m = str(item.get("alineacion_5m") or "N/D").strip()

        es_neutro = es_relleno_neutro_5m(bb_1h, vol1h, taker_buy_pct)
        dato_5m_valido = bool(
            item.get("dato_5m_valido", False)
            and (vol1h is not None)
            and (taker_buy_pct is not None)
            and (not es_neutro)
        )

        rows.append({
            "moneda": mon,
            "catalogacion": cat_raw,
            "salto_verde_rojo": salto_flag,
            "fecha": fecha_s,
            "hora": hora_s,
            "etapa": str(item.get("etapa") or item.get("etapa_actual") or item.get("tipo_alerta") or ("SALTO_VERDE_ROJO" if salto_flag else "JSON_LIVE")),
            "precio_inicial": p_ini,
            "var_24h": var24,
            "vol_1h": vol1h,
            "vol_5m_mult": safe_float(item.get("vol_5m_mult"), vol1h) if (item.get("vol_5m_mult") is not None or vol1h is not None) else None,
            "bb_1h": bb_1h if dato_5m_valido else None,
            "taker_buy_pct": taker_buy_pct if dato_5m_valido else None,
            "alineacion_5m": alineacion_5m if dato_5m_valido else "N/D",
            "dato_5m_valido": dato_5m_valido,
            "prob_ia": prob_ia,
            "taker_buy": taker_buy_pct if dato_5m_valido else None,
            "contexto_btc": str(item.get("contexto_btc") or "SIN_DATO"),
            "precio_maximo": safe_float(item.get("precio_maximo"), p_ini),
            "lectura_ia": str(item.get("lectura_ia") or item.get("dictamen_ia") or ""),
            "dashboard_url": str(item.get("dashboard_url") or ""),
            "origen_json": source_name,
        })
    return rows


def cargar_y_sincronizar_jsons(
    primary_signals: Path,
    state_json: Path,
    cazador_xlsx: Optional[Path] = None,
    extra_jsons: Optional[List[Path]] = None,
    dry_run: bool = False,
) -> Dict[str, Any]:
    json_files = descubrir_archivos_json(primary_signals, state_json, extra_jsons)
    collected_items: List[Dict[str, Any]] = []
    loaded_names: List[str] = []
    json_by_coin: Dict[str, Dict[str, Any]] = {}
    corte_cazador_art: str = ""

    for jf in json_files:
        try:
            parsed = json.loads(jf.read_text(encoding="utf-8"))
            if isinstance(parsed, dict) and jf.name == "reporte_ia_tactico.json":
                corte_cazador_art = str(parsed.get("corte_vivo_art") or parsed.get("fecha_actualizacion") or "").strip()
            items = _extraer_items_desde_json(parsed, jf.name)
            collected_items.extend(items)
            loaded_names.append(jf.name)
            for it in items:
                prev_it = json_by_coin.get(it["moneda"])
                if prev_it and prev_it.get("salto_verde_rojo") and not it.get("salto_verde_rojo"):
                    it["salto_verde_rojo"] = True
                if prev_it and prev_it.get("dato_5m_valido") and not it.get("dato_5m_valido"):
                    continue
                json_by_coin[it["moneda"]] = it
        except Exception as exc:
            logger.warning("No se pudo leer JSON %s: %s", jf.name, exc)

    return {
        "archivos_json": loaded_names,
        "total_items_json": len(collected_items),
        "items_lista": collected_items,
        "agregados_cazador": 0,
        "corte_cazador_art": corte_cazador_art,
        "por_moneda": json_by_coin,
    }


def depurar_espejo_cazador_v12(wb: openpyxl.Workbook, caz_coins: Optional[set] = None) -> int:
    if "10B_ESPEJO_CAZADOR_TACTICO" not in wb.sheetnames:
        return 0
    ws10b = wb["10B_ESPEJO_CAZADOR_TACTICO"]
    max_c = ws10b.max_column
    kept_rows: List[List[Any]] = []
    removed = 0
    for r in range(5, ws10b.max_row + 1):
        raw_m = ws10b.cell(r, 2).value
        if raw_m is None or str(raw_m).strip() == "":
            continue
        mon = normalize_coin(raw_m)
        if not mon or (caz_coins and mon not in caz_coins):
            removed += 1
            continue
        row_vals = [ws10b.cell(r, c).value for c in range(1, max_c + 1)]
        row_vals[0] = len(kept_rows) + 1
        row_vals[1] = mon
        kept_rows.append(row_vals)

    old_count = max(0, ws10b.max_row - 4)
    if removed > 0:
        for idx, row_vals in enumerate(kept_rows):
            target_r = 5 + idx
            for c, val in enumerate(row_vals, start=1):
                ws10b.cell(target_r, c).value = val
        if old_count > len(kept_rows):
            ws10b.delete_rows(5 + len(kept_rows), old_count - len(kept_rows))
        logger.info("Depuradas %d filas excluidas/no-Cazador en 10B_ESPEJO_CAZADOR_TACTICO (quedan %d).", removed, len(kept_rows))
    ws10b["A1"].value = f"ESPEJO Y LEY DEL BOT CAZADOR TÁCTICO ({len(kept_rows)} MONEDAS OFICIALES — SIN INVENTAR)"
    return removed


def reconstruir_10_y_10b_desde_cazador(
    wb: openpyxl.Workbook,
    df_reg: pd.DataFrame,
    hist_max_win: Optional[Dict[str, float]] = None,
) -> Tuple[int, int]:
    """Reconstruye 10_CAZADOR_Y_EMBUDO y 10B_ESPEJO_CAZADOR_TACTICO 1:1 desde df_reg de Cazador V6."""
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
    prob_col = next((c for c in df.columns if "prob" in str(c).lower() and "ia" in str(c).lower()), None)

    df = df.sort_values(["Fecha_dt", "Max_Sub_Pct", "Moneda_Norm"], ascending=[False, False, True]).drop_duplicates(
        subset=["Fecha_S", "Moneda_Norm", "Cat_Norm"], keep="first"
    )
    fecha_max = df["Fecha_S"].max()
    total_10 = 0
    total_10b = 0

    if "10_CAZADOR_Y_EMBUDO" in wb.sheetnames:
        ws10 = wb["10_CAZADOR_Y_EMBUDO"]
        old_10_cnt = max(0, ws10.max_row - 4)
        rows_10: List[List[Any]] = []
        for _, rr in df.iterrows():
            f_s = str(rr["Fecha_S"])[:10]
            mon = str(rr["Moneda_Norm"])
            cat = str(rr["Cat_Norm"])
            sub_pct = round(max(safe_float(rr["Max_Sub_Pct"], 0.0), safe_float(hist_map.get(mon, 0.0), 0.0)), 2)
            rows_10.append([
                f_s, mon, cat,
                normalizar_prob_ia_pct(rr.get(prob_col) if prob_col else None, 75.0),
                safe_float(rr["Precio_Ini"], 0.0),
                "1d",
                "ENVIADA_PRE_EXPLOSION" if cat == "ROJA" else "NO_APLICA_ETAPA",
                "REBOTE_EXITOSO (>=+8%)" if sub_pct >= WIN_THRESHOLD_PCT else "EN_SEGUIMIENTO",
                f"Sync 1:1 Cazador V6 ({fecha_max})",
                1 if sub_pct >= WIN_THRESHOLD_PCT else 0,
            ])
        for idx, vals in enumerate(rows_10):
            for c, v in enumerate(vals, start=1):
                ws10.cell(5 + idx, c, v)
        if old_10_cnt > len(rows_10):
            ws10.delete_rows(5 + len(rows_10), old_10_cnt - len(rows_10))
        total_10 = len(rows_10)
        ws10["A1"] = f"PUENTE CAZADOR TÁCTICO (ETAPA 1) -> PRE-EXPLOSIÓN ({total_10:,} REGISTROS • HASTA {fecha_max})"

    if "10B_ESPEJO_CAZADOR_TACTICO" in wb.sheetnames:
        ws10b = wb["10B_ESPEJO_CAZADOR_TACTICO"]
        old_10b_cnt = max(0, ws10b.max_row - 4)
        rows_10b: List[List[Any]] = []
        for mon, grp in df.groupby("Moneda_Norm"):
            sub = grp.sort_values("Fecha_dt")
            v_c = int((sub["Cat_Norm"] == "VERDE").sum())
            a_c = int((sub["Cat_Norm"] == "AMARILLA").sum())
            r_c = int((sub["Cat_Norm"] == "ROJA").sum())
            f1 = str(sub["Fecha_S"].iloc[0])[:10]
            f2 = str(sub["Fecha_S"].iloc[-1])[:10]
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
        if old_10b_cnt > len(rows_10b):
            ws10b.delete_rows(5 + len(rows_10b), old_10b_cnt - len(rows_10b))
        total_10b = len(rows_10b)
        ws10b["A1"] = f"ESPEJO Y LEY DEL BOT CAZADOR TÁCTICO ({total_10b} MONEDAS OFICIALES — SIN INVENTAR)"

    return total_10, total_10b


# ==============================================================================
# ESLABON 2: REPARACION MOTOR PATRONES + SYNC/DEPURACION HOJAS 3, 4 Y 5
# ==============================================================================
def reparar_formulas_motor_patrones(wb: openpyxl.Workbook) -> int:
    if "1_MOTOR_PATRONES_ACUMULATIVO" not in wb.sheetnames:
        return 0
    ws = wb["1_MOTOR_PATRONES_ACUMULATIVO"]
    last_data_row = max(32, ws.max_row)
    specs = {
        7: ("N", "P3: STOP_HUNT_Y_REBOTE_5M"),
        8: ("N", "P2: COMPRESION_BB_EXTREMA"),
        9: ("N", "P6: IGNICION_VOLUMEN_5M"),
        10: ("J", "SÍ"),
        11: ("J", "NO"),
        12: ("K", "3_PROCESOS"),
        13: ("K", "ROJA_DIRECTA"),
    }
    fixed = 0
    for row_idx, (col_letter, needle) in specs.items():
        cell = ws.cell(row_idx, 8)
        target_formula = (
            f'=IF(B{row_idx}>0, _xlfn.AGGREGATE(16, 6, '
            f'$V$32:$V${last_data_row}/ISNUMBER(SEARCH("{needle}", ${col_letter}$32:${col_letter}${last_data_row})), 0.5), 0)'
        )
        if cell.value != target_formula:
            cell.value = target_formula
            fixed += 1
    if fixed > 0:
        logger.info("Reparadas %d fórmulas de mediana (#VALUE! -> AGGREGATE) en 1_MOTOR_PATRONES_ACUMULATIVO.", fixed)
    return fixed


def sincronizar_hojas_3_4_5_desde_cazador(
    wb: openpyxl.Workbook,
    df_reg: pd.DataFrame,
    depurar_verdes_sin_pase: bool = DEPURAR_VERDES_SIN_PASE,
) -> Dict[str, int]:
    res = {"agregadas_3": 0, "depuradas_3": 0, "agregadas_4a": 0, "agregadas_5a": 0}
    if df_reg is None or df_reg.empty:
        return res

    df = df_reg.copy()
    if "Moneda_Norm" not in df.columns:
        if "Moneda" not in df.columns:
            return res
        df["Moneda_Norm"] = df["Moneda"].apply(normalize_coin)
    df = df[df["Moneda_Norm"] != ""]
    if df.empty:
        return res

    if "Cat_Norm" not in df.columns:
        df["Cat_Norm"] = df.get("Catalogación", "").astype(str).str.strip().str.upper()
    if "Fecha_dt" not in df.columns:
        df["Fecha_dt"] = pd.to_datetime(df.get("Fecha"), errors="coerce")
    df["Fecha_S"] = df["Fecha_dt"].dt.strftime("%Y-%m-%d").fillna("")
    df["Hora_S"] = df["Hora"].astype(str).str.strip() if "Hora" in df.columns else ""
    pase_col = "¿Pasó a Pre-Exp / Gan?"
    df["Pase_SI"] = (
        df[pase_col].astype(str).str.upper().str.startswith(("SÍ", "SI"))
        if pase_col in df.columns
        else False
    )
    df["Max_Sub_Pct"] = df["Máx. Subida (%)"].apply(normalizar_max_subida_pct).fillna(0.0) if "Máx. Subida (%)" in df.columns else 0.0
    df["Precio_Ini"] = pd.to_numeric(df["Precio Inicial ($)"], errors="coerce").fillna(0.0) if "Precio Inicial ($)" in df.columns else 0.0

    by_coin: Dict[str, Dict[str, Any]] = {}
    for m, grp in df.groupby("Moneda_Norm"):
        sub = grp.sort_values(["Fecha_dt", "Hora_S"])
        v_cnt = int((sub["Cat_Norm"] == "VERDE").sum())
        a_cnt = int((sub["Cat_Norm"] == "AMARILLA").sum())
        r_cnt = int((sub["Cat_Norm"] == "ROJA").sum())
        max_sub = round(safe_float(sub["Max_Sub_Pct"].max(), 0.0), 2)
        f_v = sub[sub["Cat_Norm"] == "VERDE"]["Fecha_S"].iloc[0] if v_cnt > 0 else ""
        f_a = sub[sub["Cat_Norm"] == "AMARILLA"]["Fecha_S"].iloc[0] if a_cnt > 0 else ""
        f_r = sub[sub["Cat_Norm"] == "ROJA"]["Fecha_S"].iloc[0] if r_cnt > 0 else ""
        dias = 0
        try:
            if pd.notna(sub["Fecha_dt"].iloc[0]) and pd.notna(sub["Fecha_dt"].iloc[-1]):
                dias = max(0, (sub["Fecha_dt"].iloc[-1] - sub["Fecha_dt"].iloc[0]).days)
        except Exception:
            pass
        by_coin[m] = {
            "total_regs": len(sub), "v_cnt": v_cnt, "a_cnt": a_cnt, "r_cnt": r_cnt,
            "f1": sub["Fecha_S"].iloc[0], "c1": sub["Cat_Norm"].iloc[0],
            "fu": sub["Fecha_S"].iloc[-1], "hu": sub["Hora_S"].iloc[-1], "cu": sub["Cat_Norm"].iloc[-1],
            "p_ini": safe_float(sub["Precio_Ini"].iloc[0], 0.0), "max_sub": max_sub,
            "f_v": f_v, "f_a": f_a, "f_r": f_r,
            "seq": "->".join(dict.fromkeys([c for c in sub["Cat_Norm"].tolist() if c in ("VERDE", "AMARILLA", "ROJA")])),
            "gano_8": "SI" if max_sub >= 8.0 else "NO",
            "gano_155": "SI" if max_sub >= 15.5 else "NO",
            "estado": "GANADORA" if max_sub >= 8.0 else "PENDIENTE",
            "dias": dias,
        }

    tiene_pase_col = pase_col in df.columns
    if "3_VERDES_ANALISIS" in wb.sheetnames and tiene_pase_col:
        ws3 = wb["3_VERDES_ANALISIS"]
        pase_si_set = {m for m in df[df["Pase_SI"]]["Moneda_Norm"].unique() if m}
        max_c3 = ws3.max_column

        existing_3 = {normalize_coin(ws3.cell(r, 1).value) for r in range(14, ws3.max_row + 1)}
        existing_3.discard("")
        missing_3 = sorted([m for m in pase_si_set if m not in existing_3])
        r_next = max(14, ws3.max_row + 1)
        for m in missing_3:
            info = by_coin[m]
            vals = [
                m, info["seq"] or "VERDE", info["f_v"] or info["f1"], info["estado"],
                info["p_ini"], info["p_ini"], 0.0, 0.0, None, None, None,
                info["total_regs"], 1 if info["gano_8"] == "SI" else 0, "Sincronizado Cazador Táctico",
                None, None, None, "NUEVA_SYNC_CAZADOR", info["cu"], None,
                info["v_cnt"], info["a_cnt"], info["r_cnt"], info["max_sub"],
                "SÍ" if info["a_cnt"] > 0 else "NO", "SÍ" if info["r_cnt"] > 0 else "NO",
                info["f1"], info["dias"],
            ]
            for c, v in enumerate(vals, start=1):
                ws3.cell(r_next, c, v)
            r_next += 1
        res["agregadas_3"] = len(missing_3)

        if depurar_verdes_sin_pase and pase_si_set:
            kept_3: List[List[Any]] = []
            removed_3 = 0
            for r in range(14, ws3.max_row + 1):
                m_raw = ws3.cell(r, 1).value
                if not m_raw or str(m_raw).strip() == "":
                    continue
                m = normalize_coin(m_raw)
                if m and m in pase_si_set:
                    kept_3.append([ws3.cell(r, c).value for c in range(1, max_c3 + 1)])
                else:
                    removed_3 += 1
            if removed_3 > 0:
                old_cnt = max(0, ws3.max_row - 13)
                for idx, row_vals in enumerate(kept_3):
                    rr = 14 + idx
                    for c, v in enumerate(row_vals, start=1):
                        ws3.cell(rr, c, v)
                if old_cnt > len(kept_3):
                    ws3.delete_rows(14 + len(kept_3), old_cnt - len(kept_3))
                res["depuradas_3"] = removed_3

        total_3 = sum(1 for r in range(14, ws3.max_row + 1) if normalize_coin(ws3.cell(r, 1).value))
        last_3 = max(14, ws3.max_row)
        ws3["B6"] = f"=COUNTA(A14:A{last_3})"
        ws3["B7"] = f'=COUNTIF(S14:S{last_3},"VERDE")'
        ws3["B8"] = f'=COUNTIF(Y14:Y{last_3},"SÍ")'
        ws3["B9"] = f'=COUNTIF(Z14:Z{last_3},"SÍ")'
        ws3["B10"] = f'=COUNTIF(W14:W{last_3},">0")'
        ws3["A1"] = f"ANÁLISIS SEMÁFORO 🟢 VERDE • ESPEJO CAZADOR TÁCTICO ({total_3} MONEDAS SPOT PURAS DEPURADAS)"

    if "4_AMARILLAS_ANALISIS" in wb.sheetnames:
        ws4 = wb["4_AMARILLAS_ANALISIS"]
        b_hdr = next((r for r in range(14, ws4.max_row + 1) if str(ws4.cell(r, 1).value or "").upper().startswith("3. BLOQUE B")), None)
        if b_hdr:
            existing_4 = {normalize_coin(ws4.cell(r, 1).value) for r in range(14, b_hdr - 1)}
            existing_4.discard("")
            missing_4 = sorted([m for m in df[df["Cat_Norm"] == "AMARILLA"]["Moneda_Norm"].unique() if m and m not in existing_4])
            if missing_4:
                ins = b_hdr - 1
                ws4.insert_rows(ins, amount=len(missing_4))
                for i, m in enumerate(missing_4):
                    info = by_coin[m]
                    v_antes = "SI" if (info["f_v"] and info["f_a"] and info["f_v"] < info["f_a"]) else "NO"
                    vals = [
                        m, "VALIDA_VERDE_PREVIO" if v_antes == "SI" else "NUEVA_AMARILLA_CAZADOR",
                        "Pasó por VERDE antes de 1ra AMARILLA" if v_antes == "SI" else f"Detectada como {info['c1']} (sync Cazador 13)",
                        "SI" if info["v_cnt"] > 0 else "NO", v_antes, "SI" if info["v_cnt"] > 0 else "NO",
                        "SI" if info["r_cnt"] > 0 else "NO", info["estado"], 0.0, info["max_sub"],
                        info["gano_8"], info["gano_155"], "SYNC_13_AMARILLAS_POR_DIA",
                        info["total_regs"], info["f1"], info["c1"], info["f_a"],
                        info["fu"], info["hu"], info["cu"], info["seq"],
                        "EN_CAZADOR", None, None, 1 if info["gano_8"] == "SI" else 0, info["max_sub"],
                    ]
                    for c, v in enumerate(vals, start=1):
                        ws4.cell(ins + i, c, v)
                last_4a = ins + len(missing_4) - 1
                start_4b = b_hdr + len(missing_4) + 2
                last_4b = ws4.max_row
                ws4["B6"] = f"=COUNTA(A14:A{last_4a})"
                ws4["B7"] = f'=COUNTIF(B14:B{last_4a},"VALIDA_VERDE_PREVIO")'
                ws4["B8"] = f'=COUNTIF(G14:G{last_4a},"SI")'
                ws4["B9"] = f'=COUNTIF(H14:H{last_4a},"GANADORA")'
                ws4["B10"] = f"=COUNTA(A{start_4b}:A{last_4b})"
                ws4["A1"] = f"ANÁLISIS SEMÁFORO 🟡 AMARILLO • RESORTE PISO Y TRANSICIÓN A ROJA ({last_4a - 13} HISTÓRICAS + {max(0, last_4b - start_4b + 1)} ACTIVAS)"
                res["agregadas_4a"] = len(missing_4)

    if "5_ROJAS_Y_COMPRIMIDAS" in wb.sheetnames:
        ws5 = wb["5_ROJAS_Y_COMPRIMIDAS"]
        b5_hdr = next((r for r in range(15, ws5.max_row + 1) if str(ws5.cell(r, 1).value or "").upper().startswith("3. BLOQUE B")), None)
        if b5_hdr:
            existing_5 = {normalize_coin(ws5.cell(r, 1).value) for r in range(15, b5_hdr - 1)}
            existing_5.discard("")
            missing_5 = sorted([m for m in df[df["Cat_Norm"] == "ROJA"]["Moneda_Norm"].unique() if m and m not in existing_5])
            if missing_5:
                ins = b5_hdr - 1
                ws5.insert_rows(ins, amount=len(missing_5))
                for i, m in enumerate(missing_5):
                    info = by_coin[m]
                    if info["v_cnt"] > 0 and info["a_cnt"] > 0:
                        patron, accion, c3 = "3_PROCESOS (V->A->R)", "PRIORIDAD_ROJA_VALIDA", "SI"
                    elif info["v_cnt"] > 0:
                        patron, accion, c3 = "ROJA_DESDE_VERDE (V->R)", "PRIORIDAD_ROJA_VALIDA", "NO"
                    elif info["a_cnt"] > 0:
                        patron, accion, c3 = "ROJA_DESDE_AMARILLA (A->R)", "PRIORIDAD_ROJA_VALIDA", "NO"
                    else:
                        patron = "ROJA_DIRECTA_CON_ROTACION" if info["total_regs"] >= 2 else "INVESTIGACION_ROJA_DIRECTA"
                        accion, c3 = "VIGILANCIA_COMPRESION", "NO"
                    vals = [
                        m, patron, accion, c3,
                        "SI" if info["v_cnt"] > 0 else "NO", "SI" if info["a_cnt"] > 0 else "NO",
                        info["estado"], 0.0, info["max_sub"], info["gano_8"], info["gano_155"],
                        None, None, None, None, None,
                        info["total_regs"], info["r_cnt"], info["f1"], info["c1"], info["f_r"],
                        info["fu"], info["hu"], info["cu"], info["seq"],
                        "EN_CAZADOR", None, None, 1 if info["gano_8"] == "SI" else 0, info["max_sub"],
                    ]
                    for c, v in enumerate(vals, start=1):
                        ws5.cell(ins + i, c, v)
                last_5a = ins + len(missing_5) - 1
                start_5b = b5_hdr + len(missing_5) + 2
                last_5b = ws5.max_row
                ws5["B6"] = f"=COUNTA(A15:A{last_5a})"
                ws5["C6"] = f'=COUNTIF(G15:G{last_5a},"GANADORA")'
                ws5["B7"] = f'=COUNTIF(B15:B{last_5a},"*3_PROCESOS*")'
                ws5["C7"] = f'=COUNTIFS(B15:B{last_5a},"*3_PROCESOS*",G15:G{last_5a},"GANADORA")'
                ws5["B8"] = f'=COUNTIF(B15:B{last_5a},"*ROJA_DESDE_VERDE*")'
                ws5["C8"] = f'=COUNTIFS(B15:B{last_5a},"*ROJA_DESDE_VERDE*",G15:G{last_5a},"GANADORA")'
                ws5["B9"] = f'=COUNTIF(B15:B{last_5a},"*ROJA_DESDE_AMARILLA*")'
                ws5["C9"] = f'=COUNTIFS(B15:B{last_5a},"*ROJA_DESDE_AMARILLA*",G15:G{last_5a},"GANADORA")'
                ws5["B10"] = f'=COUNTIF(B15:B{last_5a},"*ROJA_DIRECTA_CON_ROTACION*")'
                ws5["C10"] = f'=COUNTIFS(B15:B{last_5a},"*ROJA_DIRECTA_CON_ROTACION*",G15:G{last_5a},"GANADORA")'
                ws5["C11"] = f'=COUNTIF(P{start_5b}:P{last_5b},"EN_PREGATILLO_5M_COMPRIMIDA")'
                ws5["A1"] = f"ANÁLISIS SEMÁFORO 🔴 ROJO Y TRANSICIÓN A MONEDAS COMPRIMIDAS ({last_5a - 14} HISTÓRICAS + {max(0, last_5b - start_5b + 1)} ACTIVAS)"
                res["agregadas_5a"] = len(missing_5)

    return res


def obtener_rojas_ultimo_corte(df_reg: pd.DataFrame, caz_coins: set) -> Tuple[str, List[str]]:
    if df_reg is None or df_reg.empty or "Cat_Norm" not in df_reg.columns:
        return "", []
    df_r = df_reg[df_reg["Cat_Norm"] == "ROJA"].copy()
    if df_r.empty:
        return "", []
    if caz_coins:
        df_r = df_r[df_r["Moneda_Norm"].isin(caz_coins)]
    if df_r.empty:
        return "", []
    df_r["Fecha_dt"] = pd.to_datetime(df_r["Fecha_dt"], errors="coerce")
    df_valid_dt = df_r[df_r["Fecha_dt"].notna()]
    if not df_valid_dt.empty:
        max_dt = df_valid_dt["Fecha_dt"].max()
        corte_str = max_dt.strftime("%Y-%m-%d")
        sub_hoy = df_valid_dt[df_valid_dt["Fecha_dt"].dt.strftime("%Y-%m-%d") == corte_str]
        coins: List[str] = []
        seen: Set[str] = set()
        for m in sub_hoy["Moneda_Norm"].tolist():
            mc = normalize_coin(m)
            if mc and mc not in seen:
                seen.add(mc)
                coins.append(mc)
        return corte_str, coins
    return "", []


# ==============================================================================
# CLIENTE BINANCE SPOT Y ESCANEO TECNICO
# ==============================================================================
class BinanceSpotClient:
    def __init__(self, base_url: str = "https://api.binance.com", retries: int = 2, backoff: float = 0.4, timeout: int = 8):
        endpoints = [base_url.strip().rstrip("/"), "https://data-api.binance.vision", "https://api1.binance.com"]
        self.endpoints: List[str] = []
        for ep in endpoints:
            if ep and ep not in self.endpoints:
                self.endpoints.append(ep)
        self.retries = retries
        self.backoff = backoff
        self.timeout = timeout

    def _get_json(self, path: str, params: Optional[Dict[str, Any]] = None) -> Any:
        query = f"?{urllib.parse.urlencode(params)}" if params else ""
        last_exc: Optional[Exception] = None
        for ep in self.endpoints:
            url = f"{ep}{path}{query}"
            for attempt in range(1, self.retries + 1):
                try:
                    req = urllib.request.Request(url, headers={"User-Agent": "bot_pre_explosion_v3_sync/5.18", "Accept": "application/json"})
                    with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                        return json.loads(resp.read().decode("utf-8"))
                except HTTPError as exc:
                    last_exc = exc
                    if exc.code in (451, 403):
                        break
                    if attempt < self.retries:
                        wait_s = self.backoff * attempt * (2.0 if exc.code == 429 else 1.0)
                        if exc.code == 429:
                            ra = exc.headers.get("Retry-After") if exc.headers else None
                            if ra and str(ra).isdigit():
                                wait_s = max(wait_s, float(ra))
                        time.sleep(wait_s)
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
                base = sym[:-4]
                last_p = safe_float(item.get("lastPrice"), 0.0)
                if last_p <= 0:
                    continue
                out[base] = {
                    "symbol": sym,
                    "lastPrice": last_p,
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
    var_24h_raw = btc_t.get("priceChangePercent")
    var_24h = round(safe_float(var_24h_raw, 0.0), 2) if var_24h_raw is not None else None
    if precio <= 0:
        return {
            "btc_live_ok": False, "btc_ticker_ok": False, "btc_status": "ERROR_API_TICKER",
            "btc_precio_vivo": None, "btc_var_24h_pct": None, "btc_var_5m_pct": None, "btc_vela_utc": None,
        }
    var_5m: Optional[float] = None
    vela_utc: Optional[str] = None
    status = "OK_24H_ONLY"
    live_ok = False
    if client is not None:
        try:
            kl = client.get_klines("BTCUSDT", "5m", limit=3)
            if len(kl) >= 2:
                prev_close = float(kl[-2][4])
                curr_close = float(kl[-1][4])
                close_time_ms = int(kl[-1][6])
                vela_dt = datetime.fromtimestamp(close_time_ms / 1000.0, tz=timezone.utc)
                vela_utc = vela_dt.isoformat()
                if prev_close > 0:
                    var_5m = round(((curr_close - prev_close) / prev_close) * 100.0, 3)
                    lag_s = (datetime.now(timezone.utc) - vela_dt).total_seconds()
                    status = "STALE_DATA" if lag_s > 600 else "OK"
                    live_ok = lag_s <= 600
        except Exception as exc:
            logger.warning("Error obteniendo BTC 5m en vivo: %s", exc)
            status = "ERROR_API_5M"
    return {
        "btc_live_ok": live_ok, "btc_ticker_ok": True, "btc_status": status,
        "btc_precio_vivo": precio, "btc_var_24h_pct": var_24h, "btc_var_5m_pct": var_5m, "btc_vela_utc": vela_utc,
    }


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
            tf_data[tf] = {
                "ma7": None, "ma25": None, "ma99": None,
                "ema25": None, "rsi14": None,
                "macd": {"macd": None, "signal": None, "histogram": None},
                "bollinger": {"mid": None, "upper": None, "lower": None, "width_pct": None, "percent_b": None},
                "supertrend": None, "vol_ratio": None,
            }
            continue
        klines_closed = klines[:-1] if len(klines) > 25 else klines
        closes = [float(k[4]) for k in klines_closed]
        highs = [float(k[2]) for k in klines_closed]
        lows = [float(k[3]) for k in klines_closed]
        vols = [float(k[5]) for k in klines_closed]
        avg_vol = (sum(vols[:-1]) / len(vols[:-1])) if len(vols) > 10 else 0.0
        vol_ratio: Optional[float] = (vols[-1] / avg_vol) if (vols and avg_vol > 0) else None
        if tf == "5m" and klines_closed:
            fallback_taker: Optional[float] = None
            for k_cand in reversed(klines_closed[-3:]):
                if len(k_cand) >= 10:
                    base_vol = safe_float(k_cand[5], 0.0)
                    taker_base = safe_float(k_cand[9], 0.0)
                    if base_vol > 0:
                        pct = round(max(0.0, min(100.0, (taker_base / base_vol) * 100.0)), 1)
                        if taker_base > 0:
                            taker_buy_5m_real_pct = pct
                            break
                        if fallback_taker is None:
                            fallback_taker = pct
            if taker_buy_5m_real_pct is None and fallback_taker is not None and fallback_taker > 0:
                taker_buy_5m_real_pct = fallback_taker
        if precio_actual <= 0 and closes:
            precio_actual = closes[-1]
        tf_data[tf] = {
            "ma7": sma(closes, 7), "ma25": sma(closes, 25), "ma99": sma(closes, 99),
            "ema25": ema_latest(closes, 25), "rsi14": rsi_latest(closes, 14),
            "macd": macd_latest(closes), "bollinger": bollinger_latest(closes, 20, 2.0),
            "supertrend": supertrend_latest(highs, lows, closes),
            "vol_ratio": round(vol_ratio, 2) if vol_ratio is not None else None,
        }

    try:
        ob = analizar_libro_ordenes(client.get_orderbook(symbol, limit=30), precio_actual)
    except Exception:
        ob = {"muro_soporte": None, "muro_resistencia": None, "imbalance_bid_ask": 1.0, "taker_buy_pct": None, "precio_referencia": precio_actual}

    soporte_ref = ob["muro_soporte"]["precio"] if ob["muro_soporte"] else tf_data.get("4h", {}).get("ma25")
    cebos = calcular_niveles_escalonados(precio_actual, soporte_ref)
    rsi_1h = tf_data.get("1h", {}).get("rsi14")
    vol_1h = safe_float(tf_data.get("1h", {}).get("vol_ratio"), 0.0)
    st_4h = tf_data.get("4h", {}).get("supertrend")

    al_pts, al_txt = calcular_alineacion_5m(precio_actual, cambio_24h, tf_data, ob)
    bb_1h_raw = tf_data.get("1h", {}).get("bollinger", {}).get("width_pct")
    vol_5m_raw = tf_data.get("5m", {}).get("vol_ratio")
    taker_raw = taker_buy_5m_real_pct if taker_buy_5m_real_pct is not None else ob.get("taker_buy_pct")

    es_neutro = es_relleno_neutro_5m(bb_1h_raw, vol_5m_raw, taker_raw)
    dato_5m_ok = (bb_1h_raw is not None) and (vol_5m_raw is not None) and (taker_raw is not None) and (not es_neutro)

    bb_1h_val = safe_float(bb_1h_raw, 0.0) if bb_1h_raw is not None else 0.0
    vol_5m_mult = safe_float(vol_5m_raw, 0.0) if vol_5m_raw is not None else 0.0
    taker_buy_pct = safe_float(taker_raw, 0.0) if taker_raw is not None else 0.0

    salto_vr = detectar_salto_verde_a_rojo(
        catalogacion="VERDE_COMPRIMIDA" if (0.0 < bb_1h_val <= MAX_BB_1H_COMPRESION_PCT) else "MONITOREO",
        bb_1h=bb_1h_val, vol_mult=vol_5m_mult, taker_buy_pct=taker_buy_pct,
        var_24h=cambio_24h, alineacion_pts=al_pts if dato_5m_ok else 0,
    ) if dato_5m_ok else False

    tipo_alerta = "MONITOREO"
    if salto_vr:
        tipo_alerta = "SALTO_VERDE_ROJO"
    elif abs(cambio_24h) >= SURGE_24H_THRESHOLD:
        tipo_alerta = "IMPULSO_24H_20PCT+"
    elif rsi_1h is not None and rsi_1h <= RSI_OVERSOLD and vol_1h >= 1.5:
        tipo_alerta = "SOBREVENTA_REBOTE_POTENCIAL"
    elif vol_1h >= VOLUME_SPIKE_RATIO and st_4h == "ALCISTA":
        tipo_alerta = "PRE_EXPLOSION_VOLUMEN"

    res = {
        "timestamp_utc": datetime.now(timezone.utc).isoformat(),
        "symbol": symbol, "coin": symbol.replace("USDT", ""),
        "precio": precio_actual, "cambio_24h_pct": cambio_24h, "volumen_24h_usdt": vol_24h,
        "tipo_alerta": tipo_alerta, "salto_verde_rojo": salto_vr,
        "dato_5m_valido": dato_5m_ok,
        "alineacion_5m": al_txt if dato_5m_ok else "N/D",
        "alineacion_5m_pts": al_pts if dato_5m_ok else 0,
        "bb_1h": bb_1h_raw if dato_5m_ok else None,
        "vol_5m_mult": round(vol_5m_raw, 2) if (dato_5m_ok and vol_5m_raw is not None) else None,
        "taker_buy_pct": taker_raw if dato_5m_ok else None,
        "taker_buy_5m_real_pct": taker_buy_5m_real_pct if dato_5m_ok else None,
        "timeframes": tf_data, "libro_ordenes": ob, "cebos_limit": cebos,
        "dashboard_url": construir_url_dashboard(symbol, precio_actual, cambio_24h),
    }
    res["evaluacion_ia"] = evaluar_candidata_ia_spot(res)
    res["lectura_ia"] = generar_lectura_gemini(res)
    return res


# ==============================================================================
# TELEGRAM NOTIFIER (EXCEL + RESUMEN AL TOPICO 2464 CON CHUNKS Y HTTP 429)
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

    @staticmethod
    def _extraer_retry_after(err_body: str, default_wait: int = 15) -> int:
        try:
            data = json.loads(err_body)
            ra = data.get("parameters", {}).get("retry_after")
            if ra is not None:
                return max(2, int(ra)) + 2
        except Exception:
            pass
        m = re.search(r"retry after\s+(\d+)", err_body, flags=re.IGNORECASE)
        return max(2, int(m.group(1))) + 2 if m else default_wait

    def _request_with_retry(self, method: str, payload_bytes: bytes, content_type: str) -> bool:
        url = f"https://api.telegram.org/bot{self.token}/{method}"
        for attempt in range(1, self.max_retries + 1):
            req = urllib.request.Request(url, data=payload_bytes, headers={"Content-Type": content_type}, method="POST")
            try:
                with urllib.request.urlopen(req, timeout=self.timeout) as resp:
                    resp.read()
                return True
            except HTTPError as exc:
                err_body = exc.read().decode("utf-8", errors="replace")
                if exc.code == 429 and attempt < self.max_retries:
                    time.sleep(self._extraer_retry_after(err_body, default_wait=15))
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
        file_bytes = file_path.read_bytes()
        body.extend(
            f"--{boundary}\r\nContent-Disposition: form-data; name=\"document\"; filename=\"{file_path.name}\"\r\n"
            f"Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n".encode("utf-8")
        )
        body.extend(file_bytes)
        body.extend(f"\r\n--{boundary}--\r\n".encode("utf-8"))
        return self._request_with_retry("sendDocument", bytes(body), f"multipart/form-data; boundary={boundary}")

    def send_message(self, text: str) -> bool:
        if not self.enabled or not text:
            return False
        chunks = [text[i:i + 3900] for i in range(0, len(text), 3900)]
        ok_all = True
        for ch in chunks:
            payload = dict(self._base_payload())
            payload["text"] = ch
            payload["disable_web_page_preview"] = True
            if not self._request_with_retry("sendMessage", json.dumps(payload).encode("utf-8"), "application/json"):
                ok_all = False
        return ok_all


def cargar_espejo_cazador(cazador_xlsx: Optional[Path], master_xlsx: Optional[Path] = None) -> Tuple[set, Dict[str, Dict[str, Any]], pd.DataFrame, bool]:
    stats: Dict[str, Dict[str, Any]] = {}
    empty_cols = ["Moneda_Norm", "Cat_Norm", "Fecha_dt", "Precio Inicial ($)", "Var. 24h Detec. (%)", "Máx. Subida (%)"]
    candidate_cazador: Optional[Path] = None
    for cand in [
        cazador_xlsx,
        Path("HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx"),
        Path("HISTORICO_CAZADOR_TACTICO.xlsx"),
        Path("CAZADOR_TACTICO_PRECISION_V3.xlsx"),
    ]:
        if cand and cand.exists():
            candidate_cazador = cand
            break

    if candidate_cazador and candidate_cazador.exists():
        try:
            df_reg = pd.read_excel(candidate_cazador, sheet_name="3_REGISTRO_MAESTRO", header=3)
            df_reg["Moneda_Norm"] = df_reg["Moneda"].apply(normalize_coin)
            df_reg["Cat_Norm"] = df_reg["Catalogación"].astype(str).str.strip().str.upper()
            df_reg["Fecha_dt"] = pd.to_datetime(df_reg["Fecha"], errors="coerce")
            if "Máx. Subida (%)" not in df_reg.columns:
                df_reg["Máx. Subida (%)"] = 0.0
            valid = df_reg[df_reg["Moneda_Norm"] != ""].copy()
            cazador_coins = set(valid["Moneda_Norm"].unique())
            for m, grp in valid.groupby("Moneda_Norm"):
                grp_s = grp.sort_values("Fecha_dt")
                stats[m] = {
                    "reps_cazador": int(len(grp_s)),
                    "veces_verde": int((grp_s["Cat_Norm"] == "VERDE").sum()),
                    "veces_amarilla": int((grp_s["Cat_Norm"] == "AMARILLA").sum()),
                    "veces_roja": int((grp_s["Cat_Norm"] == "ROJA").sum()),
                }
            return cazador_coins, stats, valid, True
        except Exception as exc:
            logger.warning("No se pudo leer Cazador externo (%s); se usa espejo interno del libro maestro.", exc)

    if master_xlsx and master_xlsx.exists():
        xls = pd.ExcelFile(master_xlsx)
        rows_synth: List[Dict[str, Any]] = []
        if "10B_ESPEJO_CAZADOR_TACTICO" in xls.sheet_names:
            df_10b = pd.read_excel(xls, sheet_name="10B_ESPEJO_CAZADOR_TACTICO", header=3)
            for _, r in df_10b.iterrows():
                m = normalize_coin(r.get("Moneda"))
                if not m:
                    continue
                v_cnt = int(safe_float(r.get("Veces_VERDE"), 0))
                a_cnt = int(safe_float(r.get("Veces_AMARILLA"), 0))
                r_cnt = int(safe_float(r.get("Veces_ROJA"), 0))
                reps = int(safe_float(r.get("Reps_Cazador"), v_cnt + a_cnt + r_cnt))
                stats[m] = {"reps_cazador": reps, "veces_verde": v_cnt, "veces_amarilla": a_cnt, "veces_roja": r_cnt}
                cat_dom = "ROJA" if r_cnt >= max(v_cnt, a_cnt) and r_cnt > 0 else ("AMARILLA" if a_cnt > v_cnt else "VERDE")
                max_sub_raw = r.get("Máx. Subida (%)", r.get("Max_Subida_Pct", 0.0))
                rows_synth.append({
                    "Moneda_Norm": m, "Cat_Norm": cat_dom,
                    "Fecha_dt": pd.to_datetime(r.get("Ultima_Fecha_Cazador"), errors="coerce"),
                    "Precio Inicial ($)": 0.0, "Var. 24h Detec. (%)": 0.0,
                    "Máx. Subida (%)": normalizar_max_subida_pct(max_sub_raw),
                })
        df_out = pd.DataFrame(rows_synth) if rows_synth else pd.DataFrame(columns=empty_cols)
        return set(stats.keys()), stats, df_out, False

    return set(), {}, pd.DataFrame(columns=empty_cols), False


# ==============================================================================
# ESLABON 3: ACTUALIZACION EN CADENA DE TODAS LAS HOJAS OPERATIVAS DEL EXCEL V13
# ==============================================================================
def _limpiar_rango_celdas(ws: openpyxl.worksheet.worksheet.Worksheet, r_start: int, r_end: int, c_max: int) -> None:
    empty_fill = PatternFill(fill_type=None)
    empty_border = Border()
    for r in range(r_start, r_end + 1):
        for c in range(1, c_max + 1):
            cell = ws.cell(r, c)
            cell.value = None
            cell.fill = empty_fill
            cell.border = empty_border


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
        r_out = start_row + idx
        for col_i, val in zip(cols_to_write, vals):
            ws.cell(r_out, col_i, val)
    end_clear = (bloque_b_row - 1) if bloque_b_row is not None else ws.max_row
    for r_clr in range(start_row + need, end_clear + 1):
        for col_i in cols_to_write:
            ws.cell(r_clr, col_i).value = None


def actualizar_dashboard_dinamico(wb: openpyxl.Workbook, fecha_corte: str, coins_5b_count: int) -> None:
    """Reescribe fórmulas COUNTA de B6:B15 y textos de A13/C6:C15 con rangos reales (sin hardcodes viejos)."""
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

    if "1_BASE_MAESTRA_480" in wb.sheetnames:
        l_bm = _last_non_empty_row("1_BASE_MAESTRA_480", 1, 5)
        ws0["B6"] = f"=COUNTA('1_BASE_MAESTRA_480'!A5:A{max(5, l_bm)})"
        ws0["C6"] = f"Pestaña 1_BASE_MAESTRA_480 ({max(0, l_bm - 4)} monedas auditadas)"

    if "2_HISTORIAL_DIARIO_OCT_DIC" in wb.sheetnames:
        l_h2 = _last_non_empty_row("2_HISTORIAL_DIARIO_OCT_DIC", 1, 5)
        ws0["B7"] = f"=COUNTA('2_HISTORIAL_DIARIO_OCT_DIC'!A5:A{max(5, l_h2)})"
        ws0["C7"] = f"Pestaña 2_HISTORIAL_DIARIO_OCT_DIC ({max(0, l_h2 - 4):,} eventos verificados)"

    if "3_VERDES_ANALISIS" in wb.sheetnames:
        l_v3 = _last_non_empty_row("3_VERDES_ANALISIS", 1, 14)
        ws0["B8"] = f"=COUNTA('3_VERDES_ANALISIS'!A14:A{max(14, l_v3)})"
        ws0["C8"] = f"Pestaña 3_VERDES_ANALISIS ({max(0, l_v3 - 13)} SPOT puras depuradas)"

    if "4_AMARILLAS_ANALISIS" in wb.sheetnames:
        l_a4 = _last_non_empty_row("4_AMARILLAS_ANALISIS", 1, 14, stop_prefix="3. BLOQUE B")
        ws0["B9"] = f"=COUNTA('4_AMARILLAS_ANALISIS'!A14:A{max(14, l_a4)})"
        ws0["C9"] = f"Pestaña 4_AMARILLAS_ANALISIS ({max(0, l_a4 - 13)} históricas)"

    if "5_ROJAS_Y_COMPRIMIDAS" in wb.sheetnames:
        l_r5 = _last_non_empty_row("5_ROJAS_Y_COMPRIMIDAS", 1, 15, stop_prefix="3. BLOQUE B")
        ws0["B10"] = f"=COUNTA('5_ROJAS_Y_COMPRIMIDAS'!A15:A{max(15, l_r5)})"
        ws0["C10"] = f"Pestaña 5_ROJAS_Y_COMPRIMIDAS ({max(0, l_r5 - 14)} históricas)"

    if coins_5b_count > 0:
        last_r6 = 6 + coins_5b_count - 1
        ws0["B11"] = f"=COUNTA('6_PREGATILLO_5M_CARRIL2'!A6:A{last_r6})"
        ws0["C11"] = f"Pestaña 6_PREGATILLO_5M_CARRIL2 ({coins_5b_count} sincronizadas con 5B)"
    else:
        ws0["B11"] = 0
        ws0["C11"] = "Pestaña 6_PREGATILLO_5M_CARRIL2 (0 activas)"

    if "7_AUTOPSIA_1_CORTE_345" in wb.sheetnames:
        l_a7 = _last_non_empty_row("7_AUTOPSIA_1_CORTE_345", 1, 6, stop_prefix="BLOQUE")
        ws0["B12"] = f"=COUNTA('7_AUTOPSIA_1_CORTE_345'!A6:A{max(6, l_a7)})"
        ws0["C12"] = f"Pestaña 7_AUTOPSIA_1_CORTE_345 ({max(0, l_a7 - 5)} monedas en corte)"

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

    if "10_CAZADOR_Y_EMBUDO" in wb.sheetnames:
        l_10 = _last_non_empty_row("10_CAZADOR_Y_EMBUDO", 1, 5)
        cnt_10 = max(0, l_10 - 4)
        ws0["B15"] = f"=COUNTA('10_CAZADOR_Y_EMBUDO'!A5:A{max(5, l_10)})"
        ws0["C15"] = f"Pestaña 10_CAZADOR_Y_EMBUDO ({cnt_10:,} registros hasta {fecha_corte})"


def actualizar_libro_en_vivo(
    wb: openpyxl.Workbook,
    caz_coins: set,
    caz_stats: Dict[str, Dict[str, Any]],
    df_reg: pd.DataFrame,
    tickers_24h: Dict[str, Dict[str, float]],
    json_ctx: Dict[str, Any],
    tech_map: Dict[str, Dict[str, Any]],
    btc_vivo: Optional[Dict[str, Any]] = None,
    ganadoras_path: Optional[Path] = None,
) -> Dict[str, int]:
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    ts_short = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    fecha_hoy = ahora_art().strftime("%Y-%m-%d")
    metrics = {
        "formulas_reparadas": 0, "ganadoras_2_add": 0,
        "agregadas_3": 0, "depuradas_3": 0,
        "agregadas_4a": 0, "agregadas_5a": 0, "rojas_depuradas": 0,
        "comprimidas_act": 0, "sl_tp_recalculados_5b": 0,
        "pregatillo_depuradas": 0, "pregatillo_act": 0,
        "seguimiento_rojas_5d": 0, "autopsia1_act": 0, "top10_act": 0,
    }

    metrics["formulas_reparadas"] = reparar_formulas_motor_patrones(wb)
    metrics["ganadoras_2_add"] = sincronizar_historial_ganadoras_2(wb, ganadoras_path)
    sync_345 = sincronizar_hojas_3_4_5_desde_cazador(wb, df_reg, depurar_verdes_sin_pase=DEPURAR_VERDES_SIN_PASE)
    metrics.update(sync_345)

    corte_rojas_fecha, rojas_hoy = obtener_rojas_ultimo_corte(df_reg, caz_coins)
    fecha_corte_5b = corte_rojas_fecha or fecha_hoy
    hist_max_win, _ = _cargar_mapa_ganadoras_historial(wb)

    rojas_activas_count = 0
    if "5_ROJAS_Y_COMPRIMIDAS" in wb.sheetnames:
        ws5 = wb["5_ROJAS_Y_COMPRIMIDAS"]
        hdr_row_b = next((r for r in range(15, ws5.max_row + 1) if str(ws5.cell(r, 1).value or "").strip().upper() == "MONEDA"), None)
        if hdr_row_b is not None:
            start_b = hdr_row_b + 1
            total_b = ws5.max_row - start_b + 1
            max_c5 = ws5.max_column
            kept_b: List[List[Any]] = []
            for r in range(start_b, ws5.max_row + 1):
                raw_m = ws5.cell(r, 1).value
                if raw_m is None or str(raw_m).strip() == "":
                    continue
                mon = normalize_coin(raw_m)
                if not mon or (caz_coins and mon not in caz_coins):
                    metrics["rojas_depuradas"] += 1
                    continue
                row_vals = [ws5.cell(r, c).value for c in range(1, max_c5 + 1)]
                row_vals[0] = mon
                if mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0:
                    p_act = tickers_24h[mon]["lastPrice"]
                    sl_v, tp1_v, _ = calcular_niveles_spot(p_act)
                    row_vals[4] = p_act
                    row_vals[5] = round(tickers_24h[mon]["priceChangePercent"], 2)
                    if len(row_vals) > 12:
                        row_vals[12] = sl_v
                    if len(row_vals) > 13:
                        row_vals[13] = tp1_v
                kept_b.append(row_vals)
            rojas_activas_count = len(kept_b)
            for idx, row_vals in enumerate(kept_b):
                for c, val in enumerate(row_vals, start=1):
                    ws5.cell(start_b + idx, c).value = val
            if total_b > rojas_activas_count:
                _limpiar_rango_celdas(ws5, start_b + rojas_activas_count, start_b + total_b - 1, max_c5)
                ws5.delete_rows(start_b + rojas_activas_count, total_b - rojas_activas_count)

    comprimidas_hoy_set: Set[str] = set()
    if "5B_COMPRIMIDAS_TRADER" in wb.sheetnames:
        ws5b = wb["5B_COMPRIMIDAS_TRADER"]
        end_5b = 4
        for r in range(5, ws5b.max_row + 1):
            raw_m = str(ws5b.cell(r, 2).value or "").strip().upper()
            if not raw_m or raw_m.startswith("2.") or raw_m == "MONEDA":
                break
            end_5b = r
        total_5b = (end_5b - 5 + 1) if end_5b >= 5 else 0
        max_c5b = max(21, ws5b.max_column)
        prev_by_coin_5b = {
            normalize_coin(ws5b.cell(r, 2).value): [ws5b.cell(r, c).value for c in range(1, max_c5b + 1)]
            for r in range(5, end_5b + 1) if normalize_coin(ws5b.cell(r, 2).value)
        }
        target_coins_5b = rojas_hoy if rojas_hoy else list(prev_by_coin_5b.keys())
        kept_5b: List[List[Any]] = []
        reg_coins_set = set(df_reg["Moneda_Norm"].unique()) if (df_reg is not None and not df_reg.empty and "Moneda_Norm" in df_reg.columns) else set()
        for mon in target_coins_5b:
            if not mon or (caz_coins and mon not in caz_coins):
                continue
            comprimidas_hoy_set.add(mon)
            row_vals = list(prev_by_coin_5b.get(mon, [None] * max_c5b))
            if len(row_vals) < max_c5b:
                row_vals.extend([None] * (max_c5b - len(row_vals)))
            st = caz_stats.get(mon, {})
            row_vals[1] = mon
            row_vals[2] = f"SÍ • CAZADOR ({st.get('veces_verde', 0)}V/{st.get('veces_amarilla', 0)}A/{st.get('veces_roja', 0)}R)"
            p_act = safe_float(row_vals[6], 0.0)
            if mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0:
                p_act = tickers_24h[mon]["lastPrice"]
                row_vals[6] = p_act
                metrics["comprimidas_act"] += 1
            t_info = tech_map.get(mon, {})
            if t_info.get("dato_5m_valido"):
                c5m = _calcular_campos_5m_unificados(t_info)
                if t_info.get("bb_1h") is not None:
                    row_vals[3] = t_info.get("bb_1h")
                row_vals[7] = c5m["checks_15m"]
                if t_info.get("libro_ordenes", {}).get("imbalance_bid_ask") is not None:
                    row_vals[8] = t_info.get("libro_ordenes", {}).get("imbalance_bid_ask")
                if t_info.get("alineacion_5m") and t_info.get("alineacion_5m") != "N/D":
                    row_vals[9] = t_info.get("alineacion_5m")
                row_vals[10] = c5m["emas_5m"]
                row_vals[11] = c5m["macd_5m"]
                if t_info.get("vol_5m_mult") is not None:
                    row_vals[12] = t_info.get("vol_5m_mult")
                row_vals[13] = c5m["rsi_5m"]
                row_vals[14] = f"ACTIVO ({fecha_corte_5b})"
            else:
                row_vals[14] = f"SIN DATO 5M ({fecha_corte_5b})"

            ind_comp, urg_pct = calcular_compresion_y_urgencia_5b(
                bb_1h=safe_float(row_vals[3], None),
                checks_15m=row_vals[7],
                vol_5m=safe_float(row_vals[12], None),
                alineacion_5m=row_vals[9],
            )
            row_vals[4] = ind_comp
            row_vals[5] = urg_pct

            if p_act > 0 and len(row_vals) >= 18:
                sl_v, tp1_v, tp2_v = calcular_niveles_spot(p_act)
                row_vals[15], row_vals[16], row_vals[17] = sl_v, tp1_v, tp2_v
                metrics["sl_tp_recalculados_5b"] += 1
            if mon in reg_coins_set:
                f1_dt = pd.to_datetime(df_reg.loc[df_reg["Moneda_Norm"] == mon, "Fecha_dt"], errors="coerce").min()
                if pd.notna(f1_dt):
                    row_vals[18] = f1_dt.strftime("%Y-%m-%d")
                    row_vals[19] = max(0, (ahora_art().date() - f1_dt.date()).days)
            if len(row_vals) >= 21:
                row_vals[20] = f"CORTE VIVO {fecha_corte_5b} • ROJA CAZADOR"
            kept_5b.append(row_vals)

        kept_5b.sort(key=lambda rv: (-safe_float(rv[5], 0.0), safe_float(rv[3], 999.0), str(rv[1] or "")))
        for idx, row_vals in enumerate(kept_5b, start=1):
            row_vals[0] = idx
            for c, val in enumerate(row_vals, start=1):
                ws5b.cell(4 + idx, c).value = val
        if total_5b > len(kept_5b):
            _limpiar_rango_celdas(ws5b, 5 + len(kept_5b), 5 + total_5b - 1, max_c5b)
            ws5b.delete_rows(5 + len(kept_5b), total_5b - len(kept_5b))
        ws5b["A2"].value = f"{len(kept_5b)} altcoins candidatas del corte vivo (HOY: {fecha_hoy} • Corte Cazador: {fecha_corte_5b} • {ts_short})"

    if "5D_SEGUIMIENTO_ROJAS_DIARIO" in wb.sheetnames and df_reg is not None and not df_reg.empty:
        ws5d = wb["5D_SEGUIMIENTO_ROJAS_DIARIO"]
        df_r_all = df_reg[df_reg["Cat_Norm"] == "ROJA"].copy()
        if caz_coins:
            df_r_all = df_r_all[df_r_all["Moneda_Norm"].isin(caz_coins)]
        if not df_r_all.empty:
            df_r_all["Fecha_dt"] = pd.to_datetime(df_r_all["Fecha_dt"], errors="coerce")
            df_r_all["Fecha_S"] = df_r_all["Fecha_dt"].dt.strftime("%Y-%m-%d").fillna(fecha_hoy)
            df_r_all["Precio_Det"] = pd.to_numeric(df_r_all["Precio Inicial ($)"], errors="coerce").fillna(0.0) if "Precio Inicial ($)" in df_r_all.columns else 0.0
            df_r_all["Max_Sub_Pct"] = df_r_all["Máx. Subida (%)"].apply(normalizar_max_subida_pct).fillna(0.0) if "Máx. Subida (%)" in df_r_all.columns else 0.0
            roja_counts = df_r_all["Moneda_Norm"].value_counts().to_dict()
            max_by_coin = df_r_all.groupby("Moneda_Norm")["Max_Sub_Pct"].max().to_dict()
            df_r_all = (
                df_r_all.sort_values(["Fecha_dt", "Max_Sub_Pct", "Moneda_Norm"], ascending=[False, False, True])
                .drop_duplicates(subset=["Fecha_S", "Moneda_Norm"], keep="first")
            )
            old_rows_5d = max(0, ws5d.max_row - 4)
            row_idx = 5
            for _, rr in df_r_all.iterrows():
                mon = normalize_coin(rr["Moneda_Norm"])
                if not mon:
                    continue
                f_str = str(rr["Fecha_S"])[:10]
                sub_pct = round(safe_float(rr["Max_Sub_Pct"], 0.0), 2)
                max_hist = round(max(safe_float(max_by_coin.get(mon, sub_pct), 0.0), safe_float(hist_max_win.get(mon, 0.0), 0.0)), 2)
                en_pre = (mon in comprimidas_hoy_set and f_str == fecha_corte_5b)
                ws5d.cell(row_idx, 1, f_str)
                ws5d.cell(row_idx, 2, mon)
                ws5d.cell(row_idx, 3, int(roja_counts.get(mon, 1)))
                ws5d.cell(row_idx, 4, round(safe_float(rr["Precio_Det"], 0.0), 8))
                ws5d.cell(row_idx, 5, sub_pct)
                ws5d.cell(row_idx, 6, "GANADORA (>= +8%)" if sub_pct >= WIN_THRESHOLD_PCT else ("GANADORA EN OTRA FECHA (>= +8%)" if max_hist >= WIN_THRESHOLD_PCT else "SIN CONVERSIÓN / FALSO ROJO"))
                ws5d.cell(row_idx, 7, "ROJA CON IMPULSO / GANADORA" if max_hist >= WIN_THRESHOLD_PCT else "FALSO ROJO / SIN IMPULSO")
                ws5d.cell(row_idx, 8, "SÍ — EN PRE-GATILLO 5M" if en_pre else "NO EN CORTE VIVO 5M")
                ws5d.cell(row_idx, 9, f"LISTA/EN PRE-GATILLO 5M ({fecha_hoy})" if en_pre else "HISTÓRICO ROJA (SIN PASE ACTIVO A 5M)")
                row_idx += 1
            total_5d = row_idx - 5
            if old_rows_5d > total_5d:
                ws5d.delete_rows(row_idx, old_rows_5d - total_5d)
            max_f5d = str(df_r_all["Fecha_S"].max())[:10]
            ws5d["A1"] = f"SEGUIMIENTO DIARIO COMPLETO DE MONEDAS ROJAS ({total_5d} EVENTOS • CORTE HOY {max_f5d} • CONVERSIÓN A GANADORA Y FALSO ROJO)"
            ws5d["A2"] = f"Actualizado: {ts_art} • Responde qué pasó cada día con cada moneda Roja (100% depurado contra Cazador V6)."
            metrics["seguimiento_rojas_5d"] = total_5d

    if "7_AUTOPSIA_1_CORTE_345" in wb.sheetnames:
        ws7 = wb["7_AUTOPSIA_1_CORTE_345"]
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
        js_cnt = len(json_ctx.get("archivos_json", []))
        btc_tag = f" • BTC: ${float(btc_vivo['btc_precio_vivo']):,.0f} ({btc_vivo.get('btc_status')})" if (btc_vivo and btc_vivo.get("btc_precio_vivo")) else ""
        ws0["A2"] = f"Motor {BOT_NAME} • Vivo: {ts_art}{btc_tag} • JSONs: {js_cnt} • Cazador: {len(caz_coins)}"
        if "2026-" in str(ws0["A18"].value or ""):
            ws0["A18"] = f"3. TOP 10 OPERATIVO EN VIVO (PRECIOS VIVOS: {ts_short})"
        for r in range(20, 30):
            mon = normalize_coin(ws0.cell(r, 2).value)
            if mon and mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0:
                p_act = tickers_24h[mon]["lastPrice"]
                sl_v, tp1_v, _ = calcular_niveles_spot(p_act)
                ws0.cell(r, 9, p_act)
                ws0.cell(r, 10, sl_v)
                ws0.cell(r, 11, tp1_v)
                ws0.cell(r, 12, round(tickers_24h[mon]["priceChangePercent"] / 100.0, 4))
                metrics["top10_act"] += 1

    return metrics


def _leer_extremos_previos_15(wb: openpyxl.Workbook) -> Dict[Tuple[str, str], Tuple[Optional[float], Optional[float]]]:
    extremos: Dict[Tuple[str, str], Tuple[Optional[float], Optional[float]]] = {}
    sheet_name = "15_COMPRIMIDAS_SEG_CONTINUO"
    if sheet_name not in wb.sheetnames:
        return extremos
    ws = wb[sheet_name]
    current_date = ""
    date_re = re.compile(r"\[(\d{4}-\d{2}-\d{2})\]")
    for r in range(1, ws.max_row + 1):
        c1 = str(ws.cell(r, 1).value or "").strip()
        m_dt = date_re.search(c1)
        if m_dt:
            current_date = m_dt.group(1)
            continue
        if current_date and c1.isdigit():
            mon = normalize_coin(ws.cell(r, 2).value)
            if not mon:
                continue
            cell_max = ws.cell(r, 8)
            cell_min = ws.cell(r, 9)
            es_ratio_max = "%" in str(cell_max.number_format or "")
            es_ratio_min = "%" in str(cell_min.number_format or "")
            p_max = normalizar_max_subida_pct(cell_max.value, es_ratio=es_ratio_max) if cell_max.value not in (None, "-") else None
            p_min = normalizar_max_subida_pct(cell_min.value, es_ratio=es_ratio_min) if cell_min.value not in (None, "-") else None
            extremos[(current_date, mon)] = (p_max, p_min)
    return extremos


def _respaldar_comentarios_15(ws: openpyxl.worksheet.worksheet.Worksheet) -> Tuple[Dict[Tuple[str, str, int], Comment], Dict[Tuple[int, int], Comment]]:
    by_key: Dict[Tuple[str, str, int], Comment] = {}
    by_coord: Dict[Tuple[int, int], Comment] = {}
    current_date = ""
    date_re = re.compile(r"\[(\d{4}-\d{2}-\d{2})\]")
    for r in range(1, ws.max_row + 1):
        c1 = str(ws.cell(r, 1).value or "").strip()
        m_dt = date_re.search(c1)
        if m_dt:
            current_date = m_dt.group(1)
        mon = normalize_coin(ws.cell(r, 2).value) if (current_date and c1.isdigit()) else ""
        for c in range(1, ws.max_column + 1):
            cmt = ws.cell(r, c).comment
            if cmt is not None:
                cmt_copy = copy(cmt)
                if current_date and mon:
                    by_key[(current_date, mon, c)] = cmt_copy
                else:
                    by_coord[(r, c)] = cmt_copy
    return by_key, by_coord


def actualizar_seguimiento_continuo_15(
    wb: openpyxl.Workbook,
    caz_coins: set,
    df_reg: pd.DataFrame,
    tickers_24h: Dict[str, Dict[str, float]],
    tech_map: Dict[str, Dict[str, Any]],
) -> int:
    sheet_name = "15_COMPRIMIDAS_SEG_CONTINUO"
    if df_reg is None or df_reg.empty or "Cat_Norm" not in df_reg.columns:
        return 0
    extremos_prev = _leer_extremos_previos_15(wb)
    df = df_reg[df_reg["Cat_Norm"] == "ROJA"].copy()
    if caz_coins:
        df = df[df["Moneda_Norm"].isin(caz_coins)]
    df["Fecha_dt"] = pd.to_datetime(df["Fecha_dt"], errors="coerce")
    df = df[df["Fecha_dt"] >= pd.Timestamp("2026-10-01")].copy()
    if df.empty:
        return 0

    df["Fecha_S"] = df["Fecha_dt"].dt.strftime("%Y-%m-%d")
    df["Precio_Ini"] = pd.to_numeric(df["Precio Inicial ($)"], errors="coerce").fillna(0.0) if "Precio Inicial ($)" in df.columns else 0.0
    df["Max_Sub_Pct"] = df["Máx. Subida (%)"].apply(normalizar_max_subida_pct).fillna(0.0) if "Máx. Subida (%)" in df.columns else 0.0
    res_col = next((c for c in df.columns if "result" in str(c).lower() or "top" in str(c).lower() or "clasif" in str(c).lower()), None)
    df_day = df.sort_values(["Fecha_S", "Max_Sub_Pct", "Moneda_Norm"], ascending=[False, False, True]).drop_duplicates(subset=["Fecha_S", "Moneda_Norm"], keep="first").copy()

    hoy_dt = ahora_art().date()
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    cmts_by_key: Dict[Tuple[str, str, int], Comment] = {}
    cmts_by_coord: Dict[Tuple[int, int], Comment] = {}
    num_cols = 12

    if sheet_name in wb.sheetnames:
        ws = wb[sheet_name]
        cmts_by_key, cmts_by_coord = _respaldar_comentarios_15(ws)
        prev_max_r, prev_max_c = ws.max_row, max(num_cols, ws.max_column)
        for rng in list(ws.merged_cells.ranges):
            ws.unmerge_cells(str(rng))
        _limpiar_rango_celdas(ws, 1, prev_max_r, prev_max_c)
    else:
        ws = wb.create_sheet(title=sheet_name)

    ws.views.sheetView[0].showGridLines = True
    fill_title = PatternFill("solid", fgColor="FF7F1D1D")
    fill_sub = PatternFill("solid", fgColor="FFF1F5F9")
    fill_week = PatternFill("solid", fgColor="FFE2E8F0")
    fill_day = PatternFill("solid", fgColor="FFDBEAFE")
    fill_hdr_fijo = PatternFill("solid", fgColor="FF1E293B")
    fill_hdr_vivo = PatternFill("solid", fgColor="FF0F766E")
    fill_top10 = PatternFill("solid", fgColor="FFDCFCE7")
    fill_white = PatternFill("solid", fgColor="FFFFFFFF")

    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
    ws.cell(1, 1, "SEGUIMIENTO CONTINUO DE MONEDAS COMPRIMIDAS / ROJAS POR DÍA • OCT–DIC 2026 (A:E FIJO | F:L VIVO)").font = Font(name="Calibri", size=12, bold=True, color="FFFFFFFF")
    for col in range(1, num_cols + 1):
        ws.cell(1, col).fill = fill_title

    total_dias = df_day["Fecha_S"].nunique()
    unicas_tickers = df_day["Moneda_Norm"].nunique()
    ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=num_cols)
    ws.cell(
        2,
        1,
        f"Únicas: {unicas_tickers} | Eventos: {len(df_day)} | Días: {total_dias} ({df_day['Fecha_S'].min()} a {df_day['Fecha_S'].max()}) | Actualizado: {ts_art}",
    ).font = Font(name="Calibri", size=9, italic=True, color="FF334155")
    for col in range(1, num_cols + 1):
        ws.cell(2, col).fill = fill_sub

    df_day["ISO_Year"] = df_day["Fecha_dt"].dt.isocalendar().year.astype(int)
    df_day["ISO_Week"] = df_day["Fecha_dt"].dt.isocalendar().week.astype(int)
    df_day["Week_Key"] = df_day["ISO_Year"].astype(str) + "-W" + df_day["ISO_Week"].astype(str).str.zfill(2)

    headers = ["N°", "NOMBRE", "Base 0%", "% Subida", "Result.", "Actual ($)", "% Hoy", "% Máx.", "% Mín.", "BB 1H %", "Días", "Estado Vivo"]
    row_cur = 4
    total_rows_written = 0

    for week_key in sorted(df_day["Week_Key"].unique(), reverse=True):
        df_w = df_day[df_day["Week_Key"] == week_key]
        ws.merge_cells(start_row=row_cur, start_column=1, end_row=row_cur, end_column=num_cols)
        ws.cell(row_cur, 1, f"SEMANA {week_key} ({len(df_w)} monedas)").font = Font(name="Calibri", size=10, bold=True, color="FF0F172A")
        for col in range(1, num_cols + 1):
            ws.cell(row_cur, col).fill = fill_week
        row_cur += 1

        for fecha_s in sorted(df_w["Fecha_S"].unique(), reverse=True):
            df_d = df_w[df_w["Fecha_S"] == fecha_s].sort_values(["Max_Sub_Pct", "Moneda_Norm"], ascending=[False, True])
            dt_obj = datetime.strptime(fecha_s, "%Y-%m-%d")
            dias_trans = max(1, (hoy_dt - dt_obj.date()).days + 1)
            ws.merge_cells(start_row=row_cur, start_column=1, end_row=row_cur, end_column=num_cols)
            ws.cell(row_cur, 1, f"{_fmt_dia_es(dt_obj)} ({len(df_d)}) [{fecha_s}]").font = Font(name="Calibri", size=10, bold=True, color="FF1E3A8A")
            for col in range(1, num_cols + 1):
                ws.cell(row_cur, col).fill = fill_day
            row_cur += 1

            for col_i, h_txt in enumerate(headers, start=1):
                hc = ws.cell(row_cur, col_i, h_txt)
                hc.font = Font(name="Calibri", size=10, bold=True, color="FFFFFFFF")
                hc.fill = fill_hdr_fijo if col_i <= 5 else fill_hdr_vivo
            row_cur += 1

            for idx_pos, (_, rr) in enumerate(df_d.iterrows(), start=1):
                mon = normalize_coin(rr["Moneda_Norm"])
                if not mon:
                    continue
                base_p = safe_float(rr["Precio_Ini"], 0.0)
                sub_hist_pct = round(safe_float(rr["Max_Sub_Pct"], 0.0), 1)
                raw_res = str(rr[res_col]).strip().upper() if (res_col and pd.notna(rr.get(res_col))) else ""
                res_lbl = "TOP 10" if ("TOP 10" in raw_res or "TOP10" in raw_res) else ("GANADORA" if ("GANADORA" in raw_res or sub_hist_pct >= 8.0) else "NO")
                tk = tickers_24h.get(mon, {})
                p_vivo = safe_float(tk.get("lastPrice"), 0.0)
                pct_hoy = ((p_vivo - base_p) / base_p * 100.0) if (base_p > 0 and p_vivo > 0) else None
                prev_max, prev_min = extremos_prev.get((fecha_s, mon), (None, None))
                cand_max = [x for x in (sub_hist_pct, prev_max, pct_hoy) if x is not None]
                pct_max_vivo = round(max(cand_max), 1) if cand_max else sub_hist_pct
                cand_min = [x for x in (prev_min, pct_hoy) if x is not None]
                pct_min_vivo = round(min(cand_min), 1) if cand_min else None
                tm = tech_map.get(mon, {})
                bb_1h_v = tm.get("bb_1h") if tm.get("dato_5m_valido") else None
                estado_vivo = "TP1 HIT (+15.5%)" if pct_max_vivo >= 15.5 else ("GANADORA (>=+8%)" if pct_max_vivo >= 8.0 else ("SL TOCADO (-3.5%)" if (pct_hoy is not None and pct_hoy <= -3.5) else ("EN SEGUIMIENTO" if p_vivo > 0 else "SIN DATO VIVO")))

                row_vals = [
                    idx_pos, mon, base_p, round(sub_hist_pct / 100.0, 4), res_lbl,
                    p_vivo if p_vivo > 0 else "-", round(pct_hoy / 100.0, 4) if pct_hoy is not None else "-",
                    round(pct_max_vivo / 100.0, 4), round(pct_min_vivo / 100.0, 4) if pct_min_vivo is not None else "-",
                    round(safe_float(bb_1h_v, 0.0), 1) if bb_1h_v is not None else "-", dias_trans, estado_vivo,
                ]
                for col_i, val in enumerate(row_vals, start=1):
                    cell = ws.cell(row_cur, col_i, val)
                    cell.fill = fill_top10 if (res_lbl in ("TOP 10", "GANADORA") and col_i <= 5) else fill_white
                    if col_i in (3, 6) and isinstance(val, (int, float)):
                        cell.number_format = "0.000000" if val < 1.0 else "0.0000"
                    elif col_i in (4, 7, 8, 9) and isinstance(val, (int, float)):
                        cell.number_format = "0.0%"
                    cmt = cmts_by_key.get((fecha_s, mon, col_i))
                    if cmt is not None:
                        cell.comment = cmt
                row_cur += 1
                total_rows_written += 1
            row_cur += 1

    for (r_c, c_c), cmt_obj in cmts_by_coord.items():
        if ws.cell(r_c, c_c).comment is None:
            ws.cell(r_c, c_c).comment = cmt_obj
    ws.freeze_panes = "A3"
    return total_rows_written


def sincronizar_y_ordenar_todo_v54(
    wb: openpyxl.Workbook,
    caz_coins: set,
    caz_stats: Dict[str, Dict[str, Any]],
    df_reg: pd.DataFrame,
    tickers_24h: Dict[str, Dict[str, float]],
    tech_map: Dict[str, Dict[str, Any]],
    has_external_cazador: bool = False,
    ganadoras_path: Optional[Path] = None,
) -> Dict[str, int]:
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    ts_short = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    fecha_hoy = ahora_art().strftime("%Y-%m-%d")
    out = {
        "pregatillo_sync_5b": 0, "c5_total": 0, "e5_total": 0,
        "autopsia1_ordenadas": 0, "autopsia2_hoy": 0, "autopsia3_hoy": 0,
        "embudo10_total": 0, "espejo10b_total": 0, "seg_continuo_15": 0,
    }
    if df_reg is None or df_reg.empty:
        return out

    df = df_reg.copy()
    if "Moneda_Norm" not in df.columns:
        df["Moneda_Norm"] = df["Moneda"].apply(normalize_coin)
    df = df[df["Moneda_Norm"] != ""]
    if caz_coins:
        df = df[df["Moneda_Norm"].isin(caz_coins)]
    if df.empty:
        return out

    df["Cat_Norm"] = df["Cat_Norm"].astype(str).str.strip().str.upper()
    df["Fecha_dt"] = pd.to_datetime(df["Fecha_dt"], errors="coerce")
    df["Fecha_S"] = df["Fecha_dt"].dt.strftime("%Y-%m-%d").fillna(fecha_hoy)
    df["Precio_Ini"] = pd.to_numeric(df["Precio Inicial ($)"], errors="coerce").fillna(0.0) if "Precio Inicial ($)" in df.columns else 0.0
    df["Max_Sub_Pct"] = df["Máx. Subida (%)"].apply(normalizar_max_subida_pct).fillna(0.0) if "Máx. Subida (%)" in df.columns else 0.0
    df_valid_dt = df[df["Fecha_dt"].notna()]
    fecha_corte = df_valid_dt["Fecha_dt"].max().strftime("%Y-%m-%d") if not df_valid_dt.empty else fecha_hoy
    hist_max_win, hist_first_win = _cargar_mapa_ganadoras_historial(wb)

    # 1) 6_PREGATILLO_5M_CARRIL2 sincronizado 1:1 con 5B_COMPRIMIDAS_TRADER (limpia si queda vacío)
    coins_5b: List[str] = []
    fallback_5b: Dict[str, Dict[str, Any]] = {}
    if "5B_COMPRIMIDAS_TRADER" in wb.sheetnames:
        ws5b = wb["5B_COMPRIMIDAS_TRADER"]
        for r in range(5, ws5b.max_row + 1):
            raw_m = str(ws5b.cell(r, 2).value or "").strip().upper()
            if not raw_m or raw_m.startswith("2.") or raw_m == "MONEDA":
                break
            mc = normalize_coin(raw_m)
            if mc and mc not in coins_5b:
                coins_5b.append(mc)
                fallback_5b[mc] = {
                    "bb_1h": ws5b.cell(r, 4).value,
                    "precio": safe_float(ws5b.cell(r, 7).value, 0.0),
                    "checks_15m": ws5b.cell(r, 8).value,
                    "ob_ratio": ws5b.cell(r, 9).value,
                    "alineacion_5m": ws5b.cell(r, 10).value,
                    "emas_5m": ws5b.cell(r, 11).value,
                    "macd_5m": ws5b.cell(r, 12).value,
                    "vol_5m": ws5b.cell(r, 13).value,
                    "rsi_5m": ws5b.cell(r, 14).value,
                }

    if "6_PREGATILLO_5M_CARRIL2" in wb.sheetnames:
        ws6 = wb["6_PREGATILLO_5M_CARRIL2"]
        end_b1 = 5
        for r in range(6, ws6.max_row + 1):
            c1 = str(ws6.cell(r, 1).value or "").strip().upper()
            if not c1 or c1.startswith("2.") or c1 == "RANK":
                break
            end_b1 = r
        old_b1_cnt = max(0, end_b1 - 5)

        if not coins_5b:
            if old_b1_cnt > 0:
                _limpiar_rango_celdas(ws6, 6, 6 + old_b1_cnt - 1, max(14, ws6.max_column))
                ws6.delete_rows(6, old_b1_cnt)
            ws6.cell(4, 1, f"1. ROJAS COMPRIMIDAS ACTIVAS EN PRE-GATILLO 5M (CORTE VIVO {ts_short} • 0 MONEDAS • SYNC 5B)")
            out["pregatillo_sync_5b"] = 0
        else:
            if len(coins_5b) > old_b1_cnt:
                ws6.insert_rows(6 + old_b1_cnt, amount=len(coins_5b) - old_b1_cnt)
            elif old_b1_cnt > len(coins_5b):
                _limpiar_rango_celdas(ws6, 6 + len(coins_5b), 6 + old_b1_cnt - 1, max(14, ws6.max_column))
                ws6.delete_rows(6 + len(coins_5b), old_b1_cnt - len(coins_5b))

            coin_to_row_6: Dict[str, int] = {}
            for i, mon in enumerate(coins_5b):
                rr = 6 + i
                coin_to_row_6[mon] = rr
                t_info = tech_map.get(mon, {})
                fb = fallback_5b.get(mon, {})
                tiene_vivo = bool(t_info.get("dato_5m_valido"))
                c5m = _calcular_campos_5m_unificados(t_info)

                p_act = (
                    tickers_24h[mon]["lastPrice"]
                    if (mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0)
                    else (safe_float(t_info.get("precio"), 0.0) or safe_float(fb.get("precio"), 0.0))
                )
                ob_r = t_info.get("libro_ordenes", {}).get("imbalance_bid_ask") if tiene_vivo else fb.get("ob_ratio")
                bb_w = t_info.get("bb_1h") if tiene_vivo else fb.get("bb_1h")
                al_5m = t_info.get("alineacion_5m", "N/D") if tiene_vivo else (fb.get("alineacion_5m") or "N/D")
                checks_15m = c5m["checks_15m"] if tiene_vivo else (fb.get("checks_15m") or "0/4")
                emas_5m = c5m["emas_5m"] if tiene_vivo else (fb.get("emas_5m") or "SIN DATO 5M")
                macd_5m = c5m["macd_5m"] if tiene_vivo else (fb.get("macd_5m") or "NEUTRO / BAJISTA")
                vol_5m = t_info.get("vol_5m_mult") if tiene_vivo else fb.get("vol_5m")
                rsi_5m = c5m["rsi_5m"] if tiene_vivo else fb.get("rsi_5m")
                tk_b = (
                    t_info.get("taker_buy_5m_real_pct")
                    if t_info.get("taker_buy_5m_real_pct") is not None
                    else t_info.get("taker_buy_pct")
                ) if tiene_vivo else None
                estado_5m = _calcular_estado_pregatillo_5m(tiene_vivo, al_5m, emas_5m, macd_5m, vol_5m)
                sl_v, tp1_v, _ = calcular_niveles_spot(p_act) if p_act > 0 else (0.0, 0.0, 0.0)

                ws6.cell(rr, 1, mon)
                ws6.cell(rr, 2, p_act)
                ws6.cell(rr, 3, checks_15m)
                ws6.cell(rr, 4, ob_r if ob_r not in (None, "") else "-")
                ws6.cell(rr, 5, bb_w if bb_w not in (None, "") else "-")
                ws6.cell(rr, 6, al_5m)
                ws6.cell(rr, 7, emas_5m)
                ws6.cell(rr, 8, macd_5m)
                ws6.cell(rr, 9, vol_5m if vol_5m not in (None, "") else "-")
                ws6.cell(rr, 10, tk_b if tk_b is not None else "-")
                ws6.cell(rr, 11, rsi_5m if rsi_5m not in (None, "") else "-")
                ws6.cell(rr, 12, estado_5m)
                if ws6.max_column >= 14:
                    ws6.cell(rr, 13, sl_v)
                    ws6.cell(rr, 14, tp1_v)
            ws6.cell(4, 1, f"1. ROJAS COMPRIMIDAS ACTIVAS EN PRE-GATILLO 5M (CORTE VIVO {ts_short} • {len(coins_5b)} MONEDAS • SYNC 5B)")
            out["pregatillo_sync_5b"] = len(coins_5b)

            if "5B_COMPRIMIDAS_TRADER" in wb.sheetnames:
                ws5b = wb["5B_COMPRIMIDAS_TRADER"]
                for r in range(5, ws5b.max_row + 1):
                    raw_m = str(ws5b.cell(r, 2).value or "").strip().upper()
                    if not raw_m or raw_m.startswith("2.") or raw_m == "MONEDA":
                        break
                    mc = normalize_coin(raw_m)
                    if mc in coin_to_row_6:
                        ws5b.cell(r, 21, f"6_PREGATILLO_5M_CARRIL2 (Fila {coin_to_row_6[mc]})")

    # 2) 5C_VERDE_A_ROJA alineada 1:1 con encabezados F4:L4
    if "5C_VERDE_A_ROJA" in wb.sheetnames:
        ws5c = wb["5C_VERDE_A_ROJA"]
        old_5c_cnt = max(0, ws5c.max_row - 4)
        rows_5c: List[List[Any]] = []
        for mon, grp in df.groupby("Moneda_Norm"):
            sub = grp.sort_values("Fecha_dt")
            cats = set(sub["Cat_Norm"].tolist())
            if "ROJA" not in cats:
                continue
            f_v = sub[sub["Cat_Norm"] == "VERDE"]["Fecha_S"].min() if "VERDE" in cats else ""
            f_a = sub[sub["Cat_Norm"] == "AMARILLA"]["Fecha_S"].min() if "AMARILLA" in cats else ""
            roja_rows = sub[sub["Cat_Norm"] == "ROJA"].drop_duplicates(subset=["Fecha_S"], keep="first")
            if not f_v and "AMARILLA" not in cats:
                continue
            for _, rr in roja_rows.iterrows():
                f_r = str(rr["Fecha_S"])[:10]
                if f_v and f_v > f_r:
                    continue
                paso_ama = bool(f_a and (not f_v or f_v <= f_a) and f_a <= f_r)
                ruta = "VERDE -> AMARILLA -> ROJA" if paso_ama else "VERDE -> ROJA DIRECTA"
                f_ref_ini = f_v if f_v else f_a
                try:
                    dias_trans = max(0, (datetime.strptime(f_r, "%Y-%m-%d") - datetime.strptime(f_ref_ini, "%Y-%m-%d")).days) if f_ref_ini else 0
                except Exception:
                    dias_trans = 0
                p_ini = safe_float(rr["Precio_Ini"], 0.0)
                sub_pct = round(max(safe_float(rr["Max_Sub_Pct"], 0.0), safe_float(hist_max_win.get(mon, 0.0), 0.0)), 2)
                p_vivo = tickers_24h[mon]["lastPrice"] if (mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0) else 0.0
                ret_actual_pct = round(((p_vivo - p_ini) / p_ini) * 100.0, 2) if (p_ini > 0 and p_vivo > 0) else sub_pct
                rows_5c.append([
                    0,                                           # A: N°
                    mon,                                         # B: Moneda
                    f_r,                                         # C: Fecha_Referencia
                    ruta,                                        # D: Tipo_Recorrido_V_a_R
                    "SI" if paso_ama else "NO",                  # E: Paso_Por_Amarilla
                    sub_pct,                                     # F: Retorno_Max_Pct
                    ret_actual_pct,                              # G: Retorno_Actual_Pct
                    "SI" if sub_pct >= WIN_THRESHOLD_PCT else "NO",  # H: Win_8Pct
                    "SI" if sub_pct >= 15.5 else "NO",           # I: Win_15_5Pct
                    f_ref_ini or f_r,                            # J: 1ra_Fecha_Radar
                    dias_trans,                                  # K: Cantidad_de_Dias
                    f"SYNC CAZADOR V6 ({fecha_corte})",          # L: Detalle_Autopsia_Del_Dia
                ])
        rows_5c.sort(key=lambda x: (_fmt_fecha_10(x[2]), safe_float(x[5], 0.0), str(x[1] or "")), reverse=True)
        for idx, vals in enumerate(rows_5c):
            vals[0] = idx + 1
            for c, v in enumerate(vals, start=1):
                ws5c.cell(5 + idx, c, v)
        if old_5c_cnt > len(rows_5c):
            ws5c.delete_rows(5 + len(rows_5c), old_5c_cnt - len(rows_5c))
        ws5c["A1"] = f"TRANSICIÓN VERDE -> ROJA (DIRECTA Y CON ROTACIÓN • {len(rows_5c)} REGISTROS • CORTE {fecha_corte})"
        ws5c["A2"] = f"Ordenada por fecha descendente. Actualizado: {ts_art}"
        out["c5_total"] = len(rows_5c)

    # 3) 5E_TESOROS_CICLO_COMPLETO con A1 dinámico y sin filas fantasma
    if "5E_TESOROS_CICLO_COMPLETO" in wb.sheetnames:
        ws5e = wb["5E_TESOROS_CICLO_COMPLETO"]
        prev_5e = {
            normalize_coin(ws5e.cell(r, 1).value): [ws5e.cell(r, c).value for c in range(1, max(10, ws5e.max_column) + 1)]
            for r in range(5, ws5e.max_row + 1)
            if normalize_coin(ws5e.cell(r, 1).value)
        }
        max_c5e = max(10, ws5e.max_column)
        old_max_r_5e = ws5e.max_row
        rows_5e: List[List[Any]] = []
        for mon, grp in df[df["Cat_Norm"] == "ROJA"].groupby("Moneda_Norm"):
            sub = grp.sort_values("Fecha_dt")
            f_1ra_r = str(sub["Fecha_S"].iloc[0])[:10]
            max_sub = max(round(safe_float(sub["Max_Sub_Pct"].max(), 0.0), 2), safe_float(hist_max_win.get(mon, 0.0), 0.0))
            wins = sub[sub["Max_Sub_Pct"] >= WIN_THRESHOLD_PCT]
            win_date = str(wins["Fecha_S"].iloc[0])[:10] if not wins.empty else hist_first_win.get(mon, "")
            base = list(prev_5e.get(mon, [None] * max_c5e))
            if len(base) < max_c5e:
                base.extend([None] * (max_c5e - len(base)))
            base[0], base[1], base[2] = mon, f_1ra_r, int(len(sub))
            base[3] = win_date if win_date else "PENDIENTE / SIN WIN >=+8%"
            base[5] = max(safe_float(base[5], 0.0), round(max_sub, 2))
            base[9] = f"FASE INVESTIGACIÓN POST-WIN ({fecha_corte})" if win_date else f"SEGUIMIENTO DIARIO ACTIVO ({fecha_corte})"
            rows_5e.append(base)
        rows_5e.sort(key=lambda x: (_fmt_fecha_10(x[1]), safe_float(x[2], 0.0)), reverse=True)
        for idx, vals in enumerate(rows_5e):
            for c, v in enumerate(vals, start=1):
                ws5e.cell(5 + idx, c, v)
        target_end_5e = 4 + len(rows_5e)
        if old_max_r_5e > target_end_5e:
            ws5e.delete_rows(target_end_5e + 1, old_max_r_5e - target_end_5e)
        ws5e["A1"] = f"TESOROS ROJOS • SEGUIMIENTO CONTINUO HASTA GANADORA Y POST-WIN ({len(rows_5e)} MONEDAS • CORTE {fecha_corte})"
        out["e5_total"] = len(rows_5e)

    # 4) 7_AUTOPSIA_1_CORTE_345 ordenada por fecha desc
    if "7_AUTOPSIA_1_CORTE_345" in wb.sheetnames:
        ws7 = wb["7_AUTOPSIA_1_CORTE_345"]
        end_7a = next((r - 1 for r in range(6, ws7.max_row + 1) if not str(ws7.cell(r, 1).value or "").strip() or str(ws7.cell(r, 1).value or "").strip().upper().startswith("BLOQUE")), ws7.max_row)
        if end_7a >= 6:
            rows_7a = [[ws7.cell(r, c).value for c in range(1, ws7.max_column + 1)] for r in range(6, end_7a + 1)]
            rows_7a.sort(key=lambda x: _fmt_fecha_10(x[2]), reverse=True)
            for idx, vals in enumerate(rows_7a):
                for c, v in enumerate(vals, start=1):
                    ws7.cell(6 + idx, c, v)
            out["autopsia1_ordenadas"] = len(rows_7a)

    # 5) 8_AUTOPSIA_2_GANADORAS_HOY y 9_AUTOPSIA_3_FORENSE_24H (AUTOPSIA_VIVA_GANADORAS primero; fallback Cazador V6)
    cnt_av, _fecha_av = sincronizar_autopsia_viva_8_y_9(wb, ganadoras_path, tickers_24h)
    if cnt_av > 0:
        out["autopsia2_hoy"] = cnt_av
        out["autopsia3_hoy"] = cnt_av
    else:
        df_win_corte = df[(df["Fecha_S"] == fecha_corte) & (df["Max_Sub_Pct"] >= 8.0)].sort_values("Max_Sub_Pct", ascending=False).drop_duplicates(subset=["Moneda_Norm"], keep="first")
        if "8_AUTOPSIA_2_GANADORAS_HOY" in wb.sheetnames and not df_win_corte.empty:
            ws8 = wb["8_AUTOPSIA_2_GANADORAS_HOY"]
            rows_8 = []
            for _, rr in df_win_corte.iterrows():
                mon = rr["Moneda_Norm"]
                p_ini = safe_float(rr["Precio_Ini"], 0.0)
                p_act = tickers_24h[mon]["lastPrice"] if (mon in tickers_24h and tickers_24h[mon]["lastPrice"] > 0) else p_ini
                pct_vivo = round(((p_act - p_ini) / p_ini) * 100.0, 2) if p_ini > 0 else 0.0
                rows_8.append([fecha_corte, mon, p_ini, p_act, pct_vivo, "CAZADOR_V6_FALLBACK", round(safe_float(rr["Max_Sub_Pct"], 0.0), 2)])
            _escribir_bloque_a_protegido(ws8, start_row=6, rows_data=rows_8, cols_to_write=[1, 2, 3, 4, 5, 6, 7])
            ws8["A1"] = f"AUTOPSIA 2 • GANADORAS DEL DÍA {fecha_corte} ({len(rows_8)} MONEDAS >= +8%)"
            ws8["A4"] = f"BLOQUE A: AUTOPSIA GANADORAS DEL DÍA {fecha_corte} ({len(rows_8)} MONEDAS AUDITADAS)"
            out["autopsia2_hoy"] = len(rows_8)

        if "9_AUTOPSIA_3_FORENSE_24H" in wb.sheetnames and not df_win_corte.empty:
            ws9 = wb["9_AUTOPSIA_3_FORENSE_24H"]
            rows_9 = [
                [fecha_corte, rr["Moneda_Norm"], "CAZADOR_V6", "-", "-", f"SUBIDA_DIA: +{round(safe_float(rr['Max_Sub_Pct'], 0.0), 2)}%", "-"]
                for _, rr in df_win_corte.iterrows()
            ]
            _escribir_bloque_a_protegido(ws9, start_row=6, rows_data=rows_9, cols_to_write=[1, 2, 3, 4, 5, 6, 7])
            ws9["A4"] = f"BLOQUE A: AUTOPSIA FORENSE ({len(rows_9)} EVENTOS >= +8% • CORTE {fecha_corte})"
            out["autopsia3_hoy"] = len(rows_9)

    # 6) 10_CAZADOR_Y_EMBUDO y 10B_ESPEJO_CAZADOR_TACTICO (cruzados con hist_max_win)
    if has_external_cazador:
        t10, t10b = reconstruir_10_y_10b_desde_cazador(wb, df_reg, hist_max_win=hist_max_win)
        out["embudo10_total"] = t10
        out["espejo10b_total"] = t10b
    else:
        depurar_espejo_cazador_v12(wb, caz_coins=caz_coins)

    # 7) 15_COMPRIMIDAS_SEG_CONTINUO
    out["seg_continuo_15"] = actualizar_seguimiento_continuo_15(wb, caz_coins, df_reg, tickers_24h, tech_map)

    # 8) Dashboard ejecutivo dinámico (al final, con todos los conteos reales)
    actualizar_dashboard_dinamico(wb, fecha_corte=fecha_corte, coins_5b_count=len(coins_5b))
    return out


def _extraer_cadena_v12_desde_libro(
    wb: openpyxl.Workbook,
    caz_coins: set,
    caz_stats: Dict[str, Dict[str, Any]],
    tickers_24h: Dict[str, Dict[str, float]],
    tech_map: Dict[str, Dict[str, Any]],
    json_ctx: Dict[str, Any],
) -> Dict[str, Any]:
    por_json = json_ctx.get("por_moneda", {})

    def enrich_coin(
        coin: str, precio_base: float = 0.0, var24_base: float = 0.0,
        bb_base: Optional[float] = None, vol_base: Optional[float] = None,
        taker_base: Optional[float] = None, alineacion_base: Optional[str] = None,
        extra_meta: Optional[Dict[str, Any]] = None,
    ) -> Dict[str, Any]:
        c = normalize_coin(coin)
        t = tickers_24h.get(c, {})
        tm = tech_map.get(c, {})
        jm = por_json.get(c, {})
        st_caz = caz_stats.get(c, {})
        precio = safe_float(t.get("lastPrice"), 0.0) or safe_float(tm.get("precio"), 0.0) or precio_base or safe_float(jm.get("precio_inicial"), 0.0)
        var_24h = safe_float(t.get("priceChangePercent"), 0.0) if t else (safe_float(tm.get("cambio_24h_pct"), 0.0) or var24_base or safe_float(jm.get("var_24h"), 0.0))

        tm_ok = bool(tm.get("dato_5m_valido", False))
        jm_ok = bool(jm.get("dato_5m_valido", False))
        bb_1h_val = tm.get("bb_1h") if tm_ok else (jm.get("bb_1h") if jm_ok else bb_base)
        vol_5m_val = tm.get("vol_5m_mult") if tm_ok else (jm.get("vol_5m_mult") if jm_ok else vol_base)
        taker_val = tm.get("taker_buy_pct") if tm_ok else (jm.get("taker_buy_pct") if jm_ok else taker_base)
        taker_real_5m = tm.get("taker_buy_5m_real_pct") if tm_ok else None
        al_5m = str(tm.get("alineacion_5m") or "N/D").strip() if tm_ok else (str(jm.get("alineacion_5m") or "N/D").strip() if jm_ok else str(alineacion_base or "N/D").strip())

        if bb_1h_val is not None and (safe_float(bb_1h_val, -1.0) < 0 or safe_float(bb_1h_val, 0.0) > MAX_BB_WIDTH_OUTLIER_PCT):
            bb_1h_val = None
        es_neutro = es_relleno_neutro_5m(bb_1h_val, vol_5m_val, taker_val)
        has_live_5m = bool((bb_1h_val is not None) and (vol_5m_val is not None) and (taker_val is not None) and (not es_neutro))
        if not has_live_5m:
            bb_1h_val = vol_5m_val = taker_val = taker_real_5m = None
            al_5m = "N/D"

        al_pts = int(safe_float(al_5m, 0)) if has_live_5m else 0
        cat_ref = str(jm.get("catalogacion") or ("VERDE" if st_caz.get("veces_verde", 0) > 0 and st_caz.get("veces_amarilla", 0) == 0 else "ROJA"))
        es_salto_vr = has_live_5m and (
            bool(tm.get("salto_verde_rojo")) or bool(jm.get("salto_verde_rojo"))
            or detectar_salto_verde_a_rojo(cat_ref, safe_float(bb_1h_val, 0.0), safe_float(vol_5m_val, 0.0), safe_float(taker_val, 0.0), var_24h, al_pts, st_caz, str(jm.get("etapa") or ""))
        )
        sl_v, tp1_v, tp2_v = calcular_niveles_spot(precio)
        item = {
            "coin": c, "symbol": f"{c}USDT", "precio": precio, "cambio_24h_pct": round(var_24h, 2),
            "dato_5m_valido": has_live_5m, "alineacion_5m": al_5m,
            "bb_1h": round(safe_float(bb_1h_val, 0.0), 2) if bb_1h_val is not None else None,
            "vol_5m_mult": round(safe_float(vol_5m_val, 0.0), 2) if vol_5m_val is not None else None,
            "taker_buy_pct": round(safe_float(taker_val, 0.0), 1) if taker_val is not None else None,
            "taker_buy_5m_real_pct": round(safe_float(taker_real_5m, 0.0), 1) if taker_real_5m is not None else None,
            "salto_verde_rojo": es_salto_vr,
            "carril": "SALTO_VERDE_ROJO" if es_salto_vr else "ROJO",
            "senales": "SALTO_VERDE_ROJO | IGNICION_COMPRIMIDA" if es_salto_vr else "PREGATILLO_CAZADOR",
            "stop_loss": sl_v, "tp1": tp1_v, "tp2": tp2_v,
            "dashboard_url": construir_url_dashboard(f"{c}USDT", precio, var_24h),
        }
        if extra_meta:
            item.update(extra_meta)
        return item

    pregatillo_5m: List[Dict[str, Any]] = []
    if "6_PREGATILLO_5M_CARRIL2" in wb.sheetnames:
        ws6 = wb["6_PREGATILLO_5M_CARRIL2"]
        for r in range(6, ws6.max_row + 1):
            raw_c1 = str(ws6.cell(r, 1).value or "").strip().upper()
            if not raw_c1 or raw_c1.startswith("2.") or raw_c1 == "RANK":
                break
            mon = normalize_coin(raw_c1)
            if not mon or (caz_coins and mon not in caz_coins):
                continue
            pregatillo_5m.append(enrich_coin(
                mon,
                precio_base=safe_float(ws6.cell(r, 2).value, 0.0),
                bb_base=safe_float(ws6.cell(r, 5).value, None),
                vol_base=safe_float(ws6.cell(r, 9).value, None),
                taker_base=safe_float(ws6.cell(r, 10).value, None),
                alineacion_base=str(ws6.cell(r, 6).value or "").strip() or None,
                extra_meta={"estado_pregatillo_5m": str(ws6.cell(r, 12).value or "").strip()},
            ))

    comprimidas: List[Dict[str, Any]] = []
    if "5B_COMPRIMIDAS_TRADER" in wb.sheetnames:
        ws5b = wb["5B_COMPRIMIDAS_TRADER"]
        for r in range(5, ws5b.max_row + 1):
            mon = normalize_coin(ws5b.cell(r, 2).value)
            if not mon:
                break
            if caz_coins and mon not in caz_coins:
                continue
            comprimidas.append(enrich_coin(
                mon,
                precio_base=safe_float(ws5b.cell(r, 7).value, 0.0),
                bb_base=safe_float(ws5b.cell(r, 4).value, None),
                vol_base=safe_float(ws5b.cell(r, 13).value, None),
                taker_base=None,  # Solo dato real vivo (Binance o JSON válido)
                alineacion_base=str(ws5b.cell(r, 10).value or "").strip() or None,
                extra_meta={
                    "estado_cazador": str(ws5b.cell(r, 3).value or "").strip(),
                    "indice_compresion": safe_float(ws5b.cell(r, 5).value, 0.0),
                    "urgencia_pct": safe_float(ws5b.cell(r, 6).value, 0.0),
                },
            ))

    ganadoras_hoy: List[Dict[str, Any]] = []
    if "8_AUTOPSIA_2_GANADORAS_HOY" in wb.sheetnames:
        ws8 = wb["8_AUTOPSIA_2_GANADORAS_HOY"]
        for r in range(6, ws8.max_row + 1):
            c1 = str(ws8.cell(r, 1).value or "").strip().upper()
            mon = normalize_coin(ws8.cell(r, 2).value)
            if not c1 or c1.startswith("BLOQUE B") or not mon:
                break
            p_ini = safe_float(ws8.cell(r, 3).value, 0.0)
            p_act = safe_float(ws8.cell(r, 4).value, 0.0)
            sub_hoy = safe_float(ws8.cell(r, 5).value, 0.0)
            max_hoy = safe_float(ws8.cell(r, 7).value, sub_hoy)
            ganadoras_hoy.append(enrich_coin(mon, precio_base=p_act or p_ini, var24_base=sub_hoy, extra_meta={"precio_inicial": p_ini, "subida_hoy_pct": round(sub_hoy, 2), "max_subida_hoy_pct": round(max_hoy, 2)}))

    # Transiciones del último corte desde 5C_VERDE_A_ROJA (Carril 1: V->A->R | Carril 2: V->R directa)
    transiciones_corte: Dict[str, Any] = {"fecha": "", "v_a_r": [], "v_r_directa": []}
    if "5C_VERDE_A_ROJA" in wb.sheetnames:
        ws5c = wb["5C_VERDE_A_ROJA"]
        f_top = _fmt_fecha_10(ws5c.cell(5, 3).value)
        if f_top:
            transiciones_corte["fecha"] = f_top
            seen_tr: Set[str] = set()
            for r in range(5, ws5c.max_row + 1):
                f_row = _fmt_fecha_10(ws5c.cell(r, 3).value)
                if f_row != f_top:
                    break
                mon = normalize_coin(ws5c.cell(r, 2).value)
                if not mon or mon in seen_tr:
                    continue
                seen_tr.add(mon)
                ruta = str(ws5c.cell(r, 4).value or "").strip().upper()
                item_tr = {
                    "coin": mon,
                    "fecha_referencia": f_row,
                    "ruta": ruta,
                    "retorno_max_pct": round(safe_float(ws5c.cell(r, 6).value, 0.0), 2),
                    "retorno_actual_pct": round(safe_float(ws5c.cell(r, 7).value, 0.0), 2),
                    "dias": int(safe_float(ws5c.cell(r, 11).value, 0)),
                }
                if "AMARILLA" in ruta:
                    transiciones_corte["v_a_r"].append(item_tr)
                else:
                    transiciones_corte["v_r_directa"].append(item_tr)

    saltos_map = {e["coin"]: dict(e) for e in (comprimidas + pregatillo_5m) if e.get("salto_verde_rojo")}
    for c_key, tm in tech_map.items():
        c = normalize_coin(c_key)
        if c and (not caz_coins or c in caz_coins) and c not in saltos_map and (tm.get("salto_verde_rojo") or (tm.get("evaluacion_ia") or {}).get("salto_verde_rojo")):
            saltos_map[c] = enrich_coin(c)

    saltos_verde_a_rojo = sorted(saltos_map.values(), key=lambda x: (-safe_float(x.get("vol_5m_mult"), 0.0), -safe_float(x.get("taker_buy_pct"), 0.0)))
    return {
        "pregatillo_5m": pregatillo_5m,
        "comprimidas": comprimidas,
        "saltos_verde_a_rojo": saltos_verde_a_rojo,
        "ganadoras_hoy": ganadoras_hoy,
        "transiciones_corte": transiciones_corte,
    }


def construir_diagnostico_cadena(
    wb: openpyxl.Workbook,
    caz_coins: set,
    cadena_v12: Dict[str, Any],
    chain_metrics: Dict[str, int],
    btc_vivo: Dict[str, Any],
    tech_map: Dict[str, Dict[str, Any]],
) -> Dict[str, Any]:
    pre = cadena_v12.get("pregatillo_5m") or []
    comp = cadena_v12.get("comprimidas") or []
    saltos = cadena_v12.get("saltos_verde_a_rojo") or []
    gan = cadena_v12.get("ganadoras_hoy") or []
    trans = cadena_v12.get("transiciones_corte") or {}
    con_5m_vivo = sum(1 for x in pre if x.get("dato_5m_valido"))
    tech_ok = sum(1 for x in tech_map.values() if x.get("dato_5m_valido"))

    alertas: List[str] = []
    if not btc_vivo.get("btc_live_ok"):
        alertas.append(f"BTC_5M={btc_vivo.get('btc_status') or 'SIN_DATO'}")
    if len(pre) != len(comp):
        alertas.append(f"DESCALCE_5B_6({len(comp)}vs{len(pre)})")
    if pre and con_5m_vivo == 0:
        alertas.append("SIN_DATO_5M_EN_PREGATILLO")

    return {
        "cazador_monedas": len(caz_coins),
        "verdes_3_add": chain_metrics.get("agregadas_3", 0),
        "verdes_3_depuradas": chain_metrics.get("depuradas_3", 0),
        "amarillas_4a_add": chain_metrics.get("agregadas_4a", 0),
        "rojas_5a_add": chain_metrics.get("agregadas_5a", 0),
        "comprimidas_5b": len(comp),
        "pregatillo_6": len(pre),
        "pregatillo_con_5m_vivo": con_5m_vivo,
        "tech_scan_5m_ok": tech_ok,
        "verdes_a_roja_5c": chain_metrics.get("c5_total", 0),
        "trans_corte_v_a_r": len(trans.get("v_a_r") or []),
        "trans_corte_v_r_directa": len(trans.get("v_r_directa") or []),
        "seg_rojas_5d": chain_metrics.get("seguimiento_rojas_5d", 0),
        "tesoros_5e": chain_metrics.get("e5_total", 0),
        "ganadoras_hoy_8_9": len(gan),
        "embudo_10": chain_metrics.get("embudo10_total", 0),
        "espejo_10b": chain_metrics.get("espejo10b_total", 0),
        "seg_continuo_15": chain_metrics.get("seg_continuo_15", 0),
        "saltos_verde_a_rojo": len(saltos),
        "estado_cadena": "OK" if not alertas else "CON_OBSERVACIONES",
        "alertas_cadena": alertas,
    }


def construir_resumen_telegram(
    wb: openpyxl.Workbook, caz_coins: set, caz_stats: Dict[str, Dict[str, Any]], df_reg: pd.DataFrame,
    tickers_24h: Dict[str, Dict[str, float]], json_ctx: Dict[str, Any], tech_map: Dict[str, Dict[str, Any]],
    excel_filename: str, btc_vivo: Optional[Dict[str, Any]] = None, saltos_vr: Optional[List[Dict[str, Any]]] = None,
    radar_vivo: Optional[List[Dict[str, Any]]] = None, pregatillo_5m: Optional[List[Dict[str, Any]]] = None,
    transiciones_corte: Optional[Dict[str, Any]] = None,
) -> str:
    ts = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    btc = btc_vivo or {}
    if btc.get("btc_precio_vivo") is not None:
        v5, v24 = btc.get("btc_var_5m_pct"), btc.get("btc_var_24h_pct")
        btc_line = f"₿ BTC Vivo: ${float(btc['btc_precio_vivo']):,.2f} (5m {f'{v5:+.2f}%' if isinstance(v5, (int, float)) else 'N/D'} | 24h {f'{v24:+.2f}%' if isinstance(v24, (int, float)) else 'N/D'} | {btc.get('btc_status')})"
    else:
        btc_line = f"₿ BTC: SIN DATO VIVO ({btc.get('btc_status') or 'ERROR_API'})"

    con_5m_pg = sum(1 for x in (pregatillo_5m or []) if x.get("dato_5m_valido"))
    lines = [
        f"⚡ REPORTE BLINDADO EN VIVO v5.18 (SPOT PURO) • {ts}",
        btc_line,
        f"📘 Excel: {excel_filename} | JSONs: {', '.join(json_ctx.get('archivos_json', [])) or 'ninguno'}",
        (
            f"🔗 CADENA: Cazador {len(caz_coins)} → 5B/6: {len(pregatillo_5m or [])} "
            f"(5m vivo: {con_5m_pg}) → Saltos V→R: {len(saltos_vr or [])} → Radar Vivo: {len(radar_vivo or [])}"
        ),
    ]
    if pregatillo_5m:
        lines.append("\n🔍 PRE-GATILLO 5M (TOP ACTIVO):")
        for pg in pregatillo_5m[:5]:
            est = pg.get("estado_pregatillo_5m") or ("5M VIVO" if pg.get("dato_5m_valido") else "SIN DATO 5M")
            lines.append(
                f"  • {pg.get('coin')} • {pg.get('alineacion_5m', 'N/D')} • "
                f"Vol {_fmt_opt_metric(pg.get('vol_5m_mult'), '.2f', 'x')} • "
                f"BB1H {_fmt_opt_metric(pg.get('bb_1h'), '.1f', '%')} | {est}"
            )
    if transiciones_corte and (transiciones_corte.get("v_a_r") or transiciones_corte.get("v_r_directa")):
        f_tr = transiciones_corte.get("fecha") or "-"
        var_list = transiciones_corte.get("v_a_r") or []
        vr_dir_list = transiciones_corte.get("v_r_directa") or []
        lines.append(f"\n🔄 TRANSICIONES CORTE {f_tr} (5C_VERDE_A_ROJA):")
        if var_list:
            txt_var = ", ".join(f"{x['coin']} ({x['dias']}d)" for x in var_list[:10])
            lines.append(f"  • Carril 1 (V→A→R, {len(var_list)}): {txt_var}")
        if vr_dir_list:
            txt_vrd = ", ".join(f"{x['coin']} ({x['dias']}d)" for x in vr_dir_list[:10])
            lines.append(f"  • Carril 2 (V→R directa, {len(vr_dir_list)}): {txt_vrd}")
    if radar_vivo:
        lines.append("\n📡 RADAR VIVO BINANCE:")
        for rv in radar_vivo[:4]:
            lines.append(f"  • {rv['coin']} • ${rv['precio']:.6f} • +{rv['cambio_24h_pct']:.1f}% 24h")
    if saltos_vr:
        lines.append("\n⚡ SALTO DIRECTO VERDE → ROJO:")
        for s_it in saltos_vr[:4]:
            lines.append(
                f"  • {s_it.get('coin')} • Vol {_fmt_opt_metric(s_it.get('vol_5m_mult'), '.2f', 'x')} • "
                f"BB1H {_fmt_opt_metric(s_it.get('bb_1h'), '.1f', '%')}"
            )
    return "\n".join(lines)


def guardar_estado_json_vivo(
    state_path: Path, wb: openpyxl.Workbook, caz_coins: set, caz_stats: Dict[str, Dict[str, Any]],
    tickers_24h: Dict[str, Dict[str, float]], tech_map: Dict[str, Dict[str, Any]], json_ctx: Dict[str, Any],
    chain_metrics: Dict[str, int], btc_vivo: Dict[str, Any], dry_run: bool = False,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]], Dict[str, Any]]:
    logger.info("[4/4] Guardando estado JSON saneado y atómico...")
    now_art = ahora_art()
    corte_art = now_art.strftime("%Y-%m-%d %H:%M:%S ART")
    cadena_v12 = _extraer_cadena_v12_desde_libro(wb, caz_coins, caz_stats, tickers_24h, tech_map, json_ctx)
    radar_vivo = construir_radar_vivo_binance(tickers_24h, caz_coins, tech_map, top_n=15)
    saltos_vr = cadena_v12.get("saltos_verde_a_rojo", [])
    saltos_set = {x["coin"] for x in saltos_vr if x.get("coin")}

    activos_map: Dict[str, Dict[str, Any]] = {}
    for coin, tm in tech_map.items():
        c = normalize_coin(coin)
        if not c:
            continue
        item = dict(tm)
        item["coin"], item["symbol"] = c, f"{c}USDT"
        if c in saltos_set:
            item["salto_verde_rojo"], item["carril"] = True, "SALTO_VERDE_ROJO"
        activos_map[c] = item

    for section_key in ("saltos_verde_a_rojo", "pregatillo_5m", "comprimidas", "ganadoras_hoy"):
        for entry in cadena_v12.get(section_key, []):
            c = normalize_coin(entry.get("coin"))
            if not c:
                continue
            es_salto = bool(entry.get("salto_verde_rojo")) or (c in saltos_set)
            if c not in activos_map:
                activos_map[c] = {
                    "coin": c, "symbol": f"{c}USDT", "precio": safe_float(entry.get("precio")),
                    "cambio_24h_pct": safe_float(entry.get("cambio_24h_pct")),
                    "dato_5m_valido": bool(entry.get("dato_5m_valido", False)),
                    "alineacion_5m": entry.get("alineacion_5m", "N/D"),
                    "bb_1h": entry.get("bb_1h"), "vol_5m_mult": entry.get("vol_5m_mult"),
                    "taker_buy_pct": entry.get("taker_buy_pct"),
                    "taker_buy_5m_real_pct": entry.get("taker_buy_5m_real_pct"),
                    "salto_verde_rojo": es_salto,
                    "carril": "SALTO_VERDE_ROJO" if es_salto else "ROJO",
                    "stop_loss": entry.get("stop_loss"), "tp1": entry.get("tp1"), "tp2": entry.get("tp2"),
                    "dashboard_url": entry.get("dashboard_url"), "origen_cadena": section_key,
                }
            else:
                if entry.get("dato_5m_valido") and not activos_map[c].get("dato_5m_valido"):
                    activos_map[c].update({
                        "dato_5m_valido": True, "alineacion_5m": entry.get("alineacion_5m"),
                        "bb_1h": entry.get("bb_1h"), "vol_5m_mult": entry.get("vol_5m_mult"),
                        "taker_buy_pct": entry.get("taker_buy_pct"), "taker_buy_5m_real_pct": entry.get("taker_buy_5m_real_pct"),
                    })
                if es_salto:
                    activos_map[c]["salto_verde_rojo"], activos_map[c]["carril"] = True, "SALTO_VERDE_ROJO"

    purgadas_inactivas = 0
    if tickers_24h:
        antes = len(activos_map)
        vivos = {k for k in tickers_24h if safe_float(tickers_24h[k].get("lastPrice"), 0.0) > 0}
        activos_map = {k: v for k, v in activos_map.items() if k in vivos}
        purgadas_inactivas = antes - len(activos_map)
        for sec in ("pregatillo_5m", "comprimidas", "saltos_verde_a_rojo", "ganadoras_hoy"):
            cadena_v12[sec] = [
                x for x in (cadena_v12.get(sec) or [])
                if normalize_coin(x.get("coin")) in vivos
            ]
        saltos_vr = cadena_v12.get("saltos_verde_a_rojo", [])

    activos = [activos_map[k] for k in sorted(activos_map.keys())]
    diag_cadena = construir_diagnostico_cadena(wb, caz_coins, cadena_v12, chain_metrics, btc_vivo, tech_map)
    logger.info(
        "CADENA [%s] | Caz:%d -> 5B:%d -> 6:%d (5m vivo:%d) -> 8/9:%d -> 15:%d | V->A->R:%d | V->R:%d | Alertas:%s",
        diag_cadena["estado_cadena"],
        diag_cadena["cazador_monedas"],
        diag_cadena["comprimidas_5b"],
        diag_cadena["pregatillo_6"],
        diag_cadena["pregatillo_con_5m_vivo"],
        diag_cadena["ganadoras_hoy_8_9"],
        diag_cadena["seg_continuo_15"],
        diag_cadena["trans_corte_v_a_r"],
        diag_cadena["saltos_verde_a_rojo"],
        ", ".join(diag_cadena["alertas_cadena"]) or "ninguna",
    )

    payload = {
        "id_ciclo": f"PE-{now_art.strftime('%Y%m%d-%H%M%S')}",
        "motor": BOT_NAME,
        "actualizado_utc": datetime.now(timezone.utc).isoformat(),
        "actualizado_art": corte_art, "corte_vivo_art": corte_art,
        "corte_cazador_art": json_ctx.get("corte_cazador_art", ""),
        "btc_vivo": btc_vivo, "spot_puro_only": True,
        "excluidos_sinteticos_count": len(EXCLUDED_SYNTHETIC_B),
        "excluidos_congelados_count": len(EXCLUDED_FROZEN_DELISTED),
        "purgadas_inactivas_count": purgadas_inactivas,
        "dashboard_base_url": DASHBOARD_BASE_URL,
        "jsons_conectados": json_ctx.get("archivos_json", []),
        "metricas_cadena_excel": dict(chain_metrics),
        "diagnostico_cadena": diag_cadena,
        "total_activos": len(activos),
        "total_radar_vivo_binance": len(radar_vivo),
        "total_saltos_verde_a_rojo": len(saltos_vr),
        "radar_vivo_binance": radar_vivo,
        "saltos_verde_a_rojo": saltos_vr,
        "activos": activos,
        "cadena_v12": cadena_v12,
    }
    payload = sanear_payload_estado(payload)

    if not dry_run:
        escribir_json_atomico(state_path, payload)
        logger.info("Guardado %s saneado (%d activos | %d radar vivo | %d saltos V->R).", state_path.name, len(activos), len(radar_vivo), len(payload["saltos_verde_a_rojo"]))
    return (
        payload["saltos_verde_a_rojo"],
        radar_vivo,
        payload.get("cadena_v12", {}).get("pregatillo_5m", []),
        payload.get("cadena_v12", {}).get("transiciones_corte", {}),
    )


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


def _buscar_mejor_plantilla_maestra() -> Optional[Path]:
    vistos: Set[str] = set()
    candidatos: List[Path] = []
    for pat in ("*AUDITORIA_MAESTRA*v13*.xlsx", "*AUDITORIA_MAESTRA*v12*.xlsx", "*AUDITORIA_MAESTRA*.xlsx"):
        for p in Path(".").glob(pat):
            rp = str(p.resolve())
            if rp not in vistos:
                vistos.add(rp)
                candidatos.append(p)
    candidatos.sort(
        key=lambda p: (1 if "v13" in p.name.lower() else 0, p.stat().st_mtime),
        reverse=True,
    )
    for cand in candidatos:
        if _workbook_esta_completo(cand):
            return cand
    return None


def _resolver_o_inicializar_excel(excel_path: Path) -> Tuple[Path, openpyxl.Workbook, bool]:
    if _workbook_esta_completo(excel_path):
        return excel_path, openpyxl.load_workbook(excel_path), True

    plantilla = _buscar_mejor_plantilla_maestra()
    if plantilla is not None:
        logger.warning(
            "El archivo %s no existe o está incompleto (<12 hojas). "
            "Resembrando libro completo desde %s -> %s",
            excel_path.name,
            plantilla.name,
            excel_path.name,
        )
        return excel_path, openpyxl.load_workbook(plantilla), True

    logger.warning(
        "No se encontró ninguna plantilla completa de AUDITORIA_MAESTRA; "
        "inicializando libro nuevo vacío %s.",
        excel_path.name,
    )
    wb = openpyxl.Workbook()
    wb.active.title = "0_DASHBOARD_EJECUTIVO"
    return excel_path, wb, False


def _seleccionar_candidatas_tech_scan(wb: openpyxl.Workbook, caz_coins: set, tickers_24h: Dict[str, Dict[str, float]], json_ctx: Dict[str, Any], df_reg: Optional[pd.DataFrame] = None, max_coins: int = MAX_TECH_SCAN_COINS) -> List[str]:
    prioridad, seen = [], set()

    def add_coin(raw: Any) -> None:
        c = normalize_coin(raw)
        if c and c not in seen and (not tickers_24h or c in tickers_24h):
            seen.add(c)
            prioridad.append(c)

    if df_reg is not None and not df_reg.empty:
        _, rojas_hoy = obtener_rojas_ultimo_corte(df_reg, caz_coins)
        for c in rojas_hoy:
            add_coin(c)
    for c in json_ctx.get("por_moneda", {}).keys():
        add_coin(c)
    for sheet_name, col_idx, start_r in (("5B_COMPRIMIDAS_TRADER", 2, 5), ("6_PREGATILLO_5M_CARRIL2", 1, 6)):
        if sheet_name in wb.sheetnames:
            ws = wb[sheet_name]
            for r in range(start_r, min(ws.max_row + 1, start_r + 30)):
                val = str(ws.cell(r, col_idx).value or "").strip().upper()
                if not val or val.startswith("2.") or val in ("MONEDA", "RANK"):
                    break
                add_coin(val)
    for rv in construir_radar_vivo_binance(tickers_24h, caz_coins, {}, top_n=10):
        add_coin(rv["coin"])
    for w in WATCHLIST_DEFAULT:
        add_coin(w)
    return prioridad[:max_coins]


def ejecutar_ciclo(
    excel_path: Path, cazador_path: Path, signals_json: Path,
    state_json: Path = Path(DEFAULT_STATE_JSON_FILE), ganadoras_path: Optional[Path] = None,
    extra_jsons: Optional[List[Path]] = None, output_path: Optional[Path] = None,
    use_binance: bool = True, use_telegram: bool = True, use_tech_scan: bool = False,
    chat_id: str = DEFAULT_CHAT_ID, thread_id: Optional[int] = DEFAULT_THREAD_ID,
    dry_run: bool = False,
) -> Path:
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
        if use_tech_scan and tickers_24h:
            candidatas = _seleccionar_candidatas_tech_scan(wb, caz_coins, tickers_24h, json_ctx, df_reg=df_reg)
            with concurrent.futures.ThreadPoolExecutor(max_workers=TECH_SCAN_WORKERS) as pool:
                future_map = {pool.submit(analizar_simbolo_tecnico, client, f"{c}USDT", tickers_24h.get(c)): c for c in candidatas}
                for fut in concurrent.futures.as_completed(future_map):
                    c = future_map[fut]
                    try:
                        tech_map[c] = fut.result()
                    except Exception as exc:
                        logger.warning("Fallo escaneo técnico en %sUSDT: %s", c, exc)
            logger.info("Tech scan paralelo completado: %d/%d símbolos analizados.", len(tech_map), len(candidatas))

    btc_vivo = obtener_estado_btc_vivo(tickers_24h, client=client if use_binance else None)
    chain_metrics = actualizar_libro_en_vivo(
        wb, caz_coins, caz_stats, df_reg, tickers_24h, json_ctx, tech_map,
        btc_vivo=btc_vivo, ganadoras_path=ganadoras_path,
    )
    chain_metrics.update(sincronizar_y_ordenar_todo_v54(
        wb, caz_coins, caz_stats, df_reg, tickers_24h, tech_map,
        has_external_cazador=has_ext_caz, ganadoras_path=ganadoras_path,
    ))

    if not dry_run:
        guardar_excel_atomico(wb, save_target)

    saltos_vr, radar_vivo, pregatillo_5m, transiciones_corte = guardar_estado_json_vivo(
        state_json, wb, caz_coins, caz_stats, tickers_24h, tech_map, json_ctx, chain_metrics, btc_vivo, dry_run
    )

    if use_telegram and not dry_run:
        token = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
        cid, tid = parse_telegram_target(chat_id, thread_id)
        notifier = TelegramNotifier(token=token, chat_id=cid, thread_id=tid)
        if notifier.enabled:
            resumen_txt = construir_resumen_telegram(
                wb, caz_coins, caz_stats, df_reg, tickers_24h, json_ctx, tech_map,
                save_target.name, btc_vivo, saltos_vr, radar_vivo, pregatillo_5m,
                transiciones_corte=transiciones_corte,
            )
            if save_target.exists():
                notifier.send_document(save_target, caption=f"📘 {save_target.name} • {ahora_art().strftime('%Y-%m-%d %H:%M ART')}")
                time.sleep(1.0)
            notifier.send_message(resumen_txt)
    return save_target


def main() -> None:
    parser = argparse.ArgumentParser(description="Bot Pre-Explosión v3 Sincronizado (v5.18)")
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
