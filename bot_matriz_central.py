#!/usr/bin/env python3
"""
matriz_central_unificada_sincronizada.py (V7.0-PREGATILLO-RELEVOS-PATRONES)
---------------------------------------------------------------------------
- Evoluciona de V6.9 a V7.0 incorporando:
1. Ranking unificado en vivo de mayor a menor `% Prioridad` (`Prioridad (%)`) tanto en
`3_ETAPA3_ROJAS_EXPANSION` (Rojas Comprimidas / Expansión) como en
`4_ETAPA4_ROJAS_PREGATILLO`, conectando directamente el `% Prioridad` de Rojas con el
ranking operativo de Pre-Gatillo.
2. Separación operativa clara en `4_ETAPA4_ROJAS_PREGATILLO`, `pase_trader_ia.json` y el
mensaje de Telegram:
- `🎯 LISTA TRADER • ENTRADA ACTIVA` -> monedas listas para que opere el trader con SL/TP1.
- `🔥 RELEVO URGENTE • POR EXPLOTAR` -> monedas con alta urgencia en explotar señaladas
explícitamente como relevos inmediatos del trader.
- `🧠 EN CAJA • VIGILANCIA` -> rojas comprimidas en seguimiento esperando flujo comprador.
3. Cálculo dinámico en vivo de `Urgencia Explotar (%)` y columna `Consejo de Entrada`
calibrada con los patrones ganadores reales (`P6 Ignición Volumen 5m 73.8% win`,
`P3 Stop-Hunt/Cebo -2% 67.3% win`, `P2 Compresión Extrema BB<6.5% 53.5% win` y filtro
anti-trampa cuando hay volumen sin demanda compradora `Taker < 52%`).
4. Consulta automática en vivo de precios Spot y microflujo 5m desde Binance (`live_prices=True`
por defecto, desactivable con `--no-live-prices`), garantizando que `% Prioridad`,
`Urgencia Explotar (%)` y consejos estén siempre sincronizados al instante.
"""

from __future__ import annotations

import argparse
import json
import logging
import math
import os
import re
import tempfile
import time
import urllib.request
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple
from urllib.parse import quote

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

try:
    from zoneinfo import ZoneInfo

    ART_TZ = ZoneInfo("America/Argentina/Buenos_Aires")
except Exception:
    ART_TZ = timezone.utc

DEFAULT_STATE_JSON = Path(os.getenv("STATE_JSON_PATH", "estado_alertas_cripto.json").strip())
DEFAULT_SIGNALS_JSON = Path(os.getenv("SIGNALS_JSON_PATH", "senales_en_vivo.json").strip())
DEFAULT_V13_EXCEL = Path(
    os.getenv(
        "AUDIT_EXCEL_PATH",
        "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v12_TESOROS_CICLO.xlsx",
    ).strip()
)
DEFAULT_CAZADOR_EXCEL = Path(os.getenv("CAZADOR_EXCEL_PATH", "HISTORICO_CAZADOR_TACTICO.xlsx").strip())
DEFAULT_MATRIZ_XLSX = Path(os.getenv("MATRIZ_EXCEL_PATH", "MATRIZ_CENTRAL_MAESTRA.xlsx").strip())
DEFAULT_HIST_VERDE_JSON = Path(os.getenv("HISTORIAL_POOL_VERDE_PATH", "historial_pool_verde.json").strip())
DEFAULT_PASE_IA_JSON = Path(os.getenv("PASE_TRADER_IA_PATH", "pase_trader_ia.json").strip())
DEFAULT_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "-1003937091631").strip() or "-1003937091631"
_raw_topic = os.getenv("TELEGRAM_TOPIC_ID", os.getenv("TELEGRAM_THREAD_ID", "33812")).strip()
DEFAULT_TOPIC_ID: Optional[int] = int(_raw_topic) if _raw_topic.isdigit() else 33812
DASHBOARD_BASE_URL = os.getenv("DASHBOARD_BASE_URL", "https://gregarious-frangollo-0346c5.netlify.app/").strip()

EXCLUDED_HIGH_CAP: Set[str] = {
    "BTC",
    "ETH",
    "BNB",
    "SOL",
    "QNT",
    "MSTRB",
    "COMP",
    "USDT",
    "USDC",
    "FDUSD",
    "TUSD",
    "BUSD",
    "DAI",
    "USDE",
    "XUSD",
    "EUR",
}

EXCLUDED_SYNTHETIC_B: Set[str] = {
    "SOXLB",
    "NVDAB",
    "QQQB",
    "TSLAB",
    "TSMB",
    "EWYB",
    "BNCB",
    "ANTB",
    "INTCB",
    "MSTRB",
    "GOOGLB",
    "CRWDB",
    "CYPHB",
    "DRAMB",
    "BEB",
    "SNDKB",
}

VALID_TICKER_RE = re.compile(r"^[A-Z0-9]{2,15}$")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] [matriz_central_v70] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("matriz_central_v70")


def ahora_art() -> datetime:
    return datetime.now(ART_TZ)


def safe_float(val: Any, default: float = 0.0) -> float:
    if val is None:
        return default
    if isinstance(val, (int, float)):
        fval = float(val)
        return fval if not (math.isnan(fval) or math.isinf(fval)) else default
    s = str(val).strip()
    if not s or s in ("-", "N/A", "NAN", "None", "null", "—", "nan", "NaN"):
        return default
    s = s.replace(",", "").replace("%", "").replace("$", "").strip()
    try:
        fval = float(s)
        return fval if not (math.isnan(fval) or math.isinf(fval)) else default
    except Exception:
        return default


def safe_int(val: Any, default: int = 0) -> int:
    return int(round(safe_float(val, float(default))))


def normalize_color(raw: Any) -> str:
    s = str(raw or "").strip().upper()
    if not s or s in ("-", "0", "NAN", "NONE", "NULL"):
        return ""
    if "VERDE" in s or "🟢" in s:
        return "VERDE"
    if "AMARILL" in s or "🟡" in s:
        return "AMARILLO"
    if "ROJ" in s or "🔴" in s:
        return "ROJO"
    return s


def normalize_coin(raw: Any) -> str:
    s = str(raw or "").strip().upper()
    if not s or s in ("NAN", "NONE", "NULL", "-", "0", "MONEDA", "TICKER", "SYMBOL"):
        return ""
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    s = s.strip()
    if not VALID_TICKER_RE.match(s):
        return ""
    if s in EXCLUDED_HIGH_CAP or s in EXCLUDED_SYNTHETIC_B:
        return ""
    return s


def is_valid_date_str(raw: Any) -> bool:
    s = str(raw or "").strip()
    if not s or s in ("-", "0", "NAN", "None", "null", "Fuera de radar previo", "SIN_RUTA_RADAR"):
        return False
    return bool(re.match(r"^\d{4}-\d{2}-\d{2}", s))


def fmt_price(p: float) -> str:
    if p <= 0:
        return "$0.00000"
    if p < 0.01:
        return f"${p:.6f}"
    if p < 1.0:
        return f"${p:.5f}"
    return f"${p:.4f}"


def parse_align_ratio(al_str: Any) -> float:
    s = str(al_str or "").strip()
    m = re.match(r"^(\d+(?:\.\d+)?)\s*/\s*(\d+(?:\.\d+)?)$", s)
    if m:
        num = safe_float(m.group(1), 0.0)
        den = max(1.0, safe_float(m.group(2), 4.0))
        return num / den
    return 0.25


def fetch_binance_live_tickers(timeout: int = 8) -> Dict[str, Dict[str, float]]:
    url = "https://api.binance.com/api/v3/ticker/24hr"
    out: Dict[str, Dict[str, float]] = {}
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "MatrizCentralV70/1.0"})
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            data = json.loads(resp.read().decode("utf-8"))
        if isinstance(data, list):
            for row in data:
                sym = str(row.get("symbol") or "").upper()
                if not sym.endswith("USDT"):
                    continue
                coin = normalize_coin(sym)
                if not coin:
                    continue
                last_p = safe_float(row.get("lastPrice"), 0.0)
                chg_pct = safe_float(row.get("priceChangePercent"), 0.0)
                if last_p > 0:
                    out[coin] = {"precio": last_p, "var_24h_pct": round(chg_pct, 2)}
    except Exception as exc:
        logger.debug("No se pudo consultar ticker vivo Binance (%s); se usan datos locales.", exc)
    return out


def fetch_binance_5m_microflow(coin: str, timeout: int = 5) -> Optional[Dict[str, Any]]:
    sym = f"{coin}USDT"
    url = f"https://api.binance.com/api/v3/klines?symbol={sym}&interval=5m&limit=105"
    try:
        req = urllib.request.Request(url, headers={"User-Agent": "MatrizCentralV70/1.0"})
        with urllib.request.urlopen(req, timeout=timeout) as resp:
            klines = json.loads(resp.read().decode("utf-8"))
        if not isinstance(klines, list) or len(klines) < 30:
            return None
        closes = [safe_float(k[4], 0.0) for k in klines]
        vols = [safe_float(k[5], 0.0) for k in klines]
        taker_vols = [safe_float(k[9], 0.0) for k in klines]

        last_c = closes[-1]
        last_v = vols[-1]
        prev_v = vols[-2] if len(vols) >= 2 else 0.0
        base_vols = vols[-22:-2] if len(vols) >= 22 else vols[:-1]
        avg_v = (sum(base_vols) / len(base_vols)) if base_vols else 0.0

        vol_cur = (last_v / avg_v) if avg_v > 0 else 0.0
        vol_prev = (prev_v / avg_v) if avg_v > 0 else 0.0
        vol_mult = round(max(vol_cur, vol_prev), 2)

        tot_v2 = last_v + prev_v
        tot_tb2 = taker_vols[-1] + (taker_vols[-2] if len(taker_vols) >= 2 else 0.0)
        taker_pct = round((tot_tb2 / tot_v2 * 100.0), 1) if tot_v2 > 0 else 50.0

        def _ema(vals: List[float], span: int) -> float:
            if not vals:
                return 0.0
            k = 2.0 / (span + 1.0)
            e = vals[0]
            for v in vals[1:]:
                e = v * k + e * (1.0 - k)
            return e

        ema7 = _ema(closes[-40:], 7)
        ema25 = _ema(closes[-75:], 25)
        ema99 = _ema(closes, 99)

        pts = 0
        if last_c > ema7:
            pts += 1
        if ema7 > ema25:
            pts += 1
        if last_c > ema99:
            pts += 1
        if taker_pct >= 55.0 and vol_mult >= 1.5:
            pts += 1

        return {
            "precio": last_c,
            "vol_5m_mult": vol_mult,
            "taker_buy_pct": taker_pct,
            "alineacion_5m": f"{pts}/4",
        }
    except Exception:
        return None


def calcular_potencial_subida(
    precio: float,
    var_24h: float,
    al_5m: str,
    bb_1h: float,
    vol_5m: float,
    taker: float,
    max_sub_hist: float = 0.0,
    wins_8pct: int = 0,
    reps_caz: int = 0,
) -> float:
    comp_hist = min(15.0, wins_8pct * 3.0) + min(10.0, max(0.0, max_sub_hist) * 0.12)
    taker_pts = max(0.0, min(10.0, (taker - 45.0) * 0.35))
    vol_pts = max(0.0, min(8.0, (vol_5m - 0.5) * 2.0))
    al_pts = parse_align_ratio(al_5m) * 7.0
    comp_flow = taker_pts + vol_pts + al_pts

    if 0.0 < bb_1h <= 6.5:
        bb_pts = 12.0
    elif 6.5 < bb_1h <= 12.0:
        bb_pts = 7.0
    else:
        bb_pts = 3.0
    var_pts = max(-4.0, min(8.0, var_24h * 0.45))
    comp_struct = max(0.0, bb_pts + var_pts)

    comp_radar = min(15.0, reps_caz * 0.45)
    comp_exec = 15.0 if precio > 0 else 5.0
    total = comp_hist + comp_flow + comp_struct + comp_radar + comp_exec
    return round(max(5.0, min(99.5, total)), 1)


def calcular_potencial_pregatillo(
    al_5m: str,
    bb_1h: float,
    vol_5m: float,
    taker: float,
    riesgo_pct: float = -3.5,
    tp1_pct: float = 15.5,
    wins_8pct: int = 0,
    var_24h: float = 0.0,
    es_carril_vr: bool = False,
) -> float:
    if 0.0 < bb_1h <= 5.0:
        comp_pts = 22.0 + max(0.0, (5.0 - bb_1h) * 0.8)
    elif 5.0 < bb_1h <= 8.5:
        comp_pts = 16.0 + max(0.0, (8.5 - bb_1h) * 1.1)
    elif 8.5 < bb_1h <= 12.0:
        comp_pts = 11.0 + max(0.0, (12.0 - bb_1h) * 1.0)
    else:
        comp_pts = 6.0

    al_pts = parse_align_ratio(al_5m) * 24.0
    if taker >= 50.0:
        taker_pts = min(
