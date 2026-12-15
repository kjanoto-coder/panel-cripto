#!/usr/bin/env python3
"""
matriz_central_unificada_sincronizada.py (V7.1-SINCRONIZACION-EXACTA-CAZADOR-V6)
------------------------------------------------------------------------------
- Evoluciona de V7.0 a V7.1 corrigiendo y sincronizando al 100% los datos con
  Cazador Táctico V6 (`HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx` + `reporte_ia_tactico.json`):
  1. Ingesta directa y exacta de `2_RADAR_ACTIVO_IA`, `3_REGISTRO_MAESTRO` (último corte real,
     sin quedarse con precios viejos de octubre), `7_SEGUIMIENTO_GRADUADAS_30D` y
     `11_BITACORA_GANADORAS_VIVO` de Cazador Táctico V6, además de `reporte_ia_tactico.json`.
  2. Normalización estricta de porcentajes (`Blindaje %` 0.96 -> 96.0%, `Var 24h`, `BB 1H %`)
     evitando errores de escala decimal vs porcentaje.
  3. Consulta paralela (`ThreadPoolExecutor`) en vivo a Binance (`data-api.binance.vision` +
     respaldo `api.binance.com`) para calcular microflujo 5m (`Alineación 5m`, `Vol 5m Mult`,
     `Taker Buy %`), compresión real en velas 1H (`BB 1H %`) y profundidad de libro (`OB Ratio`)
     para TODAS las Rojas graduadas, Pre-Gatillo, Amarillas y Pool Verde prioritario,
     eliminando los valores neutros falsos (`BB=0`, `Vol=1.0`, `Taker=50%`).
  4. Inyección garantizada de las monedas graduadas a ROJO (`3⭐⭐⭐`) en Cazador Táctico V6
     (`✅ PASA A PRE-EXPLOSIÓN`) dentro de `3_ETAPA3_ROJAS_EXPANSION`,
     `4_ETAPA4_ROJAS_PREGATILLO` y `5_CARRIL_VERDE_A_ROJA` con su Blindaje IA real.
  5. Ranking unificado de mayor a menor `% Prioridad` (`Prioridad (%)`), separación operativa
     (`🎯 LISTA TRADER • ENTRADA ACTIVA`, `🔥 RELEVO URGENTE • POR EXPLOTAR`,
     `🧠 EN CAJA • VIGILANCIA`) y consejos calibrados con patrones ganadores reales.
"""

from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import glob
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
DEFAULT_REPORTE_TACTICO_JSON = Path(os.getenv("REPORTE_IA_TACTICO_PATH", "reporte_ia_tactico.json").strip())
DEFAULT_V13_EXCEL = Path(
    os.getenv(
        "AUDIT_EXCEL_PATH",
        "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v12_TESOROS_CICLO.xlsx",
    ).strip()
)
DEFAULT_CAZADOR_EXCEL = Path(
    os.getenv(
        "CAZADOR_EXCEL_PATH",
        os.getenv("EXCEL_TACTICO_FILE", "HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx"),
    ).strip()
)
DEFAULT_MATRIZ_XLSX = Path(os.getenv("MATRIZ_EXCEL_PATH", "MATRIZ_CENTRAL_MAESTRA.xlsx").strip())
DEFAULT_HIST_VERDE_JSON = Path(os.getenv("HISTORIAL_POOL_VERDE_PATH", "historial_pool_verde.json").strip())
DEFAULT_PASE_IA_JSON = Path(os.getenv("PASE_TRADER_IA_PATH", "pase_trader_ia.json").strip())
DEFAULT_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "-1003937091631").strip() or "-1003937091631"
_raw_topic = os.getenv("TELEGRAM_TOPIC_ID", os.getenv("TELEGRAM_THREAD_ID", "33812")).strip()
DEFAULT_TOPIC_ID: Optional[int] = int(_raw_topic) if _raw_topic.isdigit() else 33812
DASHBOARD_BASE_URL = os.getenv("DASHBOARD_BASE_URL", "https://gregarious-frangollo-0346c5.netlify.app/").strip()

BINANCE_BASE_ENDPOINTS: List[str] = [
    "https://data-api.binance.vision",
    "https://api.binance.com",
]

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
    format="%(asctime)s [%(levelname)s] [matriz_central_v71] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("matriz_central_v71")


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


def normalize_pct_scale(val: Any, default: float = 0.0) -> float:
    """Normaliza porcentajes que en Excel pueden venir como decimal (0.96 -> 96.0) o ya escalados (96.0)."""
    f = safe_float(val, default)
    if 0.0 < abs(f) <= 1.0:
        return round(f * 100.0, 2)
    return round(f, 2)


def normalize_color(raw: Any) -> str:
    s = str(raw or "").strip().upper()
    if not s or s in ("-", "0", "NAN", "NONE", "NULL"):
        return ""
    if "ROJ" in s or "🔴" in s or "3⭐" in s:
        return "ROJO"
    if "AMARILL" in s or "🟡" in s or "2⭐" in s:
        return "AMARILLO"
    if "VERDE" in s or "🟢" in s or "1⭐" in s:
        return "VERDE"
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


def _http_get_json(path_and_query: str, timeout: int = 6) -> Any:
    last_exc: Optional[Exception] = None
    for base in BINANCE_BASE_ENDPOINTS:
        url = f"{base}{path_and_query}"
        try:
            req = urllib.request.Request(url, headers={"User-Agent": "MatrizCentralV71/1.0", "Accept": "application/json"})
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except Exception as exc:
            last_exc = exc
            continue
    if last_exc:
        raise last_exc
    return None


def fetch_binance_live_tickers(timeout: int = 8) -> Dict[str, Dict[str, float]]:
    out: Dict[str, Dict[str, float]] = {}
    try:
        data = _http_get_json("/api/v3/ticker/24hr", timeout=timeout)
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
                vol_q = safe_float(row.get("quoteVolume"), 0.0)
                if last_p > 0:
                    out[coin] = {
                        "precio": last_p,
                        "var_24h_pct": round(chg_pct, 2),
                        "quote_vol_24h": vol_q,
                    }
    except Exception as exc:
        logger.debug("No se pudo consultar ticker vivo Binance (%s); se usan datos locales.", exc)
    return out


def fetch_binance_full_microstructure(coin: str, timeout: int = 5) -> Optional[Dict[str, Any]]:
    """Consulta en vivo velas 5m (alineación, Vol 5m, Taker Buy %), velas 1h (BB 1H %) y Depth (OB Ratio)."""
    sym = f"{coin}USDT"
    try:
        klines_5m = _http_get_json(f"/api/v3/klines?symbol={sym}&interval=5m&limit=105", timeout=timeout)
        if not isinstance(klines_5m, list) or len(klines_5m) < 30:
            return None

        closes = [safe_float(k[4], 0.0) for k in klines_5m]
        vols = [safe_float(k[5], 0.0) for k in klines_5m]
        taker_vols = [safe_float(k[9], 0.0) for k in klines_5m]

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

        bb_1h_pct = 0.0
        try:
            klines_1h = _http_get_json(f"/api/v3/klines?symbol={sym}&interval=1h&limit=25", timeout=timeout)
            if isinstance(klines_1h, list) and len(klines_1h) >= 20:
                c1h = [safe_float(k[4], 0.0) for k in klines_1h[-20:]]
                sma20 = sum(c1h) / len(c1h)
                if sma20 > 0:
                    var_sum = sum((x - sma20) ** 2 for x in c1h) / len(c1h)
                    std20 = math.sqrt(var_sum)
                    upper = sma20 + 2.0 * std20
                    lower = sma20 - 2.0 * std20
                    bb_1h_pct = round(((upper - lower) / sma20) * 100.0, 2)
        except Exception:
            bb_1h_pct = 0.0

        ob_ratio = 0.0
        try:
            depth = _http_get_json(f"/api/v3/depth?symbol={sym}&limit=20", timeout=timeout)
            if isinstance(depth, dict):
                bids = depth.get("bids") or []
                asks = depth.get("asks") or []
                bid_notional = sum(safe_float(b[0]) * safe_float(b[1]) for b in bids[:20])
                ask_notional = sum(safe_float(a[0]) * safe_float(a[1]) for a in asks[:20])
                if ask_notional > 0:
                    ob_ratio = round(bid_notional / ask_notional, 2)
        except Exception:
            ob_ratio = 0.0

        return {
            "precio": last_c,
            "vol_5m_mult": vol_mult,
            "taker_buy_pct": taker_pct,
            "alineacion_5m": f"{pts}/4",
            "bb_1h": bb_1h_pct,
            "ob_ratio": ob_ratio,
        }
    except Exception:
        return None


def fetch_microstructure_batch(coins: List[str], max_workers: int = 12) -> Dict[str, Dict[str, Any]]:
    unique_coins: List[str] = []
    seen: Set[str] = set()
    for c in coins:
        nc = normalize_coin(c)
        if nc and nc not in seen:
            seen.add(nc)
            unique_coins.append(nc)

    results: Dict[str, Dict[str, Any]] = {}
    if not unique_coins:
        return results

    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        future_map = {executor.submit(fetch_binance_full_microstructure, c): c for c in unique_coins}
        for fut in as_completed(future_map):
            coin = future_map[fut]
            try:
                data = fut.result()
                if data:
                    results[coin] = data
            except Exception:
                continue
    return results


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
    blindaje_caz: float = 0.0,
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
    bonus_blindaje = 6.0 if blindaje_caz >= 90.0 else (3.0 if blindaje_caz >= 75.0 else 0.0)
    comp_exec = 15.0 if precio > 0 else 5.0
    total = comp_hist + comp_flow + comp_struct + comp_radar + bonus_blindaje + comp_exec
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
    blindaje_caz: float = 0.0,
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
        taker_pts = min(20.0, (taker - 45.0) * 0.65)
        vol_pts = min(16.0, min(vol_5m, 20.0) * 1.1)
    else:
        taker_pts = max(-8.0, (taker - 50.0) * 0.25)
        vol_pts = min(4.0, min(vol_5m, 5.0) * 0.4)

    rr_ratio = abs(tp1_pct / riesgo_pct) if abs(riesgo_pct) > 0.1 else 2.5
    rr_pts = min(10.0, max(2.0, rr_ratio * 2.0)) + min(6.0, wins_8pct * 2.0)
    mom_fine = max(-1.5, min(2.5, var_24h * 0.25))
    vr_bonus = 3.5 if es_carril_vr else 0.0
    caz_bonus = 5.5 if blindaje_caz >= 90.0 else (2.5 if blindaje_caz >= 75.0 else 0.0)

    total = comp_pts + al_pts + taker_pts + vol_pts + rr_pts + mom_fine + vr_bonus + caz_bonus
    return round(max(5.0, min(99.9, total)), 1)


def calcular_urgencia_explotar(
    bb_1h: float,
    al_5m: str,
    vol_5m: float,
    taker: float,
    ob_ratio: float,
    pot_pg: float,
    es_carril_vr: bool = False,
    blindaje_caz: float = 0.0,
) -> float:
    al_ratio = parse_align_ratio(al_5m)
    if 0.0 < bb_1h <= 2.5:
        pts_bb = 32.0
    elif 2.5 < bb_1h <= 4.5:
        pts_bb = 27.0
    elif 4.5 < bb_1h <= 6.5:
        pts_bb = 22.0
    elif 6.5 < bb_1h <= 8.5:
        pts_bb = 15.0
    else:
        pts_bb = 7.0

    if taker >= 52.0:
        pts_taker = min(22.0, (taker - 48.0) * 0.65)
    else:
        pts_taker = max(0.0, (taker - 40.0) * 0.20)
    pts_ob = min(8.0, max(0.0, (ob_ratio - 1.0) * 3.5))

    if taker >= 52.0:
        pts_vol = min(18.0, min(vol_5m, 15.0) * 1.4)
    else:
        pts_vol = min(5.0, min(vol_5m, 10.0) * 0.4)

    pts_al = al_ratio * 12.0
    pts_vr = 4.0 if es_carril_vr else 0.0
    pts_caz = 4.5 if blindaje_caz >= 90.0 else 0.0
    pts_pg = min(4.0, pot_pg * 0.05)

    urg = pts_bb + pts_taker + pts_ob + pts_vol + pts_al + pts_vr + pts_caz + pts_pg
    return round(max(10.0, min(99.5, urg)), 1)


def generar_consejo_entrada_ganadoras(
    precio: float,
    sl_val: float,
    tp1_val: float,
    bb_1h: float,
    al_5m: str,
    vol_5m: float,
    taker: float,
    ob_ratio: float,
    wins_8pct: int,
    es_carril_vr: bool,
    rol_pg: str,
    blindaje_caz: float = 0.0,
) -> str:
    cebo_2pct = precio * 0.980 if precio > 0 else 0.0
    cebo_15pct = precio * 0.985 if precio > 0 else 0.0
    al_ratio = parse_align_ratio(al_5m)
    vr_tag = " + Carril V->R" if es_carril_vr else ""
    caz_tag = f" + Cazador {blindaje_caz:.0f}%" if blindaje_caz >= 90.0 else ""
    hist_tag = f" ({wins_8pct}W hist)" if wins_8pct > 0 else ""

    if "LISTA TRADER" in rol_pg:
        if al_ratio >= 0.50 and vol_5m >= 1.5 and taker >= 60.0:
            return (
                f"🎯 PATRÓN P6+P2 (73.8% win{vr_tag}{caz_tag}{hist_tag}): Entrar Spot en ventana <=10m "
                f"o escalonar 50% mercado ({fmt_price(precio)}) + 50% cebo -1.5% ({fmt_price(cebo_15pct)}) | "
                f"SL {fmt_price(sl_val)} -> TP1 {fmt_price(tp1_val)}"
            )
        return (
            f"🎯 PATRÓN P6+P3 (73.8% win{vr_tag}{caz_tag}{hist_tag}): Taker {taker:.0f}% en caja BB {bb_1h:.1f}%; "
            f"esperar vela 5m >=2/4 o dejar Limit cebo -2.0% ({fmt_price(cebo_2pct)}) | "
            f"SL {fmt_price(sl_val)} -> TP1 {fmt_price(tp1_val)}"
        )

    if "RELEVO URGENTE" in rol_pg:
        if vol_5m >= 1.5 and taker < 52.0:
            return (
                f"⏳ RELEVO EN CAJA EXTREMA (BB {bb_1h:.1f}%{vr_tag}{caz_tag}): Volumen sin demanda (Taker {taker:.0f}% <52%); "
                f"NO perseguir, esperar giro Taker >=58% o cebo -2.0% ({fmt_price(cebo_2pct)})"
            )
        if al_ratio >= 0.50 and vol_5m < 1.5:
            return (
                f"🔥 RELEVO LISTO POR ESTRUCTURA ({al_5m} • BB {bb_1h:.1f}%{vr_tag}{caz_tag}): "
                f"Falta ignición Vol 5m >=1.5x (P6: 73.8% win); preparar orden Limit en {fmt_price(cebo_15pct)}"
            )
        ob_txt = f" • OB {ob_ratio:.2f}x" if ob_ratio >= 1.43 else ""
        return (
            f"🔥 RELEVO URGENTE P2+P3 (67.3% win{vr_tag}{caz_tag}{ob_txt}): Caja BB {bb_1h:.1f}% lista para estallar; "
            f"dejar cebo Limit -2.0% ({fmt_price(cebo_2pct)}) y activar al cruzar Vol >=1.5x + Taker >=58%"
        )

    if vol_5m >= 1.5 and taker < 52.0:
        return (
            f"🛑 FILTRO ANTI-TRAMPA{caz_tag}: Vol {vol_5m:.1f}x con Taker {taker:.0f}% (<52% demanda); "
            f"esperar absorción sobre soporte antes de cargar"
        )

    return (
        f"🧠 VIGILANCIA P2 (53.5% win{vr_tag}{caz_tag}): Lateralizando en caja BB {bb_1h:.1f}%; "
        f"esperar consolidación y cruce Taker >=55% + Vol >=1.5x"
    )


def clasificar_bloques_ab(
    bb_1h: float,
    al_5m: str,
    vol_5m: float,
    taker: float,
    pot_pg: float,
    urgencia_pct: float,
    var_24h: float = 0.0,
    blindaje_caz: float = 0.0,
) -> Tuple[str, str, str, str]:
    al_ratio = parse_align_ratio(al_5m)
    if 0.0 < bb_1h <= 5.5:
        comp_lbl = "COMPRESIÓN EXTREMA (P1)"
    elif 5.5 < bb_1h <= 9.0:
        comp_lbl = "COMPRESIÓN ALTA (P2)"
    elif 9.0 < bb_1h <= 13.0:
        comp_lbl = "COMPRESIÓN MEDIA (P3)"
    else:
        comp_lbl = "EXPANSIÓN / VIGILANCIA"

    no_estirada = var_24h <= 14.0
    cond_disparo_5m = (0.0 < bb_1h <= 6.5) and al_ratio >= 0.50 and vol_5m >= 1.5 and taker >= 60.0 and no_estirada
    cond_ignicion_fuerte = (0.0 < bb_1h <= 6.5) and vol_5m >= 3.0 and taker >= 65.0 and pot_pg >= 68.0 and no_estirada
    cond_cazador_ignicion = (blindaje_caz >= 90.0) and (0.0 < bb_1h <= 7.5) and al_ratio >= 0.50 and taker >= 58.0 and no_estirada

    if cond_disparo_5m or cond_ignicion_fuerte or cond_cazador_ignicion:
        rol_pg = "🎯 LISTA TRADER • ENTRADA ACTIVA"
        bloque_tag = "LISTA TRADER • DISPARO / CEBO ACTIVO"
        trader_lbl = (
            "DISPARO SPOT 5M • SL/TP1 LISTOS"
            if (cond_disparo_5m or cond_cazador_ignicion)
            else "IGNICIÓN COMPRADORA • CEBO / CRUCE 5M"
        )
        return rol_pg, bloque_tag, comp_lbl, trader_lbl

    cond_relevo = no_estirada and (
        urgencia_pct >= 62.0
        or pot_pg >= 54.5
        or ((blindaje_caz >= 90.0) and (0.0 < bb_1h <= 9.5) and taker >= 52.0)
        or ((0.0 < bb_1h <= 3.0) and (al_ratio >= 0.50 or taker >= 54.0))
        or ((0.0 < bb_1h <= 6.5) and vol_5m >= 1.5 and taker >= 52.0)
    )
    if cond_relevo:
        rol_pg = "🔥 RELEVO URGENTE • POR EXPLOTAR"
        bloque_tag = "RELEVO URGENTE • COLA CALIENTE TRADER"
        if vol_5m >= 1.5 and taker < 52.0:
            trader_lbl = "URGENTE EN CAJA • ESPERAR TAKER >=55%"
        elif al_ratio >= 0.50 and vol_5m < 1.5:
            trader_lbl = "URGENTE POR ESTRUCTURA • FALTA VOL 5M"
        else:
            trader_lbl = "RELEVO INMINENTE • PREPARAR LIMIT / 5M"
        return rol_pg, bloque_tag, comp_lbl, trader_lbl

    rol_pg = "🧠 EN CAJA • VIGILANCIA"
    bloque_tag = "EN CAJA • SEGUIMIENTO COMPRESIÓN"
    if vol_5m >= 1.5 and taker < 52.0:
        trader_lbl = "EN CAJA • VOLUMEN SIN DEMANDA (TAKER <52%)"
    else:
        trader_lbl = "EN CAJA • ESPERAR FLUJO 5M"
    return rol_pg, bloque_tag, comp_lbl, trader_lbl


def construir_dashboard_url(coin: str, price: float, change_24h: float) -> str:
    c = normalize_coin(coin)
    base = DASHBOARD_BASE_URL if DASHBOARD_BASE_URL.endswith("/") else f"{DASHBOARD_BASE_URL}/"
    return f"{base}?coin={quote(c)}&price={price}&change={change_24h}"


def escribir_json_atomico(target_path: Path, payload: Any) -> None:
    target_path.parent.mkdir(parents=True, exist_ok=True)
    raw = json.dumps(payload, ensure_ascii=False, indent=2)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{target_path.name}.", suffix=".tmp", dir=str(target_path.parent))
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            fh.write(raw)
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(str(tmp_path), str(target_path))
    except Exception:
        try:
            if tmp_path.exists():
                tmp_path.unlink()
        except Exception:
            pass
        raise


def parse_telegram_target(raw_target: str, raw_topic: Optional[int] = None) -> Tuple[str, Optional[int]]:
    s = (raw_target or DEFAULT_CHAT_ID).strip()
    m = re.search(r"t\.me/c/(\d+)(?:/(\d+))?", s)
    if m:
        cid = f"-100{m.group(1)}"
        tid = raw_topic if raw_topic is not None else (int(m.group(2)) if m.group(2) else DEFAULT_TOPIC_ID)
        return cid, tid
    return s, (raw_topic if raw_topic is not None else DEFAULT_TOPIC_ID)


def send_telegram_document(
    token: str,
    chat_id: str,
    topic_id: Optional[int],
    file_path: Path,
    caption: str = "",
    timeout: int = 25,
) -> bool:
    if not token or not chat_id or not file_path.exists():
        return False
    boundary = f"----MatrizCentralV71{int(time.time() * 1000)}"
    body = bytearray()
    fields: Dict[str, Any] = {"chat_id": chat_id}
    if topic_id is not None:
        fields["message_thread_id"] = topic_id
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
    req = urllib.request.Request(
        f"https://api.telegram.org/bot{token}/sendDocument",
        data=bytes(body),
        headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        resp.read()
    return True


def send_telegram_message(
    token: str,
    chat_id: str,
    topic_id: Optional[int],
    text: str,
    timeout: int = 20,
) -> bool:
    if not token or not chat_id or not text:
        return False
    payload: Dict[str, Any] = {
        "chat_id": chat_id,
        "text": text[:4096],
        "disable_web_page_preview": True,
    }
    if topic_id is not None:
        payload["message_thread_id"] = topic_id
    req = urllib.request.Request(
        f"https://api.telegram.org/bot{token}/sendMessage",
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        resp.read()
    return True


def _extraer_metricas_item(item: Dict[str, Any]) -> Dict[str, Any]:
    tf15 = item.get("timeframes", {}).get("15m", {}) if isinstance(item.get("timeframes"), dict) else {}
    tf1h = item.get("timeframes", {}).get("1h", {}) if isinstance(item.get("timeframes"), dict) else {}
    ob = item.get("libro_ordenes", {}) if isinstance(item.get("libro_ordenes"), dict) else {}

    precio = safe_float(
        item.get("precio")
        if item.get("precio") is not None
        else (item.get("precio_actual") if item.get("precio_actual") is not None else item.get("precio_inicial")),
        0.0,
    )
    var_24h = safe_float(
        item.get("cambio_24h_pct")
        if item.get("cambio_24h_pct") is not None
        else (item.get("var_24h_pct") if item.get("var_24h_pct") is not None else item.get("var_24h")),
        0.0,
    )

    bb_raw = item.get("bb_1h")
    if bb_raw is None:
        bb_raw = tf1h.get("bollinger", {}).get("width_pct") if isinstance(tf1h.get("bollinger"), dict) else None
    bb_1h = safe_float(bb_raw, 0.0)

    vol_raw = item.get("vol_5m_mult")
    if vol_raw is None:
        vol_raw = tf15.get("vol_ratio") or tf1h.get("vol_ratio") or item.get("vol_1h")
    vol_5m_mult = safe_float(vol_raw, 0.0)

    taker_raw = item.get("taker_buy_pct")
    if taker_raw is None:
        taker_raw = ob.get("taker_buy_pct") or item.get("taker_buy")
    if taker_raw is None and ob.get("imbalance_bid_ask") is not None:
        imb = safe_float(ob.get("imbalance_bid_ask"), 1.0)
        taker_raw = round(min(95.0, max(5.0, (imb / (1.0 + imb)) * 100.0)), 1)
    taker_buy_pct = safe_float(taker_raw, 0.0)
    ob_ratio = safe_float(item.get("ob_ratio") or ob.get("imbalance_bid_ask"), 0.0)

    al_raw = str(item.get("alineacion_5m") or "").strip()
    if not al_raw or al_raw in ("-", "N/A", "0/4", "nan", "None"):
        al_5m = ""
    else:
        al_5m = al_raw

    coin = normalize_coin(item.get("coin") or item.get("symbol") or item.get("moneda"))
    return {
        "precio": precio,
        "cambio_24h_pct": round(var_24h, 2),
        "alineacion_5m": al_5m,
        "bb_1h": round(bb_1h, 2),
        "vol_5m_mult": round(vol_5m_mult, 2),
        "taker_buy_pct": round(taker_buy_pct, 1),
        "ob_ratio": round(ob_ratio, 2),
        "dashboard_url": construir_dashboard_url(coin, precio, round(var_24h, 2)),
    }


def _resolver_libro_auditoria(v13_xlsx: Path) -> Optional[Path]:
    if v13_xlsx and v13_xlsx.exists():
        return v13_xlsx
    for fallback_name in (
        "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v12_TESOROS_CICLO.xlsx",
        "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v13_MATRIZ_CENTRAL.xlsx",
        "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v12_TESOROS_CICLO (6).xlsx",
        "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v12_TESOROS_CICLO (26).xlsx",
    ):
        fb = Path(fallback_name)
        if fb.exists():
            logger.info("No se halló %s; usando respaldo %s.", v13_xlsx.name, fb.name)
            return fb
    return None


def _resolver_libro_cazador(cazador_xlsx: Path) -> Optional[Path]:
    if cazador_xlsx and cazador_xlsx.exists():
        return cazador_xlsx
    for fallback_name in (
        "HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx",
        "HISTORICO_CAZADOR_TACTICO_MAESTRO_V5.xlsx",
        "HISTORICO_CAZADOR_TACTICO.xlsx",
    ):
        fb = Path(fallback_name)
        if fb.exists():
            logger.info("Usando libro Cazador Táctico %s.", fb.name)
            return fb
    globs = sorted(glob.glob("*HISTORICO_CAZADOR_TACTICO*.xlsx"))
    if globs:
        return Path(globs[0])
    return None


def _leer_tabla_por_cabecera(xls: pd.ExcelFile, sheet_name: str, required_cols: Set[str], max_scan: int = 20) -> pd.DataFrame:
    if sheet_name not in xls.sheet_names:
        return pd.DataFrame()
    raw_df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
    header_idx: Optional[int] = None
    for idx in range(min(max_scan, len(raw_df))):
        vals = {str(x).strip() for x in raw_df.iloc[idx].values if pd.notna(x)}
        if required_cols.issubset(vals):
            header_idx = idx
            break
    if header_idx is None:
        return pd.DataFrame()
    df = pd.read_excel(xls, sheet_name=sheet_name, header=header_idx)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def cargar_cazador_tactico_v6(
    cazador_xlsx: Path,
    reporte_tactico_json: Path = DEFAULT_REPORTE_TACTICO_JSON,
) -> Dict[str, Any]:
    """Lee el radar activo (`2_RADAR_ACTIVO_IA`), histórico maestro (`3_REGISTRO_MAESTRO`),
    graduadas (`7_SEGUIMIENTO_GRADUADAS_30D`), bitácora ganadoras (`11_BITACORA_GANADORAS_VIVO`)
    y el JSON `reporte_ia_tactico.json` generado por Cazador Táctico V6."""
    out: Dict[str, Any] = {
        "radar_activo": {},
        "rojas_graduadas": [],
        "amarillas_radar": [],
        "verdes_radar": [],
        "historial_maestro": {},
        "graduadas_30d": {},
        "ganadoras_bitacora": [],
        "fuente_nombre": "",
    }

    if reporte_tactico_json and reporte_tactico_json.exists():
        try:
            rj = json.loads(reporte_tactico_json.read_text(encoding="utf-8"))
            if isinstance(rj, dict):
                out["fuente_nombre"] = reporte_tactico_json.name
                for item in rj.get("senales_activas_evaluadas", []):
                    coin = normalize_coin(item.get("ticker"))
                    if not coin:
                        continue
                    etapa = normalize_color(item.get("etapa_base") or item.get("etapa_actual"))
                    blindaje = normalize_pct_scale(item.get("blindaje_pct"), 50.0)
                    accion = str(item.get("accion_matriz") or "").strip()
                    p_ini = safe_float(item.get("precio_inicio"), 0.0)
                    p_act = safe_float(item.get("precio_actual"), 0.0)
                    pasa_pre = (etapa == "ROJO") or ("PASA A PRE-EXPLOSIÓN" in accion.upper())
                    out["radar_activo"][coin] = {
                        "moneda": coin,
                        "etapa": etapa or "VERDE",
                        "blindaje_pct": blindaje,
                        "precio_inicio": p_ini,
                        "precio_actual": p_act or p_ini,
                        "estructura_1d": str(item.get("estructura_1d") or "").strip(),
                        "fib_tag": str(item.get("fib_tag") or "").strip(),
                        "accion_matriz": accion,
                        "dictamen_ia": str(item.get("dictamen_ia") or "").strip(),
                        "graduada_hoy": bool(item.get("graduada_hoy", False)),
                        "pasa_preexplosion": pasa_pre,
                    }
        except Exception as exc:
            logger.warning("No se pudo leer %s: %s", reporte_tactico_json.name, exc)

    resolved_caz = _resolver_libro_cazador(cazador_xlsx)
    if resolved_caz is None or not resolved_caz.exists():
        return out

    out["fuente_nombre"] = resolved_caz.name
    try:
        xls_c = pd.ExcelFile(resolved_caz)
    except Exception as exc:
        logger.warning("No se pudo abrir %s: %s", resolved_caz, exc)
        return out

    # 1. Leer 2_RADAR_ACTIVO_IA (universo activo completo de Cazador V6)
    df_r2 = _leer_tabla_por_cabecera(xls_c, "2_RADAR_ACTIVO_IA", {"MONEDA", "ETAPA"})
    if not df_r2.empty:
        for _, row in df_r2.iterrows():
            coin = normalize_coin(row.get("MONEDA"))
            if not coin:
                continue
            etapa = normalize_color(row.get("ETAPA"))
            blindaje = normalize_pct_scale(row.get("BLINDAJE %"), 50.0)
            p_ini = safe_float(row.get("PRECIO INICIO"), 0.0)
            p_act = safe_float(row.get("PRECIO ACTUAL"), 0.0)
            accion = str(row.get("ACCIÓN MATRIZ") or "").strip()
            dictamen = str(row.get("DICTAMEN ASISTENTE IA") or "").strip()
            pasa_pre = (etapa == "ROJO") or ("PASA A PRE-EXPLOSIÓN" in accion.upper())
            grad_hoy = "GRADUADA HOY" in dictamen.upper()

            rep_m = re.search(r"Rep Hist:\s*(\d+)", dictamen)
            rep_hist = int(rep_m.group(1)) if rep_m else 0

            existing = out["radar_activo"].get(coin, {})
            out["radar_activo"][coin] = {
                "moneda": coin,
                "etapa": etapa or existing.get("etapa", "VERDE"),
                "blindaje_pct": max(blindaje, safe_float(existing.get("blindaje_pct"), 0.0)),
                "precio_inicio": p_ini or safe_float(existing.get("precio_inicio"), 0.0),
                "precio_actual": p_act or p_ini or safe_float(existing.get("precio_actual"), 0.0),
                "estructura_1d": str(row.get("ESTRUCTURA 1D") or existing.get("estructura_1d") or "").strip(),
                "fib_tag": str(row.get("VENTANA SIMILITUD") or existing.get("fib_tag") or "").strip(),
                "accion_matriz": accion or existing.get("accion_matriz", ""),
                "dictamen_ia": dictamen or existing.get("dictamen_ia", ""),
                "graduada_hoy": grad_hoy or bool(existing.get("graduada_hoy", False)),
                "pasa_preexplosion": pasa_pre or bool(existing.get("pasa_preexplosion", False)),
                "rep_hist": rep_hist,
            }

    for coin, info in out["radar_activo"].items():
        if info["etapa"] == "ROJO" or info["pasa_preexplosion"]:
            out["rojas_graduadas"].append(coin)
        elif info["etapa"] == "AMARILLO":
            out["amarillas_radar"].append(coin)
        else:
            out["verdes_radar"].append(coin)

    # 2. Leer 3_REGISTRO_MAESTRO (tomando ÚLTIMA detección real, recurrencia total y máximo histórico)
    df_c = _leer_tabla_por_cabecera(xls_c, "3_REGISTRO_MAESTRO", {"Moneda"})
    if not df_c.empty:
        for _, row in df_c.iterrows():
            coin = normalize_coin(row.get("Moneda"))
            if not coin:
                continue
            p_ini = safe_float(row.get("Precio Inicial ($)"), 0.0)
            p_max = safe_float(row.get("Precio Máximo ($)"), 0.0)
            chg = safe_float(row.get("Var. 24h Detec. (%)"), 0.0)
            vol_1h = safe_float(row.get("Vol. 1h (x)"), 0.0)
            taker = safe_float(row.get("Taker Buy (%)"), 50.0)
            cat = normalize_color(row.get("Catalogación"))
            fecha_str = str(row.get("Fecha") or "")[:10]
            max_gain_row = ((p_max - p_ini) / p_ini * 100.0) if (p_ini > 0 and p_max > p_ini) else 0.0

            prev = out["historial_maestro"].get(coin)
            if prev is None:
                out["historial_maestro"][coin] = {
                    "moneda": coin,
                    "precio": p_ini,
                    "var_24h_pct": chg,
                    "vol_1h": vol_1h,
                    "taker_buy_pct": taker,
                    "catalogacion": cat,
                    "ultima_fecha": fecha_str,
                    "reps_cazador": 1,
                    "max_subida_pct": round(max_gain_row, 2),
                }
            else:
                prev["reps_cazador"] += 1
                if p_ini > 0:
                    prev["precio"] = p_ini
                prev["var_24h_pct"] = chg
                if vol_1h > 0:
                    prev["vol_1h"] = vol_1h
                if taker > 0:
                    prev["taker_buy_pct"] = taker
                if cat:
                    prev["catalogacion"] = cat
                if fecha_str:
                    prev["ultima_fecha"] = fecha_str
                if max_gain_row > prev["max_subida_pct"]:
                    prev["max_subida_pct"] = round(max_gain_row, 2)

    # 3. Leer 7_SEGUIMIENTO_GRADUADAS_30D
    df_g30 = _leer_tabla_por_cabecera(xls_c, "7_SEGUIMIENTO_GRADUADAS_30D", {"Moneda"})
    if not df_g30.empty:
        for _, row in df_g30.iterrows():
            coin = normalize_coin(row.get("Moneda"))
            if not coin:
                continue
            prob_ia = normalize_pct_scale(row.get("Prob. IA (%)"), 90.0)
            p_grad = safe_float(row.get("Precio Graduación ($)"), 0.0)
            p_max = safe_float(row.get("Precio Máx. Alcanzado ($)"), 0.0)
            sub_pct = ((p_max - p_grad) / p_grad * 100.0) if (p_grad > 0 and p_max > p_grad) else 0.0
            out["graduadas_30d"][coin] = {
                "moneda": coin,
                "prob_ia_pct": prob_ia,
                "precio_grad": p_grad,
                "max_subida_pct": round(sub_pct, 2),
                "estado": str(row.get("Estado Objetivo (Seguimiento 30d)") or "").strip(),
            }

    # 4. Leer 11_BITACORA_GANADORAS_VIVO (ganadoras más recientes)
    if "11_BITACORA_GANADORAS_VIVO" in xls_c.sheet_names:
        try:
            raw_11 = pd.read_excel(xls_c, sheet_name="11_BITACORA_GANADORAS_VIVO", header=None)
            hdr_11: Optional[int] = None
            for idx in range(min(25, len(raw_11))):
                vals = {str(x).strip().upper() for x in raw_11.iloc[idx].values if pd.notna(x)}
                if "MONEDA" in vals and ("SUBIDA (%)" in vals or "SUBIDA DÍA (%)" in vals or "VAR (%)" in vals):
                    hdr_11 = idx
                    break
            if hdr_11 is not None:
                df_11 = pd.read_excel(xls_c, sheet_name="11_BITACORA_GANADORAS_VIVO", header=hdr_11)
                df_11.columns = [str(c).strip() for c in df_11.columns]
                sub_col = next(
                    (c for c in df_11.columns if "SUBIDA" in c.upper() or "VAR" in c.upper() or "%" in c.upper()),
                    None,
                )
                if sub_col:
                    for _, row in df_11.head(40).iterrows():
                        coin = normalize_coin(row.get("Moneda") or row.get("MONEDA"))
                        if not coin:
                            continue
                        pct_v = normalize_pct_scale(row.get(sub_col), 0.0)
                        if pct_v > 0:
                            out["ganadoras_bitacora"].append({"coin": coin, "subida_hoy_pct": pct_v})
        except Exception:
            pass

    logger.info(
        "Cazador Táctico V6 (%s) sincronizado: %d activas (%d Rojas Graduadas, %d Amarillas, %d Verdes) | %d monedas en historial.",
        out["fuente_nombre"],
        len(out["radar_activo"]),
        len(out["rojas_graduadas"]),
        len(out["amarillas_radar"]),
        len(out["verdes_radar"]),
        len(out["historial_maestro"]),
    )
    return out


def cargar_auditoria_espejo(audit_path: Optional[Path]) -> Dict[str, Any]:
    res: Dict[str, Any] = {
        "espejo_cazador": {},
        "base_maestra": {},
        "verdes_limpios": {},
        "amarillas_hist": {},
        "rojas_hist": {},
        "verde_a_roja_5c": {},
        "comprimidas_5b": {},
        "pregatillo_6": {},
    }
    if audit_path is None or not audit_path.exists():
        return res

    try:
        xls = pd.ExcelFile(audit_path)
    except Exception as exc:
        logger.warning("No se pudo abrir libro auditoría %s: %s", audit_path, exc)
        return res

    df_10b = _leer_tabla_por_cabecera(xls, "10B_ESPEJO_CAZADOR_TACTICO", {"Moneda", "Reps_Cazador"})
    if not df_10b.empty:
        for _, row in df_10b.iterrows():
            coin = normalize_coin(row.get("Moneda"))
            if not coin:
                continue
            res["espejo_cazador"][coin] = {
                "moneda": coin,
                "reps_cazador": safe_int(row.get("Reps_Cazador"), 0),
                "veces_verde": safe_int(row.get("Veces_VERDE"), 0),
                "veces_amarilla": safe_int(row.get("Veces_AMARILLA"), 0),
                "veces_roja": safe_int(row.get("Veces_ROJA"), 0),
                "1ra_fecha_cazador": str(row.get("1ra_Fecha_Cazador") or "").strip(),
                "max_subida_pct": safe_float(row.get("Max_Subida_Pct"), 0.0),
                "estado_alineacion": str(row.get("Estado_Alineacion") or "").strip(),
            }

    df_bm = _leer_tabla_por_cabecera(xls, "1_BASE_MAESTRA_480", {"Ticker", "En_Radar_PreExp", "Bloque_Actual"})
    if not df_bm.empty:
        for _, row in df_bm.iterrows():
            coin = normalize_coin(row.get("Ticker"))
            if not coin:
                continue
            en_radar = str(row.get("En_Radar_PreExp") or "").strip().upper() in ("SÍ", "SI", "YES", "1", "TRUE")
            bloque = normalize_color(row.get("Bloque_Actual"))
            f_verde = str(row.get("1ra_Fecha_Verde") or "").strip()
            f_caz = str(row.get("1ra_Fecha_Cazador") or "").strip()
            p_base_v = safe_float(row.get("Precio_Base_Verde"), 0.0)
            p_act = safe_float(row.get("Precio_Actual"), 0.0)
            apar = safe_int(row.get("Total_Apariciones"), 0)
            wins8 = safe_int(row.get("Wins_8Pct"), 0)
            max_sub = safe_float(row.get("Max_Subida_Hist_Pct"), 0.0)

            tiene_origen_limpio = (
                coin in res["espejo_cazador"]
                or is_valid_date_str(f_verde)
                or is_valid_date_str(f_caz)
                or (p_base_v > 0 and apar > 0)
            )
            if not en_radar or not tiene_origen_limpio:
                continue

            res["base_maestra"][coin] = {
                "moneda": coin,
                "bloque_actual": bloque or "VERDE",
                "estado_auditoria": str(row.get("Estado_Auditoria") or "").strip().upper(),
                "1ra_fecha_cazador": f_caz if is_valid_date_str(f_caz) else "",
                "1ra_fecha_verde": f_verde if is_valid_date_str(f_verde) else "",
                "ruta_colores": str(row.get("Ruta_Colores") or "").strip(),
                "total_apariciones": apar,
                "veces_en_roja": safe_int(row.get("Veces_en_Roja"), 0),
                "wins_8pct": wins8,
                "max_subida_hist_pct": max_sub,
                "precio_base_verde": p_base_v,
                "precio_actual": p_act,
                "ob_ratio": safe_float(row.get("OB_Ratio"), 0.0),
                "rsi_1h": safe_float(row.get("RSI_1H"), 0.0),
                "reps_cazador": res["espejo_cazador"].get(coin, {}).get("reps_cazador", apar),
            }

    df_v = _leer_tabla_por_cabecera(xls, "3_VERDES_ANALISIS", {"Ticker", "Ruta Colores", "Fecha Verde"})
    if not df_v.empty:
        for _, row in df_v.iterrows():
            coin = normalize_coin(row.get("Ticker"))
            if not coin:
                continue
            f_v = str(row.get("Fecha Verde") or "").strip()
            p_v = safe_float(row.get("Precio Verde ($)"), 0.0)
            p_a = safe_float(row.get("Precio Actual ($)"), 0.0)
            v24 = safe_float(row.get("Var 24h (%)"), 0.0)
            if abs(v24) <= 1.5 and v24 != 0.0 and "Var 24h (%)" in df_v.columns:
                v24 = round(v24 * 100.0, 2)
            if is_valid_date_str(f_v) or p_v > 0 or coin in res["espejo_cazador"]:
                res["verdes_limpios"][coin] = {
                    "moneda": coin,
                    "fecha_verde": f_v if is_valid_date_str(f_v) else "",
                    "ruta_colores": str(row.get("Ruta Colores") or "").strip(),
                    "estado": str(row.get("Estado") or "").strip().upper(),
                    "precio_verde": p_v,
                    "precio_actual": p_a,
                    "var_24h_pct": v24,
                }

    df_am = _leer_tabla_por_cabecera(xls, "4_AMARILLAS_ANALISIS", {"Moneda", "Clasificacion_Historial"})
    if not df_am.empty:
        for _, row in df_am.iterrows():
            coin = normalize_coin(row.get("Moneda"))
            if not coin:
                continue
            res["amarillas_hist"][coin] = {
                "moneda": coin,
                "clasificacion": str(row.get("Clasificacion_Historial") or "").strip(),
                "paso_por_verde": str(row.get("Paso_Por_Verde_En_Cazador") or "").strip().upper(),
                "estado_resultado": str(row.get("Estado_Resultado") or "").strip().upper(),
            }

    df_rj = _leer_tabla_por_cabecera(xls, "5_ROJAS_Y_COMPRIMIDAS", {"Moneda", "Patron_Evolucion"})
    if not df_rj.empty:
        for _, row in df_rj.iterrows():
            coin = normalize_coin(row.get("Moneda"))
            if not coin:
                continue
            res["rojas_hist"][coin] = {
                "moneda": coin,
                "patron": str(row.get("Patron_Evolucion") or "").strip(),
                "accion": str(row.get("Accion_Operativa") or "").strip(),
                "estado_resultado": str(row.get("Estado_Resultado") or "").strip().upper(),
            }

    df_5c = _leer_tabla_por_cabecera(xls, "5C_VERDE_A_ROJA", {"Moneda", "Tipo_Recorrido_V_a_R"})
    if not df_5c.empty:
        for _, row in df_5c.iterrows():
            coin = normalize_coin(row.get("Moneda"))
            if not coin:
                continue
            tipo_rec = str(row.get("Tipo_Recorrido_V_a_R") or "").strip()
            paso_am = str(row.get("Paso_Por_Amarilla") or "").strip().upper()
            ret_max = safe_float(row.get("Retorno_Max_Pct"), 0.0)
            ret_act = safe_float(row.get("Retorno_Actual_Pct"), 0.0)
            win8 = str(row.get("Win_8Pct") or "").strip().upper() == "SI"
            win15 = str(row.get("Win_15_5Pct") or "").strip().upper() == "SI"
            detalle = str(row.get("Detalle_Autopsia_Del_Dia") or "").strip()
            es_directa = ("DIRECTA" in tipo_rec.upper()) or (paso_am == "NO")

            prev = res["verde_a_roja_5c"].get(coin)
            if prev is None:
                res["verde_a_roja_5c"][coin] = {
                    "moneda": coin,
                    "tipo_recorrido": tipo_rec,
                    "es_directa": es_directa,
                    "paso_amarilla": paso_am or ("NO" if es_directa else "SI"),
                    "retorno_max_pct": ret_max,
                    "retorno_actual_pct": ret_act,
                    "wins_8pct": 1 if win8 else 0,
                    "wins_15_5pct": 1 if win15 else 0,
                    "eventos_vr": 1,
                    "fecha_ref": str(row.get("Fecha_Referencia") or "").strip(),
                    "dias": max(1, safe_int(row.get("Cantidad_de_Dias"), 1)),
                    "detalle": detalle,
                }
            else:
                prev["eventos_vr"] += 1
                if es_directa:
                    prev["es_directa"] = True
                    prev["tipo_recorrido"] = tipo_rec
                    prev["paso_amarilla"] = "NO"
                if ret_max > prev["retorno_max_pct"]:
                    prev["retorno_max_pct"] = ret_max
                if win8:
                    prev["wins_8pct"] += 1
                if win15:
                    prev["wins_15_5pct"] += 1
                if detalle and len(detalle) > len(prev["detalle"]):
                    prev["detalle"] = detalle

    df_5b = _leer_tabla_por_cabecera(xls, "5B_COMPRIMIDAS_TRADER", {"Moneda", "BB_Width_1H_Pct"})
    if not df_5b.empty:
        for _, row in df_5b.iterrows():
            coin = normalize_coin(row.get("Moneda"))
            if not coin:
                continue
            res["comprimidas_5b"][coin] = {
                "moneda": coin,
                "bb_1h": safe_float(row.get("BB_Width_1H_Pct"), 0.0),
                "indice_compresion": safe_float(row.get("Indice_Compresion"), 0.0),
                "urgencia_pct": safe_float(row.get("Urgencia_Pct"), 0.0),
                "precio": safe_float(row.get("Precio_Actual"), 0.0),
                "alineacion_5m": str(row.get("Alineacion_5m") or "").strip(),
                "vol_5m_mult": safe_float(row.get("Vol_5m_x"), 0.0),
                "ob_ratio": safe_float(row.get("OB_Ratio"), 0.0),
                "stop_loss": safe_float(row.get("SL_Sugerido"), 0.0),
                "tp1": safe_float(row.get("TP1_15_5_Pct"), 0.0),
                "dias": max(1, safe_int(row.get("Cantidad_de_Dias"), 1)),
            }

    df_6 = _leer_tabla_por_cabecera(xls, "6_PREGATILLO_5M_CARRIL2", {"Moneda", "Precio Actual"})
    if not df_6.empty:
        for _, row in df_6.iterrows():
            raw_m = str(row.get("Moneda") or "").strip()
            if raw_m.upper().startswith("2."):
                break
            coin = normalize_coin(raw_m)
            if not coin:
                continue
            raw_vol = row.get("Vol Surge 5m")
            has_vol = pd.notna(raw_vol) and str(raw_vol).strip() not in ("", "-", "N/A", "None")
            raw_taker = row.get("Taker Buy 5m %")
            has_taker = pd.notna(raw_taker) and str(raw_taker).strip() not in ("", "-", "N/A", "None")
            res["pregatillo_6"][coin] = {
                "moneda": coin,
                "precio": safe_float(row.get("Precio Actual"), 0.0),
                "bb_1h": safe_float(row.get("BB Width 1h %"), 0.0),
                "ob_ratio": safe_float(row.get("OB Ratio"), 0.0),
                "alineacion_5m": str(row.get("Alineación 5m") or "").strip(),
                "vol_5m_mult": safe_float(raw_vol, 0.0) if has_vol else None,
                "taker_buy_pct": safe_float(raw_taker, 0.0) if has_taker else None,
                "estado_5m_hoja": str(row.get("Estado Pre-Gatillo 5m") or "").strip(),
                "stop_loss": safe_float(row.get("Stop Loss"), 0.0),
                "tp1": safe_float(row.get("TP1 (+15.5%)"), 0.0),
                "wins_8pct": safe_int(row.get("Wins_8Pct_Hist"), 0),
            }

    return res


def cargar_estado_y_cadena(
    state_path: Path, signals_path: Path
) -> Tuple[Dict[str, Dict[str, Any]], Dict[str, List[Dict[str, Any]]]]:
    telemetria: Dict[str, Dict[str, Any]] = {}
    cadena: Dict[str, List[Dict[str, Any]]] = {
        "pregatillo_5m": [],
        "comprimidas": [],
        "ganadoras_hoy": [],
    }

    for jf in [signals_path, state_path]:
        if not jf or not jf.exists():
            continue
        try:
            data = json.loads(jf.read_text(encoding="utf-8"))
        except Exception as exc:
            logger.warning("No se pudo parsear %s: %s", jf.name, exc)
            continue

        if isinstance(data, dict):
            raw_activos = data.get("activos")
            if isinstance(raw_activos, list):
                for entry in raw_activos:
                    if not isinstance(entry, dict):
                        continue
                    c = normalize_coin(entry.get("coin") or entry.get("symbol") or entry.get("moneda"))
                    if not c:
                        continue
                    m_info = _extraer_metricas_item(entry)
                    m_info["coin"] = c
                    m_info["symbol"] = f"{c}USDT"
                    if "bloque" in entry or "color" in entry or "estado" in entry:
                        m_info["bloque_vivo"] = normalize_color(
                            entry.get("bloque") or entry.get("color") or entry.get("estado")
                        )
                    telemetria[c] = m_info

            c_node = data.get("cadena_v13") if isinstance(data.get("cadena_v13"), dict) else data.get("cadena_v12")
            if isinstance(c_node, dict):
                for sec in ("pregatillo_5m", "comprimidas", "ganadoras_hoy"):
                    lst = c_node.get(sec)
                    if isinstance(lst, list):
                        norm_lst: List[Dict[str, Any]] = []
                        seen_sec: Set[str] = set()
                        for entry in lst:
                            if not isinstance(entry, dict):
                                continue
                            c = normalize_coin(entry.get("coin") or entry.get("symbol") or entry.get("moneda"))
                            if not c or c in seen_sec:
                                continue
                            seen_sec.add(c)
                            m_info = _extraer_metricas_item(entry)
                            m_info["coin"] = c
                            m_info["symbol"] = f"{c}USDT"
                            for extra_k in (
                                "stop_loss",
                                "tp1",
                                "estado_cazador",
                                "precio_inicial",
                                "subida_hoy_pct",
                                "max_subida_hoy_pct",
                            ):
                                if extra_k in entry:
                                    m_info[extra_k] = entry[extra_k]
                            norm_lst.append(m_info)
                            if c not in telemetria:
                                telemetria[c] = dict(m_info)
                            else:
                                for mk in ("alineacion_5m", "bb_1h", "vol_5m_mult", "taker_buy_pct", "dashboard_url"):
                                    if telemetria[c].get(mk) in (None, "", 0, 0.0, "0/4") and m_info.get(mk) not in (
                                        None,
                                        "",
                                        0,
                                        0.0,
                                        "0/4",
                                    ):
                                        telemetria[c][mk] = m_info[mk]
                        if norm_lst:
                            cadena[sec] = norm_lst

    return telemetria, cadena


def _fusionar_metricas_espejo(
    coin: str,
    tel: Optional[Dict[str, Any]],
    bm: Optional[Dict[str, Any]],
    v_det: Optional[Dict[str, Any]],
    c5b: Optional[Dict[str, Any]],
    pg6: Optional[Dict[str, Any]],
    caz: Optional[Dict[str, Any]],
    vr5c: Optional[Dict[str, Any]] = None,
    caz_radar: Optional[Dict[str, Any]] = None,
    caz_grad: Optional[Dict[str, Any]] = None,
    live_tickers: Optional[Dict[str, Dict[str, float]]] = None,
    live_micro: Optional[Dict[str, Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    tel = tel or {}
    bm = bm or {}
    v_det = v_det or {}
    c5b = c5b or {}
    pg6 = pg6 or {}
    caz = caz or {}
    vr5c = vr5c or {}
    caz_radar = caz_radar or {}
    caz_grad = caz_grad or {}
    live_t = (live_tickers or {}).get(coin, {})
    mf = (live_micro or {}).get(coin, {})

    precio = (
        safe_float(mf.get("precio"), 0.0)
        or safe_float(live_t.get("precio"), 0.0)
        or safe_float(caz_radar.get("precio_actual"), 0.0)
        or safe_float(tel.get("precio"), 0.0)
        or safe_float(pg6.get("precio"), 0.0)
        or safe_float(c5b.get("precio"), 0.0)
        or safe_float(caz.get("precio"), 0.0)
        or safe_float(bm.get("precio_actual"), 0.0)
        or safe_float(v_det.get("precio_actual"), 0.0)
        or safe_float(bm.get("precio_base_verde"), 0.0)
        or safe_float(v_det.get("precio_verde"), 0.0)
    )
    var_24h = (
        safe_float(live_t.get("var_24h_pct"), 0.0)
        if live_t.get("var_24h_pct") is not None
        else (
            safe_float(tel.get("cambio_24h_pct"), 0.0)
            if tel.get("cambio_24h_pct") not in (None, 0, 0.0)
            else (
                safe_float(caz.get("var_24h_pct"), 0.0)
                if caz.get("var_24h_pct") not in (None, 0, 0.0)
                else safe_float(v_det.get("var_24h_pct"), 0.0)
            )
        )
    )

    bb_1h = (
        safe_float(mf.get("bb_1h"), 0.0)
        or safe_float(tel.get("bb_1h"), 0.0)
        or safe_float(pg6.get("bb_1h"), 0.0)
        or safe_float(c5b.get("bb_1h"), 0.0)
    )

    vol_mf = safe_float(mf.get("vol_5m_mult"), 0.0)
    vol_tel = safe_float(tel.get("vol_5m_mult"), 0.0)
    vol_pg6_raw = pg6.get("vol_5m_mult")
    vol_c5b = safe_float(c5b.get("vol_5m_mult"), 0.0)
    if vol_mf > 0:
        vol_5m = vol_mf
    elif vol_tel > 0 and vol_tel != 1.0:
        vol_5m = vol_tel
    elif vol_pg6_raw is not None:
        vol_5m = safe_float(vol_pg6_raw, 0.0)
    elif vol_c5b > 0:
        vol_5m = vol_c5b
    elif vol_tel > 0:
        vol_5m = vol_tel
    else:
        vol_5m = 1.0

    taker_mf = mf.get("taker_buy_pct")
    taker_tel = tel.get("taker_buy_pct")
    taker_pg6 = pg6.get("taker_buy_pct")
    if taker_mf is not None and safe_float(taker_mf, 0.0) > 0:
        taker = safe_float(taker_mf, 50.0)
    elif taker_tel is not None and safe_float(taker_tel, 50.0) != 50.0:
        taker = safe_float(taker_tel, 50.0)
    elif taker_pg6 is not None:
        taker = safe_float(taker_pg6, 50.0)
    elif taker_tel is not None:
        taker = safe_float(taker_tel, 50.0)
    elif safe_float(caz.get("taker_buy_pct"), 0.0) > 0:
        taker = safe_float(caz.get("taker_buy_pct"), 50.0)
    else:
        taker = 50.0

    ob_ratio = (
        safe_float(mf.get("ob_ratio"), 0.0)
        or safe_float(tel.get("ob_ratio"), 0.0)
        or safe_float(pg6.get("ob_ratio"), 0.0)
        or safe_float(c5b.get("ob_ratio"), 0.0)
        or safe_float(bm.get("ob_ratio"), 0.0)
    )

    al_5m = ""
    for cand_al in (mf.get("alineacion_5m"), tel.get("alineacion_5m"), pg6.get("alineacion_5m"), c5b.get("alineacion_5m")):
        s_al = str(cand_al or "").strip()
        if s_al and s_al not in ("-", "N/A", "0/4", "nan", "None"):
            al_5m = s_al
            break
    if not al_5m:
        pts = 0
        if var_24h > 0:
            pts += 1
        if vol_5m >= 1.2:
            pts += 1
        if taker >= 52.0:
            pts += 1
        if 0.0 < bb_1h <= 12.0:
            pts += 1
        al_5m = f"{max(1, pts)}/4" if (precio > 0 or var_24h != 0) else "1/4"

    wins_8pct = max(
        safe_int(bm.get("wins_8pct"), 0),
        safe_int(pg6.get("wins_8pct"), 0),
        safe_int(vr5c.get("wins_8pct"), 0),
    )
    max_sub_hist = max(
        safe_float(bm.get("max_subida_hist_pct"), 0.0),
        safe_float(caz.get("max_subida_pct"), 0.0),
        safe_float(vr5c.get("retorno_max_pct"), 0.0),
        safe_float(caz_grad.get("max_subida_pct"), 0.0),
    )
    reps_caz = max(
        safe_int(caz.get("reps_cazador"), 0),
        safe_int(bm.get("reps_cazador"), 0),
        safe_int(caz_radar.get("rep_hist"), 0),
    )
    blindaje_caz = max(
        safe_float(caz_radar.get("blindaje_pct"), 0.0),
        safe_float(caz_grad.get("prob_ia_pct"), 0.0),
    )
    dias = max(1, safe_int(c5b.get("dias"), safe_int(vr5c.get("dias"), 1)))

    pot_sub = calcular_potencial_subida(
        precio=precio,
        var_24h=round(var_24h, 2),
        al_5m=al_5m,
        bb_1h=round(bb_1h, 2),
        vol_5m=round(vol_5m, 2),
        taker=round(taker, 1),
        max_sub_hist=max_sub_hist,
        wins_8pct=wins_8pct,
        reps_caz=reps_caz,
        blindaje_caz=blindaje_caz,
    )

    return {
        "moneda": coin,
        "symbol": f"{coin}USDT",
        "precio": precio,
        "var_24h_pct": round(var_24h, 2),
        "alineacion_5m": al_5m,
        "bb_1h": round(bb_1h, 2),
        "vol_5m_mult": round(vol_5m, 2),
        "taker_buy_pct": round(taker, 1),
        "ob_ratio": round(ob_ratio, 2),
        "potencial_subida": pot_sub,
        "score": pot_sub,
        "wins_8pct": wins_8pct,
        "max_subida_hist_pct": max_sub_hist,
        "reps_cazador": reps_caz,
        "blindaje_caz": round(blindaje_caz, 1),
        "etapa_cazador": str(caz_radar.get("etapa") or caz.get("catalogacion") or "").strip(),
        "pasa_preexplosion_caz": bool(caz_radar.get("pasa_preexplosion", False)),
        "dias": dias,
        "dashboard_url": construir_dashboard_url(coin, precio, round(var_24h, 2)),
    }


def _evaluar_carril_verde_a_roja(
    coin: str,
    merged: Dict[str, Any],
    bm: Dict[str, Any],
    vr5c: Dict[str, Any],
    caz: Dict[str, Any],
    caz_radar: Optional[Dict[str, Any]] = None,
) -> Tuple[bool, str, str]:
    caz_radar = caz_radar or {}
    bb_1h = safe_float(merged.get("bb_1h"), 0.0)
    var_24h = safe_float(merged.get("var_24h_pct"), 0.0)
    ob_r = safe_float(merged.get("ob_ratio"), 0.0)
    taker = safe_float(merged.get("taker_buy_pct"), 50.0)
    blindaje_caz = safe_float(merged.get("blindaje_caz"), 0.0)
    ruta = str(bm.get("ruta_colores") or vr5c.get("tipo_recorrido") or "").strip()
    max_ret_vr = max(safe_float(vr5c.get("retorno_max_pct"), 0.0), safe_float(merged.get("max_subida_hist_pct"), 0.0))

    cond_vivo = (
        (0.0 < bb_1h <= 6.5)
        and (-5.0 <= var_24h <= 8.0)
        and (ob_r >= 1.5 or taker >= 55.0)
    )
    cond_hist_directa = (
        bool(vr5c.get("es_directa"))
        or ("🟢->🔴" in ruta and "🟡" not in ruta)
        or bool(caz_radar.get("pasa_preexplosion", False))
    )

    if cond_vivo and cond_hist_directa:
        caz_suf = f" • Cazador {blindaje_caz:.0f}%" if blindaje_caz >= 90.0 else ""
        return True, "CARRIL RÁPIDO V->R (VIVO + HISTÓRICO)", f"BB1H {bb_1h:.1f}% • OB {ob_r:.2f}{caz_suf} • Salto Directo (Max {max_ret_vr:.1f}%)"
    if cond_vivo:
        return True, "CARRIL RÁPIDO V->R (COMPRESIÓN VIVA)", f"BB1H {bb_1h:.1f}% • Var24h {var_24h:+.1f}% • OB {ob_r:.2f}"
    if cond_hist_directa and (0.0 < bb_1h <= 8.5):
        lbl_rec = vr5c.get("tipo_recorrido") or (f"GRADUADA CAZADOR ({blindaje_caz:.0f}%)" if blindaje_caz >= 90.0 else ruta)
        return True, "CARRIL RÁPIDO V->R (PATRÓN DIRECTO + CAJA)", f"BB1H {bb_1h:.1f}% • {lbl_rec} • Max {max_ret_vr:.1f}%"
    if cond_hist_directa:
        lbl_rec = vr5c.get("tipo_recorrido") or (f"GRADUADA CAZADOR ({blindaje_caz:.0f}%)" if blindaje_caz >= 90.0 else ruta)
        return False, "CARRIL RÁPIDO V->R (HISTÓRICO SIN CAJA VIVA)", f"{lbl_rec} • Max {max_ret_vr:.1f}% (Esperar BB 1H)"
    if vr5c:
        return False, "CARRIL LENTO (V->A->R MADURACIÓN)", f"{vr5c.get('tipo_recorrido') or ruta} • Max {max_ret_vr:.1f}%"
    return False, "CARRIL LENTO (MADURACIÓN POOL)", f"BB1H {bb_1h:.1f}% • En seguimiento"


def construir_universo_espejo(
    v13_xlsx: Path,
    cazador_xlsx: Path,
    telemetria: Dict[str, Dict[str, Any]],
    cadena_v13: Dict[str, List[Dict[str, Any]]],
    reporte_tactico_json: Path = DEFAULT_REPORTE_TACTICO_JSON,
    live_prices: bool = True,
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]], Dict[str, Any]]:
    audit_path = _resolver_libro_auditoria(v13_xlsx)
    aud = cargar_auditoria_espejo(audit_path)
    caz_v6 = cargar_cazador_tactico_v6(cazador_xlsx, reporte_tactico_json=reporte_tactico_json)

    espejo_cazador: Dict[str, Dict[str, Any]] = aud["espejo_cazador"]
    base_maestra: Dict[str, Dict[str, Any]] = aud["base_maestra"]
    verdes_limpios: Dict[str, Dict[str, Any]] = aud["verdes_limpios"]
    amarillas_hist: Dict[str, Dict[str, Any]] = aud["amarillas_hist"]
    rojas_hist: Dict[str, Dict[str, Any]] = aud["rojas_hist"]
    verde_a_roja_5c: Dict[str, Dict[str, Any]] = aud["verde_a_roja_5c"]
    comprimidas_5b: Dict[str, Dict[str, Any]] = aud["comprimidas_5b"]
    pregatillo_6: Dict[str, Dict[str, Any]] = aud["pregatillo_6"]

    caz_radar_map: Dict[str, Dict[str, Any]] = caz_v6["radar_activo"]
    caz_hist_map: Dict[str, Dict[str, Any]] = caz_v6["historial_maestro"]
    caz_grad_map: Dict[str, Dict[str, Any]] = caz_v6["graduadas_30d"]
    rojas_cazador_v6: List[str] = caz_v6["rojas_graduadas"]

    live_tickers = fetch_binance_live_tickers() if live_prices else {}
    if live_tickers:
        logger.info("Precios Spot en vivo sincronizados desde Binance: %d pares.", len(live_tickers))

    # Seleccionar todas las monedas prioritarias para microestructura real en vivo (5m + BB 1H + OB)
    live_micro: Dict[str, Dict[str, Any]] = {}
    if live_prices and live_tickers:
        priority_micro_coins: List[str] = []
        for c in (
            rojas_cazador_v6
            + list(pregatillo_6.keys())
            + list(comprimidas_5b.keys())
            + [normalize_coin(x.get("coin") or x.get("moneda")) for x in cadena_v13.get("pregatillo_5m", [])]
            + caz_v6["amarillas_radar"][:25]
            + list(verde_a_roja_5c.keys())[:25]
            + list(telemetria.keys())[:35]
        ):
            if c and c in live_tickers and c not in priority_micro_coins:
                priority_micro_coins.append(c)
        live_micro = fetch_microstructure_batch(priority_micro_coins[:95], max_workers=12)
        logger.info(
            "Microestructura real en vivo (5m + BB 1H + OB) calculada para %d monedas clave.",
            len(live_micro),
        )

    def _caz_info_for(coin: str) -> Dict[str, Any]:
        merged_caz = dict(espejo_cazador.get(coin, {}))
        hm = caz_hist_map.get(coin, {})
        if hm:
            merged_caz["reps_cazador"] = max(
                safe_int(merged_caz.get("reps_cazador"), 0),
                safe_int(hm.get("reps_cazador"), 0),
            )
            merged_caz["max_subida_pct"] = max(
                safe_float(merged_caz.get("max_subida_pct"), 0.0),
                safe_float(hm.get("max_subida_pct"), 0.0),
            )
            if hm.get("precio", 0.0) > 0:
                merged_caz["precio"] = hm["precio"]
            if hm.get("var_24h_pct", 0.0) != 0.0:
                merged_caz["var_24h_pct"] = hm["var_24h_pct"]
            if hm.get("taker_buy_pct", 0.0) > 0:
                merged_caz["taker_buy_pct"] = hm["taker_buy_pct"]
            if hm.get("catalogacion"):
                merged_caz["catalogacion"] = hm["catalogacion"]
        return merged_caz

    pool_verde_map: Dict[str, Dict[str, Any]] = {}

    # 1. Incorporar universo activo completo de Cazador Táctico V6 (2_RADAR_ACTIVO_IA)
    for coin, r_info in caz_radar_map.items():
        if not coin:
            continue
        merged = _fusionar_metricas_espejo(
            coin=coin,
            tel=telemetria.get(coin),
            bm=base_maestra.get(coin),
            v_det=verdes_limpios.get(coin),
            c5b=comprimidas_5b.get(coin),
            pg6=pregatillo_6.get(coin),
            caz=_caz_info_for(coin),
            vr5c=verde_a_roja_5c.get(coin),
            caz_radar=r_info,
            caz_grad=caz_grad_map.get(coin),
            live_tickers=live_tickers,
            live_micro=live_micro,
        )
        merged["estado"] = "POOL_VERDE"
        merged["fuente"] = "CAZADOR_V6_RADAR"
        pool_verde_map[coin] = merged

    # 2. Incorporar telemetría en vivo (estado_alertas_cripto / senales_en_vivo)
    for coin, tel in telemetria.items():
        if not coin or coin in pool_verde_map:
            continue
        merged = _fusionar_metricas_espejo(
            coin=coin,
            tel=tel,
            bm=base_maestra.get(coin),
            v_det=verdes_limpios.get(coin),
            c5b=comprimidas_5b.get(coin),
            pg6=pregatillo_6.get(coin),
            caz=_caz_info_for(coin),
            vr5c=verde_a_roja_5c.get(coin),
            caz_radar=caz_radar_map.get(coin),
            caz_grad=caz_grad_map.get(coin),
            live_tickers=live_tickers,
            live_micro=live_micro,
        )
        merged["estado"] = "POOL_VERDE"
        merged["fuente"] = "LIVE_JSON+AUDITORIA"
        pool_verde_map[coin] = merged

    # 3. Incorporar Verdes limpias de Base Maestra
    for coin, bm in base_maestra.items():
        if coin in pool_verde_map:
            continue
        if bm.get("bloque_actual", "") != "VERDE":
            continue
        merged = _fusionar_metricas_espejo(
            coin=coin,
            tel=None,
            bm=bm,
            v_det=verdes_limpios.get(coin),
            c5b=comprimidas_5b.get(coin),
            pg6=pregatillo_6.get(coin),
            caz=_caz_info_for(coin),
            vr5c=verde_a_roja_5c.get(coin),
            caz_radar=caz_radar_map.get(coin),
            caz_grad=caz_grad_map.get(coin),
            live_tickers=live_tickers,
            live_micro=live_micro,
        )
        merged["estado"] = "POOL_VERDE"
        merged["fuente"] = "BASE_MAESTRA_VERDE"
        pool_verde_map[coin] = merged

    # 4. Incorporar Comprimidas / Pre-Gatillo auditadas
    for coin in list(comprimidas_5b.keys()) + list(pregatillo_6.keys()):
        if coin in pool_verde_map:
            continue
        if coin not in espejo_cazador and coin not in base_maestra and coin not in telemetria and coin not in caz_radar_map:
            continue
        merged = _fusionar_metricas_espejo(
            coin=coin,
            tel=telemetria.get(coin),
            bm=base_maestra.get(coin),
            v_det=verdes_limpios.get(coin),
            c5b=comprimidas_5b.get(coin),
            pg6=pregatillo_6.get(coin),
            caz=_caz_info_for(coin),
            vr5c=verde_a_roja_5c.get(coin),
            caz_radar=caz_radar_map.get(coin),
            caz_grad=caz_grad_map.get(coin),
            live_tickers=live_tickers,
            live_micro=live_micro,
        )
        merged["estado"] = "POOL_VERDE"
        merged["fuente"] = "COMPRIMIDA_AUDITADA"
        pool_verde_map[coin] = merged

    etapa1_rows = list(pool_verde_map.values())
    etapa1_rows.sort(
        key=lambda x: (
            0 if safe_float(x.get("precio"), 0.0) > 0 else 1,
            -safe_float(x.get("potencial_subida"), 0.0),
            -safe_float(x.get("var_24h_pct"), 0.0),
            str(x.get("moneda") or ""),
        )
    )

    # 5. Etapa 5: Carril Rápido Verde -> Roja (incluyendo Rojas graduadas de Cazador V6)
    carril_vr_rows: List[Dict[str, Any]] = []
    carril_vr_fast_coins: Set[str] = set()
    vr_universe: List[str] = []
    for c in rojas_cazador_v6 + list(verde_a_roja_5c.keys()) + list(pool_verde_map.keys()):
        if c and c not in vr_universe:
            vr_universe.append(c)

    for coin in vr_universe:
        vr5c = verde_a_roja_5c.get(coin, {})
        bm = base_maestra.get(coin, {})
        caz = _caz_info_for(coin)
        caz_r = caz_radar_map.get(coin, {})
        if not vr5c and not caz_r.get("pasa_preexplosion") and coin not in pool_verde_map:
            continue
        merged = pool_verde_map.get(coin) or _fusionar_metricas_espejo(
            coin=coin,
            tel=telemetria.get(coin),
            bm=bm,
            v_det=verdes_limpios.get(coin),
            c5b=comprimidas_5b.get(coin),
            pg6=pregatillo_6.get(coin),
            caz=caz,
            vr5c=vr5c,
            caz_radar=caz_r,
            caz_grad=caz_grad_map.get(coin),
            live_tickers=live_tickers,
            live_micro=live_micro,
        )
        es_fast, tipo_carril, motivo = _evaluar_carril_verde_a_roja(coin, merged, bm, vr5c, caz, caz_r)
        if not vr5c and not es_fast and not caz_r.get("pasa_preexplosion"):
            continue
        precio = safe_float(merged.get("precio"), 0.0)
        bb_1h = safe_float(merged.get("bb_1h"), 0.0)
        var_24h = safe_float(merged.get("var_24h_pct"), 0.0)
        max_ret_vr = max(safe_float(vr5c.get("retorno_max_pct"), 0.0), safe_float(merged.get("max_subida_hist_pct"), 0.0))

        opcion_pg = (
            (es_fast or bool(caz_r.get("pasa_preexplosion")))
            and precio > 0
            and (-6.5 <= var_24h <= 14.0)
            and (0.0 < bb_1h <= 9.5 or bool(caz_r.get("pasa_preexplosion")))
        )
        if opcion_pg:
            carril_vr_fast_coins.add(coin)

        carril_vr_rows.append(
            {
                "moneda": coin,
                "symbol": f"{coin}USDT",
                "carril_vr": tipo_carril,
                "opcion_pregatillo": (
                    "SÍ • INYECTADA A E4"
                    if opcion_pg
                    else ("VIGILAR COMPRESIÓN" if "HISTÓRICO SIN CAJA" in tipo_carril or es_fast else "NO (CARRIL LENTO)")
                ),
                "tipo_recorrido": (
                    vr5c.get("tipo_recorrido")
                    or ("GRADUADA CAZADOR 3⭐ -> PRE-EXP" if caz_r.get("pasa_preexplosion") else bm.get("ruta_colores") or "VERDE -> ROJA")
                ),
                "retorno_max_hist_pct": round(max_ret_vr, 2),
                "wins_8pct": merged["wins_8pct"],
                "potencial_subida": merged["potencial_subida"],
                "precio": precio,
                "var_24h_pct": var_24h,
                "alineacion_5m": merged["alineacion_5m"],
                "bb_1h": bb_1h,
                "vol_5m_mult": merged["vol_5m_mult"],
                "taker_buy_pct": merged["taker_buy_pct"],
                "ob_ratio": merged["ob_ratio"],
                "motivo": motivo,
                "dashboard_url": merged["dashboard_url"],
                "_es_fast": 1 if es_fast else 0,
                "_opcion_pg": 1 if opcion_pg else 0,
            }
        )

    carril_vr_rows.sort(
        key=lambda x: (
            -x["_opcion_pg"],
            -x["_es_fast"],
            0 if safe_float(x.get("precio"), 0.0) > 0 else 1,
            -safe_float(x.get("retorno_max_hist_pct"), 0.0),
            -safe_float(x.get("potencial_subida"), 0.0),
            str(x.get("moneda") or ""),
        )
    )
    carril_vr_rows = carril_vr_rows[:45]

    # 6. Etapa 4: Pre-Gatillo en vivo (priorizando Rojas graduadas de Cazador Táctico V6 + Pre-Gatillo + Comprimidas)
    pregatillo_chain_map: Dict[str, Dict[str, Any]] = {}
    for item in cadena_v13.get("pregatillo_5m", []):
        c = normalize_coin(item.get("coin") or item.get("moneda"))
        if c:
            pregatillo_chain_map[c] = item

    rojas_pregatillo: List[Dict[str, Any]] = []
    seen_pg: Set[str] = set()

    ordered_pg_coins: List[str] = []
    for c in (
        rojas_cazador_v6
        + list(pregatillo_6.keys())
        + list(comprimidas_5b.keys())
        + list(pregatillo_chain_map.keys())
        + [r["moneda"] for r in carril_vr_rows if r["_opcion_pg"] == 1]
    ):
        if c and c not in ordered_pg_coins:
            ordered_pg_coins.append(c)

    for c in ordered_pg_coins:
        if c in seen_pg:
            continue
        if live_prices and c in live_tickers and c not in live_micro:
            mf_extra = fetch_binance_full_microstructure(c)
            if mf_extra:
                live_micro[c] = mf_extra

        base_m = _fusionar_metricas_espejo(
            coin=c,
            tel=telemetria.get(c) or pregatillo_chain_map.get(c),
            bm=base_maestra.get(c),
            v_det=verdes_limpios.get(c),
            c5b=comprimidas_5b.get(c),
            pg6=pregatillo_6.get(c),
            caz=_caz_info_for(c),
            vr5c=verde_a_roja_5c.get(c),
            caz_radar=caz_radar_map.get(c),
            caz_grad=caz_grad_map.get(c),
            live_tickers=live_tickers,
            live_micro=live_micro,
        )

        pg6_item = pregatillo_6.get(c, {})
        c5b_item = comprimidas_5b.get(c, {})
        ch_item = pregatillo_chain_map.get(c, {})
        caz_r_item = caz_radar_map.get(c, {})

        precio = base_m["precio"]
        sl_val = round(precio * 0.965, 8) if precio > 0 else (
            safe_float(ch_item.get("stop_loss"), 0.0)
            or safe_float(pg6_item.get("stop_loss"), 0.0)
            or safe_float(c5b_item.get("stop_loss"), 0.0)
        )
        tp1_val = round(precio * 1.155, 8) if precio > 0 else (
            safe_float(ch_item.get("tp1"), 0.0)
            or safe_float(pg6_item.get("tp1"), 0.0)
            or safe_float(c5b_item.get("tp1"), 0.0)
        )
        riesgo_pct = ((sl_val - precio) / precio * 100.0) if precio > 0 and sl_val > 0 else -3.5
        tp1_pct = ((tp1_val - precio) / precio * 100.0) if precio > 0 and tp1_val > 0 else 15.5
        es_vr = c in carril_vr_fast_coins or c in verde_a_roja_5c or bool(caz_r_item.get("pasa_preexplosion"))
        blindaje_caz = base_m["blindaje_caz"]

        pot_pg = calcular_potencial_pregatillo(
            al_5m=base_m["alineacion_5m"],
            bb_1h=base_m["bb_1h"],
            vol_5m=base_m["vol_5m_mult"],
            taker=base_m["taker_buy_pct"],
            riesgo_pct=riesgo_pct,
            tp1_pct=tp1_pct,
            wins_8pct=base_m["wins_8pct"],
            var_24h=base_m["var_24h_pct"],
            es_carril_vr=es_vr,
            blindaje_caz=blindaje_caz,
        )
        urgencia_pct = calcular_urgencia_explotar(
            bb_1h=base_m["bb_1h"],
            al_5m=base_m["alineacion_5m"],
            vol_5m=base_m["vol_5m_mult"],
            taker=base_m["taker_buy_pct"],
            ob_ratio=base_m["ob_ratio"],
            pot_pg=pot_pg,
            es_carril_vr=es_vr,
            blindaje_caz=blindaje_caz,
        )
        rol_pg, bloque_ab, compresion_jefe, punteria_trader = clasificar_bloques_ab(
            bb_1h=base_m["bb_1h"],
            al_5m=base_m["alineacion_5m"],
            vol_5m=base_m["vol_5m_mult"],
            taker=base_m["taker_buy_pct"],
            pot_pg=pot_pg,
            urgencia_pct=urgencia_pct,
            var_24h=base_m["var_24h_pct"],
            blindaje_caz=blindaje_caz,
        )
        if c in carril_vr_fast_coins:
            compresion_jefe = f"{compresion_jefe} • V->R"
        if blindaje_caz >= 90.0:
            compresion_jefe = f"{compresion_jefe} • CAZ {blindaje_caz:.0f}%"

        consejo_entrada = generar_consejo_entrada_ganadoras(
            precio=precio,
            sl_val=sl_val,
            tp1_val=tp1_val,
            bb_1h=base_m["bb_1h"],
            al_5m=base_m["alineacion_5m"],
            vol_5m=base_m["vol_5m_mult"],
            taker=base_m["taker_buy_pct"],
            ob_ratio=base_m["ob_ratio"],
            wins_8pct=base_m["wins_8pct"],
            es_carril_vr=es_vr,
            rol_pg=rol_pg,
            blindaje_caz=blindaje_caz,
        )

        prioridad_pct = round(min(99.9, pot_pg * 0.65 + urgencia_pct * 0.35), 1)
        tier_rank = 2 if "LISTA TRADER" in rol_pg else (1 if "RELEVO URGENTE" in rol_pg else 0)

        rojas_pregatillo.append(
            {
                "moneda": c,
                "symbol": f"{c}USDT",
                "rol_pg": rol_pg,
                "bloque_ab": bloque_ab,
                "compresion_jefe": compresion_jefe,
                "punteria_trader": punteria_trader,
                "prioridad_pct": prioridad_pct,
                "urgencia_pct": urgencia_pct,
                "score": pot_pg,
                "potencial_subida": base_m["potencial_subida"],
                "blindaje_caz": blindaje_caz,
                "es_cazador_roja": 1 if c in rojas_cazador_v6 else 0,
                "precio": precio,
                "var_24h_pct": base_m["var_24h_pct"],
                "alineacion_5m": base_m["alineacion_5m"],
                "bb_1h": base_m["bb_1h"],
                "vol_5m_mult": base_m["vol_5m_mult"],
                "taker_buy_pct": base_m["taker_buy_pct"],
                "ob_ratio": base_m["ob_ratio"],
                "gatillo": punteria_trader,
                "stop_loss": sl_val,
                "tp1": tp1_val,
                "consejo_entrada": consejo_entrada,
                "dashboard_url": base_m["dashboard_url"],
                "_tier_rank": tier_rank,
                "_is_lista_trader": 1 if tier_rank == 2 else 0,
                "_is_relevo_urgente": 1 if tier_rank == 1 else 0,
            }
        )
        seen_pg.add(c)

    rojas_pregatillo.sort(
        key=lambda x: (
            -x["_tier_rank"],
            -safe_float(x.get("prioridad_pct"), 0.0),
            -safe_float(x.get("score"), 0.0),
            str(x.get("moneda") or ""),
        )
    )
    rojas_pregatillo = rojas_pregatillo[:30]
    pg_map_by_coin = {r["moneda"]: r for r in rojas_pregatillo}

    # 7. Etapa 2 Amarillas y Etapa 3 Rojas Expansión
    amarillas_map: Dict[str, Dict[str, Any]] = {}
    rojas_exp_map: Dict[str, Dict[str, Any]] = {}

    for c, pg_r in pg_map_by_coin.items():
        rojas_exp_map[c] = {
            "moneda": c,
            "symbol": f"{c}USDT",
            "estado_roja": pg_r["rol_pg"],
            "prioridad_pct": pg_r["prioridad_pct"],
            "urgencia_pct": pg_r["urgencia_pct"],
            "potencial_pregatillo": pg_r["score"],
            "score": pg_r["potencial_subida"],
            "precio": pg_r["precio"],
            "var_24h_pct": pg_r["var_24h_pct"],
            "alineacion_5m": pg_r["alineacion_5m"],
            "bb_1h": pg_r["bb_1h"],
            "vol_5m_mult": pg_r["vol_5m_mult"],
            "taker_buy_pct": pg_r["taker_buy_pct"],
            "consejo_entrada": pg_r["consejo_entrada"],
            "dashboard_url": pg_r["dashboard_url"],
            "_in_pg": 1,
            "_estirada": 0,
        }

    for coin, item in pool_verde_map.items():
        bm = base_maestra.get(coin, {})
        caz_r = caz_radar_map.get(coin, {})
        bloque_bm = bm.get("bloque_actual", "")
        etapa_caz = caz_r.get("etapa", "")
        var_24h = safe_float(item.get("var_24h_pct"), 0.0)
        vol_5m = safe_float(item.get("vol_5m_mult"), 1.0)
        precio = safe_float(item.get("precio"), 0.0)
        bb_1h = safe_float(item.get("bb_1h"), 0.0)

        es_roja_caz = (etapa_caz == "ROJO") or bool(caz_r.get("pasa_preexplosion"))
        es_amarilla_caz = etapa_caz == "AMARILLO"

        if coin not in rojas_exp_map and (es_roja_caz or bloque_bm == "ROJO" or var_24h >= 15.0 or vol_5m >= 2.2):
            urg_r = calcular_urgencia_explotar(
                bb_1h=bb_1h,
                al_5m=item["alineacion_5m"],
                vol_5m=vol_5m,
                taker=item["taker_buy_pct"],
                ob_ratio=item.get("ob_ratio", 0.0),
                pot_pg=item["potencial_subida"] * 0.65,
                es_carril_vr=coin in verde_a_roja_5c or es_roja_caz,
                blindaje_caz=item.get("blindaje_caz", 0.0),
            )
            prio_r = round(min(95.0, item["potencial_subida"] * 0.60 + urg_r * 0.30), 1)
            rojas_exp_map[coin] = {
                "moneda": coin,
                "symbol": f"{coin}USDT",
                "estado_roja": (
                    "🔴 ROJA EN EXPANSIÓN (YA MOVIÓ)"
                    if var_24h >= 15.0
                    else (f"🚀 GRADUADA CAZADOR ({item.get('blindaje_caz', 94):.0f}%)" if es_roja_caz else "🔴 ROJA EN SEGUIMIENTO")
                ),
                "prioridad_pct": prio_r,
                "urgencia_pct": urg_r,
                "potencial_pregatillo": round(item["potencial_subida"] * 0.65, 1),
                "score": item["potencial_subida"],
                "precio": precio,
                "var_24h_pct": var_24h,
                "alineacion_5m": item["alineacion_5m"],
                "bb_1h": bb_1h,
                "vol_5m_mult": vol_5m,
                "taker_buy_pct": item["taker_buy_pct"],
                "consejo_entrada": (
                    f"⚠️ YA EXPANDIDA ({var_24h:+.1f}% 24h): No perseguir arriba; esperar retroceso a soporte 5m"
                    if var_24h >= 15.0
                    else "🔍 EN RADAR ROJA: Esperar compresión BB 1H <=8.5% y cruce Taker >=58% para pasar a Pre-Gatillo"
                ),
                "dashboard_url": item["dashboard_url"],
                "_in_pg": 0,
                "_estirada": 1 if var_24h >= 15.0 else 0,
            }
        elif coin not in pg_map_by_coin and (es_amarilla_caz or bloque_bm == "AMARILLO" or coin in amarillas_hist or precio > 0):
            amarillas_map[coin] = {
                "moneda": coin,
                "symbol": f"{coin}USDT",
                "precio": precio,
                "var_24h_pct": var_24h,
                "alineacion_5m": item["alineacion_5m"],
                "bb_1h": bb_1h,
                "vol_5m_mult": vol_5m,
                "taker_buy_pct": item["taker_buy_pct"],
                "score": item["potencial_subida"],
                "dashboard_url": item["dashboard_url"],
                "_estirada": 1 if var_24h >= 15.0 else 0,
                "_caz_am": 1 if es_amarilla_caz else 0,
            }

    for coin, bm in base_maestra.items():
        if coin in pg_map_by_coin or coin in amarillas_map or coin in rojas_exp_map:
            continue
        if bm.get("bloque_actual") == "AMARILLO":
            merged = _fusionar_metricas_espejo(
                coin=coin,
                tel=telemetria.get(coin),
                bm=bm,
                v_det=verdes_limpios.get(coin),
                c5b=comprimidas_5b.get(coin),
                pg6=pregatillo_6.get(coin),
                caz=_caz_info_for(coin),
                vr5c=verde_a_roja_5c.get(coin),
                caz_radar=caz_radar_map.get(coin),
                caz_grad=caz_grad_map.get(coin),
                live_tickers=live_tickers,
                live_micro=live_micro,
            )
            amarillas_map[coin] = {
                "moneda": coin,
                "symbol": f"{coin}USDT",
                "precio": merged["precio"],
                "var_24h_pct": merged["var_24h_pct"],
                "alineacion_5m": merged["alineacion_5m"],
                "bb_1h": merged["bb_1h"],
                "vol_5m_mult": merged["vol_5m_mult"],
                "taker_buy_pct": merged["taker_buy_pct"],
                "score": merged["potencial_subida"],
                "dashboard_url": merged["dashboard_url"],
                "_estirada": 1 if merged["var_24h_pct"] >= 15.0 else 0,
                "_caz_am": 0,
            }

    amarillas = sorted(
        amarillas_map.values(),
        key=lambda x: (
            0 if safe_float(x.get("precio"), 0.0) > 0 else 1,
            -x.get("_caz_am", 0),
            -safe_float(x.get("score"), 0.0),
            str(x.get("moneda") or ""),
        ),
    )[:30]

    rojas_expansion = sorted(
        rojas_exp_map.values(),
        key=lambda x: (
            -safe_float(x.get("prioridad_pct"), 0.0),
            -x.get("_in_pg", 0),
            -safe_float(x.get("urgencia_pct"), 0.0),
            str(x.get("moneda") or ""),
        ),
    )[:35]

    return etapa1_rows, amarillas, rojas_expansion, rojas_pregatillo, carril_vr_rows, caz_v6


def actualizar_historial_pool_verde(hist_path: Path, etapa1_rows: List[Dict[str, Any]]) -> Dict[str, Any]:
    ts_iso = datetime.now(timezone.utc).isoformat()
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    existing: Dict[str, Any] = {"actualizado_utc": ts_iso, "actualizado_art": ts_art, "monedas": {}}
    if hist_path.exists():
        try:
            loaded = json.loads(hist_path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict) and isinstance(loaded.get("monedas"), dict):
                existing = loaded
        except Exception as exc:
            logger.warning("No se pudo leer %s previo (%s); se inicializa nuevo.", hist_path.name, exc)

    prev_monedas: Dict[str, Any] = existing.get("monedas", {})
    monedas_hist: Dict[str, Any] = {}
    for raw_k, prev_v in prev_monedas.items():
        c = normalize_coin(raw_k)
        if c and isinstance(prev_v, dict):
            monedas_hist[c] = prev_v

    for r in etapa1_rows:
        c = normalize_coin(r.get("moneda"))
        if not c:
            continue
        prev = monedas_hist.get(c, {})
        apariciones = int(safe_float(prev.get("apariciones"), 0)) + 1
        primera_vista = prev.get("primera_vista_art") or ts_art
        dias_pool = max(safe_int(r.get("dias"), 1), min(30, apariciones))
        r["dias"] = dias_pool
        monedas_hist[c] = {
            "moneda": c,
            "symbol": f"{c}USDT",
            "apariciones": apariciones,
            "dias_pool": dias_pool,
            "primera_vista_art": primera_vista,
            "ultima_vista_art": ts_art,
            "ultimo_precio": r.get("precio", 0.0),
            "var_24h_pct": r.get("var_24h_pct", 0.0),
            "potencial_subida": r.get("potencial_subida", 0.0),
            "alineacion_5m": r.get("alineacion_5m", "1/4"),
            "bb_1h": r.get("bb_1h", 0.0),
            "vol_5m_mult": r.get("vol_5m_mult", 1.0),
            "taker_buy_pct": r.get("taker_buy_pct", 50.0),
            "dashboard_url": r.get("dashboard_url", ""),
        }

    out_payload = {
        "actualizado_utc": ts_iso,
        "actualizado_art": ts_art,
        "total_monedas": len(monedas_hist),
        "monedas": monedas_hist,
    }
    escribir_json_atomico(hist_path, out_payload)
    return out_payload


def construir_y_guardar_pase_trader_ia(
    pase_path: Path,
    rojas_pregatillo: List[Dict[str, Any]],
    rojas_expansion: List[Dict[str, Any]],
    etapa1_rows: List[Dict[str, Any]],
    carril_vr_rows: Optional[List[Dict[str, Any]]] = None,
    caz_v6: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    listas_trader = [r for r in rojas_pregatillo if r.get("_is_lista_trader") == 1]
    relevos_urgentes = [r for r in rojas_pregatillo if r.get("_is_relevo_urgente") == 1]
    en_caja = [r for r in rojas_pregatillo if r.get("_tier_rank") == 0]

    ranked = listas_trader + relevos_urgentes + en_caja
    if not ranked:
        ranked = rojas_expansion or etapa1_rows

    principal = ranked[0] if ranked else None
    relevos = relevos_urgentes[:6] if relevos_urgentes else (ranked[1:6] if len(ranked) > 1 else [])
    vr_fast = [r for r in (carril_vr_rows or []) if r.get("_opcion_pg") == 1]
    caz_rojas = (caz_v6 or {}).get("rojas_graduadas", [])

    payload = {
        "version": "V7.1-SINCRONIZACION-EXACTA-CAZADOR-V6",
        "actualizado_utc": datetime.now(timezone.utc).isoformat(),
        "actualizado_art": ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"),
        "modo_operativo": "SPOT_SIN_APALANCAMIENTO",
        "fuente_cazador": (caz_v6 or {}).get("fuente_nombre", ""),
        "rojas_graduadas_cazador": caz_rojas,
        "moneda_principal": principal,
        "listas_trader_activas": listas_trader,
        "relevos_urgentes_explotar": relevos_urgentes,
        "relevos": relevos,
        "en_caja_vigilancia": en_caja,
        "carril_verde_a_roja_pregatillo": vr_fast[:12],
        "total_candidatas": len(ranked),
    }
    escribir_json_atomico(pase_path, payload)
    return payload


def escribir_matriz_excel_6_hojas(
    matriz_path: Path,
    etapa1_rows: List[Dict[str, Any]],
    amarillas: List[Dict[str, Any]],
    rojas_expansion: List[Dict[str, Any]],
    rojas_pregatillo: List[Dict[str, Any]],
    carril_vr_rows: List[Dict[str, Any]],
    pase_ia: Dict[str, Any],
) -> Path:
    wb = openpyxl.Workbook()
    default_ws = wb.active
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")

    thin_side = Side(border_style="thin", color="CBD5E1")
    med_header_side = Side(border_style="medium", color="0F172A")
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=med_header_side)
    banner_border = Border(bottom=med_header_side)

    font_title = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=9, italic=True, color="E2E8F0")
    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_body = Font(name="Calibri", size=10, bold=False, color="0F172A")
    font_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    font_muted = Font(name="Calibri", size=10, italic=True, color="64748B")
    font_pos = Font(name="Calibri", size=10, bold=True, color="15803D")
    font_neg = Font(name="Calibri", size=10, bold=True, color="B91C1C")
    font_hi = Font(name="Calibri", size=10, bold=True, color="1D4ED8")
    font_warn = Font(name="Calibri", size=10, bold=True, color="B45309")
    font_link = Font(name="Calibri", size=9, underline="single", color="0369A1")

    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_white = PatternFill("solid", fgColor="FFFFFF")
    fill_spacer = PatternFill("solid", fgColor="E2E8F0")
    fill_muted = PatternFill("solid", fgColor="F1F5F9")
    fill_pos_bg = PatternFill("solid", fgColor="DCFCE7")
    fill_neg_bg = PatternFill("solid", fgColor="FEE2E2")
    fill_hi_bg = PatternFill("solid", fgColor="DBEAFE")
    fill_warn_bg = PatternFill("solid", fgColor="FEF3C7")

    sheet_themes = {
        "0_RESUMEN_EJECUTIVO": {
            "tab": "1E3A8A",
            "banner": "0F172A",
            "header": "1E3A8A",
            "title": "MATRIZ CENTRAL V7.1 — RESUMEN EJECUTIVO (SINCRONIZACIÓN EXACTA CAZADOR V6 + PRE-GATILLO)",
        },
        "1_POOL_VERDE_ACUMULATIVO": {
            "tab": "15803D",
            "banner": "14532D",
            "header": "166534",
            "title": "ETAPA 1 • POOL VERDE ACUMULATIVO (UNIVERSO CAZADOR V6 + AUDITORÍA ORDENADO POR POTENCIAL)",
        },
        "2_ETAPA2_AMARILLAS_SEGUIMIENTO": {
            "tab": "D97706",
            "banner": "78350F",
            "header": "B45309",
            "title": "ETAPA 2 • AMARILLAS EN SEGUIMIENTO (COMPRESIÓN / PRE-EXPLOSIÓN EN VIVO)",
        },
        "3_ETAPA3_ROJAS_EXPANSION": {
            "tab": "DC2626",
            "banner": "7F1D1D",
            "header": "B91C1C",
            "title": "ETAPA 3 • MONEDAS ROJAS (GRADUADAS CAZADOR V6 + PRIORIDAD EN VIVO -> PRE-GATILLO)",
        },
        "4_ETAPA4_ROJAS_PREGATILLO": {
            "tab": "991B1B",
            "banner": "450A0A",
            "header": "991B1B",
            "title": "ETAPA 4 • PRE-GATILLO EN VIVO: LISTAS TRADER + RELEVOS URGENTES + CONSEJO PATRÓN GANADORAS",
        },
        "5_CARRIL_VERDE_A_ROJA": {
            "tab": "047857",
            "banner": "064E3B",
            "header": "065F46",
            "title": "ETAPA 5 • CARRIL RÁPIDO VERDE -> ROJA (COMPRIMIDAS + GRADUADAS CAZADOR V6 INYECTADAS A E4)",
        },
    }

    def _style_sheet(
        ws: Any,
        title_text: str,
        banner_hex: str,
        header_hex: str,
        tab_hex: str,
        num_cols: int,
        has_table: bool = True,
    ) -> None:
        ws.views.sheetView[0].showGridLines = True
        ws.sheet_properties.tabColor = tab_hex

        banner_fill = PatternFill("solid", fgColor=banner_hex)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
        c1 = ws.cell(1, 1, title_text)
        c1.font = font_title
        c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 25
        for col_i in range(1, num_cols + 1):
            ws.cell(1, col_i).fill = banner_fill

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=num_cols)
        c2 = ws.cell(
            2,
            1,
            f"Actualizado: {ts_art}  |  Libro: Matriz Central V7.1 (Cazador V6 + Binance Live)  |  Zona: America/Argentina/Buenos_Aires  |  SPOT SIN APALANCAMIENTO",
        )
        c2.font = font_sub
        c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[2].height = 18
        for col_i in range(1, num_cols + 1):
            cell_r2 = ws.cell(2, col_i)
            cell_r2.fill = banner_fill
            cell_r2.border = banner_border

        ws.row_dimensions[3].height = 7
        for col_i in range(1, num_cols + 1):
            ws.cell(3, col_i).fill = fill_spacer

        header_row = 4
        ws.row_dimensions[header_row].height = 24
        header_fill = PatternFill("solid", fgColor=header_hex)
        for col_idx in range(1, num_cols + 1):
            cell = ws.cell(header_row, col_idx)
            cell.font = font_header
            cell.fill = header_fill
            cell.border = header_border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        headers_map = {str(ws.cell(header_row, c).value or "").strip(): c for c in range(1, num_cols + 1)}
        precio_col = headers_map.get("Precio ($)")

        start_data = 5
        end_data = ws.max_row
        for r_idx in range(start_data, end_data + 1):
            ws.row_dimensions[r_idx].height = 22 if "Consejo de Entrada" in headers_map else 19
            is_even = ((r_idx - start_data) % 2 == 1)
            row_bg = fill_zebra if is_even else fill_white

            sin_precio = False
            if precio_col is not None:
                p_val_cell = safe_float(ws.cell(r_idx, precio_col).value, 0.0)
                if p_val_cell <= 0.0:
                    sin_precio = True

            for c_idx in range(1, num_cols + 1):
                cell = ws.cell(r_idx, c_idx)
                col_name = str(ws.cell(header_row, c_idx).value or "").strip()
                cell.border = grid_border
                cell.fill = fill_muted if sin_precio else row_bg
                cell.font = font_muted if sin_precio else font_body

                if col_name == "#":
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.number_format = "0"
                    if not sin_precio:
                        cell.font = font_bold
                elif col_name in ("Moneda", "Symbol", "Alineación 5m", "Métrica"):
                    cell.alignment = Alignment(
                        horizontal="center" if col_name != "Métrica" else "left", vertical="center"
                    )
                    if col_name in ("Moneda", "Métrica") and not sin_precio:
                        cell.font = font_bold
                elif col_name in ("Rol Pre-Gatillo", "Estado Roja", "Bloque A/B", "Opción Pregatillo", "Carril V->R"):
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    val_b = str(cell.value or "")
                    if "LISTA TRADER" in val_b or "BLOQUE B" in val_b or "SÍ" in val_b or "CARRIL RÁPIDO" in val_b:
                        cell.font = font_pos
                        cell.fill = fill_pos_bg
                    elif "RELEVO URGENTE" in val_b or "BLOQUE A" in val_b or "VIGILAR" in val_b or "GRADUADA" in val_b:
                        cell.font = font_warn
                        cell.fill = fill_warn_bg
                elif col_name in ("Compresión Jefe", "Puntería Trader 5m", "Tipo Recorrido"):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if not sin_precio:
                        cell.font = font_bold
                elif col_name in ("Prioridad (%)", "Urgencia Explotar (%)", "Potencial Subida", "Potencial Pregatillo"):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "0.0"
                    val_num = safe_float(cell.value, 0.0)
                    if not sin_precio and val_num >= 65.0:
                        cell.font = font_pos
                        cell.fill = fill_pos_bg
                    elif not sin_precio and val_num >= 50.0:
                        cell.font = font_hi
                        cell.fill = fill_hi_bg
                    elif not sin_precio:
                        cell.font = font_bold
                elif col_name in ("Precio ($)", "Stop Loss", "TP1"):
                    cell.alignment = Alignment(horizontal="right", vertical="center
