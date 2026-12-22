#!/usr/bin/env python3
"""
bot_matriz_central.py (V7.8.4-SYNC-BLINDADO)
--------------------------------------------------
- Evoluciona de V7.8.3-FULL-LIVE-HARDENED a V7.8.4 SYNC-BLINDADO:
  1. Espejo total de ganadoras (ganadoras_consolidadas) unificando
     Pre-Explosión (cadena_v13["ganadoras_hoy"]), seguimiento_rojas_hoy,
     autopsia_rojas_mes (>= +8%) y proceso_rows (>= +8%), sin recortes.
  2. Reinicio de _NET_STATS por ciclo en modo continuo para que live_coverage
     refleje solo el corte actual.
  3. Lock global reutilizable (_DEFAULT_CACHE_LOCK) para caché de BB 1H / OB.
  4. Protección de dato_5m_valido en _aplicar_live_5m cuando solo llegan
     bb_1h u ob_ratio en el batch.
  5. Heurística conservadora mejorada en _col_is_decimal_pct (exige fracción
     < 0.05 y sube techo a 1.50 para evitar falsos positivos).
  6. Control de concurrencia, caché TTL en disco, escritura atómica y
     envío a Telegram con chunking seguro (<=4000).
"""

from __future__ import annotations

import argparse
from concurrent.futures import ThreadPoolExecutor, as_completed
import json
import logging
import math
import os
import re
import tempfile
import threading
import time
import urllib.request
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple
from urllib.error import HTTPError, URLError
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
        "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v13_MATRIZ_CENTRAL.xlsx",
    ).strip()
)
DEFAULT_CAZADOR_EXCEL = Path(os.getenv("CAZADOR_EXCEL_PATH", "HISTORICO_CAZADOR_TACTICO.xlsx").strip())
DEFAULT_MATRIZ_XLSX = Path(os.getenv("MATRIZ_EXCEL_PATH", "MATRIZ_CENTRAL_MAESTRA.xlsx").strip())
DEFAULT_HIST_VERDE_JSON = Path(os.getenv("HISTORIAL_POOL_VERDE_PATH", "historial_pool_verde.json").strip())
DEFAULT_PASE_IA_JSON = Path(os.getenv("PASE_TRADER_IA_PATH", "pase_trader_ia.json").strip())
DEFAULT_ESTADO_MATRIZ_JSON = Path(os.getenv("ESTADO_MATRIZ_JSON_PATH", "estado_matriz_central.json").strip())
DEFAULT_LIVE_CACHE_JSON = Path(os.getenv("LIVE_CACHE_PATH", ".cache_matriz_live.json").strip())

DEFAULT_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "-1003937091631").strip() or "-1003937091631"
_raw_topic = os.getenv("TELEGRAM_TOPIC_ID", os.getenv("TELEGRAM_THREAD_ID", "33812")).strip()
DEFAULT_TOPIC_ID: Optional[int] = int(_raw_topic) if _raw_topic.isdigit() else 33812
DASHBOARD_BASE_URL = os.getenv(
    "DASHBOARD_BASE_URL",
    "https://gregarious-frangollo-0346c5.netlify.app/",
).strip()

BB_CACHE_TTL_SEC = max(0, int(os.getenv("BB_1H_CACHE_TTL_SEC", "900")))
OB_CACHE_TTL_SEC = max(0, int(os.getenv("OB_CACHE_TTL_SEC", "180")))
MAX_LIVE_WORKERS = max(1, min(12, int(os.getenv("MATRIZ_LIVE_WORKERS", "5"))))

BINANCE_ENDPOINTS: List[str] = [
    "https://data-api.binance.vision",
    "https://api.binance.com",
    "https://api1.binance.com",
]

EXCLUDED_HIGH_CAP: Set[str] = {
    "BTC", "ETH", "BNB", "SOL", "QNT", "COMP", "XRP", "ADA", "DOGE",
    "TRX", "USDT", "USDC", "FDUSD", "TUSD", "BUSD", "DAI", "USDE", "XUSD",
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
    "METAB", "MSFTB",
}

VALID_TICKER_RE = re.compile(r"^[A-Z0-9]{2,15}$")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] [matriz_central_v784] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("matriz_central_v784")

_DEFAULT_CACHE_LOCK = threading.Lock()


class _EndpointTelemetry:
    def __init__(self) -> None:
        self._lock = threading.Lock()
        self._last_err_log: Dict[str, float] = {}
        self.counts: Dict[str, int] = {
            "http_429": 0,
            "http_451": 0,
            "http_403": 0,
            "http_other": 0,
            "timeout": 0,
            "network_err": 0,
        }

    def reset(self) -> None:
        with self._lock:
            self._last_err_log.clear()
            for k in self.counts:
                self.counts[k] = 0

    def record(self, key: str, msg: str = "") -> None:
        with self._lock:
            self.counts[key] = self.counts.get(key, 0) + 1
            now = time.monotonic()
            last = self._last_err_log.get(key, 0.0)
            if now - last >= 15.0:
                self._last_err_log[key] = now
                if msg:
                    logger.warning("Binance %s: %s", key, msg)

    def snapshot(self) -> Dict[str, int]:
        with self._lock:
            return dict(self.counts)


_NET_STATS = _EndpointTelemetry()


def ahora_art() -> datetime:
    return datetime.now(ART_TZ)


def _to_argb(hex_color: Any, default: str = "FF1E3A8A") -> str:
    s = str(hex_color or "").strip().lstrip("#").upper()
    if len(s) == 6:
        return f"FF{s}"
    if len(s) == 8:
        return s
    return default


def safe_float(val: Any, default: float = 0.0) -> float:
    if val is None:
        return default
    if isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        fval = float(val)
        return fval if not (math.isnan(fval) or math.isinf(fval)) else default
    s = str(val).strip()
    if not s or s in ("-", "N/A", "N/D", "NAN", "None", "null", "—", "nan", "NaN"):
        return default
    s = s.replace(",", "").replace("%", "").replace("$", "").strip()
    try:
        fval = float(s)
        return fval if not (math.isnan(fval) or math.isinf(fval)) else default
    except Exception:
        return default


def safe_int(val: Any, default: int = 0) -> int:
    return int(round(safe_float(val, float(default))))


def _is_valid_al5m(val: Any) -> bool:
    s = str(val or "").strip()
    return bool(s) and s not in ("-", "N/A", "N/D", "nan", "None", "null")


def _col_is_decimal_pct(series: pd.Series) -> bool:
    vals = [abs(safe_float(x, 0.0)) for x in series.dropna() if safe_float(x, 0.0) != 0.0]
    if len(vals) < 3:
        return False
    under_one = sum(1 for v in vals if v <= 1.0)
    has_small_frac = any(0.0 < v < 0.05 for v in vals)
    return (under_one / len(vals)) >= 0.85 and max(vals) <= 1.50 and has_small_frac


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
    if len(s) >= 5 and s.endswith("B") and s[:-1].isalpha() and s not in {"BNB", "BGB", "SCB"}:
        if s.endswith(("XB", "LB", "SB", "AB", "DB", "KB", "TB", "NB", "MB")):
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


def construir_dashboard_url(coin: str, price: float, change_24h: float) -> str:
    c = normalize_coin(coin)
    if not c:
        return ""
    base = DASHBOARD_BASE_URL if DASHBOARD_BASE_URL.endswith("/") else f"{DASHBOARD_BASE_URL}/"
    if price > 0:
        return f"{base}?coin={quote(c)}&price={price}&change={change_24h}"
    return f"{base}?coin={quote(c)}"


def _cargar_cache_live(cache_path: Path) -> Dict[str, Any]:
    if not cache_path.exists():
        return {"bb_1h": {}, "ob_ratio": {}}
    try:
        data = json.loads(cache_path.read_text(encoding="utf-8"))
        if isinstance(data, dict):
            return {
                "bb_1h": data.get("bb_1h") if isinstance(data.get("bb_1h"), dict) else {},
                "ob_ratio": data.get("ob_ratio") if isinstance(data.get("ob_ratio"), dict) else {},
            }
    except Exception:
        pass
    return {"bb_1h": {}, "ob_ratio": {}}


def _guardar_cache_live(cache_path: Path, cache_data: Dict[str, Any]) -> None:
    now = time.time()
    cleaned = {
        "bb_1h": {
            k: v for k, v in (cache_data.get("bb_1h") or {}).items()
            if isinstance(v, dict) and (now - safe_float(v.get("ts"), 0.0)) <= max(BB_CACHE_TTL_SEC * 2, 1800)
        },
        "ob_ratio": {
            k: v for k, v in (cache_data.get("ob_ratio") or {}).items()
            if isinstance(v, dict) and (now - safe_float(v.get("ts"), 0.0)) <= max(OB_CACHE_TTL_SEC * 2, 900)
        },
    }
    try:
        escribir_json_atomico(cache_path, cleaned)
    except Exception as exc:
        logger.debug("No se pudo guardar caché live %s: %s", cache_path.name, exc)


def _binance_get_json(path_with_query: str, timeout: int = 8, start_idx: int = 0) -> Any:
    last_exc: Optional[Exception] = None
    n = len(BINANCE_ENDPOINTS)
    ordered = [BINANCE_ENDPOINTS[(start_idx + i) % n] for i in range(n)]
    for ep in ordered:
        url = f"{ep}{path_with_query}"
        try:
            req = urllib.request.Request(
                url,
                headers={"User-Agent": "MatrizCentralV784/1.0", "Accept": "application/json"},
            )
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except HTTPError as exc:
            last_exc = exc
            if exc.code == 451:
                _NET_STATS.record("http_451", f"{ep} -> 451")
                continue
            if exc.code == 403:
                _NET_STATS.record("http_403", f"{ep} -> 403")
                continue
            if exc.code == 429:
                _NET_STATS.record("http_429", f"{ep} -> 429")
                time.sleep(1.0)
                continue
            _NET_STATS.record("http_other", f"{ep} -> {exc.code}")
        except URLError as exc:
            last_exc = exc
            reason_str = str(getattr(exc, "reason", exc)).lower()
            if "timed out" in reason_str or "timeout" in reason_str:
                _NET_STATS.record("timeout", f"{ep} -> {exc}")
            else:
                _NET_STATS.record("network_err", f"{ep} -> {exc}")
            continue
        except TimeoutError as exc:
            last_exc = exc
            _NET_STATS.record("timeout", f"{ep} -> timeout")
            continue
        except Exception as exc:
            last_exc = exc
            _NET_STATS.record("network_err", f"{ep} -> {exc}")
            continue
    if last_exc is not None:
        raise last_exc
    raise RuntimeError("Sin endpoints disponibles de Binance")


def fetch_binance_live_tickers(timeout: int = 10) -> Dict[str, Dict[str, float]]:
    out: Dict[str, Dict[str, float]] = {}
    try:
        data = _binance_get_json("/api/v3/ticker/24hr", timeout=timeout)
        if isinstance(data, list):
            for row in data:
                if not isinstance(row, dict):
                    continue
                sym = str(row.get("symbol") or "").upper()
                if not sym.endswith("USDT"):
                    continue
                base = sym[:-4]
                last_p = safe_float(row.get("lastPrice"), 0.0)
                chg_pct = safe_float(row.get("priceChangePercent"), 0.0)
                if base == "BTC" and last_p > 0:
                    out["BTC"] = {"precio": last_p, "var_24h_pct": round(chg_pct, 2)}
                coin = normalize_coin(sym)
                if coin and last_p > 0:
                    out[coin] = {"precio": last_p, "var_24h_pct": round(chg_pct, 2)}
    except Exception as exc:
        logger.warning("No se pudo consultar ticker vivo Binance (%s); se usan datos locales.", exc)
    return out


def fetch_binance_bb_1h(coin: str, timeout: int = 6, start_idx: int = 0) -> Optional[float]:
    sym = f"{coin}USDT"
    try:
        klines = _binance_get_json(
            f"/api/v3/klines?symbol={sym}&interval=1h&limit=25",
            timeout=timeout,
            start_idx=start_idx,
        )
        if not isinstance(klines, list) or len(klines) < 20:
            return None
        closes = [safe_float(k[4], 0.0) for k in klines[-20:] if isinstance(k, (list, tuple)) and len(k) > 4]
        if len(closes) < 20 or any(c <= 0 for c in closes):
            return None
        mean = sum(closes) / len(closes)
        if mean <= 0:
            return None
        var = sum((c - mean) ** 2 for c in closes) / len(closes)
        std = math.sqrt(var)
        width_pct = ((4.0 * std) / mean) * 100.0
        return round(width_pct, 2)
    except Exception as exc:
        _NET_STATS.record("network_err", f"bb_1h {sym}: {exc}")
        return None


def fetch_binance_ob_ratio(coin: str, limit: int = 20, timeout: int = 6, start_idx: int = 0) -> Optional[float]:
    sym = f"{coin}USDT"
    try:
        depth = _binance_get_json(
            f"/api/v3/depth?symbol={sym}&limit={limit}",
            timeout=timeout,
            start_idx=start_idx,
        )
        if not isinstance(depth, dict):
            return None
        bids = depth.get("bids") or []
        asks = depth.get("asks") or []
        bid_val = sum(
            safe_float(entry[0]) * safe_float(entry[1])
            for entry in bids
            if isinstance(entry, (list, tuple)) and len(entry) >= 2
        )
        ask_val = sum(
            safe_float(entry[0]) * safe_float(entry[1])
            for entry in asks
            if isinstance(entry, (list, tuple)) and len(entry) >= 2
        )
        if ask_val <= 0:
            return None
        return round(bid_val / ask_val, 2)
    except Exception as exc:
        _NET_STATS.record("network_err", f"ob {sym}: {exc}")
        return None


def fetch_binance_5m_microflow(
    coin: str,
    fetch_5m: bool = True,
    fetch_bb1h: bool = True,
    fetch_ob: bool = True,
    timeout: int = 6,
    start_idx: int = 0,
    cache_data: Optional[Dict[str, Any]] = None,
    cache_lock: Optional[threading.Lock] = None,
) -> Optional[Dict[str, Any]]:
    sym = f"{coin}USDT"
    out: Dict[str, Any] = {}
    now_ts = time.time()
    eff_lock = cache_lock or _DEFAULT_CACHE_LOCK

    if fetch_5m:
        try:
            klines = _binance_get_json(
                f"/api/v3/klines?symbol={sym}&interval=5m&limit=200",
                timeout=timeout,
                start_idx=start_idx,
            )
            if isinstance(klines, list) and len(klines) >= 30:
                closes = [safe_float(k[4], 0.0) for k in klines if isinstance(k, (list, tuple)) and len(k) > 9]
                vols = [safe_float(k[5], 0.0) for k in klines if isinstance(k, (list, tuple)) and len(k) > 9]
                taker_vols = [safe_float(k[9], 0.0) for k in klines if isinstance(k, (list, tuple)) and len(k) > 9]

                if len(closes) >= 30 and len(vols) == len(closes) and len(taker_vols) == len(closes):
                    last_c = closes[-1]
                    last_v = vols[-1]
                    prev_v = vols[-2] if len(vols) >= 2 else 0.0
                    base_vols = vols[-22:-2] if len(vols) >= 22 else vols[:-1]
                    avg_v = (sum(base_vols) / len(base_vols)) if base_vols else 0.0

                    vol_cur = (last_v / avg_v) if avg_v > 0 else 0.0
                    vol_prev = (prev_v / avg_v) if avg_v > 0 else 0.0
                    vol_mult: Optional[float] = round(max(vol_cur, vol_prev), 2) if avg_v > 0 else None

                    tot_v2 = last_v + prev_v
                    tot_tb2 = taker_vols[-1] + (taker_vols[-2] if len(taker_vols) >= 2 else 0.0)
                    taker_pct: Optional[float] = round((tot_tb2 / tot_v2 * 100.0), 1) if tot_v2 > 0 else None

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
                    if (taker_pct if taker_pct is not None else 0.0) >= 55.0 and (vol_mult if vol_mult is not None else 0.0) >= 1.5:
                        pts += 1

                    dato_ok = (
                        vol_mult is not None
                        and vol_mult >= 0.0
                        and taker_pct is not None
                        and taker_pct >= 0.0
                    )
                    out.update({
                        "precio": last_c,
                        "vol_5m_mult": vol_mult,
                        "taker_buy_pct": taker_pct,
                        "alineacion_5m": f"{pts}/4",
                        "dato_5m_valido": dato_ok,
                    })
        except Exception as exc:
            _NET_STATS.record("network_err", f"5m {sym}: {exc}")

    if fetch_bb1h:
        bb_cached: Optional[float] = None
        if cache_data is not None and BB_CACHE_TTL_SEC > 0:
            with eff_lock:
                entry = (cache_data.get("bb_1h") or {}).get(coin)
                if isinstance(entry, dict) and (now_ts - safe_float(entry.get("ts"), 0.0)) <= BB_CACHE_TTL_SEC:
                    val = safe_float(entry.get("val"), 0.0)
                    if val > 0:
                        bb_cached = val
        if bb_cached is not None:
            out["bb_1h"] = bb_cached
        else:
            bb = fetch_binance_bb_1h(coin, timeout=timeout, start_idx=start_idx)
            if bb is not None and bb > 0:
                out["bb_1h"] = bb
                if cache_data is not None and BB_CACHE_TTL_SEC > 0:
                    with eff_lock:
                        cache_data.setdefault("bb_1h", {})[coin] = {"val": bb, "ts": now_ts}

    if fetch_ob:
        ob_cached: Optional[float] = None
        if cache_data is not None and OB_CACHE_TTL_SEC > 0:
            with eff_lock:
                entry = (cache_data.get("ob_ratio") or {}).get(coin)
                if isinstance(entry, dict) and (now_ts - safe_float(entry.get("ts"), 0.0)) <= OB_CACHE_TTL_SEC:
                    val = safe_float(entry.get("val"), 0.0)
                    if val > 0:
                        ob_cached = val
        if ob_cached is not None:
            out["ob_ratio"] = ob_cached
        else:
            ob_r = fetch_binance_ob_ratio(coin, timeout=timeout, start_idx=start_idx)
            if ob_r is not None and ob_r > 0:
                out["ob_ratio"] = ob_r
                if cache_data is not None and OB_CACHE_TTL_SEC > 0:
                    with eff_lock:
                        cache_data.setdefault("ob_ratio", {})[coin] = {"val": ob_r, "ts": now_ts}

    return out if out else None


def fetch_binance_5m_batch(
    coins: List[str],
    need_5m: Optional[Set[str]] = None,
    need_bb1h: Optional[Set[str]] = None,
    need_ob: Optional[Set[str]] = None,
    max_workers: int = MAX_LIVE_WORKERS,
    timeout: int = 6,
    start_idx: int = 0,
    cache_data: Optional[Dict[str, Any]] = None,
    cache_lock: Optional[threading.Lock] = None,
) -> Dict[str, Dict[str, Any]]:
    results: Dict[str, Dict[str, Any]] = {}
    if not coins:
        return results
    m5_set = set(coins) if need_5m is None else need_5m
    bb_set = set(coins) if need_bb1h is None else need_bb1h
    ob_set = set(coins) if need_ob is None else need_ob
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        future_to_coin = {
            executor.submit(
                fetch_binance_5m_microflow,
                c,
                c in m5_set,
                c in bb_set,
                c in ob_set,
                timeout,
                start_idx,
                cache_data,
                cache_lock,
            ): c
            for c in coins
            if (c in m5_set or c in bb_set or c in ob_set)
        }
        for future in as_completed(future_to_coin):
            c = future_to_coin[future]
            try:
                mf = future.result()
                if mf:
                    results[c] = mf
            except Exception as exc:
                logger.debug("Error en batch para %s: %s", c, exc)
                continue
    return results


def _merge_live_retry(live_map: Dict[str, Dict[str, Any]], retry_map: Dict[str, Dict[str, Any]]) -> None:
    for c, mf in retry_map.items():
        if c not in live_map:
            live_map[c] = mf
            continue
        if not live_map[c].get("dato_5m_valido") and mf.get("dato_5m_valido"):
            live_map[c].update({
                "precio": mf["precio"],
                "vol_5m_mult": mf["vol_5m_mult"],
                "taker_buy_pct": mf["taker_buy_pct"],
                "alineacion_5m": mf["alineacion_5m"],
                "dato_5m_valido": True,
            })
        if safe_float(live_map[c].get("bb_1h"), 0.0) <= 0 and safe_float(mf.get("bb_1h"), 0.0) > 0:
            live_map[c]["bb_1h"] = mf["bb_1h"]
        if safe_float(live_map[c].get("ob_ratio"), 0.0) <= 0 and safe_float(mf.get("ob_ratio"), 0.0) > 0:
            live_map[c]["ob_ratio"] = mf["ob_ratio"]


def fetch_binance_full_live_sync(
    coins: List[str],
    max_workers: int = MAX_LIVE_WORKERS,
    stats_out: Optional[Dict[str, Any]] = None,
    cache_path: Path = DEFAULT_LIVE_CACHE_JSON,
) -> Dict[str, Dict[str, Any]]:
    uniq: List[str] = []
    seen: Set[str] = set()
    for c in coins:
        if c and c not in seen:
            uniq.append(c)
            seen.add(c)
    if not uniq:
        if stats_out is not None:
            stats_out.update({
                "total_objetivo": 0,
                "ok_5m": 0,
                "ok_bb1h": 0,
                "ok_ob": 0,
                "pct_5m": 0.0,
                "pct_bb1h": 0.0,
                "pct_ob": 0.0,
                "net_errors": _NET_STATS.snapshot(),
            })
        return {}

    cache_data = _cargar_cache_live(cache_path)
    cache_lock = threading.Lock()

    logger.info("Consultando microflujo 5m + BB 1H + OB Ratio EN VIVO para %d monedas...", len(uniq))
    live_map = fetch_binance_5m_batch(
        uniq,
        need_5m=set(uniq),
        need_bb1h=set(uniq),
        need_ob=set(uniq),
        max_workers=max_workers,
        timeout=6,
        start_idx=0,
        cache_data=cache_data,
        cache_lock=cache_lock,
    )

    miss_5m = {c for c in uniq if not (live_map.get(c) or {}).get("dato_5m_valido")}
    miss_bb = {c for c in uniq if safe_float((live_map.get(c) or {}).get("bb_1h"), 0.0) <= 0}
    miss_ob = {c for c in uniq if safe_float((live_map.get(c) or {}).get("ob_ratio"), 0.0) <= 0}
    incompletas = sorted(miss_5m | miss_bb | miss_ob)

    if incompletas:
        logger.info(
            "2da pasada selectiva EN VIVO (timeout=8s, start_idx=1) para %d monedas (5m:%d | BB:%d | OB:%d)...",
            len(incompletas), len(miss_5m), len(miss_bb), len(miss_ob),
        )
        time.sleep(0.5)
        retry_map = fetch_binance_5m_batch(
            incompletas,
            need_5m=miss_5m,
            need_bb1h=miss_bb,
            need_ob=miss_ob,
            max_workers=min(3, max_workers),
            timeout=8,
            start_idx=1,
            cache_data=cache_data,
            cache_lock=cache_lock,
        )
        _merge_live_retry(live_map, retry_map)

    miss_5m_2 = {c for c in uniq if not (live_map.get(c) or {}).get("dato_5m_valido")}
    miss_bb_2 = {c for c in uniq if safe_float((live_map.get(c) or {}).get("bb_1h"), 0.0) <= 0}
    miss_ob_2 = {c for c in uniq if safe_float((live_map.get(c) or {}).get("ob_ratio"), 0.0) <= 0}
    restantes = sorted(miss_5m_2 | miss_bb_2 | miss_ob_2)

    if restantes:
        logger.info(
            "3ra pasada suave EN VIVO (timeout=10s, workers=2, start_idx=2) para %d monedas (5m:%d | BB:%d | OB:%d)...",
            len(restantes), len(miss_5m_2), len(miss_bb_2), len(miss_ob_2),
        )
        time.sleep(1.2)
        retry_map_2 = fetch_binance_5m_batch(
            restantes,
            need_5m=miss_5m_2,
            need_bb1h=miss_bb_2,
            need_ob=miss_ob_2,
            max_workers=2,
            timeout=10,
            start_idx=2,
            cache_data=cache_data,
            cache_lock=cache_lock,
        )
        _merge_live_retry(live_map, retry_map_2)

    _guardar_cache_live(cache_path, cache_data)

    ok_5m = sum(1 for c in uniq if (live_map.get(c) or {}).get("dato_5m_valido"))
    ok_bb = sum(1 for c in uniq if safe_float((live_map.get(c) or {}).get("bb_1h"), 0.0) > 0)
    ok_ob = sum(1 for c in uniq if safe_float((live_map.get(c) or {}).get("ob_ratio"), 0.0) > 0)
    tot = len(uniq)
    net_errs = _NET_STATS.snapshot()
    if stats_out is not None:
        stats_out.update({
            "total_objetivo": tot,
            "ok_5m": ok_5m,
            "ok_bb1h": ok_bb,
            "ok_ob": ok_ob,
            "pct_5m": round((ok_5m / tot) * 100.0, 1) if tot > 0 else 0.0,
            "pct_bb1h": round((ok_bb / tot) * 100.0, 1) if tot > 0 else 0.0,
            "pct_ob": round((ok_ob / tot) * 100.0, 1) if tot > 0 else 0.0,
            "net_errors": net_errs,
        })
    logger.info(
        "Cobertura EN VIVO final: %d/%d 5m (%.1f%%) | %d/%d BB1H (%.1f%%) | %d/%d OB (%.1f%%) | err=%s",
        ok_5m, tot, (ok_5m / tot * 100.0) if tot else 0.0,
        ok_bb, tot, (ok_bb / tot * 100.0) if tot else 0.0,
        ok_ob, tot, (ok_ob / tot * 100.0) if tot else 0.0,
        net_errs,
    )
    return live_map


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
        taker_pts = min(20.0, (taker - 45.0) * 0.65)
        vol_pts = min(16.0, min(vol_5m, 20.0) * 1.1)
    else:
        taker_pts = max(-8.0, (taker - 50.0) * 0.25)
        vol_pts = min(4.0, min(vol_5m, 5.0) * 0.4)

    rr_ratio = abs(tp1_pct / riesgo_pct) if abs(riesgo_pct) > 0.1 else 2.5
    rr_pts = min(10.0, max(2.0, rr_ratio * 2.0)) + min(6.0, wins_8pct * 2.0)
    mom_fine = max(-1.5, min(2.5, var_24h * 0.25))
    vr_bonus = 3.5 if es_carril_vr else 0.0

    total = comp_pts + al_pts + taker_pts + vol_pts + rr_pts + mom_fine + vr_bonus
    return round(max(5.0, min(99.9, total)), 1)


def calcular_urgencia_explotar(
    bb_1h: float,
    al_5m: str,
    vol_5m: float,
    taker: float,
    ob_ratio: float,
    pot_pg: float,
    es_carril_vr: bool = False,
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
    pts_pg = min(4.0, pot_pg * 0.05)

    urg = pts_bb + pts_taker + pts_ob + pts_vol + pts_al + pts_vr + pts_pg
    return round(max(10.0, min(99.5, urg)), 1)


def evaluar_calce_autopsia(
    bb_1h: float,
    al_5m: str,
    vol_5m: float,
    taker: float,
    ob_ratio: float,
    dato_5m_valido: bool,
    autopsia_stats: Dict[str, Any],
) -> Tuple[str, str]:
    if not dato_5m_valido:
        return "NO", "SIN FLUJO 5M (Vol/Taker)"
    bb_ref = max(4.5, min(7.0, safe_float(autopsia_stats.get("bb_1h_prom"), 6.5)))
    taker_ref = max(55.0, min(65.0, safe_float(autopsia_stats.get("taker_prom"), 60.0)))
    vol_ref = max(1.5, min(2.5, safe_float(autopsia_stats.get("vol_5m_prom"), 1.5)))
    ob_ref = max(1.0, min(1.5, safe_float(autopsia_stats.get("ob_ratio_prom"), 1.0)))

    cumple: List[str] = []
    faltan: List[str] = []
    if 0.0 < bb_1h <= bb_ref:
        cumple.append(f"BB {bb_1h:.1f}%")
    else:
        faltan.append(f"BB>{bb_ref:.1f}%")
    if parse_align_ratio(al_5m) >= 0.50:
        cumple.append(f"Al {al_5m}")
    else:
        faltan.append("Al<2/4")
    if vol_5m >= vol_ref:
        cumple.append(f"Vol {vol_5m:.1f}x")
    else:
        faltan.append(f"Vol<{vol_ref:.1f}x")
    if taker >= taker_ref:
        cumple.append(f"Taker {taker:.0f}%")
    else:
        faltan.append(f"Taker<{taker_ref:.0f}%")
    if ob_ratio >= ob_ref:
        cumple.append(f"OB {ob_ratio:.2f}")
    else:
        faltan.append(f"OB<{ob_ref:.2f}")

    if len(cumple) == 5:
        return "SÍ", f"OK ({', '.join(cumple)})"
    if len(cumple) >= 3:
        return "PARCIAL", f"Falta: {', '.join(faltan)}"
    return "NO", f"Falta: {', '.join(faltan)}"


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
    dato_5m_valido: bool = True,
    calce_autopsia: str = "NO",
    detalle_autopsia: str = "",
) -> str:
    cebo_2pct = precio * 0.980 if precio > 0 else 0.0
    cebo_15pct = precio * 0.985 if precio > 0 else 0.0
    vr_tag = " + V->R" if es_carril_vr else ""
    hist_tag = f" ({wins_8pct}W hist)" if wins_8pct > 0 else ""

    if not dato_5m_valido:
        return f"⏸️ SIN FLUJO 5M VÁLIDO: Esperar lectura real de Vol/Taker antes de operar{vr_tag}"

    if "LISTA TRADER" in rol_pg:
        return (
            f"🎯 DISPARO VERIFICADO [Autopsia {calce_autopsia}{vr_tag}{hist_tag}]: "
            f"50% mercado ({fmt_price(precio)}) + 50% cebo -1.5% ({fmt_price(cebo_15pct)}) | "
            f"OB {ob_ratio:.2f} | SL {fmt_price(sl_val)} -> TP1 {fmt_price(tp1_val)}"
        )

    if "RELEVO URGENTE" in rol_pg:
        return (
            f"⏳ RELEVO [Autopsia {calce_autopsia}{vr_tag}] {detalle_autopsia} | "
            f"Cebo Limit -2.0% ({fmt_price(cebo_2pct)}) | SL {fmt_price(sl_val)}"
        )

    if vol_5m >= 1.5 and taker < 52.0:
        return (
            f"🛑 ANTI-TRAMPA: Vol {vol_5m:.1f}x con Taker {taker:.0f}% (<52%); "
            f"esperar absorción sobre soporte"
        )

    return f"🧠 EN CAJA [Autopsia {calce_autopsia}{vr_tag}]: BB {bb_1h:.1f}% | {detalle_autopsia}"


def clasificar_bloques_ab(
    bb_1h: float,
    al_5m: str,
    vol_5m: float,
    taker: float,
    ob_ratio: float,
    pot_pg: float,
    prioridad_pct: float,
    urgencia_pct: float,
    var_24h: float = 0.0,
    dato_5m_valido: bool = True,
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

    if not dato_5m_valido:
        return "🧠 EN CAJA • VIGILANCIA", "EN CAJA • SIN FLUJO 5M", comp_lbl, "SIN DATO 5M • ESPERAR LECTURA"

    no_estirada = (var_24h <= 12.0) or (var_24h <= 18.0 and 0.0 < bb_1h <= 5.5 and taker >= 62.0)

    faltantes_lista: List[str] = []
    if not (0.0 < bb_1h <= 6.5):
        faltantes_lista.append("BB>6.5%")
    if prioridad_pct < 72.0:
        faltantes_lista.append(f"Prio {prioridad_pct:.1f}%<72%")
    if vol_5m < 1.5:
        faltantes_lista.append(f"Vol {vol_5m:.1f}x<1.5x")
    if taker < 60.0:
        faltantes_lista.append(f"Taker {taker:.0f}%<60%")
    if al_ratio < 0.50:
        faltantes_lista.append(f"Al {al_5m}<2/4")
    if ob_ratio < 1.0:
        faltantes_lista.append(f"OB {ob_ratio:.2f}<1.0")
    if not no_estirada:
        faltantes_lista.append(f"Var {var_24h:+.1f}% estirada")

    if not faltantes_lista:
        return (
            "🎯 LISTA TRADER • ENTRADA ACTIVA",
            "LISTA TRADER • DISPARO / CEBO ACTIVO",
            comp_lbl,
            "DISPARO SPOT 5M VERIFICADO • SL/TP1 LISTOS",
        )

    cond_relevo = no_estirada and (
        urgencia_pct >= 62.0
        or pot_pg >= 54.5
        or ((0.0 < bb_1h <= 3.0) and (al_ratio >= 0.50 or taker >= 54.0))
        or ((0.0 < bb_1h <= 6.5) and vol_5m >= 1.5 and taker >= 52.0)
    )
    if cond_relevo:
        motivo_corto = " • ".join(faltantes_lista[:2])
        return (
            "🔥 RELEVO URGENTE • ESPERAR CONFIRMACIÓN",
            "RELEVO URGENTE • COLA CALIENTE TRADER",
            comp_lbl,
            f"FALTA: {motivo_corto}",
        )

    if vol_5m >= 1.5 and taker < 52.0:
        trader_lbl = "EN CAJA • VOLUMEN SIN DEMANDA (TAKER <52%)"
    else:
        trader_lbl = "EN CAJA • ESPERAR FLUJO 5M"
    return "🧠 EN CAJA • VIGILANCIA", "EN CAJA • SEGUIMIENTO COMPRESIÓN", comp_lbl, trader_lbl


def escribir_json_atomico(target_path: Path, payload: Any) -> None:
    parent = target_path.parent if str(target_path.parent) else Path(".")
    parent.mkdir(parents=True, exist_ok=True)
    raw = json.dumps(payload, ensure_ascii=False, indent=2)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{target_path.name}.", suffix=".tmp", dir=str(parent))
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


def _extraer_retry_after_tg(err_body: str, default_wait: int = 15) -> int:
    try:
        data = json.loads(err_body)
        ra = data.get("parameters", {}).get("retry_after")
        if ra is not None:
            return max(2, int(ra)) + 2
    except Exception:
        pass
    m = re.search(r"retry after\s+(\d+)", err_body, flags=re.IGNORECASE)
    if m:
        return max(2, int(m.group(1))) + 2
    return default_wait


def _telegram_request_with_retry(
    token: str,
    method: str,
    payload_bytes: bytes,
    content_type: str,
    timeout: int = 30,
    max_retries: int = 4,
) -> bool:
    url = f"https://api.telegram.org/bot{token}/{method}"
    for attempt in range(1, max_retries + 1):
        req = urllib.request.Request(
            url,
            data=payload_bytes,
            headers={"Content-Type": content_type},
            method="POST",
        )
        try:
            with urllib.request.urlopen(req, timeout=timeout) as resp:
                resp.read()
            return True
        except HTTPError as exc:
            err_body = exc.read().decode("utf-8", errors="replace")
            if exc.code == 429 and attempt < max_retries:
                wait_s = _extraer_retry_after_tg(err_body, default_wait=15)
                logger.warning("Telegram 429 en %s; esperando %ss (%d/%d)...", method, wait_s, attempt, max_retries)
                time.sleep(wait_s)
                continue
            logger.warning("Telegram %s HTTPError %s (%d/%d): %s", method, exc.code, attempt, max_retries, err_body)
            return False
        except Exception as exc:
            if attempt < max_retries:
                time.sleep(4)
                continue
            logger.warning("Error final en Telegram %s: %s", method, exc)
            return False
    return False


def send_telegram_document(
    token: str,
    chat_id: str,
    topic_id: Optional[int],
    file_path: Path,
    caption: str = "",
    timeout: int = 90,
) -> bool:
    if not token or not chat_id or not file_path.exists():
        return False
    boundary = f"----MatrizCentralV784{int(time.time() * 1000)}"
    body = bytearray()
    fields: Dict[str, Any] = {"chat_id": chat_id}
    if topic_id is not None:
        fields["message_thread_id"] = topic_id
    if caption:
        fields["caption"] = caption[:1024]
    for k, v in fields.items():
        body.extend(f'--{boundary}\r\nContent-Disposition: form-data; name="{k}"\r\n\r\n{v}\r\n'.encode("utf-8"))
    file_bytes = file_path.read_bytes()
    body.extend(
        f'--{boundary}\r\nContent-Disposition: form-data; name="document"; filename="{file_path.name}"\r\n'
        f"Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n".encode("utf-8")
    )
    body.extend(file_bytes)
    body.extend(f"\r\n--{boundary}--\r\n".encode("utf-8"))
    return _telegram_request_with_retry(
        token=token,
        method="sendDocument",
        payload_bytes=bytes(body),
        content_type=f"multipart/form-data; boundary={boundary}",
        timeout=timeout,
    )


def send_telegram_message(
    token: str,
    chat_id: str,
    topic_id: Optional[int],
    text: str,
    timeout: int = 30,
) -> bool:
    if not token or not chat_id or not text:
        return False
    chunks: List[str] = []
    remaining = text
    while remaining:
        if len(remaining) <= 4000:
            chunks.append(remaining)
            break
        cut = remaining.rfind("\n", 0, 4000)
        if cut <= 0:
            cut = 4000
        chunks.append(remaining[:cut])
        remaining = remaining[cut:].lstrip("\n")

    all_ok = True
    for idx, ch in enumerate(chunks):
        payload: Dict[str, Any] = {
            "chat_id": chat_id,
            "text": ch,
            "disable_web_page_preview": True,
        }
        if topic_id is not None:
            payload["message_thread_id"] = topic_id
        ok = _telegram_request_with_retry(
            token=token,
            method="sendMessage",
            payload_bytes=json.dumps(payload).encode("utf-8"),
            content_type="application/json",
            timeout=timeout,
        )
        if not ok:
            all_ok = False
        if idx + 1 < len(chunks):
            time.sleep(0.5)
    return all_ok


def _extraer_metricas_item(item: Dict[str, Any]) -> Dict[str, Any]:
    tf1h = item.get("timeframes", {}).get("1h", {}) if isinstance(item.get("timeframes"), dict) else {}
    ob = item.get("libro_ordenes", {}) if isinstance(item.get("libro_ordenes"), dict) else {}

    if item.get("precio") is not None:
        precio = safe_float(item.get("precio"), 0.0)
    elif item.get("precio_actual") is not None:
        precio = safe_float(item.get("precio_actual"), 0.0)
    else:
        precio = safe_float(item.get("precio_inicial"), 0.0)

    if item.get("cambio_24h_pct") is not None:
        var_24h = safe_float(item.get("cambio_24h_pct"), 0.0)
    elif item.get("var_24h_pct") is not None:
        var_24h = safe_float(item.get("var_24h_pct"), 0.0)
    else:
        var_24h = safe_float(item.get("var_24h"), 0.0)

    bb_raw = item.get("bb_1h")
    if bb_raw is None and isinstance(tf1h.get("bollinger"), dict):
        bb_raw = tf1h.get("bollinger", {}).get("width_pct")
    bb_1h = safe_float(bb_raw, 0.0)

    vol_raw = item.get("vol_5m_mult")
    vol_f = safe_float(vol_raw, -1.0) if vol_raw is not None else -1.0
    vol_5m_mult: Optional[float] = round(vol_f, 2) if vol_f >= 0 else None

    taker_raw = item.get("taker_buy_pct")
    if taker_raw is None:
        taker_raw = ob.get("taker_buy_pct") if ob.get("taker_buy_pct") is not None else item.get("taker_buy")
    taker_f = safe_float(taker_raw, -1.0) if taker_raw is not None else -1.0
    taker_buy_pct: Optional[float] = round(taker_f, 1) if taker_f >= 0 else None

    ob_raw = item.get("ob_ratio") if item.get("ob_ratio") is not None else ob.get("imbalance_bid_ask")
    ob_ratio = safe_float(ob_raw, 0.0)

    al_raw = str(item.get("alineacion_5m") or "").strip()
    al_5m = al_raw if _is_valid_al5m(al_raw) else ""

    coin = normalize_coin(item.get("coin") or item.get("symbol") or item.get("moneda"))
    dato_5m_valido = bool(vol_5m_mult is not None and taker_buy_pct is not None and item.get("dato_5m_valido", True))

    return {
        "precio": precio,
        "cambio_24h_pct": round(var_24h, 2),
        "alineacion_5m": al_5m,
        "bb_1h": round(bb_1h, 2),
        "vol_5m_mult": vol_5m_mult,
        "taker_buy_pct": taker_buy_pct,
        "ob_ratio": round(ob_ratio, 2),
        "dato_5m_valido": dato_5m_valido,
        "dashboard_url": construir_dashboard_url(coin, precio, round(var_24h, 2)),
    }


def _merge_telemetria(base: Dict[str, Any], incoming: Dict[str, Any]) -> Dict[str, Any]:
    out = dict(base)
    if safe_float(out.get("precio"), 0.0) <= 0 and safe_float(incoming.get("precio"), 0.0) > 0:
        out["precio"] = incoming["precio"]
    if safe_float(out.get("cambio_24h_pct"), 0.0) == 0.0 and safe_float(incoming.get("cambio_24h_pct"), 0.0) != 0.0:
        out["cambio_24h_pct"] = incoming["cambio_24h_pct"]
    if safe_float(out.get("bb_1h"), 0.0) <= 0 and safe_float(incoming.get("bb_1h"), 0.0) > 0:
        out["bb_1h"] = incoming["bb_1h"]
    if out.get("vol_5m_mult") is None and incoming.get("vol_5m_mult") is not None:
        out["vol_5m_mult"] = incoming["vol_5m_mult"]
    if out.get("taker_buy_pct") is None and incoming.get("taker_buy_pct") is not None:
        out["taker_buy_pct"] = incoming["taker_buy_pct"]
    if not _is_valid_al5m(out.get("alineacion_5m")) and _is_valid_al5m(incoming.get("alineacion_5m")):
        out["alineacion_5m"] = incoming["alineacion_5m"]
    if safe_float(out.get("ob_ratio"), 0.0) <= 0 and safe_float(incoming.get("ob_ratio"), 0.0) > 0:
        out["ob_ratio"] = incoming["ob_ratio"]
    out["dato_5m_valido"] = bool(out.get("vol_5m_mult") is not None and out.get("taker_buy_pct") is not None)
    return out


def _resolver_libro_auditoria(v13_xlsx: Path) -> Optional[Path]:
    if v13_xlsx and v13_xlsx.exists():
        return v13_xlsx
    for fallback_name in (
        "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v13_MATRIZ_CENTRAL.xlsx",
        "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v12_TESOROS_CICLO.xlsx",
    ):
        fb = Path(fallback_name)
        if fb.exists():
            return fb
    for p in sorted(Path(".").glob("AUDITORIA_MAESTRA_UNIFICADA_*.xlsx"), reverse=True):
        if p.exists():
            return p
    return None


def _resolver_libro_cazador(cazador_xlsx: Optional[Path]) -> Optional[Path]:
    if cazador_xlsx and cazador_xlsx.exists():
        return cazador_xlsx
    for cand_name in (
        "HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx",
        "HISTORICO_CAZADOR_TACTICO.xlsx",
        "CAZADOR_TACTICO_V6.xlsx",
        "CAZADOR_TACTICO_PRECISION_V3.xlsx",
    ):
        cand = Path(cand_name)
        if cand.exists():
            return cand
    for p in sorted(Path(".").glob("*CAZADOR*.xlsx")):
        if p.exists():
            return p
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


def _leer_hoja_simple(xls: pd.ExcelFile, sheet_name: str) -> pd.DataFrame:
    if sheet_name not in xls.sheet_names:
        return pd.DataFrame()
    try:
        df = pd.read_excel(xls, sheet_name=sheet_name)
        df.columns = [str(c).strip() for c in df.columns]
        return df
    except Exception:
        return pd.DataFrame()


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
        "rojas_corte_fallback": [],
        "rojas_mes_eventos": [],
        "fecha_corte_fallback": "",
        "proceso_15": [],
        "autopsia_rows": [],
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

    df_10 = _leer_tabla_por_cabecera(xls, "10_CAZADOR_Y_EMBUDO", {"Moneda", "Catalogación"})
    if not df_10.empty:
        sub_is_decimal = _col_is_decimal_pct(df_10["Máx. Subida (%)"]) if "Máx. Subida (%)" in df_10.columns else False
        agg_10: Dict[str, Dict[str, Any]] = {}
        rojas_fechas_10: Dict[str, List[Dict[str, Any]]] = {}
        for _, row in df_10.iterrows():
            coin = normalize_coin(row.get("Moneda"))
            if not coin:
                continue
            cat = normalize_color(row.get("Catalogación"))
            f_str = str(row.get("Fecha") or "").strip()[:10]
            p_ini = safe_float(row.get("Precio Inicial ($)"), 0.0)
            max_sub_raw = safe_float(row.get("Máx. Subida (%)"), 0.0)
            max_sub_pct = (max_sub_raw * 100.0) if sub_is_decimal else max_sub_raw

            if cat == "ROJO" and is_valid_date_str(f_str):
                ev_r = {
                    "moneda": coin,
                    "fecha_roja": f_str,
                    "precio_deteccion": p_ini,
                    "max_subida_hist_pct": round(max_sub_pct, 2),
                }
                rojas_fechas_10.setdefault(f_str, []).append(ev_r)
                res["rojas_mes_eventos"].append(ev_r)

            rec = agg_10.setdefault(coin, {"reps": 0, "v": 0, "a": 0, "r": 0, "f1": f_str, "last_cat": cat, "precio": 0.0})
            rec["reps"] += 1
            if cat == "VERDE":
                rec["v"] += 1
            elif cat == "AMARILLO":
                rec["a"] += 1
            elif cat == "ROJO":
                rec["r"] += 1
            if cat:
                rec["last_cat"] = cat
            if p_ini > 0:
                rec["precio"] = p_ini
            if f_str and (not rec["f1"] or f_str < rec["f1"]):
                rec["f1"] = f_str

        if rojas_fechas_10:
            max_f10 = max(rojas_fechas_10.keys())
            res["fecha_corte_fallback"] = max_f10
            res["rojas_corte_fallback"] = rojas_fechas_10[max_f10]

        for coin, rec in agg_10.items():
            prev = res["espejo_cazador"].get(coin)
            if prev is None:
                res["espejo_cazador"][coin] = {
                    "moneda": coin,
                    "reps_cazador": rec["reps"],
                    "veces_verde": rec["v"],
                    "veces_amarilla": rec["a"],
                    "veces_roja": rec["r"],
                    "1ra_fecha_cazador": rec["f1"],
                    "max_subida_pct": 0.0,
                    "estado_alineacion": "CAZADOR_V6_SYNC",
                    "ultima_cat": rec["last_cat"],
                    "precio_inicial": rec["precio"],
                }
            else:
                prev["reps_cazador"] = max(prev["reps_cazador"], rec["reps"])
                prev["veces_verde"] = max(prev["veces_verde"], rec["v"])
                prev["veces_amarilla"] = max(prev["veces_amarilla"], rec["a"])
                prev["veces_roja"] = max(prev["veces_roja"], rec["r"])
                prev["ultima_cat"] = rec["last_cat"]
                if rec["precio"] > 0:
                    prev["precio_inicial"] = rec["precio"]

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
            tiene_origen_limpio = coin in res["espejo_cazador"] or is_valid_date_str(f_verde) or is_valid_date_str(f_caz) or (p_base_v > 0 and apar > 0)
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
                "wins_8pct": safe_int(row.get("Wins_8Pct"), 0),
                "max_subida_hist_pct": safe_float(row.get("Max_Subida_Hist_Pct"), 0.0),
                "precio_base_verde": p_base_v,
                "precio_actual": p_act,
                "ob_ratio": safe_float(row.get("OB_Ratio"), 0.0),
                "rsi_1h": safe_float(row.get("RSI_1H"), 0.0),
                "reps_cazador": res["espejo_cazador"].get(coin, {}).get("reps_cazador", apar),
            }

    df_v = _leer_tabla_por_cabecera(xls, "3_VERDES_ANALISIS", {"Ticker", "Ruta Colores", "Fecha Verde"})
    if not df_v.empty:
        v24_is_decimal = _col_is_decimal_pct(df_v["Var 24h (%)"]) if "Var 24h (%)" in df_v.columns else False
        for _, row in df_v.iterrows():
            coin = normalize_coin(row.get("Ticker"))
            if not coin:
                continue
            f_v = str(row.get("Fecha Verde") or "").strip()
            p_v = safe_float(row.get("Precio Verde ($)"), 0.0)
            p_a = safe_float(row.get("Precio Actual ($)"), 0.0)
            v24 = safe_float(row.get("Var 24h (%)"), 0.0)
            if v24_is_decimal and v24 != 0.0:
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
            if coin:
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
            if coin:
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
            win8 = str(row.get("Win_8Pct") or "").strip().upper() == "SI"
            win15 = str(row.get("Win_15_5Pct") or "").strip().upper() == "SI"
            es_directa = ("DIRECTA" in tipo_rec.upper()) or (paso_am == "NO")
            prev = res["verde_a_roja_5c"].get(coin)
            if prev is None:
                res["verde_a_roja_5c"][coin] = {
                    "moneda": coin,
                    "tipo_recorrido": tipo_rec,
                    "es_directa": es_directa,
                    "paso_amarilla": paso_am or ("NO" if es_directa else "SI"),
                    "retorno_max_pct": ret_max,
                    "wins_8pct": 1 if win8 else 0,
                    "wins_15_5pct": 1 if win15 else 0,
                    "eventos_vr": 1,
                    "dias": max(1, safe_int(row.get("Cantidad_de_Dias"), 1)),
                }
            else:
                prev["eventos_vr"] += 1
                if es_directa:
                    prev["es_directa"] = True
                    prev["tipo_recorrido"] = tipo_rec
                    prev["paso_amarilla"] = "NO"
                prev["retorno_max_pct"] = max(prev["retorno_max_pct"], ret_max)
                if win8:
                    prev["wins_8pct"] += 1
                if win15:
                    prev["wins_15_5pct"] += 1

    df_5b = _leer_tabla_por_cabecera(xls, "5B_COMPRIMIDAS_TRADER", {"Moneda", "BB_Width_1H_Pct"})
    if not df_5b.empty:
        for _, row in df_5b.iterrows():
            coin = normalize_coin(row.get("Moneda"))
            if coin:
                raw_v5 = safe_float(row.get("Vol_5m_x"), -1.0)
                res["comprimidas_5b"][coin] = {
                    "moneda": coin,
                    "bb_1h": safe_float(row.get("BB_Width_1H_Pct"), 0.0),
                    "precio": safe_float(row.get("Precio_Actual"), 0.0),
                    "alineacion_5m": str(row.get("Alineacion_5m") or "").strip(),
                    "vol_5m_mult": raw_v5 if raw_v5 >= 0 else None,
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
            vol_f = safe_float(raw_vol, -1.0) if pd.notna(raw_vol) else -1.0
            raw_taker = row.get("Taker Buy 5m %")
            taker_f = safe_float(raw_taker, -1.0) if pd.notna(raw_taker) else -1.0
            res["pregatillo_6"][coin] = {
                "moneda": coin,
                "precio": safe_float(row.get("Precio Actual"), 0.0),
                "bb_1h": safe_float(row.get("BB Width 1h %"), 0.0),
                "ob_ratio": safe_float(row.get("OB Ratio"), 0.0),
                "alineacion_5m": str(row.get("Alineación 5m") or "").strip(),
                "vol_5m_mult": vol_f if vol_f >= 0 else None,
                "taker_buy_pct": taker_f if taker_f >= 0 else None,
                "stop_loss": safe_float(row.get("Stop Loss"), 0.0),
                "tp1": safe_float(row.get("TP1 (+15.5%)"), 0.0),
                "wins_8pct": safe_int(row.get("Wins_8Pct_Hist"), 0.0),
            }

    df_15 = _leer_hoja_simple(xls, "15_COMPRIMIDAS_SEG_CONTINUO")
    if not df_15.empty:
        for _, row in df_15.iterrows():
            coin = normalize_coin(row.get("Moneda") or row.get("Ticker") or row.get("Symbol"))
            if not coin:
                continue
            res["proceso_15"].append({
                "moneda": coin,
                "fecha_1ra": str(row.get("Fecha") or row.get("1ra_Fecha") or row.get("Fecha_Deteccion") or "").strip()[:10],
                "dias": max(1, safe_int(row.get("Dias") or row.get("Cantidad_de_Dias"), 1)),
                "color": normalize_color(row.get("Color") or row.get("Catalogación") or row.get("Bloque")),
                "ruta": str(row.get("Ruta") or row.get("Ruta_Colores") or "").strip(),
                "precio_entrada": safe_float(row.get("Precio_Entrada") or row.get("Precio Inicial ($)"), 0.0),
                "pct_max": safe_float(row.get("Max_Pct") or row.get("Máx. Subida (%)") or row.get("Retorno_Max_Pct"), 0.0),
                "pct_min": safe_float(row.get("Min_Pct") or row.get("Mín. Caída (%)"), 0.0),
                "estado": str(row.get("Estado") or row.get("Veredicto") or "").strip(),
            })

    for sheet_aut in ("autopsia1_ordenadas", "autopsia2_hoy", "autopsia3_hoy"):
        if sheet_aut not in xls.sheet_names:
            continue
        df_a = pd.DataFrame()
        for req in ({"Moneda"}, {"Ticker"}, {"Symbol"}):
            df_a = _leer_tabla_por_cabecera(xls, sheet_aut, req, max_scan=20)
            if not df_a.empty:
                break
        if df_a.empty:
            df_a = _leer_hoja_simple(xls, sheet_aut)
        if df_a.empty:
            continue
        for _, row in df_a.iterrows():
            coin = normalize_coin(row.get("Moneda") or row.get("Ticker") or row.get("Symbol"))
            if not coin:
                continue
            res["autopsia_rows"].append({
                "fuente": sheet_aut,
                "moneda": coin,
                "bb_1h": safe_float(row.get("BB_1H") or row.get("BB Width 1h %") or row.get("BB_Width_1H_Pct"), 0.0),
                "vol_5m": safe_float(row.get("Vol_5m") or row.get("Vol Surge 5m") or row.get("Vol_5m_x"), 0.0),
                "taker": safe_float(row.get("Taker_Buy") or row.get("Taker Buy 5m %") or row.get("Taker_Pct"), 0.0),
                "ob_ratio": safe_float(row.get("OB_Ratio") or row.get("OB Ratio"), 0.0),
                "alineacion_5m": str(row.get("Alineacion_5m") or row.get("Alineación 5m") or "").strip(),
                "dias": max(1, safe_int(row.get("Dias") or row.get("Cantidad_de_Dias"), 1)),
                "retorno_pct": safe_float(row.get("Retorno_Max_Pct") or row.get("Max_Subida_Pct") or row.get("Ganancia_Pct"), 0.0),
            })

    if not res["autopsia_rows"] and res["verde_a_roja_5c"]:
        for coin_vr, vr in res["verde_a_roja_5c"].items():
            if vr.get("wins_8pct", 0) > 0:
                res["autopsia_rows"].append({
                    "fuente": "5C_VERDE_A_ROJA (Wins >=8%)",
                    "moneda": coin_vr,
                    "bb_1h": safe_float((res["comprimidas_5b"].get(coin_vr) or {}).get("bb_1h"), 0.0),
                    "vol_5m": safe_float((res["comprimidas_5b"].get(coin_vr) or {}).get("vol_5m_mult"), 0.0),
                    "taker": 0.0,
                    "ob_ratio": safe_float((res["comprimidas_5b"].get(coin_vr) or {}).get("ob_ratio"), 0.0),
                    "alineacion_5m": str((res["comprimidas_5b"].get(coin_vr) or {}).get("alineacion_5m") or ""),
                    "dias": safe_int(vr.get("dias"), 1),
                    "retorno_pct": safe_float(vr.get("retorno_max_pct"), 0.0),
                })

    return res


def cargar_estado_y_cadena(
    state_path: Path, signals_path: Path
) -> Tuple[Dict[str, Dict[str, Any]], Dict[str, List[Dict[str, Any]]], Dict[str, Any]]:
    telemetria: Dict[str, Dict[str, Any]] = {}
    cadena: Dict[str, List[Dict[str, Any]]] = {
        "pregatillo_5m": [],
        "comprimidas": [],
        "ganadoras_hoy": [],
    }
    meta_ciclo: Dict[str, Any] = {
        "id_ciclo": "",
        "corte_vivo_art": "",
        "btc_vivo": {},
        "fecha_corte_rojas": "",
        "rojas_corte_hoy": [],
        "seguimiento_rojas_hoy": [],
        "ganadoras_consolidadas": [],
        "live_coverage": {},
    }

    for jf in [state_path, signals_path, Path("reporte_ia_tactico.json")]:
        if not jf or not jf.exists():
            continue
        try:
            data = json.loads(jf.read_text(encoding="utf-8"))
        except Exception as exc:
            logger.warning("No se pudo parsear %s: %s", jf.name, exc)
            continue

        if not isinstance(data, dict):
            continue

        if data.get("id_ciclo") and not meta_ciclo["id_ciclo"]:
            meta_ciclo["id_ciclo"] = str(data["id_ciclo"]).strip()
        if (data.get("corte_vivo_art") or data.get("actualizado_art")) and not meta_ciclo["corte_vivo_art"]:
            meta_ciclo["corte_vivo_art"] = str(data.get("corte_vivo_art") or data.get("actualizado_art")).strip()
        if isinstance(data.get("btc_vivo"), dict) and data["btc_vivo"] and not meta_ciclo["btc_vivo"]:
            meta_ciclo["btc_vivo"] = data["btc_vivo"]

        raw_activos = data.get("activos") or data.get("top_candidatas") or data.get("candidatas")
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
                if c not in telemetria:
                    telemetria[c] = m_info
                else:
                    telemetria[c] = _merge_telemetria(telemetria[c], m_info)

        c_node = data.get("cadena_v13") if isinstance(data.get("cadena_v13"), dict) else data.get("cadena_v12")
        if isinstance(c_node, dict):
            for sec in ("pregatillo_5m", "comprimidas", "ganadoras_hoy"):
                lst = c_node.get(sec)
                if not isinstance(lst, list):
                    continue
                existing_sec = {x["coin"] for x in cadena[sec]}
                for entry in lst:
                    if not isinstance(entry, dict):
                        continue
                    c = normalize_coin(entry.get("coin") or entry.get("symbol") or entry.get("moneda"))
                    if not c:
                        continue
                    m_info = _extraer_metricas_item(entry)
                    m_info["coin"] = c
                    m_info["symbol"] = f"{c}USDT"
                    for extra_k in ("stop_loss", "tp1", "estado_cazador", "precio_inicial", "subida_hoy_pct", "max_subida_hoy_pct"):
                        if extra_k in entry:
                            m_info[extra_k] = entry[extra_k]
                    if c not in existing_sec:
                        cadena[sec].append(m_info)
                        existing_sec.add(c)
                    if c not in telemetria:
                        telemetria[c] = dict(m_info)
                    else:
                        telemetria[c] = _merge_telemetria(telemetria[c], m_info)

    return telemetria, cadena, meta_ciclo


def _fusionar_metricas_espejo(
    coin: str,
    tel: Optional[Dict[str, Any]],
    bm: Optional[Dict[str, Any]],
    v_det: Optional[Dict[str, Any]],
    c5b: Optional[Dict[str, Any]],
    pg6: Optional[Dict[str, Any]],
    caz: Optional[Dict[str, Any]],
    vr5c: Optional[Dict[str, Any]] = None,
    live_tickers: Optional[Dict[str, Dict[str, float]]] = None,
    require_live: bool = False,
) -> Dict[str, Any]:
    tel = tel or {}
    bm = bm or {}
    v_det = v_det or {}
    c5b = c5b or {}
    pg6 = pg6 or {}
    caz = caz or {}
    vr5c = vr5c or {}
    live_t = (live_tickers or {}).get(coin, {})

    if require_live and live_tickers:
        precio = safe_float(live_t.get("precio"), 0.0)
        var_24h = safe_float(live_t.get("var_24h_pct"), 0.0)
        bb_1h = 0.0
        vol_5m: Optional[float] = None
        taker: Optional[float] = None
        dato_5m_valido = False
        ob_ratio = 0.0
        al_5m = "N/D"
    else:
        precio = (
            safe_float(live_t.get("precio"), 0.0)
            or safe_float(tel.get("precio"), 0.0)
            or safe_float(pg6.get("precio"), 0.0)
            or safe_float(c5b.get("precio"), 0.0)
            or safe_float(bm.get("precio_actual"), 0.0)
            or safe_float(v_det.get("precio_actual"), 0.0)
            or safe_float(bm.get("precio_base_verde"), 0.0)
            or safe_float(v_det.get("precio_verde"), 0.0)
            or safe_float(caz.get("precio"), 0.0)
            or safe_float(caz.get("precio_inicial"), 0.0)
        )
        if live_t.get("var_24h_pct") is not None:
            var_24h = safe_float(live_t.get("var_24h_pct"), 0.0)
        elif tel.get("cambio_24h_pct") is not None:
            var_24h = safe_float(tel.get("cambio_24h_pct"), 0.0)
        elif v_det.get("var_24h_pct") is not None:
            var_24h = safe_float(v_det.get("var_24h_pct"), 0.0)
        else:
            var_24h = safe_float(caz.get("var_24h_pct"), 0.0)

        bb_1h = safe_float(tel.get("bb_1h"), 0.0) or safe_float(pg6.get("bb_1h"), 0.0) or safe_float(c5b.get("bb_1h"), 0.0)

        vol_5m = None
        for cand_v in (tel.get("vol_5m_mult"), pg6.get("vol_5m_mult"), c5b.get("vol_5m_mult")):
            if cand_v is not None and safe_float(cand_v, -1.0) >= 0:
                vol_5m = round(safe_float(cand_v, 0.0), 2)
                break

        taker = None
        for cand_t in (tel.get("taker_buy_pct"), pg6.get("taker_buy_pct")):
            if cand_t is not None and safe_float(cand_t, -1.0) >= 0:
                taker = round(safe_float(cand_t, 0.0), 1)
                break

        dato_5m_valido = bool(vol_5m is not None and taker is not None)
        ob_ratio = (
            safe_float(tel.get("ob_ratio"), 0.0)
            or safe_float(pg6.get("ob_ratio"), 0.0)
            or safe_float(c5b.get("ob_ratio"), 0.0)
            or safe_float(bm.get("ob_ratio"), 0.0)
        )
        al_5m = "N/D"
        for cand_al in (tel.get("alineacion_5m"), pg6.get("alineacion_5m"), c5b.get("alineacion_5m")):
            if _is_valid_al5m(cand_al):
                al_5m = str(cand_al).strip()
                break

    vol_calc = vol_5m if vol_5m is not None else 0.0
    taker_calc = taker if taker is not None else 0.0

    wins_8pct = max(safe_int(bm.get("wins_8pct"), 0), safe_int(pg6.get("wins_8pct"), 0), safe_int(vr5c.get("wins_8pct"), 0))
    max_sub_hist = max(safe_float(bm.get("max_subida_hist_pct"), 0.0), safe_float(caz.get("max_subida_pct"), 0.0), safe_float(vr5c.get("retorno_max_pct"), 0.0))
    reps_caz = max(safe_int(caz.get("reps_cazador"), 0), safe_int(bm.get("reps_cazador"), 0))
    dias = max(1, safe_int(c5b.get("dias"), safe_int(vr5c.get("dias"), 1)))

    pot_sub = calcular_potencial_subida(
        precio=precio,
        var_24h=round(var_24h, 2),
        al_5m=al_5m if al_5m != "N/D" else "1/4",
        bb_1h=round(bb_1h, 2),
        vol_5m=vol_calc,
        taker=taker_calc,
        max_sub_hist=max_sub_hist,
        wins_8pct=wins_8pct,
        reps_caz=reps_caz,
    )

    return {
        "moneda": coin,
        "symbol": f"{coin}USDT",
        "precio": precio,
        "var_24h_pct": round(var_24h, 2),
        "alineacion_5m": al_5m,
        "bb_1h": round(bb_1h, 2),
        "vol_5m_mult": vol_5m,
        "taker_buy_pct": taker,
        "dato_5m_valido": dato_5m_valido,
        "ob_ratio": round(ob_ratio, 2),
        "potencial_subida": pot_sub,
        "score": pot_sub,
        "wins_8pct": wins_8pct,
        "max_subida_hist_pct": max_sub_hist,
        "reps_cazador": reps_caz,
        "dias": dias,
        "dashboard_url": construir_dashboard_url(coin, precio, round(var_24h, 2)),
    }


def _evaluar_carril_verde_a_roja(
    coin: str,
    merged: Dict[str, Any],
    bm: Dict[str, Any],
    vr5c: Dict[str, Any],
    caz: Dict[str, Any],
) -> Tuple[bool, str, str]:
    bb_1h = safe_float(merged.get("bb_1h"), 0.0)
    var_24h = safe_float(merged.get("var_24h_pct"), 0.0)
    ob_r = safe_float(merged.get("ob_ratio"), 0.0)
    taker = safe_float(merged.get("taker_buy_pct"), 0.0)
    ruta = str(bm.get("ruta_colores") or vr5c.get("tipo_recorrido") or "").strip()
    max_ret_vr = max(safe_float(vr5c.get("retorno_max_pct"), 0.0), safe_float(merged.get("max_subida_hist_pct"), 0.0))

    cond_vivo = (0.0 < bb_1h <= 6.5) and (-5.0 <= var_24h <= 8.0) and (ob_r >= 1.5 or taker >= 55.0)
    cond_hist_directa = bool(vr5c.get("es_directa")) or ("🟢->🔴" in ruta and "🟡" not in ruta)

    if cond_vivo and cond_hist_directa:
        return True, "CARRIL RÁPIDO V->R (VIVO + HISTÓRICO)", f"BB1H {bb_1h:.1f}% • OB {ob_r:.2f} • Salto Directo (Max {max_ret_vr:.1f}%)"
    if cond_vivo:
        return True, "CARRIL RÁPIDO V->R (COMPRESIÓN VIVA)", f"BB1H {bb_1h:.1f}% • Var24h {var_24h:+.1f}% • OB {ob_r:.2f}"
    if cond_hist_directa and (0.0 < bb_1h <= 8.5):
        return True, "CARRIL RÁPIDO V->R (PATRÓN DIRECTO + CAJA)", f"BB1H {bb_1h:.1f}% • {vr5c.get('tipo_recorrido') or ruta} • Max {max_ret_vr:.1f}%"
    if cond_hist_directa:
        return False, "CARRIL RÁPIDO V->R (HISTÓRICO SIN CAJA VIVA)", f"{vr5c.get('tipo_recorrido') or ruta} • Max {max_ret_vr:.1f}%"
    if vr5c:
        return False, "CARRIL LENTO (V->A->R MADURACIÓN)", f"{vr5c.get('tipo_recorrido') or ruta} • Max {max_ret_vr:.1f}%"
    return False, "CARRIL LENTO (MADURACIÓN POOL)", f"BB1H {bb_1h:.1f}% • En seguimiento"


def _aplicar_live_5m(row: Dict[str, Any], live_5m_batch: Dict[str, Dict[str, Any]]) -> None:
    c = row.get("moneda")
    mf5 = live_5m_batch.get(c) if c else None
    if not mf5:
        return
    if safe_float(mf5.get("precio"), 0.0) > 0:
        row["precio"] = mf5["precio"]
    if mf5.get("vol_5m_mult") is not None:
        row["vol_5m_mult"] = mf5["vol_5m_mult"]
    if mf5.get("taker_buy_pct") is not None:
        row["taker_buy_pct"] = mf5["taker_buy_pct"]
    if mf5.get("bb_1h") is not None and safe_float(mf5.get("bb_1h"), 0.0) > 0:
        row["bb_1h"] = mf5["bb_1h"]
    if mf5.get("ob_ratio") is not None and safe_float(mf5.get("ob_ratio"), 0.0) > 0:
        row["ob_ratio"] = mf5["ob_ratio"]
    if _is_valid_al5m(mf5.get("alineacion_5m")):
        row["alineacion_5m"] = mf5["alineacion_5m"]
    if "dato_5m_valido" in mf5:
        row["dato_5m_valido"] = bool(mf5.get("dato_5m_valido"))
    else:
        row["dato_5m_valido"] = bool(
            row.get("vol_5m_mult") is not None and row.get("taker_buy_pct") is not None
        )
    row["dashboard_url"] = construir_dashboard_url(c, row["precio"], safe_float(row.get("var_24h_pct"), 0.0))


def _calcular_autopsia_stats(
    autopsia_raw: List[Dict[str, Any]],
    verde_a_roja_5c: Dict[str, Dict[str, Any]],
    rojas_pregatillo: List[Dict[str, Any]],
) -> Tuple[Dict[str, Any], List[Dict[str, Any]]]:
    bbs = [safe_float(x.get("bb_1h")) for x in autopsia_raw if safe_float(x.get("bb_1h")) > 0]
    vols = [safe_float(x.get("vol_5m")) for x in autopsia_raw if safe_float(x.get("vol_5m")) > 0]
    takers = [safe_float(x.get("taker")) for x in autopsia_raw if safe_float(x.get("taker")) > 0]
    obs = [safe_float(x.get("ob_ratio")) for x in autopsia_raw if safe_float(x.get("ob_ratio")) > 0]
    dias_lst = [safe_int(x.get("dias"), 1) for x in autopsia_raw if safe_int(x.get("dias"), 0) > 0]

    def _avg(lst: List[float], default: float) -> float:
        return round(sum(lst) / len(lst), 2) if lst else default

    fuente_default = (
        str(autopsia_raw[0].get("fuente"))
        if autopsia_raw and all(x.get("fuente") == autopsia_raw[0].get("fuente") for x in autopsia_raw)
        else ("autopsia1/2/3 (libro espejo)" if autopsia_raw else "Parámetros base + 5C_VERDE_A_ROJA")
    )

    stats = {
        "muestra_autopsia": len(autopsia_raw),
        "fuente_datos": fuente_default,
        "bb_1h_prom": _avg(bbs, 6.2),
        "vol_5m_prom": _avg(vols, 1.8),
        "taker_prom": _avg(takers, 60.0),
        "ob_ratio_prom": _avg(obs, 1.25),
        "dias_prom": _avg([float(d) for d in dias_lst], 3.0),
        "wins_8pct_vr": sum(safe_int(v.get("wins_8pct")) for v in verde_a_roja_5c.values()),
    }

    evaluacion_e4: List[Dict[str, Any]] = []
    for r in rojas_pregatillo:
        calce, detalle = evaluar_calce_autopsia(
            bb_1h=safe_float(r.get("bb_1h"), 0.0),
            al_5m=str(r.get("alineacion_5m") or "N/D"),
            vol_5m=safe_float(r.get("vol_5m_mult"), 0.0),
            taker=safe_float(r.get("taker_buy_pct"), 0.0),
            ob_ratio=safe_float(r.get("ob_ratio"), 0.0),
            dato_5m_valido=bool(r.get("dato_5m_valido")),
            autopsia_stats=stats,
        )
        r["calce_autopsia"] = calce
        r["detalle_autopsia"] = detalle
        r["consejo_entrada"] = generar_consejo_entrada_ganadoras(
            precio=safe_float(r.get("precio")),
            sl_val=safe_float(r.get("stop_loss")),
            tp1_val=safe_float(r.get("tp1")),
            bb_1h=safe_float(r.get("bb_1h")),
            al_5m=str(r.get("alineacion_5m") or "1/4"),
            vol_5m=safe_float(r.get("vol_5m_mult")),
            taker=safe_float(r.get("taker_buy_pct")),
            ob_ratio=safe_float(r.get("ob_ratio")),
            wins_8pct=safe_int(r.get("wins_8pct")),
            es_carril_vr=bool(r.get("_es_vr")),
            rol_pg=str(r.get("rol_pg") or ""),
            dato_5m_valido=bool(r.get("dato_5m_valido")),
            calce_autopsia=calce,
            detalle_autopsia=detalle,
        )
        evaluacion_e4.append({
            "moneda": r["moneda"],
            "rol_pg": r["rol_pg"],
            "calce_autopsia": calce,
            "detalle": detalle,
            "bb_1h": r["bb_1h"],
            "vol_5m_mult": r["vol_5m_mult"],
            "taker_buy_pct": r["taker_buy_pct"],
            "ob_ratio": r["ob_ratio"],
            "alineacion_5m": r["alineacion_5m"],
        })

    return stats, evaluacion_e4


def _construir_proceso_pre_explosion(
    proceso_15: List[Dict[str, Any]],
    rojas_corte_hoy: List[str],
    seguimiento_rojas_hoy: List[Dict[str, Any]],
    pool_verde_map: Dict[str, Dict[str, Any]],
    base_maestra: Dict[str, Dict[str, Any]],
    live_tickers: Dict[str, Dict[str, float]],
    fecha_corte_rojas: str,
) -> List[Dict[str, Any]]:
    hoy_str = fecha_corte_rojas or ahora_art().strftime("%Y-%m-%d")
    filas: List[Dict[str, Any]] = []
    vistas_hoy: Set[str] = set()

    for seg in seguimiento_rojas_hoy:
        c = seg["moneda"]
        vistas_hoy.add(c)
        p_ent = safe_float(seg.get("precio_deteccion"), 0.0)
        p_vivo = safe_float(seg.get("precio_vivo"), 0.0)
        pct_act = round(((p_vivo - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 and p_vivo > 0 else 0.0
        pct_max = safe_float(seg.get("max_subida_pct"), pct_act)
        if pct_max >= 8.0:
            est = "GANADORA >=+8%"
        elif pct_act >= 2.0:
            est = "DESPERTANDO"
        elif pct_act <= -6.0:
            est = "DESCARTADA"
        else:
            est = "EN CAJA"
        bm = base_maestra.get(c, {})
        filas.append({
            "bloque": "A • HOY",
            "moneda": c,
            "fecha_1ra": hoy_str,
            "dias": 1,
            "color_actual": "ROJO",
            "ruta_colores": bm.get("ruta_colores") or "ROJA HOY",
            "precio_entrada": p_ent,
            "precio_vivo": p_vivo,
            "pct_actual": pct_act,
            "pct_max": pct_max,
            "pct_min": min(0.0, pct_act),
            "estado": est,
        })

    vistas_b: Set[str] = set()
    for item in proceso_15:
        c = item["moneda"]
        if c in vistas_hoy or c in vistas_b:
            continue
        if live_tickers and c not in live_tickers:
            continue
        f1 = item.get("fecha_1ra") or ""
        if f1 == hoy_str:
            continue
        vistas_b.add(c)
        p_ent = safe_float(item.get("precio_entrada"), 0.0)
        p_vivo = safe_float((live_tickers.get(c) or {}).get("precio"), 0.0) or safe_float((pool_verde_map.get(c) or {}).get("precio"), 0.0)
        pct_act = round(((p_vivo - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 and p_vivo > 0 else 0.0
        pct_max = max(safe_float(item.get("pct_max"), 0.0), pct_act)
        pct_min = min(safe_float(item.get("pct_min"), 0.0), pct_act)
        if pct_max >= 8.0:
            est = item.get("estado") or "GANADORA >=+8%"
        elif pct_act <= -6.0:
            est = item.get("estado") or "DESCARTADA"
        else:
            est = item.get("estado") or "EN PROCESO"
        filas.append({
            "bloque": "B • DÍAS ANTERIORES",
            "moneda": c,
            "fecha_1ra": f1 or "-",
            "dias": max(1, safe_int(item.get("dias"), 1)),
            "color_actual": item.get("color") or (base_maestra.get(c, {}).get("bloque_actual") or "VERDE"),
            "ruta_colores": item.get("ruta") or (base_maestra.get(c, {}).get("ruta_colores") or "-"),
            "precio_entrada": p_ent,
            "precio_vivo": p_vivo,
            "pct_actual": pct_act,
            "pct_max": round(pct_max, 2),
            "pct_min": round(pct_min, 2),
            "estado": est,
        })

    if not vistas_b:
        for c, bm in sorted(base_maestra.items(), key=lambda kv: (-safe_int(kv[1].get("total_apariciones"), 0), kv[0]))[:30]:
            if c in vistas_hoy:
                continue
            if live_tickers and c not in live_tickers:
                continue
            p_ent = safe_float(bm.get("precio_base_verde"), 0.0)
            p_vivo = safe_float((live_tickers.get(c) or {}).get("precio"), 0.0) or safe_float(bm.get("precio_actual"), 0.0)
            pct_act = round(((p_vivo - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 and p_vivo > 0 else 0.0
            pct_max = max(safe_float(bm.get("max_subida_hist_pct"), 0.0), pct_act)
            filas.append({
                "bloque": "B • DÍAS ANTERIORES",
                "moneda": c,
                "fecha_1ra": bm.get("1ra_fecha_verde") or bm.get("1ra_fecha_cazador") or "-",
                "dias": max(1, safe_int(bm.get("total_apariciones"), 1)),
                "color_actual": bm.get("bloque_actual") or "VERDE",
                "ruta_colores": bm.get("ruta_colores") or "-",
                "precio_entrada": p_ent,
                "precio_vivo": p_vivo,
                "pct_actual": pct_act,
                "pct_max": round(pct_max, 2),
                "pct_min": round(min(0.0, pct_act), 2),
                "estado": "GANADORA >=+8%" if pct_max >= 8.0 else "EN PROCESO",
            })

    return filas


def _construir_autopsia_rojas_mensual(
    eventos_rojas: List[Dict[str, Any]],
    fecha_corte_rojas: str,
    pg_map_by_coin: Dict[str, Dict[str, Any]],
    live_tickers: Dict[str, Dict[str, float]],
    live_5m_batch: Dict[str, Dict[str, Any]],
    pool_verde_map: Dict[str, Dict[str, Any]],
    autopsia_stats: Dict[str, Any],
) -> List[Dict[str, Any]]:
    hoy_dt = ahora_art().date()
    corte_str = fecha_corte_rojas or hoy_dt.strftime("%Y-%m-%d")
    try:
        corte_dt = datetime.strptime(corte_str[:10], "%Y-%m-%d").date()
    except Exception:
        corte_dt = hoy_dt

    inicio_mes_str = corte_dt.strftime("%Y-%m-01")
    por_moneda: Dict[str, List[Dict[str, Any]]] = {}
    for ev in eventos_rojas:
        f_r = str(ev.get("fecha_roja") or "")[:10]
        coin = normalize_coin(ev.get("moneda"))
        if not coin or not is_valid_date_str(f_r) or f_r < inicio_mes_str:
            continue
        if live_tickers and coin not in live_tickers:
            continue
        por_moneda.setdefault(coin, []).append(ev)

    filas: List[Dict[str, Any]] = []
    for coin, evs in por_moneda.items():
        evs_sorted = sorted(evs, key=lambda x: str(x.get("fecha_roja") or ""))
        fechas_unicas = sorted({str(x["fecha_roja"])[:10] for x in evs_sorted})
        f_primera = fechas_unicas[0]
        f_ultima = fechas_unicas[-1]

        try:
            d_primera = datetime.strptime(f_primera, "%Y-%m-%d").date()
            dias_desde = max(1, (corte_dt - d_primera).days + 1)
        except Exception:
            dias_desde = 1

        try:
            d_ultima = datetime.strptime(f_ultima, "%Y-%m-%d").date()
            delta_ult = (corte_dt - d_ultima).days
        except Exception:
            delta_ult = 99

        if delta_ult <= 0:
            cohorte = "A • HOY"
        elif delta_ult == 1:
            cohorte = "B • AYER"
        elif delta_ult == 2:
            cohorte = "C • ANTES DE AYER"
        else:
            cohorte = "D • DÍAS PREVIOS MES"

        p_primera = next((safe_float(x.get("precio_deteccion")) for x in evs_sorted if safe_float(x.get("precio_deteccion")) > 0), 0.0)
        max_hist_ev = max((safe_float(x.get("max_subida_hist_pct")) for x in evs_sorted), default=0.0)

        pg = pg_map_by_coin.get(coin) or {}
        mf5 = live_5m_batch.get(coin) or {}
        pv = pool_verde_map.get(coin) or {}
        lt = live_tickers.get(coin) or {}

        p_vivo = (
            safe_float(lt.get("precio"))
            or safe_float(mf5.get("precio"))
            or safe_float(pg.get("precio"))
            or safe_float(pv.get("precio"))
            or p_primera
        )
        pct_actual = round(((p_vivo - p_primera) / p_primera) * 100.0, 2) if (p_primera > 0 and p_vivo > 0) else 0.0
        pct_max = round(max(max_hist_ev, pct_actual), 2)
        supero_8 = pct_max >= 8.0

        p_pico_est = p_primera * (1.0 + pct_max / 100.0) if (p_primera > 0 and pct_max > 0) else p_vivo
        drawdown_pico = round(((p_vivo - p_pico_est) / p_pico_est) * 100.0, 2) if (p_pico_est > 0 and p_vivo > 0) else 0.0

        bb_1h = safe_float(mf5.get("bb_1h")) or safe_float(pg.get("bb_1h")) or safe_float(pv.get("bb_1h"))
        vol_5m = mf5.get("vol_5m_mult") if mf5.get("vol_5m_mult") is not None else (pg.get("vol_5m_mult") if pg.get("vol_5m_mult") is not None else pv.get("vol_5m_mult"))
        taker = mf5.get("taker_buy_pct") if mf5.get("taker_buy_pct") is not None else (pg.get("taker_buy_pct") if pg.get("taker_buy_pct") is not None else pv.get("taker_buy_pct"))
        ob_ratio = safe_float(mf5.get("ob_ratio")) or safe_float(pg.get("ob_ratio")) or safe_float(pv.get("ob_ratio"))
        al_5m = str(mf5.get("alineacion_5m") or pg.get("alineacion_5m") or pv.get("alineacion_5m") or "N/D")
        dato_5m_ok = bool(vol_5m is not None and taker is not None)

        calce, _ = evaluar_calce_autopsia(
            bb_1h=bb_1h,
            al_5m=al_5m,
            vol_5m=safe_float(vol_5m),
            taker=safe_float(taker),
            ob_ratio=ob_ratio,
            dato_5m_valido=dato_5m_ok,
            autopsia_stats=autopsia_stats,
        )

        en_e4 = coin in pg_map_by_coin
        rol_e4 = str(pg.get("rol_pg") or "FUERA DE E4 (SEGUIMIENTO)")
        prioridad = safe_float(pg.get("prioridad_pct"), 0.0)

        if en_e4 and "LISTA TRADER" in rol_e4:
            estado_ciclo = "🎯 PRE-GATILLO LISTA (EN E4)"
            ord_estado = 1
        elif supero_8 and (0.0 < bb_1h <= 6.5) and drawdown_pico <= -4.0:
            estado_ciclo = "♻️ RE-COMPRESIÓN / RE-ENTRADA"
            ord_estado = 2
        elif supero_8:
            estado_ciclo = "🏆 GANADORA >=+8% (NO SOLTAR)"
            ord_estado = 4
        else:
            estado_ciclo = "👁️ SEGUIMIENTO ACTIVO (PRE-EXP ROJA)"
            ord_estado = 3

        filas.append({
            "cohorte": cohorte,
            "moneda": coin,
            "f_primera": f_primera,
            "f_ultima": f_ultima,
            "dias_desde": dias_desde,
            "veces_roja": len(fechas_unicas),
            "p_primera": p_primera,
            "p_vivo": p_vivo,
            "pct_actual": pct_actual,
            "pct_max": pct_max,
            "supero_8": "SÍ" if supero_8 else "NO",
            "drawdown_pico": drawdown_pico,
            "en_e4": "SÍ" if en_e4 else "NO",
            "rol_e4": rol_e4,
            "prioridad_pct": prioridad,
            "bb_1h": bb_1h,
            "vol_5m_mult": vol_5m,
            "taker_buy_pct": taker,
            "ob_ratio": ob_ratio,
            "alineacion_5m": al_5m,
            "calce_autopsia": calce,
            "estado_ciclo": estado_ciclo,
            "_ord_estado": ord_estado,
            "_delta_ult": delta_ult,
        })

    filas.sort(
        key=lambda x: (
            x["_ord_estado"],
            x["_delta_ult"],
            -safe_float(x.get("prioridad_pct")),
            -safe_float(x.get("pct_max")),
            str(x.get("moneda") or ""),
        )
    )
    return filas


def construir_universo_espejo(
    v13_xlsx: Path,
    cazador_xlsx: Path,
    telemetria: Dict[str, Dict[str, Any]],
    cadena_v13: Dict[str, List[Dict[str, Any]]],
    live_prices: bool = True,
    meta_ciclo: Optional[Dict[str, Any]] = None,
) -> Tuple[
    List[Dict[str, Any]],
    List[Dict[str, Any]],
    List[Dict[str, Any]],
    List[Dict[str, Any]],
    List[Dict[str, Any]],
    List[Dict[str, Any]],
    Dict[str, Any],
    List[Dict[str, Any]],
    List[Dict[str, Any]],
]:
    audit_path = _resolver_libro_auditoria(v13_xlsx)
    aud = cargar_auditoria_espejo(audit_path)

    espejo_cazador = aud["espejo_cazador"]
    base_maestra = aud["base_maestra"]
    verdes_limpios = aud["verdes_limpios"]
    amarillas_hist = aud["amarillas_hist"]
    verde_a_roja_5c = aud["verde_a_roja_5c"]
    comprimidas_5b = aud["comprimidas_5b"]
    pregatillo_6 = aud["pregatillo_6"]
    eventos_rojas_mes: List[Dict[str, Any]] = list(aud.get("rojas_mes_eventos") or [])

    live_tickers = fetch_binance_live_tickers() if live_prices else {}
    live_ok = bool(live_tickers)
    if live_ok:
        logger.info("Precios Spot en vivo sincronizados desde Binance: %d pares.", len(live_tickers))
        if meta_ciclo is not None and "BTC" in live_tickers:
            btc_live = live_tickers["BTC"]
            meta_ciclo["btc_vivo"] = {
                "btc_live_ok": True,
                "btc_precio_vivo": btc_live["precio"],
                "btc_var_24h_pct": btc_live["var_24h_pct"],
                "btc_status": f"OK {btc_live['var_24h_pct']:+.2f}% 24h",
            }

    cazador_extra: Dict[str, Dict[str, Any]] = {}
    rojas_por_fecha_caz: Dict[str, List[Dict[str, Any]]] = {}
    resolved_cazador = _resolver_libro_cazador(cazador_xlsx)
    if resolved_cazador and resolved_cazador.exists():
        try:
            xls_c = pd.ExcelFile(resolved_cazador)
            df_c = _leer_tabla_por_cabecera(xls_c, "3_REGISTRO_MAESTRO", {"Moneda"})
            sub_is_decimal = _col_is_decimal_pct(df_c["Máx. Subida (%)"]) if (not df_c.empty and "Máx. Subida (%)" in df_c.columns) else False
            for _, row in df_c.iterrows():
                coin = normalize_coin(row.get("Moneda"))
                if not coin:
                    continue
                p_ini = safe_float(row.get("Precio Inicial ($)"), 0.0)
                chg = safe_float(row.get("Var. 24h Detec. (%)"), 0.0)
                cat = normalize_color(row.get("Catalogación"))
                f_str = str(row.get("Fecha") or "").strip()[:10]
                max_sub_raw = safe_float(row.get("Máx. Subida (%)"), 0.0)
                max_sub_pct = (max_sub_raw * 100.0) if sub_is_decimal else max_sub_raw

                if cat == "ROJO" and is_valid_date_str(f_str):
                    ev_c = {
                        "moneda": coin,
                        "fecha_roja": f_str,
                        "precio_deteccion": p_ini,
                        "max_subida_hist_pct": round(max_sub_pct, 2),
                    }
                    rojas_por_fecha_caz.setdefault(f_str, []).append(ev_c)
                    eventos_rojas_mes.append(ev_c)

                prev = cazador_extra.get(coin)
                if prev is None:
                    cazador_extra[coin] = {
                        "moneda": coin,
                        "precio": p_ini,
                        "var_24h_pct": chg,
                        "catalogacion": cat,
                        "reps_cazador": 1,
                        "veces_verde": 1 if cat == "VERDE" else 0,
                        "veces_amarilla": 1 if cat == "AMARILLO" else 0,
                        "veces_roja": 1 if cat == "ROJO" else 0,
                    }
                else:
                    prev["reps_cazador"] += 1
                    if cat == "VERDE":
                        prev["veces_verde"] += 1
                    elif cat == "AMARILLO":
                        prev["veces_amarilla"] += 1
                    elif cat == "ROJO":
                        prev["veces_roja"] += 1
                    if cat:
                        prev["catalogacion"] = cat
                    if p_ini > 0:
                        prev["precio"] = p_ini
        except Exception as exc:
            logger.warning("Error leyendo Cazador Táctico (%s): %s", resolved_cazador.name, exc)

    if rojas_por_fecha_caz:
        fecha_corte_rojas = max(rojas_por_fecha_caz.keys())
        rojas_hoy_raw = rojas_por_fecha_caz[fecha_corte_rojas]
    else:
        fecha_corte_rojas = str(aud.get("fecha_corte_fallback") or "")
        rojas_hoy_raw = list(aud.get("rojas_corte_fallback") or [])

    rojas_hoy_dedup: Dict[str, Dict[str, Any]] = {}
    for ev in rojas_hoy_raw:
        cm = ev["moneda"]
        if live_ok and cm not in live_tickers:
            continue
        if cm not in rojas_hoy_dedup:
            rojas_hoy_dedup[cm] = dict(ev)
        else:
            rojas_hoy_dedup[cm]["max_subida_hist_pct"] = max(
                rojas_hoy_dedup[cm]["max_subida_hist_pct"],
                ev["max_subida_hist_pct"],
            )
    rojas_corte_hoy: List[str] = sorted(rojas_hoy_dedup.keys())
    if rojas_corte_hoy:
        logger.info("Corte vivo de Rojas detectado: %s (%d monedas: %s)", fecha_corte_rojas, len(rojas_corte_hoy), ", ".join(rojas_corte_hoy))

    cazador_universe: Set[str] = set(espejo_cazador.keys()) | set(cazador_extra.keys())

    def _en_universo_cazador(c: str) -> bool:
        if not c:
            return False
        if live_ok and c not in live_tickers:
            return False
        if not cazador_universe:
            return True
        return c in cazador_universe or c in base_maestra or c in pregatillo_6 or c in comprimidas_5b

    pool_verde_map: Dict[str, Dict[str, Any]] = {}
    for coin, tel in telemetria.items():
        if not _en_universo_cazador(coin):
            continue
        merged = _fusionar_metricas_espejo(
            coin=coin,
            tel=tel,
            bm=base_maestra.get(coin),
            v_det=verdes_limpios.get(coin),
            c5b=comprimidas_5b.get(coin),
            pg6=pregatillo_6.get(coin),
            caz=espejo_cazador.get(coin) or cazador_extra.get(coin),
            vr5c=verde_a_roja_5c.get(coin),
            live_tickers=live_tickers,
            require_live=live_ok,
        )
        merged["estado"] = "POOL_VERDE"
        pool_verde_map[coin] = merged

    for coin in sorted(cazador_universe):
        if coin in pool_verde_map or (live_ok and coin not in live_tickers):
            continue
        caz_info = espejo_cazador.get(coin) or cazador_extra.get(coin) or {}
        bm_info = base_maestra.get(coin, {})
        cat_dom = normalize_color(caz_info.get("ultima_cat") or caz_info.get("catalogacion") or bm_info.get("bloque_actual"))
        if cat_dom and cat_dom != "VERDE" and coin not in verdes_limpios:
            continue
        merged = _fusionar_metricas_espejo(
            coin=coin,
            tel=None,
            bm=bm_info,
            v_det=verdes_limpios.get(coin),
            c5b=comprimidas_5b.get(coin),
            pg6=pregatillo_6.get(coin),
            caz=caz_info,
            vr5c=verde_a_roja_5c.get(coin),
            live_tickers=live_tickers,
            require_live=live_ok,
        )
        merged["estado"] = "POOL_VERDE"
        pool_verde_map[coin] = merged

    pregatillo_chain_map: Dict[str, Dict[str, Any]] = {
        normalize_coin(item.get("coin") or item.get("moneda")): item
        for item in cadena_v13.get("pregatillo_5m", [])
        if normalize_coin(item.get("coin") or item.get("moneda")) and _en_universo_cazador(normalize_coin(item.get("coin") or item.get("moneda")))
    }

    ordered_pg_coins: List[str] = []
    for c in (
        rojas_corte_hoy
        + list(pregatillo_6.keys())
        + list(comprimidas_5b.keys())
        + list(pregatillo_chain_map.keys())
    ):
        if c and _en_universo_cazador(c) and c not in ordered_pg_coins:
            ordered_pg_coins.append(c)

    hoy_dt = ahora_art().date()
    corte_str_ref = fecha_corte_rojas or hoy_dt.strftime("%Y-%m-%d")
    try:
        inicio_mes_ref = datetime.strptime(corte_str_ref[:10], "%Y-%m-%d").date().strftime("%Y-%m-01")
    except Exception:
        inicio_mes_ref = hoy_dt.strftime("%Y-%m-01")
    rojas_mes_coins = [
        normalize_coin(ev.get("moneda"))
        for ev in eventos_rojas_mes
        if is_valid_date_str(ev.get("fecha_roja")) and str(ev.get("fecha_roja"))[:10] >= inicio_mes_ref
    ]

    all_live_coins: List[str] = []
    for c in (
        ordered_pg_coins
        + list(pool_verde_map.keys())
        + list(verde_a_roja_5c.keys())
        + rojas_mes_coins
    ):
        if c and (not live_ok or c in live_tickers) and c not in all_live_coins:
            all_live_coins.append(c)

    live_coverage: Dict[str, Any] = {
        "ticker_live_ok": live_ok,
        "total_objetivo": 0,
        "ok_5m": 0,
        "ok_bb1h": 0,
        "ok_ob": 0,
        "pct_5m": 0.0,
        "pct_bb1h": 0.0,
        "pct_ob": 0.0,
        "net_errors": {},
    }
    live_5m_batch = (
        fetch_binance_full_live_sync(all_live_coins, max_workers=MAX_LIVE_WORKERS, stats_out=live_coverage)
        if live_prices
        else {}
    )
    if meta_ciclo is not None:
        meta_ciclo["live_coverage"] = live_coverage

    for c, row in pool_verde_map.items():
        if c in live_5m_batch:
            _aplicar_live_5m(row, live_5m_batch)
            row["potencial_subida"] = calcular_potencial_subida(
                precio=row["precio"],
                var_24h=row["var_24h_pct"],
                al_5m=row["alineacion_5m"] if row["alineacion_5m"] != "N/D" else "1/4",
                bb_1h=row["bb_1h"],
                vol_5m=safe_float(row.get("vol_5m_mult"), 0.0),
                taker=safe_float(row.get("taker_buy_pct"), 0.0),
                max_sub_hist=safe_float(row.get("max_subida_hist_pct"), 0.0),
                wins_8pct=safe_int(row.get("wins_8pct"), 0),
                reps_caz=safe_int(row.get("reps_cazador"), 0),
            )
            row["score"] = row["potencial_subida"]

    etapa1_rows = sorted(
        pool_verde_map.values(),
        key=lambda x: (
            0 if safe_float(x.get("precio"), 0.0) > 0 else 1,
            -safe_float(x.get("potencial_subida"), 0.0),
            -safe_float(x.get("var_24h_pct"), 0.0),
            str(x.get("moneda") or ""),
        ),
    )

    carril_vr_rows: List[Dict[str, Any]] = []
    carril_vr_fast_coins: Set[str] = set()
    vr_universe: List[str] = []
    for c in list(verde_a_roja_5c.keys()) + list(pool_verde_map.keys()):
        if c and _en_universo_cazador(c) and c not in vr_universe:
            vr_universe.append(c)

    for coin in vr_universe:
        vr5c = verde_a_roja_5c.get(coin, {})
        bm = base_maestra.get(coin, {})
        caz = espejo_cazador.get(coin) or cazador_extra.get(coin) or {}
        if not vr5c and coin not in pool_verde_map:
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
            live_tickers=live_tickers,
            require_live=live_ok,
        )
        _aplicar_live_5m(merged, live_5m_batch)
        es_fast, tipo_carril, motivo = _evaluar_carril_verde_a_roja(coin, merged, bm, vr5c, caz)
        if not vr5c and not es_fast:
            continue
        precio = safe_float(merged.get("precio"), 0.0)
        bb_1h = safe_float(merged.get("bb_1h"), 0.0)
        var_24h = safe_float(merged.get("var_24h_pct"), 0.0)
        dato_5m_ok = bool(merged.get("dato_5m_valido"))
        max_ret_vr = max(safe_float(vr5c.get("retorno_max_pct"), 0.0), safe_float(merged.get("max_subida_hist_pct"), 0.0))

        opcion_pg = es_fast and dato_5m_ok and precio > 0 and (-5.0 <= var_24h <= 12.0) and (0.0 < bb_1h <= 8.5)
        if opcion_pg:
            carril_vr_fast_coins.add(coin)
            lbl_opcion = "SÍ • INYECTADA A E4"
        elif es_fast and not dato_5m_ok:
            lbl_opcion = "VIGILAR (SIN FLUJO 5M)"
        elif es_fast:
            lbl_opcion = "VIGILAR COMPRESIÓN"
        else:
            lbl_opcion = "NO (CARRIL LENTO)"

        carril_vr_rows.append(
            {
                "moneda": coin,
                "symbol": f"{coin}USDT",
                "carril_vr": tipo_carril,
                "opcion_pregatillo": lbl_opcion,
                "tipo_recorrido": vr5c.get("tipo_recorrido") or bm.get("ruta_colores") or "VERDE -> ROJA",
                "retorno_max_hist_pct": round(max_ret_vr, 2),
                "wins_8pct": merged["wins_8pct"],
                "potencial_subida": merged["potencial_subida"],
                "precio": precio,
                "var_24h_pct": var_24h,
                "alineacion_5m": merged["alineacion_5m"],
                "bb_1h": bb_1h,
                "vol_5m_mult": merged["vol_5m_mult"],
                "taker_buy_pct": merged["taker_buy_pct"],
                "dato_5m_valido": dato_5m_ok,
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
            -(1 if x.get("dato_5m_valido") else 0),
            -safe_float(x.get("potencial_subida"), 0.0),
            safe_float(x.get("bb_1h"), 99.0) if safe_float(x.get("bb_1h"), 0.0) > 0 else 99.0,
            -safe_float(x.get("taker_buy_pct"), 0.0),
            -safe_float(x.get("vol_5m_mult"), 0.0),
            str(x.get("moneda") or ""),
        )
    )
    carril_vr_rows = carril_vr_rows[:40]

    for r in carril_vr_rows:
        if r["_opcion_pg"] == 1 and r["moneda"] not in ordered_pg_coins:
            ordered_pg_coins.append(r["moneda"])

    rojas_pregatillo_all: List[Dict[str, Any]] = []
    for c in ordered_pg_coins:
        if live_ok and c not in live_tickers:
            continue
        base_m = _fusionar_metricas_espejo(
            coin=c,
            tel=telemetria.get(c) or pregatillo_chain_map.get(c),
            bm=base_maestra.get(c),
            v_det=verdes_limpios.get(c),
            c5b=comprimidas_5b.get(c),
            pg6=pregatillo_6.get(c),
            caz=espejo_cazador.get(c) or cazador_extra.get(c),
            vr5c=verde_a_roja_5c.get(c),
            live_tickers=live_tickers,
            require_live=live_ok,
        )
        _aplicar_live_5m(base_m, live_5m_batch)

        pg6_item = pregatillo_6.get(c, {})
        c5b_item = comprimidas_5b.get(c, {})
        ch_item = pregatillo_chain_map.get(c, {})

        precio = base_m["precio"]
        sl_val = round(precio * 0.965, 8) if precio > 0 else (safe_float(ch_item.get("stop_loss")) or safe_float(pg6_item.get("stop_loss")) or safe_float(c5b_item.get("stop_loss")))
        tp1_val = round(precio * 1.155, 8) if precio > 0 else (safe_float(ch_item.get("tp1")) or safe_float(pg6_item.get("tp1")) or safe_float(c5b_item.get("tp1")))
        riesgo_pct = ((sl_val - precio) / precio * 100.0) if precio > 0 and sl_val > 0 else -3.5
        tp1_pct = ((tp1_val - precio) / precio * 100.0) if precio > 0 and tp1_val > 0 else 15.5
        es_vr = c in carril_vr_fast_coins
        es_roja_hoy = c in rojas_hoy_dedup

        vol_calc = safe_float(base_m.get("vol_5m_mult"), 0.0)
        taker_calc = safe_float(base_m.get("taker_buy_pct"), 0.0)
        al_calc = base_m["alineacion_5m"] if base_m["alineacion_5m"] != "N/D" else "1/4"
        dato_5m_ok = bool(base_m.get("dato_5m_valido"))

        pot_pg = calcular_potencial_pregatillo(al_calc, base_m["bb_1h"], vol_calc, taker_calc, riesgo_pct, tp1_pct, base_m["wins_8pct"], base_m["var_24h_pct"], es_vr)
        urgencia_pct = calcular_urgencia_explotar(base_m["bb_1h"], al_calc, vol_calc, taker_calc, base_m["ob_ratio"], pot_pg, es_vr)
        prioridad_pct = round(min(99.9, pot_pg * 0.65 + urgencia_pct * 0.35), 1)

        rol_pg, bloque_ab, compresion_jefe, punteria_trader = clasificar_bloques_ab(
            base_m["bb_1h"], al_calc, vol_calc, taker_calc, base_m["ob_ratio"], pot_pg, prioridad_pct, urgencia_pct, base_m["var_24h_pct"], dato_5m_ok
        )
        dias_txt = f"DÍA {base_m['dias']}"
        if es_roja_hoy:
            compresion_jefe = f"ROJA HOY • {dias_txt} • {compresion_jefe}"
        elif es_vr:
            compresion_jefe = f"HISTÓRICA V->R • {compresion_jefe}"

        tier_rank = 2 if "LISTA TRADER" in rol_pg else (1 if "RELEVO URGENTE" in rol_pg else 0)

        rojas_pregatillo_all.append(
            {
                "moneda": c,
                "symbol": f"{c}USDT",
                "bloque_origen": "ROJA HOY" if es_roja_hoy else ("V->R VIVA" if es_vr else "HISTÓRICA"),
                "rol_pg": rol_pg,
                "bloque_ab": bloque_ab,
                "compresion_jefe": compresion_jefe,
                "punteria_trader": punteria_trader,
                "prioridad_pct": prioridad_pct,
                "urgencia_pct": urgencia_pct,
                "score": pot_pg,
                "potencial_subida": base_m["potencial_subida"],
                "wins_8pct": base_m["wins_8pct"],
                "precio": precio,
                "var_24h_pct": base_m["var_24h_pct"],
                "alineacion_5m": base_m["alineacion_5m"],
                "bb_1h": base_m["bb_1h"],
                "vol_5m_mult": base_m["vol_5m_mult"],
                "taker_buy_pct": base_m["taker_buy_pct"],
                "dato_5m_valido": dato_5m_ok,
                "ob_ratio": base_m["ob_ratio"],
                "gatillo": punteria_trader,
                "stop_loss": sl_val,
                "tp1": tp1_val,
                "consejo_entrada": "",
                "calce_autopsia": "NO",
                "detalle_autopsia": "",
                "dashboard_url": base_m["dashboard_url"],
                "es_roja_corte_hoy": es_roja_hoy,
                "_es_vr": es_vr,
                "_tier_rank": tier_rank,
                "_is_lista_trader": 1 if tier_rank == 2 else 0,
                "_is_relevo_urgente": 1 if tier_rank == 1 else 0,
            }
        )

    listas_ordenadas = sorted(
        [r for r in rojas_pregatillo_all if r["_tier_rank"] == 2],
        key=lambda x: (-safe_float(x.get("prioridad_pct")), str(x.get("moneda") or "")),
    )
    recortadas_cupo = max(0, len(listas_ordenadas) - 6)
    for extra in listas_ordenadas[6:]:
        extra["rol_pg"] = "🔥 RELEVO URGENTE • ESPERAR CONFIRMACIÓN"
        extra["punteria_trader"] = "TOP 6 LISTA LLENO • COLA SIGUIENTE"
        extra["_tier_rank"] = 1
        extra["_is_lista_trader"] = 0
        extra["_is_relevo_urgente"] = 1

    rojas_hoy_rows = sorted(
        [r for r in rojas_pregatillo_all if r["es_roja_corte_hoy"]],
        key=lambda x: (-x["_tier_rank"], -safe_float(x.get("prioridad_pct")), str(x.get("moneda") or "")),
    )
    otras_rows = sorted(
        [r for r in rojas_pregatillo_all if not r["es_roja_corte_hoy"]],
        key=lambda x: (-x["_tier_rank"], -safe_float(x.get("prioridad_pct")), -safe_float(x.get("score")), str(x.get("moneda") or "")),
    )[:25]
    rojas_pregatillo = sorted(
        rojas_hoy_rows + otras_rows,
        key=lambda x: (-x["_tier_rank"], -(1 if x["es_roja_corte_hoy"] else 0), -safe_float(x.get("prioridad_pct")), str(x.get("moneda") or "")),
    )

    autopsia_stats, autopsia_eval_e4 = _calcular_autopsia_stats(
        aud.get("autopsia_rows") or [],
        verde_a_roja_5c,
        rojas_pregatillo,
    )

    pg_map_by_coin = {r["moneda"]: r for r in rojas_pregatillo}

    for r in carril_vr_rows:
        if r.get("_opcion_pg") == 1 and r["moneda"] not in pg_map_by_coin:
            r["_opcion_pg"] = 0
            r["opcion_pregatillo"] = "LISTA V->R (CUPO E4 LLENO)"
        elif r.get("_opcion_pg") == 1 and r["moneda"] in pg_map_by_coin:
            r["opcion_pregatillo"] = "SÍ • INYECTADA A E4"

    seguimiento_rojas_hoy: List[Dict[str, Any]] = []
    for c in rojas_corte_hoy:
        ev = rojas_hoy_dedup[c]
        p_det = safe_float(ev.get("precio_deteccion"), 0.0)
        p_vivo = safe_float((live_tickers.get(c) or {}).get("precio"), 0.0) or safe_float((pg_map_by_coin.get(c) or {}).get("precio"), 0.0)
        sub_viva = round(((p_vivo - p_det) / p_det) * 100.0, 2) if (p_det > 0 and p_vivo > 0) else 0.0
        max_sub = round(max(safe_float(ev.get("max_subida_hist_pct"), 0.0), sub_viva), 2)
        es_gan = max_sub >= 8.0
        estado_gan = "GANADORA (>= +8%)" if es_gan else "SIN CONVERSIÓN / FALSO ROJO"
        seguimiento_rojas_hoy.append({
            "fecha_roja": fecha_corte_rojas,
            "moneda": c,
            "precio_deteccion": p_det,
            "precio_vivo": p_vivo,
            "subida_viva_pct": sub_viva,
            "max_subida_pct": max_sub,
            "es_ganadora_8pct": es_gan,
            "estado_ganadora": estado_gan,
            "en_pregatillo_5m": c in pg_map_by_coin,
        })

    proceso_rows = _construir_proceso_pre_explosion(
        proceso_15=aud.get("proceso_15") or [],
        rojas_corte_hoy=rojas_corte_hoy,
        seguimiento_rojas_hoy=seguimiento_rojas_hoy,
        pool_verde_map=pool_verde_map,
        base_maestra=base_maestra,
        live_tickers=live_tickers,
        fecha_corte_rojas=fecha_corte_rojas,
    )

    autopsia_rojas_mes = _construir_autopsia_rojas_mensual(
        eventos_rojas=eventos_rojas_mes,
        fecha_corte_rojas=fecha_corte_rojas,
        pg_map_by_coin=pg_map_by_coin,
        live_tickers=live_tickers,
        live_5m_batch=live_5m_batch,
        pool_verde_map=pool_verde_map,
        autopsia_stats=autopsia_stats,
    )

    if meta_ciclo is not None:
        meta_ciclo["fecha_corte_rojas"] = fecha_corte_rojas
        meta_ciclo["rojas_corte_hoy"] = rojas_corte_hoy
        meta_ciclo["seguimiento_rojas_hoy"] = seguimiento_rojas_hoy
        meta_ciclo["lista_trader_recortadas_cupo"] = recortadas_cupo

        # Consolidación espejo de TODAS las ganadoras (sin recortes ni pérdidas entre bots)
        ganadoras_cons_map: Dict[str, Dict[str, Any]] = {}

        def _reg_ganadora(
            coin_raw: Any,
            fuente: str,
            pct_max: float,
            precio_det: float = 0.0,
            precio_vivo: float = 0.0,
            fecha: str = "",
        ) -> None:
            ck = normalize_coin(coin_raw)
            if not ck:
                return
            pm = round(safe_float(pct_max, 0.0), 2)
            prev = ganadoras_cons_map.get(ck)
            if prev is None:
                ganadoras_cons_map[ck] = {
                    "moneda": ck,
                    "symbol": f"{ck}USDT",
                    "fuente": fuente,
                    "max_subida_pct": pm,
                    "precio_deteccion": precio_det,
                    "precio_vivo": precio_vivo,
                    "fecha": fecha,
                }
            else:
                if fuente not in prev["fuente"]:
                    prev["fuente"] = f"{prev['fuente']} + {fuente}"
                prev["max_subida_pct"] = max(prev["max_subida_pct"], pm)
                if precio_vivo > 0:
                    prev["precio_vivo"] = precio_vivo
                if prev["precio_deteccion"] <= 0 and precio_det > 0:
                    prev["precio_deteccion"] = precio_det

        # 1. Directo desde Pre-Explosión (cadena_v13["ganadoras_hoy"])
        for g in (cadena_v13.get("ganadoras_hoy") or []):
            c_g = normalize_coin(g.get("coin") or g.get("moneda"))
            _reg_ganadora(
                c_g,
                "PRE_EXPLOSION_HOY",
                safe_float(g.get("max_subida_hoy_pct") or g.get("subida_hoy_pct"), 0.0),
                safe_float(g.get("precio_inicial"), 0.0),
                safe_float((live_tickers.get(c_g) or {}).get("precio") or g.get("precio"), 0.0),
                fecha_corte_rojas,
            )

        # 2. Desde seguimiento_rojas_hoy (>= +8%)
        for sg in seguimiento_rojas_hoy:
            if bool(sg.get("es_ganadora_8pct")):
                _reg_ganadora(
                    sg.get("moneda"),
                    "ROJA_HOY_8PCT",
                    safe_float(sg.get("max_subida_pct"), 0.0),
                    safe_float(sg.get("precio_deteccion"), 0.0),
                    safe_float(sg.get("precio_vivo"), 0.0),
                    str(sg.get("fecha_roja") or fecha_corte_rojas),
                )

        # 3. Desde autopsia_rojas_mes (>= +8%)
        for ar in autopsia_rojas_mes:
            if ar.get("supero_8") == "SÍ":
                _reg_ganadora(
                    ar.get("moneda"),
                    "AUTOPSIA_ROJAS_MES",
                    safe_float(ar.get("pct_max"), 0.0),
                    safe_float(ar.get("p_primera"), 0.0),
                    safe_float(ar.get("p_vivo"), 0.0),
                    str(ar.get("f_primera") or ""),
                )

        # 4. Desde proceso_rows (>= +8%)
        for pr in proceso_rows:
            if safe_float(pr.get("pct_max"), 0.0) >= 8.0:
                _reg_ganadora(
                    pr.get("moneda"),
                    "PROCESO_PRE_EXP",
                    safe_float(pr.get("pct_max"), 0.0),
                    safe_float(pr.get("precio_entrada"), 0.0),
                    safe_float(pr.get("precio_vivo"), 0.0),
                    str(pr.get("fecha_1ra") or ""),
                )

        meta_ciclo["ganadoras_consolidadas"] = sorted(
            ganadoras_cons_map.values(),
            key=lambda x: (-safe_float(x.get("max_subida_pct"), 0.0), str(x.get("moneda") or "")),
        )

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
            "dato_5m_valido": pg_r["dato_5m_valido"],
            "consejo_entrada": pg_r["consejo_entrada"],
            "dashboard_url": pg_r["dashboard_url"],
            "_in_pg": 1,
        }

    for coin, item in pool_verde_map.items():
        bm = base_maestra.get(coin, {})
        caz_i = espejo_cazador.get(coin) or cazador_extra.get(coin) or {}
        bloque_bm = bm.get("bloque_actual") or normalize_color(caz_i.get("ultima_cat") or caz_i.get("catalogacion"))
        var_24h = safe_float(item.get("var_24h_pct"), 0.0)
        vol_5m = safe_float(item.get("vol_5m_mult"), 0.0)
        precio = safe_float(item.get("precio"), 0.0)
        bb_1h = safe_float(item.get("bb_1h"), 0.0)

        if coin not in rojas_exp_map and (bloque_bm == "ROJO" or var_24h >= 15.0 or vol_5m >= 2.2):
            urg_r = calcular_urgencia_explotar(bb_1h, item["alineacion_5m"] if item["alineacion_5m"] != "N/D" else "1/4", vol_5m, safe_float(item.get("taker_buy_pct")), item.get("ob_ratio", 0.0), item["potencial_subida"] * 0.65, coin in verde_a_roja_5c)
            prio_r = round(min(95.0, item["potencial_subida"] * 0.60 + urg_r * 0.30), 1)
            rojas_exp_map[coin] = {
                "moneda": coin,
                "symbol": f"{coin}USDT",
                "estado_roja": "🔴 ROJA EN EXPANSIÓN (YA MOVIÓ)" if var_24h >= 15.0 else "🔴 ROJA EN SEGUIMIENTO",
                "prioridad_pct": prio_r,
                "urgencia_pct": urg_r,
                "potencial_pregatillo": round(item["potencial_subida"] * 0.65, 1),
                "score": item["potencial_subida"],
                "precio": precio,
                "var_24h_pct": var_24h,
                "alineacion_5m": item["alineacion_5m"],
                "bb_1h": bb_1h,
                "vol_5m_mult": item.get("vol_5m_mult"),
                "taker_buy_pct": item.get("taker_buy_pct"),
                "dato_5m_valido": item.get("dato_5m_valido", False),
                "consejo_entrada": f"⚠️ YA EXPANDIDA ({var_24h:+.1f}% 24h): No perseguir arriba" if var_24h >= 15.0 else "🔍 EN RADAR ROJA: Esperar compresión y cruce Taker >=58%",
                "dashboard_url": item["dashboard_url"],
                "_in_pg": 0,
            }
        elif coin not in pg_map_by_coin and (bloque_bm == "AMARILLO" or coin in amarillas_hist):
            amarillas_map[coin] = {
                "moneda": coin,
                "symbol": f"{coin}USDT",
                "precio": precio,
                "var_24h_pct": var_24h,
                "alineacion_5m": item["alineacion_5m"],
                "bb_1h": bb_1h,
                "vol_5m_mult": item.get("vol_5m_mult"),
                "taker_buy_pct": item.get("taker_buy_pct"),
                "dato_5m_valido": item.get("dato_5m_valido", False),
                "score": item["potencial_subida"],
                "dashboard_url": item["dashboard_url"],
            }

    amarillas = sorted(amarillas_map.values(), key=lambda x: (0 if safe_float(x.get("precio")) > 0 else 1, -safe_float(x.get("score")), str(x.get("moneda") or "")))[:25]
    rojas_expansion = sorted(rojas_exp_map.values(), key=lambda x: (-safe_float(x.get("prioridad_pct")), -x.get("_in_pg", 0), -safe_float(x.get("urgencia_pct")), str(x.get("moneda") or "")))[:30]
    return etapa1_rows, amarillas, rojas_expansion, rojas_pregatillo, carril_vr_rows, proceso_rows, autopsia_stats, autopsia_eval_e4, autopsia_rojas_mes


def actualizar_historial_pool_verde(hist_path: Path, etapa1_rows: List[Dict[str, Any]], meta_ciclo: Dict[str, Any]) -> Dict[str, Any]:
    ts_iso = datetime.now(timezone.utc).isoformat()
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    hoy_art = ahora_art().date()
    existing: Dict[str, Any] = {"actualizado_utc": ts_iso, "actualizado_art": ts_art, "monedas": {}}
    if hist_path.exists():
        try:
            loaded = json.loads(hist_path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict) and isinstance(loaded.get("monedas"), dict):
                existing = loaded
        except Exception as exc:
            logger.warning("No se pudo leer %s previo (%s); se inicializa nuevo.", hist_path.name, exc)

    monedas_hist: Dict[str, Any] = {
        normalize_coin(k): v for k, v in (existing.get("monedas") or {}).items() if normalize_coin(k) and isinstance(v, dict)
    }

    for r in etapa1_rows:
        c = normalize_coin(r.get("moneda"))
        if not c:
            continue
        prev = monedas_hist.get(c, {})
        apariciones = int(safe_float(prev.get("apariciones"), 0)) + 1
        primera_str = str(prev.get("primera_vista_art") or ts_art)
        try:
            d0 = datetime.strptime(primera_str[:10], "%Y-%m-%d").date()
            dias_calc = max(1, (hoy_art - d0).days + 1)
        except Exception:
            dias_calc = 1
        dias_pool = max(safe_int(r.get("dias"), 1), dias_calc)
        r["dias"] = dias_pool
        monedas_hist[c] = {
            "moneda": c,
            "symbol": f"{c}USDT",
            "apariciones": apariciones,
            "dias_pool": dias_pool,
            "primera_vista_art": primera_str,
            "ultima_vista_art": ts_art,
            "ultimo_precio": r.get("precio", 0.0),
            "var_24h_pct": r.get("var_24h_pct", 0.0),
            "potencial_subida": r.get("potencial_subida", 0.0),
            "alineacion_5m": r.get("alineacion_5m", "N/D"),
            "bb_1h": r.get("bb_1h", 0.0),
            "vol_5m_mult": r.get("vol_5m_mult"),
            "taker_buy_pct": r.get("taker_buy_pct"),
            "dato_5m_valido": bool(r.get("dato_5m_valido", False)),
            "dashboard_url": r.get("dashboard_url", ""),
        }

    out_payload = {
        "id_ciclo": meta_ciclo.get("id_ciclo", ""),
        "fecha_corte_rojas": meta_ciclo.get("fecha_corte_rojas", ""),
        "btc_vivo": meta_ciclo.get("btc_vivo", {}),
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
    autopsia_stats: Optional[Dict[str, Any]] = None,
    autopsia_rojas_mes: Optional[List[Dict[str, Any]]] = None,
    hist_verde: Optional[Dict[str, Any]] = None,
    estado_matriz_path: Path = DEFAULT_ESTADO_MATRIZ_JSON,
    meta_ciclo: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    def _clean(row: Optional[Dict[str, Any]]) -> Optional[Dict[str, Any]]:
        if not isinstance(row, dict):
            return None
        return {k: v for k, v in row.items() if not k.startswith("_")}

    meta = meta_ciclo or {}
    ganadoras_hoy_set = {
        normalize_coin(x.get("moneda"))
        for x in (meta.get("seguimiento_rojas_hoy") or [])
        if bool(x.get("es_ganadora_8pct"))
    }
    ganadoras_consolidadas = meta.get("ganadoras_consolidadas") or []

    listas_trader = [
        r for r in rojas_pregatillo
        if r.get("_is_lista_trader") == 1
        and r.get("dato_5m_valido")
        and r.get("moneda") not in ganadoras_hoy_set
    ]
    relevos_urgentes = [
        r for r in rojas_pregatillo
        if r.get("_is_relevo_urgente") == 1
        and r.get("dato_5m_valido")
        and r.get("moneda") not in ganadoras_hoy_set
    ]
    en_caja = [
        r for r in rojas_pregatillo
        if r.get("_tier_rank") == 0
        and r.get("dato_5m_valido")
        and r.get("moneda") not in ganadoras_hoy_set
    ]
    en_caja_sin_5m = [
        r for r in rojas_pregatillo
        if r.get("_tier_rank") == 0
        and not r.get("dato_5m_valido")
        and r.get("moneda") not in ganadoras_hoy_set
    ]
    rojas_hoy_ya_ganadoras = [
        r for r in rojas_pregatillo
        if r.get("moneda") in ganadoras_hoy_set
    ]
    rojas_hoy_en_e4 = [r for r in rojas_pregatillo if r.get("es_roja_corte_hoy")]

    vr_fast = [r for r in (carril_vr_rows or []) if r.get("opcion_pregatillo") == "SÍ • INYECTADA A E4"]
    rojas_mes = autopsia_rojas_mes or []
    recompresion_mes = [r for r in rojas_mes if "RE-COMPRESIÓN" in str(r.get("estado_ciclo") or "")]

    ranked_verificadas = listas_trader + relevos_urgentes
    principal = ranked_verificadas[0] if ranked_verificadas else None
    relevos = relevos_urgentes[:6] if relevos_urgentes else []

    monedas_hist = (hist_verde or {}).get("monedas", {}) if isinstance((hist_verde or {}).get("monedas"), dict) else {}
    verdes_vivas = [
        r for r in etapa1_rows
        if safe_float(r.get("precio"), 0.0) > 0
        and 0.0 < safe_float(r.get("bb_1h"), 0.0) <= 12.0
        and safe_float(r.get("var_24h_pct"), 0.0) <= 15.0
    ]
    verdes_vivas.sort(
        key=lambda r: (
            -(1 if r.get("dato_5m_valido") else 0),
            -(1 if safe_float(r.get("ob_ratio"), 0.0) >= 0.8 else 0),
            -safe_float(r.get("potencial_subida"), 0.0),
        )
    )

    corte_tag = str(meta.get("fecha_corte_rojas") or ahora_art().strftime("%Y%m%d")).replace("-", "")[:8]
    pool_verde_lento: List[Dict[str, Any]] = []
    for idx_v, v in enumerate(verdes_vivas[:15], start=1):
        coin = v["moneda"]
        precio = safe_float(v.get("precio"), 0.0)
        pot = safe_float(v.get("potencial_subida"), 0.0)
        dias_p = int(safe_float(monedas_hist.get(coin, {}).get("dias_pool"), v.get("dias", 1)))
        apar_p = int(safe_float(monedas_hist.get(coin, {}).get("apariciones"), dias_p))
        pool_verde_lento.append(
            {
                "orden_id": f"TRV-{corte_tag}-{idx_v:02d}",
                "carril": "TRADER_VERDE_DIAS",
                "moneda": coin,
                "ticker": coin,
                "symbol": f"{coin}USDT",
                "estado_orden": "LISTA_VERDE",
                "accion": "COMPRA_SOPORTE_DIAS",
                "precio": precio,
                "limit_1": round(precio * 0.985, 8),
                "limit_2": round(precio * 0.970, 8),
                "stop_loss": round(precio * 0.958, 8),
                "tp1": round(precio * 1.120, 8),
                "tp2": round(precio * 1.200, 8),
                "var_24h_pct": safe_float(v.get("var_24h_pct"), 0.0),
                "alineacion_5m": v.get("alineacion_5m", "N/D"),
                "bb_1h": safe_float(v.get("bb_1h"), 0.0),
                "vol_5m_mult": v.get("vol_5m_mult"),
                "taker_buy_pct": v.get("taker_buy_pct"),
                "dato_5m_valido": bool(v.get("dato_5m_valido", False)),
                "ob_ratio": safe_float(v.get("ob_ratio"), 0.0),
                "potencial_subida": pot,
                "score": pot,
                "dias_pool": dias_p,
                "apariciones": apar_p,
                "dashboard_url": v.get("dashboard_url", ""),
            }
        )

    ts_utc = datetime.now(timezone.utc).isoformat()
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")

    payload = {
        "version": "V7.8.4-SYNC-BLINDADO",
        "id_ciclo": meta.get("id_ciclo", ""),
        "fecha_corte_rojas": meta.get("fecha_corte_rojas", ""),
        "rojas_corte_hoy": meta.get("rojas_corte_hoy", []),
        "rojas_hoy_en_e4_count": len(rojas_hoy_en_e4),
        "vr_en_e4_count": len(vr_fast),
        "lista_trader_recortadas_cupo": int(meta.get("lista_trader_recortadas_cupo", 0)),
        "autopsia_rojas_mes_count": len(rojas_mes),
        "autopsia_recompresion_count": len(recompresion_mes),
        "ganadoras_consolidadas_count": len(ganadoras_consolidadas),
        "ganadoras_consolidadas": ganadoras_consolidadas,
        "seguimiento_rojas_hoy": meta.get("seguimiento_rojas_hoy", []),
        "corte_pre_explosion_art": meta.get("corte_vivo_art", ""),
        "btc_vivo": meta.get("btc_vivo", {}),
        "live_coverage": meta.get("live_coverage", {}),
        "autopsia_stats": autopsia_stats or {},
        "actualizado_utc": ts_utc,
        "actualizado_art": ts_art,
        "mercado_vivo_ok": len(verdes_vivas) > 0,
        "modo_operativo": "SPOT_SIN_APALANCAMIENTO",
        "moneda_principal": _clean(principal),
        "listas_trader_activas": [_clean(x) for x in listas_trader],
        "relevos_urgentes_explotar": [_clean(x) for x in relevos_urgentes],
        "relevos": [_clean(x) for x in relevos],
        "en_caja_vigilancia": [_clean(x) for x in en_caja],
        "en_caja_sin_dato_5m": [_clean(x) for x in en_caja_sin_5m],
        "rojas_hoy_ya_ganadoras": [_clean(x) for x in rojas_hoy_ya_ganadoras],
        "carril_verde_a_roja_pregatillo": [_clean(x) for x in vr_fast[:10]],
        "autopsia_rojas_mensual": [_clean(x) for x in rojas_mes],
        "pool_verde_carril_lento": pool_verde_lento,
        "ordenes_verdes": pool_verde_lento,
        "ordenes_verdes_count": len(pool_verde_lento),
        "total_candidatas": len(ranked_verificadas),
        "telegram_status": meta.get("telegram_status", {"enabled": False, "doc_sent": False, "msg_sent": False, "ok": False}),
    }
    escribir_json_atomico(pase_path, payload)
    escribir_json_atomico(estado_matriz_path, payload)
    return payload


def escribir_matriz_excel_9_hojas(
    matriz_path: Path,
    etapa1_rows: List[Dict[str, Any]],
    amarillas: List[Dict[str, Any]],
    rojas_expansion: List[Dict[str, Any]],
    rojas_pregatillo: List[Dict[str, Any]],
    carril_vr_rows: List[Dict[str, Any]],
    proceso_rows: List[Dict[str, Any]],
    autopsia_stats: Dict[str, Any],
    autopsia_eval_e4: List[Dict[str, Any]],
    autopsia_rojas_mes: List[Dict[str, Any]],
    pase_ia: Dict[str, Any],
) -> Path:
    wb = openpyxl.Workbook()
    default_ws = wb.active
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    id_ciclo = str(pase_ia.get("id_ciclo") or "-")
    fecha_corte_rojas = str(pase_ia.get("fecha_corte_rojas") or "-")

    thin_side = Side(border_style="thin", color="FFCBD5E1")
    med_header_side = Side(border_style="medium", color="FF0F172A")
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=med_header_side)
    banner_border = Border(bottom=med_header_side)

    font_title = Font(name="Calibri", size=12, bold=True, color="FFFFFFFF")
    font_sub = Font(name="Calibri", size=9, italic=True, color="FFE2E8F0")
    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFFFF")
    font_body = Font(name="Calibri", size=10, bold=False, color="FF0F172A")
    font_muted = Font(name="Calibri", size=10, italic=True, color="FF64748B")
    font_pos = Font(name="Calibri", size=10, bold=True, color="FF15803D")
    font_neg = Font(name="Calibri", size=10, bold=True, color="FFB91C1C")
    font_link = Font(name="Calibri", size=9, underline="single", color="FF0369A1")

    fill_zebra = PatternFill("solid", fgColor="FFF8FAFC")
    fill_white = PatternFill("solid", fgColor="FFFFFFFF")
    fill_spacer = PatternFill("solid", fgColor="FFE2E8F0")
    fill_muted = PatternFill("solid", fgColor="FFF1F5F9")
    fill_pos_bg = PatternFill("solid", fgColor="FFDCFCE7")
    fill_neg_bg = PatternFill("solid", fgColor="FFFEE2E2")

    sheet_themes = {
        "0_RESUMEN_EJECUTIVO": ("FF1E3A8A", "FF0F172A", "FF1E3A8A", "MATRIZ CENTRAL V7.8.4 SYNC-BLINDADO — RESUMEN EJECUTIVO"),
        "1_POOL_VERDE_ACUMULATIVO": ("FF15803D", "FF14532D", "FF166534", "ETAPA 1 • POOL VERDE ACUMULATIVO (100% VIVO)"),
        "2_ETAPA2_AMARILLAS_SEGUIMIENTO": ("FFD97706", "FF78350F", "FFB45309", "ETAPA 2 • AMARILLAS EN SEGUIMIENTO (100% VIVO)"),
        "3_ETAPA3_ROJAS_EXPANSION": ("FFDC2626", "FF7F1D1D", "FFB91C1C", "ETAPA 3 • MONEDAS ROJAS (RANKING % PRIORIDAD)"),
        "4_ETAPA4_ROJAS_PREGATILLO": ("FF991B1B", "FF450A0A", "FF991B1B", "ETAPA 4 • PRE-GATILLO EN VIVO (ROJAS HOY BLINDADAS)"),
        "5_CARRIL_VERDE_A_ROJA": ("FF047857", "FF064E3B", "FF065F46", "ETAPA 5 • CARRIL RÁPIDO VERDE -> ROJA (CALIDAD VIVA)"),
        "6_PRE_EXPLOSION_PROCESO": ("FF0369A1", "FF0C4A6E", "FF0284C7", "ETAPA 6 • PRE-EXPLOSIÓN PROCESO (HOY VS DÍAS ANTERIORES)"),
        "7_AUTOPSIA_GANADORAS": ("FF6D28D9", "FF4C1D95", "FF7C3AED", "ETAPA 7 • AUTOPSIA GANADORAS Y CALCE DE CANDIDATAS E4"),
        "8_AUTOPSIA_ROJAS_MENSUAL": ("FFBE123C", "FF881337", "FF9F1239", "ETAPA 8 • AUTOPSIA MENSUAL COMPLETA DE ROJAS PRE-EXPLOSIÓN"),
    }

    def _mf_val(val: Any) -> Any:
        return val if val is not None else "SIN DATO 5M"

    def _style_sheet(ws: Any, banner_hex: str, header_hex: str, tab_hex: str, title_text: str, num_cols: int, has_table: bool = True) -> None:
        ws.views.sheetView[0].showGridLines = True
        ws.sheet_properties.tabColor = _to_argb(tab_hex, "FF1E3A8A")
        banner_fill = PatternFill("solid", fgColor=_to_argb(banner_hex, "FF1E3A8A"))
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
        c1 = ws.cell(1, 1, title_text)
        c1.font = font_title
        c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 25
        for col_i in range(1, num_cols + 1):
            ws.cell(1, col_i).fill = banner_fill

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=num_cols)
        c2 = ws.cell(2, 1, f"Ciclo: {id_ciclo} | Corte Rojas: {fecha_corte_rojas} | Actualizado: {ts_art} | SPOT SIN APALANCAMIENTO | FULL LIVE")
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
        header_fill = PatternFill("solid", fgColor=_to_argb(header_hex, "FF0F172A"))
        for col_idx in range(1, num_cols + 1):
            cell = ws.cell(header_row, col_idx)
            cell.font = font_header
            cell.fill = header_fill
            cell.border = header_border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        headers_map = {str(ws.cell(header_row, c).value or "").strip(): c for c in range(1, num_cols + 1)}
        precio_col = headers_map.get("Precio ($)") or headers_map.get("Precio Vivo ($)")

        end_data = ws.max_row
        for r_idx in range(5, end_data + 1):
            ws.row_dimensions[r_idx].height = 22 if "Consejo de Entrada" in headers_map else 19
            row_bg = fill_zebra if ((r_idx - 5) % 2 == 1) else fill_white
            sin_precio = precio_col is not None and safe_float(ws.cell(r_idx, precio_col).value, 0.0) <= 0.0
            for c_idx in range(1, num_cols + 1):
                cell = ws.cell(r_idx, c_idx)
                col_name = str(ws.cell(header_row, c_idx).value or "").strip()
                cell.border = grid_border
                cell.fill = fill_muted if sin_precio else row_bg
                cell.font = font_muted if sin_precio else font_body
                if col_name == "Dashboard URL" and str(cell.value or "").startswith("http"):
                    cell.hyperlink = str(cell.value).strip()
                    cell.font = font_link
                elif col_name in ("Precio ($)", "Precio Entrada ($)", "Precio 1ra Roja ($)", "Precio Vivo ($)", "Stop Loss", "TP1"):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    p_num = safe_float(cell.value, 0.0)
                    cell.number_format = "$0.000000" if p_num < 0.01 else ("$0.00000" if p_num < 1.0 else "$0.0000")
                elif col_name in ("Prioridad (%)", "Urgencia Explotar (%)", "Potencial Subida", "Potencial Pregatillo"):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "0.0"
                elif col_name in ("Var 24h (%)", "% Actual", "% Máx.", "% Mín.", "% Máx. Mes", "Drawdown Máx (%)"):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "+0.00;-0.00;0.00"
                    v_num = safe_float(cell.value, 0.0)
                    if not sin_precio and v_num > 0:
                        cell.font = font_pos
                        cell.fill = fill_pos_bg
                    elif not sin_precio and v_num < 0:
                        cell.font = font_neg
                        cell.fill = fill_neg_bg

        ws.freeze_panes = f"A{header_row + 1}"
        if has_table and end_data >= header_row:
            ws.auto_filter.ref = f"A{header_row}:{get_column_letter(num_cols)}{end_data}"
        for col_idx in range(1, num_cols + 1):
            col_hdr = str(ws.cell(header_row, col_idx).value or "").strip()
            if col_hdr in ("Consejo de Entrada", "Diagnóstico / Detalle Autopsia"):
                ws.column_dimensions[get_column_letter(col_idx)].width = 58
            elif col_hdr in ("Estado del Ciclo", "Rol Actual E4"):
                ws.column_dimensions[get_column_letter(col_idx)].width = 30
            else:
                ws.column_dimensions[get_column_letter(col_idx)].width = 18

    btc = pase_ia.get("btc_vivo") or {}
    btc_txt = (
        f"${float(btc['btc_precio_vivo']):,.2f} ({btc.get('btc_status')})"
        if btc.get("btc_live_ok") and btc.get("btc_precio_vivo") is not None
        else f"SIN DATO VIVO ({btc.get('btc_status') or 'N/D'})"
    )
    cov = pase_ia.get("live_coverage") or {}
    tot_cov = int(cov.get("total_objetivo") or 0)
    cov_txt = (
        f"5m: {cov.get('ok_5m', 0)}/{tot_cov} ({cov.get('pct_5m', 0):.0f}%) | "
        f"BB1H: {cov.get('ok_bb1h', 0)}/{tot_cov} ({cov.get('pct_bb1h', 0):.0f}%) | "
        f"OB: {cov.get('ok_ob', 0)}/{tot_cov} ({cov.get('pct_ob', 0):.0f}%)"
        if tot_cov > 0 else "SIN CONSULTA EN VIVO"
    )
    rojas_hoy_lst = pase_ia.get("rojas_corte_hoy") or []
    seg_hoy = pase_ia.get("seguimiento_rojas_hoy") or []
    ganadoras_hoy_cnt = sum(1 for x in seg_hoy if bool(x.get("es_ganadora_8pct")))
    ganadoras_cons = pase_ia.get("ganadoras_consolidadas") or []

    ws0 = wb.create_sheet(title="0_RESUMEN_EJECUTIVO")
    for _ in range(3):
        ws0.append([])
    ws0.append(["Métrica", "Valor"])
    ws0.append(["ID Ciclo Sincronizado", id_ciclo])
    ws0.append(["Fecha Corte Rojas (Cazador)", fecha_corte_rojas])
    ws0.append(["Rojas del Día (Total | En E4 | Ganadoras >=+8%)", f"{len(rojas_hoy_lst)} | {pase_ia.get('rojas_hoy_en_e4_count', 0)} | {ganadoras_hoy_cnt} ({', '.join(rojas_hoy_lst[:12])})"])
    ws0.append(["Ganadoras Consolidadas (Espejo Total)", f"{len(ganadoras_cons)} ({', '.join(x['moneda'] for x in ganadoras_cons[:12])})"])
    ws0.append(["BTC Vivo", btc_txt])
    ws0.append(["Cobertura EN VIVO (5m | BB1H | OB)", cov_txt])
    ws0.append(["Errores Red Binance", json.dumps(cov.get("net_errors") or {}, ensure_ascii=False)])
    ws0.append(["Candidatas Pool Verde / Etapa 1", len(etapa1_rows)])
    ws0.append(["Candidatas Etapa 2 Amarillas", len(amarillas)])
    ws0.append(["Monedas Rojas (Etapa 3)", len(rojas_expansion)])
    ws0.append(["Total Candidatas Pre-Gatillo (Etapa 4)", len(rojas_pregatillo)])
    ws0.append(["Listas Trader • Entrada Activa (máx. 6)", len(pase_ia.get("listas_trader_activas") or [])])
    ws0.append(["Recortadas por Cupo Lista Trader", pase_ia.get("lista_trader_recortadas_cupo", 0)])
    ws0.append(["Relevos Urgentes • Esperar Confirmación", len(pase_ia.get("relevos_urgentes_explotar") or [])])
    ws0.append(["V->R Inyectadas Realmente en Etapa 4", pase_ia.get("vr_en_e4_count", 0)])
    ws0.append(["Proceso Pre-Explosión (Filas HOY / Días Ant.)", len(proceso_rows)])
    ws0.append(["Muestra Autopsia Ganadoras", autopsia_stats.get("muestra_autopsia", 0)])
    ws0.append(["Autopsia Mensual Rojas (Total | Re-Compresión)", f"{pase_ia.get('autopsia_rojas_mes_count', 0)} | {pase_ia.get('autopsia_recompresion_count', 0)}"])
    _style_sheet(ws0, *sheet_themes["0_RESUMEN_EJECUTIVO"], num_cols=2, has_table=False)

    def _build_sheet(name: str, headers: List[str], rows: List[List[Any]]) -> None:
        ws = wb.create_sheet(title=name)
        for _ in range(3):
            ws.append([])
        ws.append(headers)
        for row in rows:
            ws.append(row)
        _style_sheet(ws, *sheet_themes[name], num_cols=len(headers), has_table=True)

    _build_sheet(
        "1_POOL_VERDE_ACUMULATIVO",
        ["#", "Moneda", "Symbol", "Potencial Subida", "Precio ($)", "Var 24h (%)", "Alineación 5m", "BB 1H (%)", "Vol 5m Mult", "Taker Buy (%)", "Dashboard URL"],
        [[i, r["moneda"], r["symbol"], safe_float(r.get("potencial_subida")), r["precio"], r["var_24h_pct"], r["alineacion_5m"], r["bb_1h"], _mf_val(r.get("vol_5m_mult")), _mf_val(r.get("taker_buy_pct")), r["dashboard_url"]] for i, r in enumerate(etapa1_rows, 1)],
    )
    _build_sheet(
        "2_ETAPA2_AMARILLAS_SEGUIMIENTO",
        ["#", "Moneda", "Symbol", "Potencial Subida", "Precio ($)", "Var 24h (%)", "Alineación 5m", "BB 1H (%)", "Vol 5m Mult", "Taker Buy (%)", "Dashboard URL"],
        [[i, r["moneda"], r["symbol"], safe_float(r.get("score")), r["precio"], r["var_24h_pct"], r["alineacion_5m"], r["bb_1h"], _mf_val(r.get("vol_5m_mult")), _mf_val(r.get("taker_buy_pct")), r["dashboard_url"]] for i, r in enumerate(amarillas, 1)],
    )
    _build_sheet(
        "3_ETAPA3_ROJAS_EXPANSION",
        ["#", "Moneda", "Symbol", "Estado Roja", "Prioridad (%)", "Urgencia Explotar (%)", "Potencial Pregatillo", "Precio ($)", "Var 24h (%)", "Alineación 5m", "BB 1H (%)", "Vol 5m Mult", "Taker Buy (%)", "Consejo de Entrada", "Dashboard URL"],
        [[i, r["moneda"], r["symbol"], r["estado_roja"], safe_float(r.get("prioridad_pct")), safe_float(r.get("urgencia_pct")), safe_float(r.get("potencial_pregatillo")), r["precio"], r["var_24h_pct"], r["alineacion_5m"], r["bb_1h"], _mf_val(r.get("vol_5m_mult")), _mf_val(r.get("taker_buy_pct")), r.get("consejo_entrada", ""), r["dashboard_url"]] for i, r in enumerate(rojas_expansion, 1)],
    )
    _build_sheet(
        "4_ETAPA4_ROJAS_PREGATILLO",
        ["#", "Moneda", "Bloque Origen", "Rol Pre-Gatillo", "Compresión Jefe", "Puntería Trader 5m", "Calza Autopsia", "Prioridad (%)", "Urgencia Explotar (%)", "Potencial Pregatillo", "Precio ($)", "Var 24h (%)", "Alineación 5m", "BB 1H (%)", "Vol 5m Mult", "Taker Buy (%)", "OB Ratio", "Stop Loss", "TP1", "Consejo de Entrada", "Dashboard URL"],
        [[i, r["moneda"], r.get("bloque_origen", ""), r["rol_pg"], r["compresion_jefe"], r["punteria_trader"], r.get("calce_autopsia", "NO"), safe_float(r.get("prioridad_pct")), safe_float(r.get("urgencia_pct")), safe_float(r.get("score")), r["precio"], r["var_24h_pct"], r["alineacion_5m"], r["bb_1h"], _mf_val(r.get("vol_5m_mult")), _mf_val(r.get("taker_buy_pct")), r["ob_ratio"], r["stop_loss"], r["tp1"], r.get("consejo_entrada", ""), r["dashboard_url"]] for i, r in enumerate(rojas_pregatillo, 1)],
    )
    _build_sheet(
        "5_CARRIL_VERDE_A_ROJA",
        ["#", "Moneda", "Symbol", "Carril V->R", "Opción Pregatillo", "Tipo Recorrido", "Retorno Máx Hist (%)", "Wins 8%", "Potencial Subida", "Precio ($)", "Var 24h (%)", "Alineación 5m", "BB 1H (%)", "Vol 5m Mult", "Taker Buy (%)", "OB Ratio", "Diagnóstico / Motivo", "Dashboard URL"],
        [[i, r["moneda"], r["symbol"], r["carril_vr"], r["opcion_pregatillo"], r["tipo_recorrido"], safe_float(r.get("retorno_max_hist_pct")), safe_int(r.get("wins_8pct")), safe_float(r.get("potencial_subida")), r["precio"], r["var_24h_pct"], r["alineacion_5m"], r["bb_1h"], _mf_val(r.get("vol_5m_mult")), _mf_val(r.get("taker_buy_pct")), r["ob_ratio"], r.get("motivo", ""), r["dashboard_url"]] for i, r in enumerate(carril_vr_rows, 1)],
    )
    _build_sheet(
        "6_PRE_EXPLOSION_PROCESO",
        ["#", "Bloque", "Moneda", "Fecha 1ra Detección", "Días", "Color Actual", "Ruta Colores", "Precio Entrada ($)", "Precio Vivo ($)", "% Actual", "% Máx.", "% Mín.", "Estado"],
        [[i, r["bloque"], r["moneda"], r["fecha_1ra"], r["dias"], r["color_actual"], r["ruta_colores"], r["precio_entrada"], r["precio_vivo"], r["pct_actual"], r["pct_max"], r["pct_min"], r["estado"]] for i, r in enumerate(proceso_rows, 1)],
    )

    autopsia_rows_excel: List[List[Any]] = [
        ["RESUMEN", "Fuente", autopsia_stats.get("fuente_datos", ""), f"Muestra: {autopsia_stats.get('muestra_autopsia', 0)}", "-", "-", "-", "-", "-"],
        ["RESUMEN", "Promedios Ganadoras", "Regla Referencia", f"BB1H <= {autopsia_stats.get('bb_1h_prom')}% | Vol >= {autopsia_stats.get('vol_5m_prom')}x | Taker >= {autopsia_stats.get('taker_prom')}% | OB >= {autopsia_stats.get('ob_ratio_prom')}", autopsia_stats.get("bb_1h_prom"), autopsia_stats.get("vol_5m_prom"), autopsia_stats.get("taker_prom"), autopsia_stats.get("ob_ratio_prom"), f"~{autopsia_stats.get('dias_prom')}d"],
    ]
    for ev in autopsia_eval_e4:
        autopsia_rows_excel.append([
            "CANDIDATA E4",
            ev["moneda"],
            ev["calce_autopsia"],
            ev["detalle"],
            ev["bb_1h"],
            _mf_val(ev.get("vol_5m_mult")),
            _mf_val(ev.get("taker_buy_pct")),
            ev["ob_ratio"],
            ev["alineacion_5m"],
        ])
    _build_sheet(
        "7_AUTOPSIA_GANADORAS",
        ["Tipo", "Moneda / Métrica", "Calza con Autopsia", "Diagnóstico / Detalle Autopsia", "BB 1H (%)", "Vol 5m Mult", "Taker Buy (%)", "OB Ratio", "Alineación / Días"],
        autopsia_rows_excel,
    )

    _build_sheet(
        "8_AUTOPSIA_ROJAS_MENSUAL",
        [
            "#", "Cohorte", "Moneda", "1ra Fecha Roja", "Última Fecha Roja",
            "Días Desde 1ra", "Veces Roja Mes", "Precio 1ra Roja ($)", "Precio Vivo ($)",
            "% Actual", "% Máx. Mes", "¿Superó +8%?", "Drawdown Máx (%)",
            "En E4", "Rol Actual E4", "Prioridad (%)", "BB 1H (%)",
            "Vol 5m Mult", "Taker Buy (%)", "OB Ratio", "Alineación 5m",
            "Calza Autopsia", "Estado del Ciclo",
        ],
        [
            [
                i, r["cohorte"], r["moneda"], r["f_primera"], r["f_ultima"],
                r["dias_desde"], r["veces_roja"], r["p_primera"], r["p_vivo"],
                r["pct_actual"], r["pct_max"], r["supero_8"], r["drawdown_pico"],
                r["en_e4"], r["rol_e4"], r["prioridad_pct"], r["bb_1h"],
                _mf_val(r.get("vol_5m_mult")), _mf_val(r.get("taker_buy_pct")),
                r["ob_ratio"], r["alineacion_5m"], r["calce_autopsia"], r["estado_ciclo"],
            ]
            for i, r in enumerate(autopsia_rojas_mes, 1)
        ],
    )

    if default_ws in wb.worksheets and len(wb.worksheets) > 1:
        wb.remove(default_ws)

    parent = matriz_path.parent if str(matriz_path.parent) else Path(".")
    parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{matriz_path.name}.", suffix=".tmp.xlsx", dir=str(parent))
    os.close(fd)
    tmp_path = Path(tmp_name)
    try:
        wb.save(tmp_path)
        os.replace(str(tmp_path), str(matriz_path))
    except Exception:
        try:
            if tmp_path.exists():
                tmp_path.unlink()
        except Exception:
            pass
        raise
    return matriz_path


def construir_resumen_telegram_matriz(
    pase_ia: Dict[str, Any],
    etapa1_rows: List[Dict[str, Any]],
    amarillas: List[Dict[str, Any]],
    rojas_expansion: List[Dict[str, Any]],
    rojas_pregatillo: List[Dict[str, Any]],
    carril_vr_rows: List[Dict[str, Any]],
    matriz_filename: str,
) -> str:
    ts = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    id_ciclo = str(pase_ia.get("id_ciclo") or "SIN_CICLO")
    fecha_corte = str(pase_ia.get("fecha_corte_rojas") or "-")
    rojas_hoy = pase_ia.get("rojas_corte_hoy") or []
    seg_hoy = pase_ia.get("seguimiento_rojas_hoy") or []
    ganadoras_hoy = [x["moneda"] for x in seg_hoy if bool(x.get("es_ganadora_8pct"))]
    ganadoras_cons = pase_ia.get("ganadoras_consolidadas") or []

    btc = pase_ia.get("btc_vivo") or {}
    if btc.get("btc_live_ok") and btc.get("btc_precio_vivo") is not None:
        btc_line = f"₿ BTC Vivo: ${float(btc['btc_precio_vivo']):,.2f} ({btc.get('btc_status')})"
    else:
        btc_line = f"₿ BTC: SIN DATO VIVO ({btc.get('btc_status') or 'N/D'})"

    cov = pase_ia.get("live_coverage") or {}
    tot_cov = int(cov.get("total_objetivo") or 0)
    if tot_cov > 0:
        cov_line = (
            f"📡 Cobertura Live: 5m {cov.get('ok_5m', 0)}/{tot_cov} ({cov.get('pct_5m', 0):.0f}%) | "
            f"BB1H {cov.get('ok_bb1h', 0)}/{tot_cov} ({cov.get('pct_bb1h', 0):.0f}%) | "
            f"OB {cov.get('ok_ob', 0)}/{tot_cov} ({cov.get('pct_ob', 0):.0f}%)"
        )
    else:
        cov_line = "📡 Cobertura Live: SIN CONSULTA EN VIVO"

    listas_t = pase_ia.get("listas_trader_activas", [])
    relevos_u = pase_ia.get("relevos_urgentes_explotar", [])
    recortadas = int(pase_ia.get("lista_trader_recortadas_cupo", 0))
    vr_en_e4 = int(pase_ia.get("vr_en_e4_count", 0))
    rojas_hoy_en_e4 = int(pase_ia.get("rojas_hoy_en_e4_count", 0))
    rojas_mes_cnt = int(pase_ia.get("autopsia_rojas_mes_count", 0))
    recomp_cnt = int(pase_ia.get("autopsia_recompresion_count", 0))

    cupo_note = f" (cupo top 6; {recortadas} movidas a relevo)" if recortadas > 0 else ""

    lines = [
        f"🧭 MATRIZ CENTRAL V7.8.4 SYNC-BLINDADO • {ts} | Ciclo {id_ciclo}",
        btc_line,
        cov_line,
        f"📅 Corte Rojas: {fecha_corte} ({len(rojas_hoy)} total | {rojas_hoy_en_e4} en E4 | {len(ganadoras_hoy)} >=+8%: {', '.join(ganadoras_hoy[:6]) or 'ninguna'})",
        f"🏆 Ganadoras Consolidadas (Espejo): {len(ganadoras_cons)} ({', '.join(x['moneda'] for x in ganadoras_cons[:8]) or 'ninguna'})",
        f"📘 Excel: {matriz_filename}",
        f"📊 Verde: {len(etapa1_rows)} | Amarillas: {len(amarillas)} | Rojas: {len(rojas_expansion)} | Pre-Gatillo: {len(rojas_pregatillo)} (V→R en E4: {vr_en_e4})",
        f"♻️ Autopsia Mensual Rojas: {rojas_mes_cnt} seguidas | {recomp_cnt} en Re-Compresión",
        "",
        f"🎯 LISTA TRADER • ENTRADA ACTIVA (OB>=1.0 | Prio>=72%){cupo_note}:",
    ]
    if listas_t:
        for r in listas_t[:6]:
            lines.append(
                f"  • {r['moneda']} • {fmt_price(r['precio'])} ({r['var_24h_pct']:+.1f}%) | "
                f"Prio {r['prioridad_pct']:.1f}% | OB {r['ob_ratio']:.2f} | Autopsia {r.get('calce_autopsia', 'NO')} | "
                f"SL {fmt_price(r['stop_loss'])} → TP1 {fmt_price(r['tp1'])}"
            )
    else:
        lines.append("  • Ninguna cumple filtro estricto de disparo inmediato.")

    lines.append("")
    lines.append("🔥 RELEVO URGENTE • ESPERAR CONFIRMACIÓN:")
    if relevos_u:
        for r in relevos_u[:5]:
            lines.append(f"  • {r['moneda']} • {fmt_price(r['precio'])} | {r.get('punteria_trader', '')} | BB1H {r['bb_1h']:.1f}%")
    else:
        lines.append("  • Sin relevos urgentes en este corte.")

    return "\n".join(lines)


def ejecutar_ciclo(
    v13_xlsx: Path = DEFAULT_V13_EXCEL,
    cazador_xlsx: Path = DEFAULT_CAZADOR_EXCEL,
    state_json: Path = DEFAULT_STATE_JSON,
    signals_json: Path = DEFAULT_SIGNALS_JSON,
    matriz_xlsx: Path = DEFAULT_MATRIZ_XLSX,
    hist_verde_json: Path = DEFAULT_HIST_VERDE_JSON,
    pase_ia_json: Path = DEFAULT_PASE_IA_JSON,
    estado_matriz_json: Path = DEFAULT_ESTADO_MATRIZ_JSON,
    live_prices: bool = True,
    use_telegram: bool = True,
    chat_id: str = DEFAULT_CHAT_ID,
    topic_id: Optional[int] = DEFAULT_TOPIC_ID,
    dry_run: bool = False,
) -> Dict[str, Any]:
    _NET_STATS.reset()
    logger.info("=== Iniciando ciclo Matriz Central V7.8.4 SYNC-BLINDADO ===")
    telemetria, cadena_v13, meta_ciclo = cargar_estado_y_cadena(state_json, signals_json)
    logger.info("Telemetría JSON: %d monedas | Ciclo=%s", len(telemetria), meta_ciclo.get("id_ciclo") or "-")

    (
        etapa1_rows,
        amarillas,
        rojas_expansion,
        rojas_pregatillo,
        carril_vr_rows,
        proceso_rows,
        autopsia_stats,
        autopsia_eval_e4,
        autopsia_rojas_mes,
    ) = construir_universo_espejo(
        v13_xlsx=v13_xlsx,
        cazador_xlsx=cazador_xlsx,
        telemetria=telemetria,
        cadena_v13=cadena_v13,
        live_prices=live_prices,
        meta_ciclo=meta_ciclo,
    )
    if dry_run:
        return {
            "ok": True,
            "dry_run": True,
            "id_ciclo": meta_ciclo.get("id_ciclo", ""),
            "fecha_corte_rojas": meta_ciclo.get("fecha_corte_rojas", ""),
            "ganadoras_consolidadas_count": len(meta_ciclo.get("ganadoras_consolidadas") or []),
            "live_coverage": meta_ciclo.get("live_coverage", {}),
        }

    hist_verde = actualizar_historial_pool_verde(hist_verde_json, etapa1_rows, meta_ciclo)
    pase_ia = construir_y_guardar_pase_trader_ia(
        pase_path=pase_ia_json,
        rojas_pregatillo=rojas_pregatillo,
        rojas_expansion=rojas_expansion,
        etapa1_rows=etapa1_rows,
        carril_vr_rows=carril_vr_rows,
        autopsia_stats=autopsia_stats,
        autopsia_rojas_mes=autopsia_rojas_mes,
        hist_verde=hist_verde,
        estado_matriz_path=estado_matriz_json,
        meta_ciclo=meta_ciclo,
    )
    escribir_matriz_excel_9_hojas(
        matriz_xlsx,
        etapa1_rows,
        amarillas,
        rojas_expansion,
        rojas_pregatillo,
        carril_vr_rows,
        proceso_rows,
        autopsia_stats,
        autopsia_eval_e4,
        autopsia_rojas_mes,
        pase_ia,
    )

    tg_status = {"enabled": bool(use_telegram), "doc_sent": False, "msg_sent": False, "ok": False}
    if use_telegram:
        token = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
        cid, tid = parse_telegram_target(chat_id, topic_id)
        if token and cid:
            resumen_txt = construir_resumen_telegram_matriz(
                pase_ia, etapa1_rows, amarillas, rojas_expansion, rojas_pregatillo, carril_vr_rows, matriz_xlsx.name
            )
            if matriz_xlsx.exists():
                tg_status["doc_sent"] = send_telegram_document(
                    token, cid, tid, matriz_xlsx,
                    caption=f"🧭 {matriz_xlsx.name} • {ahora_art().strftime('%Y-%m-%d %H:%M ART')}",
                    timeout=90,
                )
                time.sleep(1.0)
            tg_status["msg_sent"] = send_telegram_message(token, cid, tid, resumen_txt, timeout=30)
            tg_status["ok"] = bool(tg_status["doc_sent"] and tg_status["msg_sent"])
        else:
            logger.warning("Telegram habilitado pero falta TELEGRAM_BOT_TOKEN o chat_id.")

    meta_ciclo["telegram_status"] = tg_status
    pase_ia["telegram_status"] = tg_status
    escribir_json_atomico(pase_ia_json, pase_ia)
    escribir_json_atomico(estado_matriz_json, pase_ia)

    logger.info("=== Ciclo Matriz Central V7.8.4 SYNC-BLINDADO finalizado (tg_ok=%s) ===", tg_status["ok"])
    return pase_ia


def main() -> None:
    parser = argparse.ArgumentParser(description="Matriz Central V7.8.4 SYNC-BLINDADO")
    parser.add_argument("--once", action="store_true")
    parser.add_argument("--topic-id", "--thread-id", dest="topic_id", type=int, default=DEFAULT_TOPIC_ID)
    parser.add_argument("--chat-id", type=str, default=DEFAULT_CHAT_ID)
    parser.add_argument("--v13-excel", type=str, default=str(DEFAULT_V13_EXCEL))
    parser.add_argument("--cazador-excel", type=str, default=str(DEFAULT_CAZADOR_EXCEL))
    parser.add_argument("--state-json", type=str, default=str(DEFAULT_STATE_JSON))
    parser.add_argument("--signals-json", type=str, default=str(DEFAULT_SIGNALS_JSON))
    parser.add_argument("--matriz-excel", type=str, default=str(DEFAULT_MATRIZ_XLSX))
    parser.add_argument("--hist-verde-json", type=str, default=str(DEFAULT_HIST_VERDE_JSON))
    parser.add_argument("--pase-ia-json", type=str, default=str(DEFAULT_PASE_IA_JSON))
    parser.add_argument("--estado-matriz-json", type=str, default=str(DEFAULT_ESTADO_MATRIZ_JSON))
    parser.add_argument("--no-live", action="store_true")
    parser.add_argument("--no-telegram", action="store_true")
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--interval", type=float, default=15.0)
    args = parser.parse_args()

    if args.once:
        ejecutar_ciclo(
            v13_xlsx=Path(args.v13_excel),
            cazador_xlsx=Path(args.cazador_excel),
            state_json=Path(args.state_json),
            signals_json=Path(args.signals_json),
            matriz_xlsx=Path(args.matriz_excel),
            hist_verde_json=Path(args.hist_verde_json),
            pase_ia_json=Path(args.pase_ia_json),
            estado_matriz_json=Path(args.estado_matriz_json),
            live_prices=not args.no_live,
            use_telegram=not args.no_telegram,
            chat_id=args.chat_id,
            topic_id=args.topic_id,
            dry_run=args.dry_run,
        )
        return

    sleep_secs = max(60, int(args.interval * 60))
    while True:
        try:
            ejecutar_ciclo(
                v13_xlsx=Path(args.v13_excel),
                cazador_xlsx=Path(args.cazador_excel),
                state_json=Path(args.state_json),
                signals_json=Path(args.signals_json),
                matriz_xlsx=Path(args.matriz_excel),
                hist_verde_json=Path(args.hist_verde_json),
                pase_ia_json=Path(args.pase_ia_json),
                estado_matriz_json=Path(args.estado_matriz_json),
                live_prices=not args.no_live,
                use_telegram=not args.no_telegram,
                chat_id=args.chat_id,
                topic_id=args.topic_id,
                dry_run=args.dry_run,
            )
        except Exception as exc:
            logger.exception("Error inesperado en ciclo Matriz Central: %s", exc)
        time.sleep(sleep_secs)


if __name__ == "__main__":
    main()
