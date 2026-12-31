#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTÓNOMO BETA • V8.0.1-ARQUITECTURA-BLINDADA
Separación estricta: ASISTENTE/JEFE (Audita y Firma) -> orden_paquete_trader.json -> TRADER IA (Ejecuta Spot)

Cambios en V8.0.1:
- Agrega envío automático de RESPALDO_TRADER_IA.xlsx por Telegram (sendDocument) al Topic 201126.
"""

import argparse
import hashlib
import html
import json
import math
import os
import re
import subprocess
import sys
import time
import uuid
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone

for mod, pkg in [("requests", "requests"), ("openpyxl", "openpyxl")]:
    try:
        __import__(mod)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])

import requests
from openpyxl import load_workbook
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry

TZ_ART = timezone(timedelta(hours=-3))
VERSION_BOT = "V8.0.1-BLINDADA"
DEFAULT_TELEGRAM_CHAT_ID = "-1003937091631"
DEFAULT_TELEGRAM_TOPIC_ID = 201126  # Respaldo trader ia beta

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "BUSD",
    "USD1", "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "PAXG", "XAUT", "GUSD", "SUSD", "FRAX_OLD",
}

BINANCE_BASE_URLS = [
    "https://data-api.binance.vision",
    "https://api-gcp.binance.com",
    "https://api1.binance.com",
    "https://api2.binance.com",
    "https://api.binance.com",
]


# ============================================================
# UTILIDADES BASE (conservadas y saneadas desde V7.6.2)
# ============================================================
def crear_sesion_resiliente(user_agent: str) -> requests.Session:
    s = requests.Session()
    retry = Retry(
        total=2,
        backoff_factor=0.3,
        status_forcelist=(429, 500, 502, 503, 504),
        allowed_methods=("GET", "POST"),
    )
    adapter = HTTPAdapter(max_retries=retry, pool_connections=16, pool_maxsize=16)
    s.mount("https://", adapter)
    s.mount("http://", adapter)
    s.headers.update({"User-Agent": user_agent})
    return s


def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def a_float(val, default=None):
    """Convierte strings US/EU a float. Devuelve default (None por defecto para no enmascarar vacíos)."""
    if val is None or isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        f = float(val)
        return f if math.isfinite(f) else default
    s = str(val).replace("%", "").replace("+", "").replace("$", "").strip()
    if not s or s.upper() in {"N/A", "NAN", "NONE", "-", "—"}:
        return default
    m = re.search(r"-?\d[\d.,]*", s)
    if not m:
        return default
    num_s = m.group(0)
    if "," in num_s and "." in num_s:
        if num_s.rfind(".") > num_s.rfind(","):
            num_s = num_s.replace(",", "")
        else:
            num_s = num_s.replace(".", "").replace(",", ".")
    elif "," in num_s:
        partes = num_s.split(",")
        if len(partes) == 2 and len(partes[1]) == 3 and len(partes[0]) <= 3 and partes[0] != "0":
            num_s = "".join(partes)
        elif len(partes) > 2:
            num_s = "".join(partes)
        else:
            num_s = num_s.replace(",", ".")
    elif num_s.count(".") > 1:
        num_s = num_s.replace(".", "")
    try:
        f = float(num_s)
        return f if math.isfinite(f) else default
    except Exception:
        return default


def a_bool(val, default: bool = False) -> bool:
    if isinstance(val, bool):
        return val
    if isinstance(val, (int, float)):
        return bool(val)
    if isinstance(val, str):
        s = val.strip().lower()
        if s in {"1", "true", "yes", "si", "sí", "ok", "activo", "activa"}:
            return True
        if s in {"0", "false", "no", "inactivo", "inactiva"}:
            return False
    return default


def normalizar_ticker(raw) -> str:
    if not raw:
        return ""
    s = str(raw).strip().upper().replace("/USDT", "").replace("-USDT", "")
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    if not s or s in EXCL_BASE or s.isdigit() or not re.match(r"^[A-Z0-9]+$", s):
        return ""
    return s


def _parsear_topic_id(raw: str, default: int = DEFAULT_TELEGRAM_TOPIC_ID) -> int:
    s = str(raw or "").strip()
    m = re.search(r"(\d+)$", s)
    if not m:
        return default
    val = int(m.group(1))
    return val if val > 0 else default


def escribir_json_atomico(ruta: str, payload: dict) -> None:
    tmp = f"{ruta}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp"
    carpeta = os.path.dirname(os.path.abspath(ruta))
    if carpeta:
        os.makedirs(carpeta, exist_ok=True)
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    os.replace(tmp, ruta)


def append_jsonl(ruta: str, registro: dict) -> None:
    carpeta = os.path.dirname(os.path.abspath(ruta))
    if carpeta:
        os.makedirs(carpeta, exist_ok=True)
    with open(ruta, "a", encoding="utf-8") as f:
        f.write(json.dumps(registro, ensure_ascii=False) + "\n")


def cargar_json(ruta: str, default: dict) -> dict:
    if not ruta or not os.path.isfile(ruta):
        return dict(default)
    try:
        with open(ruta, "r", encoding="utf-8-sig") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else dict(default)
    except Exception:
        return dict(default)


# ============================================================
# CONFIGURACIÓN ÚNICA BETA
# ============================================================
@dataclass
class ConfigBeta:
    # Único Excel operativo (reemplaza a Matriz Central)
    archivo_excel_respaldo: str = field(
        default_factory=lambda: (os.getenv("ARCHIVO_EXCEL_RESPALDO") or "RESPALDO_TRADER_IA.xlsx").strip()
    )
    # Archivos de contrato y persistencia
    archivo_orden_jefe: str = field(
        default_factory=lambda: (os.getenv("PASE_JEFE_JSON") or "orden_paquete_trader.json").strip()
    )
    archivo_state_trader: str = field(
        default_factory=lambda: (os.getenv("TRADER_STATE_JSON") or "trader_state.json").strip()
    )
    archivo_log_jsonl: str = field(
        default_factory=lambda: (os.getenv("TRADER_LOG_JSONL") or "trader_decisions_log.jsonl").strip()
    )
    archivo_killswitch: str = field(
        default_factory=lambda: (os.getenv("KILLSWITCH_FILE") or ".stop").strip()
    )

    # Modo operativo y seguridad
    modo_operacion: str = field(default_factory=lambda: (os.getenv("MODO_OPERACION") or "SHADOW").strip().upper())
    trader_pausado: bool = field(default_factory=lambda: a_bool(os.getenv("TRADER_PAUSADO"), False))
    max_posiciones_abiertas: int = field(default_factory=lambda: int(float(os.getenv("MAX_POSICIONES_ABIERTAS") or 3)))
    capital_total_usd: float = field(default_factory=lambda: float(os.getenv("CAPITAL_TOTAL_USD") or 1800.0))
    reserva_usdt_pct: float = field(default_factory=lambda: float(os.getenv("RESERVA_USDT_PCT") or 15.0))

    # Candados de Jefe (Microestructura, 5m cerrado, BTC, R:R)
    max_spread_pct: float = field(default_factory=lambda: float(os.getenv("MAX_SPREAD_PCT") or 0.15))
    min_taker_60s_pct: float = field(default_factory=lambda: float(os.getenv("MIN_TAKER_60S_PCT") or 58.0))
    min_bid_ask_ratio: float = field(default_factory=lambda: float(os.getenv("MIN_BID_ASK_RATIO") or 1.20))
    min_vol_60s_usdt: float = field(default_factory=lambda: float(os.getenv("MIN_VOL_60S_USDT") or 250.0))
    min_vol_surge_5m: float = field(default_factory=lambda: float(os.getenv("MIN_VOL_SURGE_5M") or 1.50))
    min_taker_buy_5m_pct: float = field(default_factory=lambda: float(os.getenv("MIN_TAKER_BUY_5M_PCT") or 55.0))
    min_rr_tp1: float = field(default_factory=lambda: float(os.getenv("MIN_RR_TP1") or 2.0))
    stop_min_estructural_pct: float = field(default_factory=lambda: float(os.getenv("STOP_MIN_ESTRUCTURAL_PCT") or 2.50))
    escudo_btc_caida_5m_pct: float = field(default_factory=lambda: float(os.getenv("ESCUDO_BTC_CAIDA_5M_PCT") or -0.80))
    escudo_btc_caida_24h_pct: float = field(default_factory=lambda: float(os.getenv("ESCUDO_BTC_CAIDA_24H_PCT") or -4.50))
    cooldown_sl_min: float = field(default_factory=lambda: float(os.getenv("COOLDOWN_SL_MIN") or 240.0))
    max_cortes_veto: int = field(default_factory=lambda: int(float(os.getenv("MAX_CORTES_VETO") or 2)))
    comision_ida_vuelta_pct: float = field(default_factory=lambda: float(os.getenv("COMISION_IDA_VUELTA_PCT") or 0.20))
    intervalo_loop_seg: float = field(default_factory=lambda: max(10.0, float(os.getenv("INTERVALO_LOOP_SEG") or 30.0)))

    # Telegram exclusivo Beta (Topic 201126)
    telegram_bot_token: str = field(default_factory=lambda: (os.getenv("TELEGRAM_BOT_TOKEN") or "").strip())
    telegram_chat_id: str = field(default_factory=lambda: (os.getenv("TELEGRAM_CHAT_ID") or DEFAULT_TELEGRAM_CHAT_ID).strip())
    telegram_topic_id: int = field(
        default_factory=lambda: _parsear_topic_id(
            os.getenv("TELEGRAM_TOPIC_ID") or os.getenv("TELEGRAM_THREAD_ID") or "",
            DEFAULT_TELEGRAM_TOPIC_ID,
        )
    )
    enviar_telegram_cada_ciclo: bool = field(default_factory=lambda: a_bool(os.getenv("ENVIAR_TELEGRAM_CADA_CICLO"), False))
    enviar_excel_telegram: bool = field(default_factory=lambda: a_bool(os.getenv("ENVIAR_EXCEL_TELEGRAM"), True))

    @property
    def asignacion_por_slot_usd(self) -> float:
        operable = self.capital_total_usd * (1.0 - self.reserva_usdt_pct / 100.0)
        return round(operable / max(1, self.max_posiciones_abiertas), 2)


# ============================================================
# CLIENTE BINANCE (Batch + vela cerrada + microestructura)
# ============================================================
def _get_json(session: requests.Session, url: str, params: dict = None, timeout: float = 4.0):
    for intento, espera in enumerate((0.15, 0.45)):
        try:
            r = session.get(url, params=params, timeout=timeout)
            if r.status_code == 200:
                return r.json()
        except Exception:
            pass
        if intento == 0:
            time.sleep(espera)
    return None


def _ema_serie(valores: list, periodo: int) -> list:
    if not valores:
        return []
    k = 2.0 / (periodo + 1.0)
    out = [valores[0]]
    for v in valores[1:]:
        out.append(v * k + out[-1] * (1.0 - k))
    return out


def obtener_precios_batch(session: requests.Session, tickers: list) -> tuple:
    objetivos = sorted({t for t in (normalizar_ticker(x) for x in tickers) if t} | {"BTC"})
    symbols_param = json.dumps([f"{tk}USDT" for tk in objetivos], separators=(",", ":"))
    for base in BINANCE_BASE_URLS:
        data = _get_json(session, f"{base}/api/v3/ticker/24hr", params={"symbols": symbols_param}, timeout=6.0)
        if isinstance(data, list) and data:
            mapa = {}
            for item in data:
                tk = normalizar_ticker(item.get("symbol"))
                px = a_float(item.get("lastPrice"), None)
                c24 = a_float(item.get("priceChangePercent"), None)
                if tk and px is not None and px > 0:
                    mapa[tk] = {"precio": px, "var_24h": round(c24, 2) if c24 is not None else None}
            return mapa, base
    return {}, BINANCE_BASE_URLS[0]


def evaluar_btc_vivo(session: requests.Session, base: str, mapa: dict, cfg: ConfigBeta) -> dict:
    if "BTC" not in mapa or mapa["BTC"]["var_24h"] is None:
        return {"btc_live_ok": False, "btc_var_5m": None, "btc_var_24h": None, "btc_shock": True, "motivo": "SIN_BTC_TICKER"}
    kl = _get_json(session, f"{base}/api/v3/klines", params={"symbol": "BTCUSDT", "interval": "5m", "limit": 4}, timeout=4.0)
    if not isinstance(kl, list) or len(kl) < 3:
        return {"btc_live_ok": False, "btc_var_5m": None, "btc_var_24h": mapa["BTC"]["var_24h"], "btc_shock": True, "motivo": "SIN_BTC_KLINES_5M"}
    # Vela cerrada [-2] vs [-3]
    c_cerrada = a_float(kl[-2][4], None)
    c_prev = a_float(kl[-3][4], None)
    if not c_cerrada or not c_prev or c_prev <= 0:
        return {"btc_live_ok": False, "btc_var_5m": None, "btc_var_24h": mapa["BTC"]["var_24h"], "btc_shock": True, "motivo": "BTC_VELA_INVALIDA"}
    btc_5m = round(((c_cerrada - c_prev) / c_prev) * 100.0, 2)
    btc_24h = mapa["BTC"]["var_24h"]
    shock = (btc_5m <= cfg.escudo_btc_caida_5m_pct) or (btc_24h <= cfg.escudo_btc_caida_24h_pct)
    return {"btc_live_ok": True, "btc_var_5m": btc_5m, "btc_var_24h": btc_24h, "btc_shock": shock, "motivo": "BTC_SHOCK" if shock else "OK"}


def evaluar_vela_5m_cerrada(session: requests.Session, base: str, symbol: str, cfg: ConfigBeta) -> dict:
    kl = _get_json(session, f"{base}/api/v3/klines", params={"symbol": symbol, "interval": "5m", "limit": 40}, timeout=4.5)
    if not isinstance(kl, list) or len(kl) < 28:
        return {"dato_5m_ok": False, "motivo": "SIN_5M_VALIDO"}
    # Usamos estrictamente hasta -2 (última vela 5m CERRADA)
    cerradas = kl[:-1]
    opens = [a_float(k[1], 0.0) for k in cerradas]
    highs = [a_float(k[2], 0.0) for k in cerradas]
    lows = [a_float(k[3], 0.0) for k in cerradas]
    closes = [a_float(k[4], 0.0) for k in cerradas]
    vols = [a_float(k[5], 0.0) for k in cerradas]
    takers = [a_float(k[9], 0.0) for k in cerradas]

    if vols[-1] <= 0 or closes[-1] <= 0:
        return {"dato_5m_ok": False, "motivo": "VELA_5M_VACIA"}

    ema7 = _ema_serie(closes, 7)[-1]
    ema25 = _ema_serie(closes, 25)[-1]
    vol_base = sum(vols[-21:-1]) / 20.0 if len(vols) >= 21 else (sum(vols[:-1]) / max(1, len(vols) - 1))
    vol_mult = round(vols[-1] / vol_base, 2) if vol_base > 0 else 0.0
    taker_pct = round((takers[-1] / vols[-1]) * 100.0, 1)
    rango = max(1e-12, highs[-1] - lows[-1])
    mecha_sup = round((highs[-1] - max(opens[-1], closes[-1])) / rango, 2)

    alcista = closes[-1] > opens[-1] and closes[-1] > ema7 and ema7 >= ema25 * 0.998
    flujo_ok = vol_mult >= cfg.min_vol_surge_5m and taker_pct >= cfg.min_taker_buy_5m_pct
    sin_rechazo = mecha_sup < 0.45

    ok = alcista and flujo_ok and sin_rechazo
    motivo = "OK" if ok else (
        "RECHAZO_MECHA" if not sin_rechazo else ("FLUJO_5M_DEBIL" if not flujo_ok else "SIN_QUIEBRE_EMA7")
    )
    return {
        "dato_5m_ok": True,
        "vela_cerrada_ok": ok,
        "vol_5m_mult": vol_mult,
        "taker_buy_pct": taker_pct,
        "mecha_sup_ratio": mecha_sup,
        "cierre_5m": closes[-1],
        "motivo": motivo,
    }


def evaluar_microestructura_vivo(session: requests.Session, base: str, symbol: str, cfg: ConfigBeta) -> dict:
    depth = _get_json(session, f"{base}/api/v3/depth", params={"symbol": symbol, "limit": 20}, timeout=2.5)
    if not isinstance(depth, dict) or not depth.get("bids") or not depth.get("asks"):
        return {"micro_ok": False, "motivo": "SIN_DEPTH"}
    bids = [(a_float(p, 0.0), a_float(q, 0.0)) for p, q in depth["bids"][:20]]
    asks = [(a_float(p, 0.0), a_float(q, 0.0)) for p, q in depth["asks"][:20]]
    best_bid, best_ask = bids[0][0], asks[0][0]
    if best_bid <= 0 or best_ask <= 0:
        return {"micro_ok": False, "motivo": "DEPTH_INVALIDO"}
    spread_pct = round(((best_ask - best_bid) / best_bid) * 100.0, 4)
    bid_ask_ratio = round(sum(p * q for p, q in bids) / max(1e-9, sum(p * q for p, q in asks)), 2)

    trades = _get_json(session, f"{base}/api/v3/aggTrades", params={"symbol": symbol, "limit": 500}, timeout=2.5)
    if not isinstance(trades, list) or not trades:
        return {"micro_ok": False, "motivo": "SIN_AGG_TRADES"}
    ahora_ms = time.time() * 1000.0
    total_usdt = buy_usdt = 0.0
    for tr in trades:
        if ahora_ms - (a_float(tr.get("T"), 0.0) or 0.0) > 60_000.0:
            continue
        monto = (a_float(tr.get("p"), 0.0) or 0.0) * (a_float(tr.get("q"), 0.0) or 0.0)
        total_usdt += monto
        if not tr.get("m", True):
            buy_usdt += monto
    taker_60s = round((buy_usdt / total_usdt) * 100.0, 1) if total_usdt > 0 else 0.0

    if spread_pct > cfg.max_spread_pct:
        return {"micro_ok": False, "spread_pct": spread_pct, "motivo": f"SPREAD_ALTO_{spread_pct:.3f}%"}
    if total_usdt < cfg.min_vol_60s_usdt:
        return {"micro_ok": False, "vol_60s_usdt": round(total_usdt, 2), "motivo": "VOL_60S_BAJO"}
    if taker_60s < cfg.min_taker_60s_pct:
        return {"micro_ok": False, "taker_60s_pct": taker_60s, "motivo": f"TAKER_60S_BAJO_{taker_60s:.1f}%"}
    if bid_ask_ratio < cfg.min_bid_ask_ratio:
        return {"micro_ok": False, "bid_ask_ratio": bid_ask_ratio, "motivo": f"BID_ASK_BAJO_{bid_ask_ratio:.2f}"}

    return {
        "micro_ok": True,
        "spread_pct": spread_pct,
        "taker_60s_pct": taker_60s,
        "bid_ask_ratio": bid_ask_ratio,
        "vol_60s_usdt": round(total_usdt, 2),
        "motivo": "OK",
    }


# ============================================================
# ROL 1 & 2: ASISTENTE + JEFE (Lee SOLO RESPALDO_TRADER_IA.xlsx)
# ============================================================
def _leer_metadata_excel(ws) -> tuple:
    """Extrae id_ciclo y actualizado desde la fila 2 (sin usar os.path.getmtime)."""
    id_ciclo = ""
    actualizado = ""
    for c in range(1, ws.max_column + 1):
        val = str(ws.cell(2, c).value or "").strip()
        if val.lower().startswith("id_ciclo"):
            id_ciclo = str(ws.cell(2, c + 1).value or "").strip()
        elif val.lower().startswith("actualizado"):
            actualizado = str(ws.cell(2, c + 1).value or "").strip()
    return id_ciclo, actualizado


def _leer_tabla_hoja(wb, nombre_hoja: str) -> list:
    if nombre_hoja not in wb.sheetnames:
        return []
    ws = wb[nombre_hoja]
    headers = [str(ws.cell(4, c).value or "").strip() for c in range(1, ws.max_column + 1)]
    if not any(headers):
        return []
    filas = []
    for r in range(5, ws.max_row + 1):
        vals = [ws.cell(r, c).value for c in range(1, len(headers) + 1)]
        if not any(v is not None and str(v).strip() != "" for v in vals):
            continue
        filas.append({headers[i]: vals[i] for i in range(len(headers)) if headers[i]})
    return filas


def ejecutar_jefe_auditor(session: requests.Session, cfg: ConfigBeta) -> dict:
    t0 = time.time()
    ruta = cfg.archivo_excel_respaldo
    if not os.path.isfile(ruta):
        paquete = {
            "version": VERSION_BOT,
            "id_ciclo": f"ERR-{ahora_art().strftime('%Y%m%d-%H%M%S')}",
            "actualizado_art": ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"),
            "autorizado_global": False,
            "motivo_bloqueo": f"NO_EXISTE_{os.path.basename(ruta)}",
            "ordenes": [],
        }
        escribir_json_atomico(cfg.archivo_orden_jefe, paquete)
        return paquete

    wb = load_workbook(ruta, data_only=True)
    try:
        ws_ref = wb["5_RELEVOS_URGENCIA"] if "5_RELEVOS_URGENCIA" in wb.sheetnames else wb[wb.sheetnames[0]]
        id_ciclo, actualizado_xl = _leer_metadata_excel(ws_ref)
        rojas_comp = _leer_tabla_hoja(wb, "2_COMPRIMIDAS_ROJA")
        relevos = _leer_tabla_hoja(wb, "5_RELEVOS_URGENCIA")
    finally:
        wb.close()

    if not id_ciclo:
        paquete = {
            "version": VERSION_BOT,
            "id_ciclo": "",
            "actualizado_art": ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"),
            "autorizado_global": False,
            "motivo_bloqueo": "EXCEL_SIN_ID_CICLO",
            "ordenes": [],
        }
        escribir_json_atomico(cfg.archivo_orden_jefe, paquete)
        return paquete

    rojas_set = {normalizar_ticker(r.get("Moneda")) for r in rojas_comp if normalizar_ticker(r.get("Moneda"))}
    candidatas = []
    for row in relevos:
        tk = normalizar_ticker(row.get("Moneda"))
        if not tk or tk == "BTC":
            continue
        candidatas.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "rank": int(a_float(row.get("Rank") or row.get("Prioridad_Rank"), 99) or 99),
            "prioridad_pct": a_float(row.get("Prioridad_Pct"), None),
            "urgencia_pct": a_float(row.get("Urgencia_Pct"), None),
            "stop_excel": a_float(row.get("Stop_Loss_E4") or row.get("Stop_Loss"), None),
            "tp1_excel": a_float(row.get("TP1_E4") or row.get("TP1_15_5"), None),
            "en_rojas_comp": tk in rojas_set,
            "estado_jefe_xl": str(row.get("Estado_Jefe") or "").strip().upper(),
        })

    # Consultar precios reales en batch
    mapa, base_activa = obtener_precios_batch(session, [c["ticker"] for c in candidatas])
    if not mapa:
        paquete = {
            "version": VERSION_BOT,
            "id_ciclo": id_ciclo,
            "actualizado_art": ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"),
            "autorizado_global": False,
            "motivo_bloqueo": "SIN_BINANCE_LIVE",
            "ordenes": [],
        }
        escribir_json_atomico(cfg.archivo_orden_jefe, paquete)
        return paquete

    btc = evaluar_btc_vivo(session, base_activa, mapa, cfg)
    ordenes = []
    for c in candidatas[:12]:
        tk, sym = c["ticker"], c["symbol"]
        px = (mapa.get(tk) or {}).get("precio")
        vetos = []
        if not px or px <= 0:
            vetos.append("SIN_PRECIO_VIVO")
        if btc["btc_shock"]:
            vetos.append(btc["motivo"])
        if c["estado_jefe_xl"].startswith("VETO"):
            vetos.append(c["estado_jefe_xl"])

        # Calcular Stop/TP coherente y R:R >= 2.0
        sl_min = px * (1.0 - cfg.stop_min_estructural_pct / 100.0) if px else None
        sl = min(c["stop_excel"], sl_min) if (c["stop_excel"] and sl_min) else sl_min
        tp1 = c["tp1_excel"] if (c["tp1_excel"] and px and c["tp1_excel"] > px) else (px * 1.155 if px else None)
        rr = round((tp1 - px) / (px - sl), 2) if (px and sl and tp1 and px > sl) else 0.0
        if rr < cfg.min_rr_tp1:
            vetos.append(f"RR_BAJO_{rr:.2f}")

        info_5m = evaluar_vela_5m_cerrada(session, base_activa, sym, cfg) if not vetos else {}
        if not vetos and (not info_5m.get("dato_5m_ok") or not info_5m.get("vela_cerrada_ok")):
            vetos.append(info_5m.get("motivo", "SIN_5M_VALIDO"))

        micro = evaluar_microestructura_vivo(session, base_activa, sym, cfg) if not vetos else {}
        if not vetos and not micro.get("micro_ok"):
            vetos.append(micro.get("motivo", "MICRO_RECHAZADA"))

        autorizado = len(vetos) == 0
        ordenes.append({
            "ticker": tk,
            "symbol": sym,
            "rank": c["rank"],
            "precio_vivo": px,
            "stop_loss": round(sl, 8) if sl else None,
            "tp1": round(tp1, 8) if tp1 else None,
            "rr_tp1": rr,
            "cebo_1": round(px * 0.995, 8) if px else None,
            "cebo_2": round(px * 0.985, 8) if px else None,
            "autorizado": autorizado,
            "motivo_veto": "" if autorizado else " | ".join(vetos),
            "metricas_5m": info_5m,
            "micro": micro,
        })

    firma = hashlib.sha256(
        json.dumps([{"t": o["ticker"], "a": o["autorizado"], "c": id_ciclo} for o in ordenes], sort_keys=True).encode("utf-8")
    ).hexdigest()[:16]

    paquete = {
        "version": VERSION_BOT,
        "id_ciclo": id_ciclo,
        "excel_actualizado": actualizado_xl,
        "actualizado_art": ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"),
        "feed_hash": firma,
        "latencia_jefe_ms": int((time.time() - t0) * 1000),
        "btc": btc,
        "autorizado_global": btc["btc_live_ok"] and not btc["btc_shock"],
        "motivo_bloqueo": "" if (btc["btc_live_ok"] and not btc["btc_shock"]) else btc["motivo"],
        "ordenes": ordenes,
    }
    escribir_json_atomico(cfg.archivo_orden_jefe, paquete)
    return paquete


# ============================================================
# ROL 3: TRADER IA (Solo lee orden_paquete_trader.json + ledger)
# ============================================================
def _kill_switch_activo(cfg: ConfigBeta) -> bool:
    return cfg.trader_pausado or os.path.isfile(cfg.archivo_killswitch)


def _en_cooldown_o_veto(state: dict, tk: str, cfg: ConfigBeta, ahora_ts: float) -> tuple:
    info = (state.get("historial_monedas") or {}).get(tk) or {}
    if int(info.get("cortes_contra", 0)) >= cfg.max_cortes_veto:
        return True, "VETADA_POR_SL"
    ult_sl = float(info.get("ultimo_sl_epoch", 0.0))
    if ult_sl > 0 and (ahora_ts - ult_sl) < cfg.cooldown_sl_min * 60.0:
        return True, "COOLDOWN_SL"
    return False, ""


def ejecutar_trader_ia(paquete: dict, cfg: ConfigBeta) -> dict:
    ahora_ts = time.time()
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    state = cargar_json(cfg.archivo_state_trader, {
        "modo": cfg.modo_operacion,
        "posiciones_abiertas": {},
        "ejecuciones_id_ciclo": [],
        "historial_monedas": {},
        "stats": {"ganadoras": 0, "perdedoras": 0, "empates_neutros": 0, "pnl_usd": 0.0},
    })

    if _kill_switch_activo(cfg):
        append_jsonl(cfg.archivo_log_jsonl, {
            "ts": ts_art, "id_ciclo": paquete.get("id_ciclo"), "modo": cfg.modo_operacion,
            "evento": "KILL_SWITCH_ACTIVO", "detalle": "Nuevas entradas congeladas",
        })
        return {"accion": "PAUSADO_KILLSWITCH", "state": state}

    id_ciclo = str(paquete.get("id_ciclo") or "")
    pos = state.setdefault("posiciones_abiertas", {})
    precios_map = {o["ticker"]: o.get("precio_vivo") for o in paquete.get("ordenes", []) if o.get("precio_vivo")}
    acciones = []

    # 1. Gestión de posiciones abiertas (SL estructural / TP1)
    for tk in list(pos.keys()):
        p_info = pos[tk]
        px = precios_map.get(tk)
        if not px or px <= 0:
            continue
        p_ent = float(p_info["precio_entrada"])
        sl = float(p_info["stop_loss"])
        tp1 = float(p_info["tp1"])
        asig = float(p_info["asignacion_usd"])
        rend_neto = (((px - p_ent) / p_ent) * 100.0) - cfg.comision_ida_vuelta_pct
        pnl_usd = round(asig * (rend_neto / 100.0), 2)

        cierre_tipo = ""
        if px <= sl:
            cierre_tipo = "STOP_LOSS_ESTRUCTURAL"
        elif px >= tp1:
            cierre_tipo = "TP1_ALCANZADO"

        if cierre_tipo:
            del pos[tk]
            st = state.setdefault("stats", {"ganadoras": 0, "perdedoras": 0, "empates_neutros": 0, "pnl_usd": 0.0})
            st["pnl_usd"] = round(float(st.get("pnl_usd", 0.0)) + pnl_usd, 2)
            # Regla corregida: PnL == 0 es EMPATE_NEUTRO (NO veta ni suma cortes_contra)
            if pnl_usd > 0:
                st["ganadoras"] = int(st.get("ganadoras", 0)) + 1
                resultado = "GANADORA"
            elif pnl_usd < 0:
                st["perdedoras"] = int(st.get("perdedoras", 0)) + 1
                resultado = "PERDEDORA"
                hm = state.setdefault("historial_monedas", {}).setdefault(tk, {"cortes_contra": 0})
                hm["cortes_contra"] = int(hm.get("cortes_contra", 0)) + 1
                hm["ultimo_sl_epoch"] = ahora_ts
            else:
                st["empates_neutros"] = int(st.get("empates_neutros", 0)) + 1
                resultado = "EMPATE_NEUTRO"

            ev = {
                "ts": ts_art, "id_ciclo": id_ciclo, "modo": cfg.modo_operacion,
                "ticker": tk, "evento": cierre_tipo, "resultado": resultado, "pnl_usd": pnl_usd,
            }
            append_jsonl(cfg.archivo_log_jsonl, ev)
            acciones.append(f"CIERRE {tk} ({cierre_tipo}: ${pnl_usd:+.2f})")

    # 2. Nuevas entradas idempotentes (solo si el Jefe autorizó global y por moneda)
    if paquete.get("autorizado_global") and id_ciclo:
        ej_keys = set(state.setdefault("ejecuciones_id_ciclo", []))
        for o in paquete.get("ordenes", []):
            tk = o["ticker"]
            if len(pos) >= cfg.max_posiciones_abiertas:
                break
            if not o.get("autorizado"):
                append_jsonl(cfg.archivo_log_jsonl, {
                    "ts": ts_art, "id_ciclo": id_ciclo, "modo": cfg.modo_operacion,
                    "ticker": tk, "evento": "VETO", "motivo_veto": o.get("motivo_veto", ""),
                })
                continue
            idem_key = f"{id_ciclo}|{tk}|TRAMO1"
            if idem_key in ej_keys or tk in pos:
                continue
            bloq, mot = _en_cooldown_o_veto(state, tk, cfg, ahora_ts)
            if bloq:
                append_jsonl(cfg.archivo_log_jsonl, {
                    "ts": ts_art, "id_ciclo": id_ciclo, "modo": cfg.modo_operacion,
                    "ticker": tk, "evento": "VETO", "motivo_veto": mot,
                })
                continue

            asig = cfg.asignacion_por_slot_usd
            pos[tk] = {
                "id_ciclo": id_ciclo,
                "symbol": o["symbol"],
                "modo": cfg.modo_operacion,
                "precio_entrada": o["precio_vivo"],
                "stop_loss": o["stop_loss"],
                "tp1": o["tp1"],
                "asignacion_usd": asig,
                "abierta_art": ts_art,
            }
            state["ejecuciones_id_ciclo"].append(idem_key)
            ej_keys.add(idem_key)
            append_jsonl(cfg.archivo_log_jsonl, {
                "ts": ts_art, "id_ciclo": id_ciclo, "modo": cfg.modo_operacion,
                "ticker": tk, "evento": "ENTRADA_SPOT", "precio": o["precio_vivo"],
                "stop_loss": o["stop_loss"], "tp1": o["tp1"], "rr_tp1": o["rr_tp1"],
            })
            acciones.append(f"ENTRADA [{cfg.modo_operacion}] {tk} @ {o['precio_vivo']}")

        # Limitar tamaño del historial de idempotencia
        state["ejecuciones_id_ciclo"] = state["ejecuciones_id_ciclo"][-500:]

    escribir_json_atomico(cfg.archivo_state_trader, state)
    return {"accion": " | ".join(acciones) if acciones else "SIN_OPERACIONES", "state": state}


# ============================================================
# TELEGRAM EXCLUSIVO TOPIC 201126 (Respaldo trader ia beta)
# ============================================================
def enviar_telegram(
    session: requests.Session,
    cfg: ConfigBeta,
    texto_html: str,
    ruta_excel: str = "",
) -> bool:
    if not cfg.telegram_bot_token or not cfg.telegram_chat_id:
        print("[TG] Omitido: falta TELEGRAM_BOT_TOKEN o TELEGRAM_CHAT_ID", flush=True)
        return False

    ok_msg = False
    payload = {
        "chat_id": cfg.telegram_chat_id,
        "message_thread_id": cfg.telegram_topic_id,
        "text": texto_html[:4000],
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    try:
        r = session.post(f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendMessage", json=payload, timeout=12)
        ok_msg = r.status_code == 200
        if not ok_msg:
            print(f"[TG] sendMessage status={r.status_code} topic={cfg.telegram_topic_id} resp={r.text[:250]}", flush=True)
    except Exception as exc:
        print(f"[TG] Error sendMessage: {exc}", flush=True)

    if cfg.enviar_excel_telegram and ruta_excel and os.path.isfile(ruta_excel):
        try:
            data = {
                "chat_id": cfg.telegram_chat_id,
                "message_thread_id": str(cfg.telegram_topic_id),
            }
            with open(ruta_excel, "rb") as fh:
                r_doc = session.post(
                    f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendDocument",
                    data=data,
                    files={"document": (os.path.basename(ruta_excel), fh)},
                    timeout=25,
                )
            if r_doc.status_code != 200:
                print(f"[TG] sendDocument status={r_doc.status_code} topic={cfg.telegram_topic_id} resp={r_doc.text[:250]}", flush=True)
            return ok_msg or (r_doc.status_code == 200)
        except Exception as exc:
            print(f"[TG] Error sendDocument: {exc}", flush=True)

    return ok_msg


def construir_mensaje_html(paquete: dict, res_trader: dict, cfg: ConfigBeta) -> str:
    btc = paquete.get("btc") or {}
    st = (res_trader.get("state") or {}).get("stats") or {}
    abiertas = list(((res_trader.get("state") or {}).get("posiciones_abiertas") or {}).keys())
    autorizadas = [o["ticker"] for o in (paquete.get("ordenes") or []) if o.get("autorizado")]
    lineas = [
        f"🤖 <b>TRADER IA BETA {html.escape(VERSION_BOT)}</b> [{html.escape(cfg.modo_operacion)}]",
        f"Ciclo Excel: <code>{html.escape(str(paquete.get('id_ciclo') or 'SIN_ID'))}</code>",
        f"BTC 5m cerrado: <b>{btc.get('btc_var_5m')}%</b> | Shock: <b>{btc.get('btc_shock')}</b>",
        f"Jefe global: <b>{'AUTORIZADO' if paquete.get('autorizado_global') else 'BLOQUEADO'}</b> {html.escape(str(paquete.get('motivo_bloqueo') or ''))}",
        f"Señales autorizadas ({len(autorizadas)}): <code>{html.escape(', '.join(autorizadas) or 'Ninguna')}</code>",
        f"Posiciones abiertas ({len(abiertas)}/{cfg.max_posiciones_abiertas}): <code>{html.escape(', '.join(abiertas) or 'Ninguna')}</code>",
        f"Stats: G={st.get('ganadoras', 0)} | P={st.get('perdedoras', 0)} | Emp={st.get('empates_neutros', 0)} | PnL=${st.get('pnl_usd', 0.0):+.2f}",
        f"Acción: {html.escape(str(res_trader.get('accion')))}",
    ]
    return "\n".join(lineas)


def main():
    parser = argparse.ArgumentParser(description=f"TRADER IA BETA ({VERSION_BOT})")
    parser.add_argument("--once", action="store_true", help="Ejecutar un único ciclo y salir")
    parser.add_argument("--max-ciclos", type=int, default=None)
    parser.add_argument("--topic-id", "--thread-id", dest="topic_id", type=int, default=None)
    parser.add_argument("--chat-id", type=str, default=None)
    parser.add_argument("--modo", type=str, choices=["SHADOW", "LIVE"], default=None)
    parser.add_argument("--no-telegram", action="store_true")
    args = parser.parse_args()

    cfg = ConfigBeta()
    if args.topic_id is not None:
        cfg.telegram_topic_id = args.topic_id
    if args.chat_id:
        cfg.telegram_chat_id = args.chat_id.strip()
    if args.modo:
        cfg.modo_operacion = args.modo

    es_ci = os.getenv("GITHUB_ACTIONS", "").lower() == "true"
    max_ciclos = 1 if args.once else (args.max_ciclos if args.max_ciclos is not None else int(os.getenv("MAX_CICLOS") or ("1" if es_ci else "0")))

    session = crear_sesion_resiliente(f"TraderIABeta/{VERSION_BOT}")
    ciclo = 0
    try:
        while True:
            ciclo += 1
            paquete = ejecutar_jefe_auditor(session, cfg)
            res_trader = ejecutar_trader_ia(paquete, cfg)
            print(
                f"[{paquete.get('actualizado_art')}] Ciclo={ciclo} ID={paquete.get('id_ciclo')} "
                f"Topic={cfg.telegram_topic_id} Accion={res_trader.get('accion')}",
                flush=True,
            )
            if not args.no_telegram and (ciclo == 1 or cfg.enviar_telegram_cada_ciclo or res_trader.get("accion") != "SIN_OPERACIONES"):
                enviar_telegram(
                    session,
                    cfg,
                    construir_mensaje_html(paquete, res_trader, cfg),
                    ruta_excel=cfg.archivo_excel_respaldo,
                )
            if max_ciclos > 0 and ciclo >= max_ciclos:
                break
            time.sleep(cfg.intervalo_loop_seg)
    finally:
        session.close()


if __name__ == "__main__":
    main()
