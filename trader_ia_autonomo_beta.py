#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTÓNOMO • V7.6.2-BLINDADO
Mejoras aplicadas:
- Fix en a_float() para separadores de miles US/EU (evita "1,250.50" -> 1.25).
- Bloqueo de reentrada inmediata tras cerrar una operación en el mismo ciclo + enfriamiento configurable tras ganancia.
- Fix en evaluar_microestructura_vivo(): rechaza si no hubo trades reales en los últimos 60s.
- Ajuste opcional de tamaño por riesgo cuando entra por piso_15m (-3.5% vs -0.45%).
- Consulta optimizada por lotes (symbols=[...]) en Binance ticker/24hr para bajar peso de API.
- Registro completo de perfil_ganadoras, deuda_recuperacion_trader y bitacora_perdidas_y_acciones.
- Soporte CLI con argparse (--once, --topic-id, --thread-id, --chat-id, --max-ciclos, --no-telegram).
"""

import argparse
import glob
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
VERSION_BOT = "V7.6.2-BLINDADO"
DEFAULT_TELEGRAM_CHAT_ID = "-1003937091631"
DEFAULT_TELEGRAM_TOPIC_ID = 18574

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "BUSD",
    "USD1", "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "PAXG", "XAUT", "GUSD", "SUSD", "FRAX_OLD",
}

EXCL_SYNTHETIC_B = {
    "WBTC", "WBETH", "BETH", "WETH", "USTC", "SOXLB", "SOXSB", "SQQQB", "TQQQB", "AXTIB", "BABAB",
    "BMNRB", "BNCB", "BOTB", "BRKBB", "CBRSB", "COHRB", "COINB", "CRCLB", "CRDOB", "CRWDB", "CRWVB",
    "CYPHB", "DELLB", "DJTB", "DRAMB", "FLNCB", "FRHCB", "FWDIB", "GLWB", "HOODB", "HPEB", "IBMB",
    "INTCB", "INTWB", "IRENB", "KORUB", "LITEB", "LLYB", "MINIMAXB", "MRNAB", "MRVLB", "MSTRB", "MUB",
    "MUUB", "MVLLB", "NBISB", "NVDAB", "POPMARTB", "SKDDB", "SKHYB", "SNDKB", "SNXXB", "AVGOB", "BEB",
    "QQQB", "TSLAB", "TSMB", "EWYB", "ANTB", "AAPLB", "AMZNB", "GOOGLB", "METAB", "MSFTB",
    "USDEB", "AAOIB", "ASTSB",
}

BINANCE_BASE_URLS = [
    "https://data-api.binance.vision",
    "https://api-gcp.binance.com",
    "https://api1.binance.com",
    "https://api2.binance.com",
    "https://api.binance.com",
]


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


def fecha_art_str(dt: datetime = None) -> str:
    return (dt or ahora_art()).strftime("%Y-%m-%d")


def semana_iso_art(dt: datetime = None) -> str:
    d = dt or ahora_art()
    iso_y, iso_w, _ = d.isocalendar()
    return f"{iso_y}-W{iso_w:02d}"


def es_horario_madrugada_art(dt: datetime = None) -> bool:
    d = dt or ahora_art()
    return 0 <= d.hour < 7


def a_float(val, default: float = 0.0) -> float:
    """Convierte números o strings con separadores de miles US/EU a float sin perder decimales."""
    if val is None or isinstance(val, bool):
        return float(default)
    if isinstance(val, (int, float)):
        f = float(val)
        return f if math.isfinite(f) else float(default)

    s = str(val).replace("%", "").replace("+", "").replace("$", "").strip()
    m = re.search(r"-?\d[\d.,]*", s)
    if not m:
        return float(default)
    num_s = m.group(0)

    if "," in num_s and "." in num_s:
        # El último separador indica decimal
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
        return f if math.isfinite(f) else float(default)
    except Exception:
        return float(default)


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


def fmt_precio(p: float) -> str:
    v = a_float(p, 0.0)
    if v <= 0:
        return "$0.00"
    if v >= 100:
        return f"${v:,.2f}"
    if v >= 1:
        return f"${v:,.4f}"
    if v >= 0.01:
        return f"${v:.5f}"
    return f"${v:.8f}".rstrip("0").rstrip(".")


def normalizar_ticker(raw) -> str:
    if not raw:
        return ""
    s = str(raw).strip().upper().replace("/USDT", "").replace("-USDT", "")
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    if not s or s in EXCL_BASE or s in EXCL_SYNTHETIC_B or s.isdigit() or not re.match(r"^[A-Z0-9]+$", s):
        return ""
    return s


def _parsear_topic_id(raw: str, default: int = DEFAULT_TELEGRAM_TOPIC_ID) -> int:
    s = str(raw or "").strip()
    if not s:
        return default
    m = re.search(r"(\d+)$", s)
    if not m:
        return default
    try:
        val = int(m.group(1))
        return val if val > 0 else default
    except ValueError:
        return default


def buscar_archivo_mas_reciente(patron_o_nombre: str) -> str:
    if not patron_o_nombre:
        return ""
    if os.path.isfile(patron_o_nombre):
        return os.path.abspath(patron_o_nombre)
    base, ext = os.path.splitext(os.path.basename(patron_o_nombre))
    candidatos = []
    for pat in (patron_o_nombre, f"*/{patron_o_nombre}", f"*/{base}*{ext}" if ext else f"*/{base}*"):
        for p in glob.glob(pat):
            if os.path.isfile(p) and not os.path.basename(p).startswith("~$") and ".tmp" not in os.path.basename(p):
                candidatos.append(os.path.abspath(p))
    if not candidatos:
        return ""
    candidatos.sort(key=lambda p: (-os.path.getmtime(p), len(p)))
    return candidatos[0]


@dataclass
class ConfiguracionCarrilRapido:
    pase_jefe_fuentes: list = field(default_factory=lambda: [
        p.strip() for p in (
            os.getenv("PASE_JEFE_FUENTES")
            or "pase_trader_ia.json,estado_matriz_central.json,MATRIZ_CENTRAL_MAESTRA.xlsx,AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v13_MATRIZ_CENTRAL.xlsx,AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v12_TESOROS_CICLO.xlsx"
        ).split(",") if p.strip()
    ])

    archivo_salida_trader: str = field(default_factory=lambda: (os.getenv("ARCHIVO_SALIDA_TRADER") or "estado_trader_ia_autonomo.json").strip())
    archivo_reporte_txt: str = field(default_factory=lambda: (os.getenv("ARCHIVO_REPORTE_TXT") or "reporte_trader_ia_autonomo.txt").strip())
    archivo_excel_registro: str = field(default_factory=lambda: (os.getenv("ARCHIVO_EXCEL_REGISTRO") or "registro_trader_ia_autonomo.xlsx").strip())
    archivo_excel_base: str = field(default_factory=lambda: (os.getenv("ARCHIVO_EXCEL_BASE") or "REGISTRO_TRADER_IA_MAESTRO-v4.xlsx").strip())

    activar_filtro_microestructura: bool = field(default_factory=lambda: a_bool(os.getenv("ACTIVAR_FILTRO_MICROESTRUCTURA"), True))
    max_spread_pct: float = field(default_factory=lambda: float(os.getenv("MAX_SPREAD_PCT") or 0.15))
    min_taker_60s_pct: float = field(default_factory=lambda: float(os.getenv("MIN_TAKER_60S_PCT") or 60.0))
    min_bid_ask_ratio: float = field(default_factory=lambda: float(os.getenv("MIN_BID_ASK_RATIO") or 1.25))
    min_vol_60s_usdt: float = field(default_factory=lambda: float(os.getenv("MIN_VOL_60S_USDT") or 250.0))

    min_vol_usdt_24h: float = field(default_factory=lambda: float(os.getenv("MIN_VOL_USDT_24H") or 1_200_000.0))
    max_antiguedad_pase_min: float = field(default_factory=lambda: float(os.getenv("MAX_ANTIGUEDAD_PASE_MIN") or 90.0))

    activar_piso_silencioso_15m: bool = field(default_factory=lambda: a_bool(os.getenv("ACTIVAR_PISO_SILENCIOSO_15M"), True))
    max_rango_vela_15m_pct: float = field(default_factory=lambda: float(os.getenv("MAX_RANGO_VELA_15M_PCT") or 1.10))
    max_spread_ma_15m_pct: float = field(default_factory=lambda: float(os.getenv("MAX_SPREAD_MA_15M_PCT") or 2.50))
    escalar_riesgo_piso_15m: bool = field(default_factory=lambda: a_bool(os.getenv("ESCALAR_RIESGO_PISO_15M"), True))

    min_vol_surge_5m: float = field(default_factory=lambda: float(os.getenv("MIN_VOL_SURGE_5M") or 1.60))
    min_taker_buy_5m_pct: float = field(default_factory=lambda: float(os.getenv("MIN_TAKER_BUY_5M_PCT") or 56.0))
    min_vol_salto_verde_rojo_5m: float = field(default_factory=lambda: float(os.getenv("MIN_VOL_SALTO_VERDE_ROJO_5M") or 1.75))
    min_taker_salto_verde_rojo_pct: float = field(default_factory=lambda: float(os.getenv("MIN_TAKER_SALTO_VERDE_ROJO_PCT") or 56.0))
    min_vol_madrugada_5m: float = field(default_factory=lambda: float(os.getenv("MIN_VOL_MADRUGADA_5M") or 2.00))
    min_vol_ignicion_pool_verde: float = field(default_factory=lambda: float(os.getenv("MIN_VOL_IGNICION_POOL_VERDE") or 1.50))
    min_taker_ignicion_pool_verde: float = field(default_factory=lambda: float(os.getenv("MIN_TAKER_IGNICION_POOL_VERDE") or 50.0))
    min_potencial_pool_verde: float = field(default_factory=lambda: float(os.getenv("MIN_POTENCIAL_POOL_VERDE") or 60.0))

    rsi_min_ignicion_5m: float = field(default_factory=lambda: float(os.getenv("RSI_MIN_IGNICION_5M") or 45.0))
    rsi_max_ignicion_5m: float = field(default_factory=lambda: float(os.getenv("RSI_MAX_IGNICION_5M") or 70.0))
    max_extension_desde_base_5m_pct: float = field(default_factory=lambda: float(os.getenv("MAX_EXTENSION_DESDE_BASE_5M_PCT") or 2.20))
    max_mecha_superior_ratio: float = field(default_factory=lambda: float(os.getenv("MAX_MECHA_SUPERIOR_RATIO") or 0.45))
    techo_cambio_24h_entrada_pct: float = field(default_factory=lambda: float(os.getenv("TECHO_CAMBIO_24H_ENTRADA_PCT") or 25.0))
    max_bb_1h_compresion_pct: float = field(default_factory=lambda: float(os.getenv("MAX_BB_1H_COMPRESION_PCT") or 6.5))
    vigencia_relevo_horas: float = field(default_factory=lambda: float(os.getenv("VIGENCIA_RELEVO_HORAS") or 6.0))

    comision_ida_vuelta_pct: float = field(default_factory=lambda: float(os.getenv("COMISION_IDA_VUELTA_PCT") or 0.20))
    colchon_slippage_tol_cero_pct: float = field(default_factory=lambda: float(os.getenv("COLCHON_SLIPPAGE_TOL_CERO_PCT") or 0.25))
    stop_perdida_max_pct: float = field(default_factory=lambda: min(0.80, max(0.25, float(os.getenv("STOP_PERDIDA_MAX_PCT") or 0.45))))
    stop_estructural_piso_pct: float = field(default_factory=lambda: min(8.0, max(1.5, float(os.getenv("STOP_ESTRUCTURAL_PISO_PCT") or 3.5))))
    activacion_tolerancia_cero_pct: float = field(default_factory=lambda: float(os.getenv("ACTIVACION_TOLERANCIA_CERO_PCT") or 1.15))
    blindaje_piso_real_neto_pct: float = field(default_factory=lambda: float(os.getenv("BLINDAJE_PISO_REAL_NETO_PCT") or 0.05))
    retroceso_pico_tramo2_pct: float = field(default_factory=lambda: float(os.getenv("RETROCESO_PICO_TRAMO2_PCT") or 0.45))
    activar_toma_parcial_50_50: bool = field(default_factory=lambda: a_bool(os.getenv("ACTIVAR_TOMA_PARCIAL_50_50"), True))
    retroceso_pico_tramo2_remanente_pct: float = field(default_factory=lambda: float(os.getenv("RETROCESO_PICO_TRAMO2_REMANENTE_PCT") or 2.50))
    umbral_expansion_tramo3_pct: float = field(default_factory=lambda: float(os.getenv("UMBRAL_EXPANSION_TRAMO3_PCT") or 2.50))
    retroceso_pico_tramo3_pct: float = field(default_factory=lambda: float(os.getenv("RETROCESO_PICO_TRAMO3_PCT") or 1.10))
    umbral_expansion_tramo4_pct: float = field(default_factory=lambda: float(os.getenv("UMBRAL_EXPANSION_TRAMO4_PCT") or 8.00))
    retroceso_pico_tramo4_pct: float = field(default_factory=lambda: float(os.getenv("RETROCESO_PICO_TRAMO4_PCT") or 1.80))

    escudo_btc_caida_5m_pct: float = field(default_factory=lambda: float(os.getenv("ESCUDO_BTC_CAIDA_5M_PCT") or -0.80))
    escudo_btc_caida_24h_pct: float = field(default_factory=lambda: float(os.getenv("ESCUDO_BTC_CAIDA_24H_PCT") or -4.50))
    max_cortes_veto_moneda: int = field(default_factory=lambda: int(float(os.getenv("MAX_CORTES_VETO_MONEDA") or 2)))
    enfriamiento_corte_min: float = field(default_factory=lambda: float(os.getenv("ENFRIAMIENTO_CORTE_MIN") or 240.0))
    enfriamiento_reintento_prioritaria_min: float = field(default_factory=lambda: float(os.getenv("ENFRIAMIENTO_REINTENTO_PRIORITARIA_MIN") or 30.0))
    enfriamiento_ganancia_min: float = field(default_factory=lambda: float(os.getenv("ENFRIAMIENTO_GANANCIA_MIN") or 15.0))

    capital_rapido_usd: float = field(default_factory=lambda: float(os.getenv("CAPITAL_RAPIDO_USD") or 1800.0))
    traders_rapidos: int = 3
    relevos_por_trader: int = 3
    meta_semanal_usd: float = field(default_factory=lambda: float(os.getenv("META_SEMANAL_USD") or 600.0))
    poll_vivo_segundos: float = field(default_factory=lambda: max(1.0, float(os.getenv("POLL_VIVO_SEGUNDOS") or 1.5)))
    intervalo_radar_5m_seg: float = field(default_factory=lambda: max(10.0, float(os.getenv("INTERVALO_RADAR_5M_SEG") or 20.0)))
    intervalo_excel_seg: float = field(default_factory=lambda: max(15.0, float(os.getenv("INTERVALO_EXCEL_SEG") or 45.0)))
    reset_historial_rojo: bool = field(default_factory=lambda: a_bool(os.getenv("RESET_HISTORIAL_ROJO"), False))
    auto_reset_semanal: bool = field(default_factory=lambda: a_bool(os.getenv("AUTO_RESET_SEMANAL"), True))

    telegram_bot_token: str = field(default_factory=lambda: (os.getenv("TELEGRAM_BOT_TOKEN") or "").strip())
    telegram_chat_id: str = field(default_factory=lambda: (os.getenv("TELEGRAM_CHAT_ID") or DEFAULT_TELEGRAM_CHAT_ID).strip())
    telegram_topic_id: int = field(default_factory=lambda: _parsear_topic_id(os.getenv("TELEGRAM_TOPIC_ID") or os.getenv("TELEGRAM_THREAD_ID") or "", DEFAULT_TELEGRAM_TOPIC_ID))
    enviar_telegram_cada_ciclo: bool = field(default_factory=lambda: a_bool(os.getenv("ENVIAR_TELEGRAM_CADA_CICLO"), False))
    enviar_excel_telegram: bool = field(default_factory=lambda: a_bool(os.getenv("ENVIAR_EXCEL_TELEGRAM"), True))

    @property
    def asignacion_base_trader_usd(self) -> float:
        return round(self.capital_rapido_usd / max(1, self.traders_rapidos), 2)

    @property
    def meta_diaria_usd(self) -> float:
        return round(self.meta_semanal_usd / 7.0, 2)


def _request_json_con_reintento(session: requests.Session, url: str, params: dict = None, timeout: float = 4.0):
    for intento, espera in enumerate((0.15, 0.45)):
        try:
            r = session.get(url, params=params, timeout=timeout)
            if r.status_code == 200:
                data = r.json()
                if data is not None:
                    return data
        except Exception:
            pass
        if intento < 1:
            time.sleep(espera)
    return None


def evaluar_microestructura_vivo(session: requests.Session, symbol: str, cfg: ConfiguracionCarrilRapido) -> dict:
    if not cfg.activar_filtro_microestructura:
        return {"micro_ok": True, "spread_pct": 0.0, "taker_60s_pct": 0.0, "bid_ask_ratio": 0.0, "vol_60s_usdt": 0.0, "detalle": "Filtro desactivado"}
    if session is None or not symbol:
        return {"micro_ok": True, "spread_pct": 0.0, "taker_60s_pct": 0.0, "bid_ask_ratio": 0.0, "vol_60s_usdt": 0.0, "detalle": "Sin sesión"}

    depth = None
    for base in BINANCE_BASE_URLS:
        depth = _request_json_con_reintento(session, f"{base}/api/v3/depth", params={"symbol": symbol, "limit": 20}, timeout=2.5)
        if isinstance(depth, dict) and depth.get("bids") and depth.get("asks"):
            break
    if not depth:
        return {"micro_ok": False, "spread_pct": 99.0, "taker_60s_pct": 0.0, "bid_ask_ratio": 0.0, "vol_60s_usdt": 0.0, "detalle": "RECHAZO [SIN_DEPTH]"}

    bids = [(a_float(p), a_float(q)) for p, q in depth["bids"][:20]]
    asks = [(a_float(p), a_float(q)) for p, q in depth["asks"][:20]]
    best_bid = bids[0][0] if bids else 0.0
    best_ask = asks[0][0] if asks else 0.0
    spread_pct = round(((best_ask - best_bid) / best_bid) * 100.0, 4) if (best_bid > 0 and best_ask > 0) else 99.0
    bid_usdt = sum(p * q for p, q in bids)
    ask_usdt = sum(p * q for p, q in asks)
    bid_ask_ratio = round(bid_usdt / ask_usdt, 2) if ask_usdt > 0 else 0.0

    trades = None
    for base in BINANCE_BASE_URLS:
        trades = _request_json_con_reintento(session, f"{base}/api/v3/aggTrades", params={"symbol": symbol, "limit": 500}, timeout=2.5)
        if isinstance(trades, list) and trades:
            break

    taker_buy_usdt = total_usdt = 0.0
    if trades:
        ahora_ms = time.time() * 1000.0
        for tr in trades:
            if ahora_ms - a_float(tr.get("T"), 0.0) > 60_000.0:
                continue
            monto = a_float(tr.get("p")) * a_float(tr.get("q"))
            total_usdt += monto
            if not tr.get("m", True):
                taker_buy_usdt += monto

    taker_60s_pct = round((taker_buy_usdt / total_usdt) * 100.0, 1) if total_usdt > 0 else 0.0
    motivos = []
    if spread_pct > cfg.max_spread_pct:
        motivos.append(f"Spread {spread_pct:.3f}%>{cfg.max_spread_pct:.2f}%")
    if total_usdt < cfg.min_vol_60s_usdt:
        motivos.append(f"Vol60s ${total_usdt:.0f}<${cfg.min_vol_60s_usdt:.0f}")
    elif taker_60s_pct < cfg.min_taker_60s_pct:
        motivos.append(f"Taker60s {taker_60s_pct:.1f}%<{cfg.min_taker_60s_pct:.0f}%")
    if bid_ask_ratio < cfg.min_bid_ask_ratio:
        motivos.append(f"Bid/Ask {bid_ask_ratio:.2f}<{cfg.min_bid_ask_ratio:.2f}")

    ok = len(motivos) == 0
    return {
        "micro_ok": ok,
        "spread_pct": spread_pct,
        "taker_60s_pct": taker_60s_pct,
        "bid_ask_ratio": bid_ask_ratio,
        "vol_60s_usdt": round(total_usdt, 2),
        "detalle": (
            f"OK [Spread {spread_pct:.3f}% | Vol60s ${total_usdt:.0f} | Taker60s {taker_60s_pct:.1f}% | B/A {bid_ask_ratio:.2f}]"
            if ok
            else f"RECHAZO [{', '.join(motivos)}]"
        ),
    }


def _request_klines_con_fallback(session, bases_ordenadas, symbol, interval="5m", limit=40, timeout=4.5):
    for base in bases_ordenadas:
        data = _request_json_con_reintento(
            session,
            f"{base}/api/v3/klines",
            params={"symbol": symbol, "interval": interval, "limit": limit},
            timeout=timeout,
        )
        if isinstance(data, list) and len(data) >= 2:
            return data, base
    return [], ""


def _ema_serie(valores: list, periodo: int) -> list:
    if not valores:
        return []
    k = 2.0 / (periodo + 1.0)
    emas = [valores[0]]
    for v in valores[1:]:
        emas.append(v * k + emas[-1] * (1.0 - k))
    return emas


def _sma_ultimo(valores: list, periodo: int) -> float:
    return sum(valores[-periodo:]) / float(periodo) if valores and len(valores) >= periodo else 0.0


def _rsi_ultimo(cierres: list, periodo: int = 14) -> float:
    if len(cierres) < periodo + 1:
        return 50.0
    gan = [max(0.0, cierres[i] - cierres[i - 1]) for i in range(1, len(cierres))]
    per = [max(0.0, cierres[i - 1] - cierres[i]) for i in range(1, len(cierres))]
    ag, ap = sum(gan[:periodo]) / periodo, sum(per[:periodo]) / periodo
    for i in range(periodo, len(gan)):
        ag = (ag * (periodo - 1) + gan[i]) / periodo
        ap = (ap * (periodo - 1) + per[i]) / periodo
    return 100.0 if ap == 0 and ag > 0 else (50.0 if ap == 0 else round(100.0 - (100.0 / (1.0 + ag / ap)), 2))


def _evaluar_piso_silencioso_15m(klines_15m: list, cfg: ConfiguracionCarrilRapido) -> dict:
    validas = [k for k in (klines_15m or []) if isinstance(k, (list, tuple)) and len(k) >= 6]
    if len(validas) < 100:
        return {"piso_15m_ok": False, "rango_15m_pct": 99.0, "spread_ma_15m_pct": 99.0, "detalle": "Velas 15m insuficientes"}
    closes = [a_float(k[4]) for k in validas]
    o_prev, h_prev, l_prev = a_float(validas[-2][1]), a_float(validas[-2][2]), a_float(validas[-2][3])
    rango_pct = round(((h_prev - l_prev) / o_prev) * 100.0, 2) if o_prev > 0 else 99.0
    ma7, ma25, ma99 = _sma_ultimo(closes[:-1], 7), _sma_ultimo(closes[:-1], 25), _sma_ultimo(closes[:-1], 99)
    ma_min, ma_max = min(ma7, ma25, ma99), max(ma7, ma25, ma99)
    spread_ma_pct = round(((ma_max - ma_min) / ma_min) * 100.0, 2) if ma_min > 0 else 99.0
    ok = (rango_pct <= cfg.max_rango_vela_15m_pct) and (spread_ma_pct <= cfg.max_spread_ma_15m_pct)
    return {"piso_15m_ok": ok, "rango_15m_pct": rango_pct, "spread_ma_15m_pct": spread_ma_pct, "detalle": f"Piso15m={'OK' if ok else 'NO'}"}


def _construir_contrato_relevo(item: dict, cfg: ConfiguracionCarrilRapido) -> dict:
    fase_orig = str(item.get("fase_origen") or "ROJO").upper()
    es_salto = "VERDE" in fase_orig or "SALTO" in fase_orig
    p_gatillo = a_float(item.get("precio_gatillo") or item.get("precio_ref") or item.get("precio_actual"), 0.0)
    vol_base = max(cfg.min_vol_salto_verde_rojo_5m if es_salto else cfg.min_vol_surge_5m, cfg.min_vol_madrugada_5m if es_horario_madrugada_art() else 0.0)
    vol_min = max(vol_base, a_float(item.get("vol_min_relevo"), 0.0))
    taker_min = max(cfg.min_taker_salto_verde_rojo_pct if es_salto else cfg.min_taker_buy_5m_pct, a_float(item.get("taker_min_relevo"), 0.0))
    condicion = str(item.get("condicion_entrada") or "").strip() or f"PREGATILLO_5M: cierre>EMA7 | Vol>={vol_min:.2f}x | Taker>={taker_min:.0f}%"
    expira_en = str(item.get("expira_en") or "").strip() or (ahora_art() + timedelta(hours=cfg.vigencia_relevo_horas)).strftime("%Y-%m-%d %H:%M ART")
    return {
        "condicion_entrada": condicion,
        "precio_gatillo": round(p_gatillo, 8) if p_gatillo > 0 else 0.0,
        "vol_min_relevo": round(vol_min, 2),
        "taker_min_relevo": round(taker_min, 1),
        "expira_en": expira_en,
    }


def _evaluar_chispa_hibrida_5m(
    klines,
    cfg: ConfiguracionCarrilRapido,
    bb_1h_pct=0.0,
    ind_comp=0.0,
    origen_fase="ROJO",
    vol_min_override=0.0,
    taker_min_override=0.0,
    precio_gatillo=0.0,
) -> dict:
    validas = [k for k in (klines or []) if isinstance(k, (list, tuple)) and len(k) >= 10]
    if len(validas) < 25:
        return {
            "estado_grafico": "ESPERANDO_VELAS", "calor_relevo": 0, "alineacion_txt": "0/4",
            "vol_surge_5m": 1.0, "taker_buy_pct": 50.0, "rsi_5m": 50.0, "extension_base_pct": 0.0,
            "salto_verde_rojo": False, "disparo_quirurgico_ok": False, "velas_ok": False,
            "detalle": "Velas 5m insuficientes.",
        }

    opens = [a_float(k[1]) for k in validas]
    highs = [a_float(k[2]) for k in validas]
    lows = [a_float(k[3]) for k in validas]
    closes = [a_float(k[4]) for k in validas]
    vols = [a_float(k[5]) for k in validas]
    taker_vols = [a_float(k[9]) for k in validas]
    c_act, o_act, h_act, l_act = closes[-1], opens[-1], highs[-1], lows[-1]
    c_prev, o_prev, vol_prev = closes[-2], opens[-2], vols[-2]
    ema7, ema25 = _ema_serie(closes, 7)[-1], _ema_serie(closes, 25)[-1]
    macd_line = [a - b for a, b in zip(_ema_serie(closes, 12), _ema_serie(closes, 26))]
    macd_hist = macd_line[-1] - _ema_serie(macd_line, 9)[-1]
    rsi_5m = _rsi_ultimo(closes, 14)
    vol_base = sum(vols[-21:-1]) / 20.0 if len(vols) >= 21 else (sum(vols[:-1]) / max(1, len(vols) - 1))
    vol_surge = round(vols[-1] / vol_base, 2) if vol_base > 0 else 1.0
    taker_buy_pct = round((taker_vols[-1] / vols[-1]) * 100.0, 1) if vols[-1] > 0 else 50.0
    vol_surge_prev = round(vol_prev / vol_base, 2) if vol_base > 0 else 1.0
    taker_prev_pct = round((taker_vols[-2] / vol_prev) * 100.0, 1) if vol_prev > 0 else 50.0
    min_base_1h = min(lows[-12:]) if len(lows) >= 12 else min(lows)
    extension_pct = round(((c_act - min_base_1h) / min_base_1h) * 100.0, 2) if min_base_1h > 0 else 0.0
    mecha_sup_ratio = (h_act - max(o_act, c_act)) / max(1e-12, h_act - l_act)
    viene_de_verde = "VERDE" in str(origen_fase or "").upper()
    esta_comprimida = (0.0 < bb_1h_pct <= cfg.max_bb_1h_compresion_pct) or (ind_comp >= 70.0)
    vol_req = max(cfg.min_vol_madrugada_5m if es_horario_madrugada_art() else cfg.min_vol_surge_5m, vol_min_override)
    taker_req = max(cfg.min_taker_buy_5m_pct, taker_min_override)
    cumple_gatillo = (precio_gatillo <= 0) or (c_act >= precio_gatillo * 0.997)
    vela_cerrada_confirma = c_prev > o_prev and vol_surge_prev >= (vol_req * 0.85) and taker_prev_pct >= max(50.0, taker_req - 3.0)

    c1 = c_act > ema7 and c_act > o_act and cumple_gatillo
    c2 = (vol_surge >= vol_req and taker_buy_pct >= taker_req) or (vela_cerrada_confirma and vol_surge >= 0.35 and taker_buy_pct >= 50.0)
    c3 = (0.0 <= extension_pct <= cfg.max_extension_desde_base_5m_pct) and (cfg.rsi_min_ignicion_5m <= rsi_5m <= cfg.rsi_max_ignicion_5m)
    c4 = (mecha_sup_ratio < cfg.max_mecha_superior_ratio) and (ema7 >= ema25 * 0.998 or macd_hist > 0)
    vol_salto_req = max(cfg.min_vol_salto_verde_rojo_5m, vol_req)
    salto_ok = (viene_de_verde or esta_comprimida) and c1 and c3 and c4 and (
        (vol_surge >= vol_salto_req and taker_buy_pct >= max(cfg.min_taker_salto_verde_rojo_pct, taker_min_override))
        or (vela_cerrada_confirma and vol_surge_prev >= vol_salto_req)
    )
    score_4 = int(c1) + int(c2) + int(c3) + int(c4)
    es_rechazo = (vols[-1] > 0) and ((c_act < o_act and mecha_sup_ratio > 0.65) or (mecha_sup_ratio > 0.78 and vol_surge >= 2.0))
    calor = round(
        min(40.0, max(vol_surge, vol_surge_prev * 0.85) * 18.0)
        + min(30.0, max(0.0, max(taker_buy_pct, taker_prev_pct) - 45.0) * 1.5)
        + (20.0 if c1 else 0.0)
        + (10.0 if c3 else 0.0)
        + (12.0 if salto_ok else 0.0),
        1,
    )
    if es_rechazo:
        estado, calor = "RECHAZO_5M", 0.0
    elif extension_pct > cfg.max_extension_desde_base_5m_pct or rsi_5m > cfg.rsi_max_ignicion_5m:
        estado, calor = "EXTENDIDA", min(calor, 25.0)
    elif salto_ok:
        estado, calor = "SALTO_VERDE_ROJO", max(calor, 95.0)
    elif c1 and c2 and c3 and c4:
        estado, calor = "LISTA_DISPARO", max(calor, 90.0)
    elif c1 or c2:
        estado = "PRE_CALENTANDO"
    else:
        estado = "COMPRESION_LISTA"

    return {
        "estado_grafico": estado,
        "calor_relevo": calor,
        "alineacion_txt": f"{score_4}/4",
        "vol_surge_5m": vol_surge,
        "taker_buy_pct": taker_buy_pct,
        "rsi_5m": rsi_5m,
        "extension_base_pct": extension_pct,
        "salto_verde_rojo": salto_ok,
        "disparo_quirurgico_ok": estado in ("LISTA_DISPARO", "SALTO_VERDE_ROJO"),
        "velas_ok": True,
        "detalle": f"[{estado} • Calor {calor:.0f}] Alin={score_4}/4 | Vol5m={vol_surge:.2f}x | Taker={taker_buy_pct:.0f}% | RSI={rsi_5m:.1f}",
    }


def _cargar_hojas_matriz_central_xlsx(ruta_xlsx, rojas_map, orden_rojas, cfg):
    wb = None
    try:
        wb = load_workbook(ruta_xlsx, data_only=True)
        for h_name in ("4_ETAPA4_ROJAS_PREGATILLO", "5_CARRIL_VERDE_A_ROJA", "6_PRE_EXPLOSION_PROCESO", "1_POOL_VERDE_ACUMULATIVO"):
            if h_name not in wb.sheetnames:
                continue
            ws = wb[h_name]
            header_row, col_map = None, {}
            for r_idx in range(1, min(15, ws.max_row + 1)):
                vals = [str(ws.cell(r_idx, c_idx).value or "").strip() for c_idx in range(1, ws.max_column + 1)]
                if "moneda" in [v.lower() for v in vals]:
                    header_row = r_idx
                    col_map = {v: c_idx for c_idx, v in enumerate(vals, 1) if v}
                    break
            if not header_row or "Moneda" not in col_map:
                continue
            for r_idx in range(header_row + 1, ws.max_row + 1):
                tk = normalizar_ticker(ws.cell(r_idx, col_map["Moneda"]).value)
                if not tk or tk == "BTC":
                    continue
                row = {k: ws.cell(r_idx, c_idx).value for k, c_idx in col_map.items()}
                pot = a_float(row.get("Potencial Subida") or row.get("Potencial Pregatillo"), 75.0)
                if h_name == "1_POOL_VERDE_ACUMULATIVO" and a_float(row.get("Var 24h (%)"), 0.0) > cfg.techo_cambio_24h_entrada_pct:
                    continue
                if tk not in rojas_map:
                    orden_rojas.append(tk)
                    rojas_map[tk] = {
                        "ticker": tk,
                        "symbol": f"{tk}USDT",
                        "rama": "ROJO",
                        "fase_origen": "SALTO_VERDE_ROJO" if h_name != "4_ETAPA4_ROJAS_PREGATILLO" else "ROJO",
                        "score": round(min(99.5, max(72.0, pot)), 1),
                        "precio_ref": a_float(row.get("Precio ($)"), 0.0),
                        "soporte_compresion": a_float(row.get("Stop Loss"), 0.0),
                        "bb_1h_pct": a_float(row.get("BB 1H (%)"), 0.0),
                        "indice_compresion": pot,
                        "es_lista_activa": pot >= 70.0,
                        "origen_jefe": h_name,
                    }
    except Exception:
        return
    finally:
        if wb is not None:
            try:
                wb.close()
            except Exception:
                pass


def recibir_colchon_rojas_del_jefe(cfg: ConfiguracionCarrilRapido) -> tuple:
    rutas_validas = [r for r in (buscar_archivo_mas_reciente(f) for f in cfg.pase_jefe_fuentes) if r and os.path.isfile(r)]
    if not rutas_validas:
        return [], "", "SIN_PASE_JEFE"
    ahora_epoch = time.time()
    rutas_frescas = sorted(
        dict.fromkeys(p for p in rutas_validas if (ahora_epoch - os.path.getmtime(p)) <= cfg.max_antiguedad_pase_min * 60.0),
        key=os.path.getmtime,
    )
    if not rutas_frescas:
        return [], "", "PASE_VENCIDO"

    rojas_map, orden_rojas, origenes, ganadoras_excl = {}, [], [], set()
    for ruta in rutas_frescas:
        bn = os.path.basename(ruta)
        stamp = datetime.fromtimestamp(os.path.getmtime(ruta), TZ_ART).strftime("%H:%M:%S")
        origenes.append(f"{bn} ({stamp} ART)")
        if ruta.lower().endswith(".xlsx"):
            _cargar_hojas_matriz_central_xlsx(ruta, rojas_map, orden_rojas, cfg)
            continue
        try:
            with open(ruta, "r", encoding="utf-8-sig") as f:
                data = json.load(f)
        except Exception:
            continue
        if not isinstance(data, dict):
            continue
        for g in (data.get("rojas_hoy_ya_ganadoras") or []):
            tk_g = normalizar_ticker(g.get("ticker") if isinstance(g, dict) else g)
            if tk_g:
                ganadoras_excl.add(tk_g)
        for key in (
            "ordenes_ejecutables", "listas_trader_activas", "relevos_urgentes_explotar",
            "relevos", "carril_verde_a_roja_pregatillo", "top_10_priorizadas", "ordenes_rojas",
        ):
            for it in (data.get(key) or []):
                if not isinstance(it, dict):
                    continue
                tk = normalizar_ticker(it.get("ticker") or it.get("coin") or it.get("moneda") or it.get("symbol"))
                if not tk or tk == "BTC" or tk in ganadoras_excl:
                    continue
                score = a_float(it.get("prioridad_pct") or it.get("score") or it.get("precision_pct"), 80.0)
                if tk not in rojas_map:
                    orden_rojas.append(tk)
                    rojas_map[tk] = {
                        "ticker": tk,
                        "symbol": f"{tk}USDT",
                        "rama": "ROJO",
                        "fase_origen": "ROJO",
                        "score": round(min(99.5, score), 1),
                        "precio_ref": a_float(it.get("precio_entrada") or it.get("precio_ref"), 0.0),
                        "soporte_compresion": a_float(it.get("stop_loss"), 0.0),
                        "bb_1h_pct": a_float(it.get("bb_1h"), 0.0),
                        "indice_compresion": score,
                        "origen_jefe": key,
                        "es_lista_activa": "listas_trader_activas" in key,
                    }

    colchon = sorted(
        [rojas_map[t] for t in orden_rojas if t not in ganadoras_excl],
        key=lambda x: (-int(bool(x.get("es_lista_activa"))), -x["score"], x["ticker"]),
    )[:20]
    for idx, item in enumerate(colchon, 1):
        item["rank_jefe"] = idx
        item.update(_construir_contrato_relevo(item, cfg))
    firma = hashlib.sha256(
        json.dumps([{"t": x["ticker"], "s": x["score"]} for x in colchon], sort_keys=True).encode("utf-8")
    ).hexdigest()[:16]
    return colchon, firma, " + ".join(origenes)


def consultar_radar_vivo_binance(session, tickers_precio, tickers_klines_5m, cfg, meta_por_ticker=None) -> dict:
    meta_por_ticker = meta_por_ticker or {}
    objetivos = sorted({t for t in (normalizar_ticker(x) for x in (tickers_precio or [])) if t} | {"BTC"})
    base_activa, tickers_raw = BINANCE_BASE_URLS[0], None

    # Optimización de peso: pedir solo los símbolos necesarios cuando son <= 40
    symbols_param = json.dumps([f"{tk}USDT" for tk in objetivos], separators=(",", ":")) if len(objetivos) <= 40 else None
    for base in BINANCE_BASE_URLS:
        if symbols_param:
            data = _request_json_con_reintento(session, f"{base}/api/v3/ticker/24hr", params={"symbols": symbols_param}, timeout=6.0)
            if isinstance(data, list) and data:
                tickers_raw, base_activa = data, base
                break
        data = _request_json_con_reintento(session, f"{base}/api/v3/ticker/24hr", timeout=10.0)
        if isinstance(data, list) and data:
            tickers_raw, base_activa = data, base
            break

    objetivos_set = set(objetivos)
    bases_klines = [base_activa] + [b for b in BINANCE_BASE_URLS if b != base_activa]
    mapa = {}
    for t in (tickers_raw or []):
        if not isinstance(t, dict):
            continue
        sym = str(t.get("symbol") or "").upper()
        tk = normalizar_ticker(sym)
        p = a_float(t.get("lastPrice"), 0.0)
        if tk in objetivos_set and p > 0:
            mapa[tk] = {
                "ticker": tk,
                "symbol": sym,
                "precio": p,
                "cambio_24h": round(a_float(t.get("priceChangePercent"), 0.0), 2),
                "vol_usdt": round(a_float(t.get("quoteVolume"), 0.0), 2),
            }

    kl_btc, _ = _request_klines_con_fallback(session, bases_klines, "BTCUSDT", "5m", 4, 4.5)
    btc_var_5m = round(((a_float(kl_btc[-1][4]) - a_float(kl_btc[-2][4])) / a_float(kl_btc[-2][4])) * 100.0, 2) if len(kl_btc) >= 2 and a_float(kl_btc[-2][4]) > 0 else 0.0
    btc_24h = a_float((mapa.get("BTC") or {}).get("cambio_24h"), 0.0)
    escudo = (btc_var_5m <= cfg.escudo_btc_caida_5m_pct) or (btc_24h <= cfg.escudo_btc_caida_24h_pct)

    analisis_5m, ok_cnt = {}, 0
    lista_kl = [tk for tk in dict.fromkeys(normalizar_ticker(x) for x in (tickers_klines_5m or [])[:20]) if tk and tk != "BTC" and tk in mapa]
    for tk in lista_kl:
        kl, _ = _request_klines_con_fallback(session, bases_klines, f"{tk}USDT", "5m", 40, 4.5)
        m_info = meta_por_ticker.get(tk) or {}
        ev = _evaluar_chispa_hibrida_5m(
            kl,
            cfg,
            a_float(m_info.get("bb_1h_pct")),
            a_float(m_info.get("indice_compresion")),
            str(m_info.get("fase_origen") or "ROJO"),
            a_float(m_info.get("vol_min_relevo")),
            a_float(m_info.get("taker_min_relevo")),
            a_float(m_info.get("precio_gatillo")),
        )
        if cfg.activar_piso_silencioso_15m:
            kl_15m, _ = _request_klines_con_fallback(session, bases_klines, f"{tk}USDT", "15m", 102, 4.5)
            ev.update(_evaluar_piso_silencioso_15m(kl_15m, cfg))
        if ev.get("velas_ok"):
            ok_cnt += 1
        analisis_5m[tk] = ev

    return {
        "mapa": mapa,
        "analisis_5m": analisis_5m,
        "btc_var_5m": btc_var_5m,
        "btc_var_24h": btc_24h,
        "escudo_btc_activo": escudo,
        "live_ok": bool(mapa),
        "klines_5m_ok": ok_cnt,
        "klines_5m_total": len(lista_kl),
    }


def evaluar_tolerancia_cero_y_trailing(precio_entrada, pico_subida, precio_actual, precio_anterior, cfg, soporte_inicial=0.0, es_piso_15m=False, fraccion_viva=1.0) -> dict:
    if precio_entrada <= 0 or precio_actual <= 0:
        return {"stop_activo": 0.0, "debe_cerrar": False, "es_parcial_50": False, "motivo_cierre": "", "tipo_salida": "", "etapa": "SIN_DATOS", "max_subida_pct": 0.0, "retroceso_pico_pct": 0.0, "rend_neto_pct": 0.0}

    fee_pct = cfg.comision_ida_vuelta_pct
    max_sub = max(0.0, ((pico_subida - precio_entrada) / precio_entrada) * 100.0)
    ret = max(0.0, ((pico_subida - precio_actual) / pico_subida) * 100.0) if pico_subida > 0 else 0.0
    rend_neto = (((precio_actual - precio_entrada) / precio_entrada) * 100.0) - fee_pct
    stop_pct = cfg.stop_estructural_piso_pct if es_piso_15m else cfg.stop_perdida_max_pct
    stop_duro = precio_entrada * (1.0 - stop_pct / 100.0)
    en_t2 = max_sub >= cfg.activacion_tolerancia_cero_pct
    en_t3 = max_sub >= cfg.umbral_expansion_tramo3_pct
    en_t4 = max_sub >= cfg.umbral_expansion_tramo4_pct
    piso_tol = precio_entrada * (1.0 + (fee_pct + cfg.blindaje_piso_real_neto_pct + cfg.colchon_slippage_tol_cero_pct) / 100.0) if en_t2 else stop_duro
    ret_gat = cfg.retroceso_pico_tramo4_pct if en_t4 else (
        cfg.retroceso_pico_tramo3_pct if en_t3 else (
            cfg.retroceso_pico_tramo2_remanente_pct if (cfg.activar_toma_parcial_50_50 and fraccion_viva <= 0.55) else cfg.retroceso_pico_tramo2_pct
        )
    )
    stop_act = max(stop_duro, piso_tol, pico_subida * (1.0 - ret_gat / 100.0) if en_t2 else stop_duro)
    no_sube = (precio_anterior <= 0) or (precio_actual <= precio_anterior)

    if precio_actual <= stop_duro:
        tag = "CORTE_PISO_ESTRUCTURAL" if es_piso_15m else "CORTE_ERROR_045"
        return {"stop_activo": round(stop_duro, 8), "debe_cerrar": True, "es_parcial_50": False, "motivo_cierre": f"Corte -{stop_pct:.2f}%", "tipo_salida": tag, "etapa": tag, "max_subida_pct": round(max_sub, 2), "retroceso_pico_pct": round(ret, 2), "rend_neto_pct": round(rend_neto, 2)}
    if en_t2 and precio_actual <= piso_tol:
        return {"stop_activo": round(stop_act, 8), "debe_cerrar": True, "es_parcial_50": False, "motivo_cierre": "Tolerancia 0 Real", "tipo_salida": "TOLERANCIA_CERO_NETA", "etapa": "CIERRE_TOLERANCIA_0", "max_subida_pct": round(max_sub, 2), "retroceso_pico_pct": round(ret, 2), "rend_neto_pct": round(rend_neto, 2)}
    if en_t2 and ret >= ret_gat and no_sube:
        parcial = cfg.activar_toma_parcial_50_50 and (not en_t3 and not en_t4) and fraccion_viva > 0.55 and rend_neto > 0.10
        return {"stop_activo": round(stop_act, 8), "debe_cerrar": True, "es_parcial_50": parcial, "motivo_cierre": f"Trail -{ret:.2f}%", "tipo_salida": "PARCIAL_50_TRAMO_2" if parcial else "TRAILING", "etapa": "TOMA_PARCIAL_50" if parcial else "CIERRE_MAXIMO_PICO", "max_subida_pct": round(max_sub, 2), "retroceso_pico_pct": round(ret, 2), "rend_neto_pct": round(rend_neto, 2)}

    etapa = f"TOL.0 ACTIVA (+{max_sub:.2f}%)" if en_t2 else f"DESPEGUE (corte -{stop_pct:.2f}%)"
    return {"stop_activo": round(stop_act, 8), "debe_cerrar": False, "es_parcial_50": False, "motivo_cierre": "", "tipo_salida": "", "etapa": etapa, "max_subida_pct": round(max_sub, 2), "retroceso_pico_pct": round(ret, 2), "rend_neto_pct": round(rend_neto, 2)}


def sanitizar_aprendizaje_rojo(aprendizaje_prev, reset_total=False):
    traders = [f"TRADER_ROJO_{n}" for n in (1, 2, 3)]
    if reset_total or not isinstance(aprendizaje_prev, dict):
        return {
            "trades_cerrados": 0,
            "ganadoras": 0,
            "perdedoras": 0,
            "pnl_cerrado_sprint_usd": 0.0,
            "pnl_cerrado_por_trader": {t: 0.0 for t in traders},
            "deuda_recuperacion_trader": {t: 0.0 for t in traders},
            "aprendizaje_por_moneda": {},
            "perfil_ganadoras": {},
            "historial_cierres": [],
            "bitacora_perdidas_y_acciones": [],
            "rechazos_microestructura": [],
        }
    apr = dict(aprendizaje_prev)
    apr.setdefault("pnl_cerrado_por_trader", {t: 0.0 for t in traders})
    apr.setdefault("deuda_recuperacion_trader", {t: 0.0 for t in traders})
    apr.setdefault("aprendizaje_por_moneda", {})
    apr.setdefault("perfil_ganadoras", {})
    apr.setdefault("historial_cierres", [])
    apr.setdefault("bitacora_perdidas_y_acciones", [])
    apr.setdefault("rechazos_microestructura", [])
    return apr


def _moneda_en_enfriamiento_o_vetada(tk, aprendizaje, cfg: ConfiguracionCarrilRapido, ahora_ts: float, es_prioritaria=False):
    penal = (aprendizaje.get("aprendizaje_por_moneda") or {}).get(tk) or {}
    cortes = int(a_float(penal.get("cortes_contra"), 0))
    if cortes >= cfg.max_cortes_veto_moneda:
        return True, "VETADA"
    ult_corte = a_float(penal.get("ultimo_corte_epoch"), 0.0)
    lim_corte = cfg.enfriamiento_reintento_prioritaria_min if (es_prioritaria and cortes == 1) else cfg.enfriamiento_corte_min
    if ult_corte > 0 and (ahora_ts - ult_corte) < lim_corte * 60.0:
        return True, "ENFRIANDO_CORTE"
    ult_gan = a_float(penal.get("ultimo_cierre_ganancia_epoch"), 0.0)
    if ult_gan > 0 and cfg.enfriamiento_ganancia_min > 0 and (ahora_ts - ult_gan) < cfg.enfriamiento_ganancia_min * 60.0:
        return True, "ENFRIANDO_GANANCIA"
    return False, ""


def _registrar_cierre_operacion(aprendizaje, trader_id, ticker, p_ent, pico, p_sal, pnl, rend, tipo, det, ts_art, cfg):
    aprendizaje["trades_cerrados"] = int(a_float(aprendizaje.get("trades_cerrados"), 0)) + 1
    es_ganadora = pnl > 0
    aprendizaje["ganadoras" if es_ganadora else "perdedoras"] = int(a_float(aprendizaje.get("ganadoras" if es_ganadora else "perdedoras"), 0)) + 1
    aprendizaje["pnl_cerrado_sprint_usd"] = round(a_float(aprendizaje.get("pnl_cerrado_sprint_usd"), 0.0) + pnl, 2)

    pnl_tr = aprendizaje.setdefault("pnl_cerrado_por_trader", {})
    pnl_tr[trader_id] = round(a_float(pnl_tr.get(trader_id), 0.0) + pnl, 2)

    deuda_tr = aprendizaje.setdefault("deuda_recuperacion_trader", {})
    deuda_actual = a_float(deuda_tr.get(trader_id), 0.0)
    deuda_tr[trader_id] = round(max(0.0, deuda_actual - pnl), 2) if es_ganadora else round(deuda_actual + abs(pnl), 2)

    pm = aprendizaje.setdefault("aprendizaje_por_moneda", {})
    info = dict(pm.get(ticker) or {})
    if not es_ganadora:
        info["cortes_contra"] = int(a_float(info.get("cortes_contra"), 0)) + 1
        info["ultimo_corte_epoch"] = time.time()
        bit = aprendizaje.setdefault("bitacora_perdidas_y_acciones", [])
        bit.insert(0, {"hora": ts_art, "trader": trader_id, "ticker": ticker, "pnl_usd": round(pnl, 2), "tipo": tipo, "accion": "ENFRIAMIENTO" if info["cortes_contra"] < cfg.max_cortes_veto_moneda else "VETO"})
        del bit[100:]
    else:
        info["ultimo_cierre_ganancia_epoch"] = time.time()
        pg = aprendizaje.setdefault("perfil_ganadoras", {})
        rec_g = dict(pg.get(ticker) or {"trades": 0, "pnl_usd": 0.0, "max_rend_pct": 0.0})
        rec_g["trades"] = int(rec_g.get("trades", 0)) + 1
        rec_g["pnl_usd"] = round(a_float(rec_g.get("pnl_usd"), 0.0) + pnl, 2)
        rec_g["max_rend_pct"] = round(max(a_float(rec_g.get("max_rend_pct"), 0.0), rend), 2)
        pg[ticker] = rec_g
    pm[ticker] = info

    hist = aprendizaje.setdefault("historial_cierres", [])
    hist.insert(0, {
        "hora_cierre": ts_art, "trader": trader_id, "ticker": ticker, "tipo_salida": tipo,
        "precio_entrada": p_ent, "pico_subida": pico, "precio_salida": p_sal,
        "rend_pct": rend, "pnl_usd": round(pnl, 2), "detalle": det,
    })
    del hist[150:]


def _calcular_asignacion_usd(cfg: ConfiguracionCarrilRapido, es_piso_15m: bool) -> float:
    base = cfg.asignacion_base_trader_usd
    if es_piso_15m and cfg.escalar_riesgo_piso_15m and cfg.stop_estructural_piso_pct > cfg.stop_perdida_max_pct:
        factor = cfg.stop_perdida_max_pct / cfg.stop_estructural_piso_pct
        return round(max(50.0, base * factor), 2)
    return base


def gestionar_3_francotiradores_relevo_caliente(traders_previos, colchon_jefe, mapa_mercado, analisis_5m, escudo_btc_activo, aprendizaje, ts_art, cfg: ConfiguracionCarrilRapido, session=None):
    prev_map = {str(t.get("trader")): t for t in (traders_previos or []) if isinstance(t, dict)}
    ahora_ts = time.time()
    hubo_evento = False
    ocupados = set()
    salida = []
    rechazos_micro = aprendizaje.setdefault("rechazos_microestructura", [])

    for i in range(cfg.traders_rapidos):
        tid = f"TRADER_ROJO_{i + 1}"
        prev = prev_map.get(tid) or {}
        tk = normalizar_ticker(prev.get("ticker"))
        p_ent = a_float(prev.get("precio_entrada"), 0.0)
        frac = a_float(prev.get("fraccion_viva"), 1.0 if (tk and p_ent > 0) else 0.0)
        esta_abierta = bool(tk) and p_ent > 0 and frac > 0.01 and str(prev.get("estado") or "").startswith(("OPERANDO", "DISPARO_", "RELEVO_INMEDIATO"))

        if esta_abierta:
            p_act = a_float((mapa_mercado.get(tk) or {}).get("precio"), a_float(prev.get("precio_actual"), p_ent))
            pico = max(a_float(prev.get("pico_subida"), p_ent), p_act, p_ent)
            ev = evaluar_tolerancia_cero_y_trailing(p_ent, pico, p_act, a_float(prev.get("precio_actual"), p_ent), cfg, es_piso_15m=bool(prev.get("es_piso_15m")), fraccion_viva=frac)
            asig = a_float(prev.get("asignacion_usd"), cfg.asignacion_base_trader_usd)
            if ev["debe_cerrar"]:
                hubo_evento = True
                if ev["es_parcial_50"]:
                    _registrar_cierre_operacion(aprendizaje, tid, tk, p_ent, pico, p_act, round((asig * 0.5) * (ev["rend_neto_pct"] / 100.0), 2), ev["rend_neto_pct"], ev["tipo_salida"], ev["motivo_cierre"], ts_art, cfg)
                    frac = 0.5
                else:
                    _registrar_cierre_operacion(aprendizaje, tid, tk, p_ent, pico, p_act, round((asig * frac) * (ev["rend_neto_pct"] / 100.0), 2), ev["rend_neto_pct"], ev["tipo_salida"], ev["motivo_cierre"], ts_art, cfg)
                    # Evita reentrada inmediata en el mismo ciclo tras cerrar
                    ocupados.add(tk)
                    esta_abierta = False

            if esta_abierta:
                ocupados.add(tk)
                salida.append({
                    **prev,
                    "trader": tid,
                    "ticker": tk,
                    "fraccion_viva": frac,
                    "pct_vivo": f"{int(frac * 100)}%",
                    "precio_actual": p_act,
                    "pico_subida": pico,
                    "rend_actual_pct": ev["rend_neto_pct"],
                    "stop_loss": ev["stop_activo"],
                    "pnl_vivo_usd": round((asig * frac) * (ev["rend_neto_pct"] / 100.0), 2),
                    "estado": f"OPERANDO_SIN_TECHO ({ev['etapa']})",
                })
                continue

        relevos = [
            c for c in colchon_jefe
            if c["ticker"] not in ocupados
            and not _moneda_en_enfriamiento_o_vetada(c["ticker"], aprendizaje, cfg, ahora_ts, bool(c.get("es_lista_activa")))[0]
        ][:cfg.relevos_por_trader]

        elegido = None
        if not escudo_btc_activo:
            for r in relevos:
                if not (analisis_5m.get(r["ticker"]) or {}).get("disparo_quirurgico_ok"):
                    continue
                micro = evaluar_microestructura_vivo(session, f"{r['ticker']}USDT", cfg)
                if micro.get("micro_ok"):
                    elegido = r
                    break
                rechazos_micro.insert(0, {"hora": ts_art, "trader": tid, "ticker": r["ticker"], "detalle": micro.get("detalle", "")})
                del rechazos_micro[100:]

        if elegido:
            hubo_evento = True
            ocupados.add(elegido["ticker"])
            p_n = a_float((mapa_mercado.get(elegido["ticker"]) or {}).get("precio"), a_float(elegido.get("precio_ref"), 0.0))
            es_p15 = bool((analisis_5m.get(elegido["ticker"]) or {}).get("piso_15m_ok"))
            asig = _calcular_asignacion_usd(cfg, es_p15)
            salida.append({
                "trader": tid,
                "estado": "DISPARO_QUIRURGICO",
                "ticker": elegido["ticker"],
                "symbol": f"{elegido['ticker']}USDT",
                "pct_vivo": "100%",
                "fraccion_viva": 1.0,
                "es_piso_15m": es_p15,
                "fase": elegido.get("fase_origen", "ROJO"),
                "score": elegido.get("score", 80.0),
                "precio_entrada": p_n,
                "precio_actual": p_n,
                "pico_subida": p_n,
                "rend_actual_pct": round(-cfg.comision_ida_vuelta_pct, 2),
                "pnl_vivo_usd": round(asig * (-cfg.comision_ida_vuelta_pct / 100.0), 2),
                "asignacion_usd": asig,
                "cola_cupo": [r["ticker"] for r in relevos],
                "siguiente_relevo": ", ".join(r["ticker"] for r in relevos),
            })
        else:
            top = relevos[0] if relevos else {}
            for r in relevos:
                ocupados.add(r["ticker"])
            salida.append({
                "trader": tid,
                "estado": "ESCUDO_BTC_ACTIVO" if escudo_btc_activo else "EN_GUARDIA_3X3",
                "ticker": top.get("ticker", "—"),
                "symbol": f"{top['ticker']}USDT" if top.get("ticker") else "—",
                "pct_vivo": "0%",
                "fraccion_viva": 0.0,
                "pnl_vivo_usd": 0.0,
                "asignacion_usd": cfg.asignacion_base_trader_usd,
                "cola_cupo": [r["ticker"] for r in relevos],
                "siguiente_relevo": ", ".join(r["ticker"] for r in relevos) or "Sin relevos",
            })

    return salida, hubo_evento


def escribir_json_atomico(ruta: str, payload: dict) -> None:
    tmp = f"{ruta}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp"
    carpeta = os.path.dirname(os.path.abspath(ruta))
    if carpeta:
        os.makedirs(carpeta, exist_ok=True)
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(payload, f, ensure_ascii=False, indent=2)
    os.replace(tmp, ruta)


def escribir_texto_atomico(ruta: str, texto: str) -> None:
    tmp = f"{ruta}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp"
    carpeta = os.path.dirname(os.path.abspath(ruta))
    if carpeta:
        os.makedirs(carpeta, exist_ok=True)
    with open(tmp, "w", encoding="utf-8") as f:
        f.write(texto)
    os.replace(tmp, ruta)


def cargar_estado_previo(ruta: str) -> dict:
    if not ruta or not os.path.isfile(ruta):
        return {}
    try:
        with open(ruta, "r", encoding="utf-8-sig") as f:
            data = json.load(f)
        return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def invocar_constructor_maestro_9_vinetas(estado_nuevo, cfg) -> str:
    for mod_name in ("constructor_excel_unificado_v2", "constructor_excel_unificado"):
        try:
            mod = __import__(mod_name)
            fn = getattr(mod, "generar_excel_maestro_unificado", None)
            if callable(fn):
                res = fn(
                    ruta_estado_rapido=cfg.archivo_salida_trader,
                    ruta_excel_salida=cfg.archivo_excel_registro,
                    estado_rapido_override=estado_nuevo,
                )
                return str(res or cfg.archivo_excel_registro)
        except Exception:
            continue
    return ""


def construir_resumen_ejecutivo_html(est: dict, cfg: ConfiguracionCarrilRapido) -> str:
    fuentes = est.get("fuentes_vivo") or {}
    rojas = (est.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
    lineas = [
        f"🤖 <b>TRADER IA {html.escape(VERSION_BOT)}</b> • <code>{html.escape(str(est.get('actualizado_art') or ''))}</code>",
        f"Pase jefe: <code>{html.escape(str(fuentes.get('pase_jefe') or 'SIN_PASE'))}</code> | BTC 5m: <b>{a_float(fuentes.get('btc_var_5m')):+.2f}%</b>",
    ]
    for t in rojas:
        lineas.append(f"• <b>{html.escape(str(t.get('trader')))}</b>: <code>{html.escape(str(t.get('ticker')))}</code> ({html.escape(str(t.get('estado')))})")
    return "\n".join(lineas)


def enviar_telegram_si_configurado(session, texto_html, cfg, ruta_excel="", incluir_excel=False) -> bool:
    if not cfg.telegram_bot_token or not cfg.telegram_chat_id:
        print("[TG] Omitido: falta TELEGRAM_BOT_TOKEN o TELEGRAM_CHAT_ID", flush=True)
        return False
    topic_id = _parsear_topic_id(str(cfg.telegram_topic_id), DEFAULT_TELEGRAM_TOPIC_ID)
    ok_msg = False
    try:
        payload = {
            "chat_id": cfg.telegram_chat_id,
            "message_thread_id": topic_id,
            "text": texto_html[:4000],
            "parse_mode": "HTML",
            "disable_web_page_preview": True,
        }
        r = session.post(f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendMessage", json=payload, timeout=12)
        ok_msg = r.status_code == 200
        if not ok_msg:
            print(f"[TG] sendMessage status={r.status_code} topic={topic_id} resp={r.text[:250]}", flush=True)
    except Exception as exc:
        print(f"[TG] Error sendMessage: {exc}", flush=True)
        ok_msg = False

    if incluir_excel and cfg.enviar_excel_telegram and ruta_excel and os.path.isfile(ruta_excel):
        try:
            data = {"chat_id": cfg.telegram_chat_id, "message_thread_id": str(topic_id)}
            with open(ruta_excel, "rb") as fh:
                r_doc = session.post(
                    f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendDocument",
                    data=data,
                    files={"document": (os.path.basename(ruta_excel), fh)},
                    timeout=25,
                )
            if r_doc.status_code != 200:
                print(f"[TG] sendDocument status={r_doc.status_code} topic={topic_id} resp={r_doc.text[:250]}", flush=True)
            return ok_msg or (r_doc.status_code == 200)
        except Exception as exc:
            print(f"[TG] Error sendDocument: {exc}", flush=True)
    return ok_msg


def ejecutar_ciclo_carril_rapido(session, cfg, ciclo=1, forzar_excel=False, estado_previo=None):
    ahora_dt = ahora_art()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    semana_act = semana_iso_art(ahora_dt)
    prev = estado_previo if isinstance(estado_previo, dict) else cargar_estado_previo(cfg.archivo_salida_trader)

    traders_prev = ((prev.get("vineta_2_grupo_trader_rojo") or {}).get("traders")) or []
    apr_prev = ((prev.get("vineta_4_aprendizaje_y_calculadora") or {}).get("aprendizaje")) or {}
    reset_semanal = cfg.auto_reset_semanal and bool(prev.get("semana")) and prev.get("semana") != semana_act
    reset_total = (ciclo == 1 and cfg.reset_historial_rojo) or reset_semanal

    colchon, firma, origen = recibir_colchon_rojas_del_jefe(cfg)
    meta = {x["ticker"]: x for x in colchon}
    tickers_abiertos = [normalizar_ticker(t.get("ticker")) for t in traders_prev if isinstance(t, dict)]
    tickers = list(dict.fromkeys([x["ticker"] for x in colchon] + [t for t in tickers_abiertos if t]))
    mercado = consultar_radar_vivo_binance(session, tickers, [x["ticker"] for x in colchon], cfg, meta)
    apr = sanitizar_aprendizaje_rojo(apr_prev, reset_total=reset_total)
    traders, hubo = gestionar_3_francotiradores_relevo_caliente(
        traders_prev,
        colchon,
        mercado.get("mapa") or {},
        mercado.get("analisis_5m") or {},
        bool(mercado.get("escudo_btc_activo")),
        apr,
        ts_art,
        cfg,
        session,
    )
    estado = {
        "bot": VERSION_BOT,
        "version": VERSION_BOT,
        "actualizado_art": ts_art,
        "semana": semana_act,
        "firma_cadena": firma,
        "fuentes_vivo": {
            "pase_jefe": origen,
            "binance_live_ok": mercado.get("live_ok"),
            "klines_5m_ok": mercado.get("klines_5m_ok"),
            "klines_5m_total": mercado.get("klines_5m_total"),
            "btc_var_5m": mercado.get("btc_var_5m"),
            "btc_var_24h": mercado.get("btc_var_24h"),
            "escudo_btc_activo": mercado.get("escudo_btc_activo"),
        },
        "vineta_2_grupo_trader_rojo": {"traders_count": cfg.traders_rapidos, "traders": traders},
        "vineta_3_mesa_limpia_jefe": {"rojas": colchon},
        "vineta_4_aprendizaje_y_calculadora": {"aprendizaje": apr},
    }
    escribir_json_atomico(cfg.archivo_salida_trader, estado)
    ruta_excel = ""
    if forzar_excel or hubo:
        ruta_excel = invocar_constructor_maestro_9_vinetas(estado, cfg)
    resumen = construir_resumen_ejecutivo_html(estado, cfg)
    escribir_texto_atomico(cfg.archivo_reporte_txt, resumen + "\n")
    return estado, (forzar_excel or hubo), ruta_excel


def main():
    parser = argparse.ArgumentParser(description=f"TRADER IA AUTÓNOMO ({VERSION_BOT})")
    parser.add_argument("--once", action="store_true", help="Ejecutar un único ciclo y salir")
    parser.add_argument("--max-ciclos", type=int, default=None, help="Límite de ciclos a ejecutar")
    parser.add_argument("--topic-id", "--thread-id", dest="topic_id", type=int, default=None, help="Telegram topic/thread ID")
    parser.add_argument("--chat-id", type=str, default=None, help="Telegram chat ID")
    parser.add_argument("--no-telegram", action="store_true", help="Desactivar envío a Telegram")
    args = parser.parse_args()

    cfg = ConfiguracionCarrilRapido()
    if args.topic_id is not None:
        cfg.telegram_topic_id = args.topic_id
    if args.chat_id:
        cfg.telegram_chat_id = args.chat_id.strip()

    session = crear_sesion_resiliente(f"TraderRelevoCaliente/{VERSION_BOT}")
    es_ci = os.getenv("GITHUB_ACTIONS", "").lower() == "true"
    if args.once:
        max_ciclos = 1
    elif args.max_ciclos is not None:
        max_ciclos = args.max_ciclos
    else:
        max_ciclos = int(os.getenv("MAX_CICLOS") or ("1" if es_ci else "0"))

    ciclo = 0
    estado_previo = cargar_estado_previo(cfg.archivo_salida_trader)
    try:
        while True:
            ciclo += 1
            est, hubo_excel, ruta_excel = ejecutar_ciclo_carril_rapido(
                session, cfg, ciclo=ciclo, forzar_excel=(ciclo == 1), estado_previo=estado_previo
            )
            estado_previo = est
            print(
                f"[{est['actualizado_art']}] Ciclo={ciclo} Pase={est['fuentes_vivo']['pase_jefe']} | BTC5m={est['fuentes_vivo']['btc_var_5m']}%",
                flush=True,
            )
            if not args.no_telegram and (ciclo == 1 or cfg.enviar_telegram_cada_ciclo or hubo_excel):
                enviar_telegram_si_configurado(
                    session,
                    construir_resumen_ejecutivo_html(est, cfg),
                    cfg,
                    ruta_excel=ruta_excel,
                    incluir_excel=bool(ruta_excel),
                )
            if max_ciclos > 0 and ciclo >= max_ciclos:
                break
            time.sleep(cfg.intervalo_radar_5m_seg)
    finally:
        session.close()


if __name__ == "__main__":
    main()
