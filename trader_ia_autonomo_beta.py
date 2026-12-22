#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTÓNOMO • V7.6.0-PISO-SILENCIOSO-Y-REINTENTO
Mejoras V7.6.0 sobre V7.5.7:
1. Filtro liquidez 24h flexible ($1.2M) + detector opcional de piso silencioso 15m (MA7/25/99 <= 2.5%, rango <= 1.1%).
2. Stop separado por origen: -0.45% en ruptura rápida | -3.50% estructural si la entrada es piso silencioso 15m.
3. Enfriamiento inteligente: 1 re-intento permitido tras 30m en monedas prioritarias (evita perder rallies tipo BMT).
4. Puente Radar Maduro × Ignición: bypass de "CUPO E4 LLENO" para monedas con Potencial >= 70.0 (caso AIGENSYN).
5. Salida parcial 50/50 en TRAMO_2_PROTEGIDO (asegura 50% y deja correr 50% con trailing -2.50%).
6. Colchón de slippage (+0.25%) en TOLERANCIA_CERO_NETA para que no cierre en pérdida tras fees.
7. Continuidad desde 1_POOL_VERDE_ACUMULATIVO (Potencial >= 60.0) aunque no esté en 5B_COMPRIMIDAS_TRADER.
"""

import os
import re
import sys
import json
import glob
import time
import uuid
import math
import html
import hashlib
import subprocess
from dataclasses import dataclass, field
from datetime import datetime, timezone, timedelta

for mod, pkg in [("requests", "requests"), ("openpyxl", "openpyxl")]:
    try:
        __import__(mod)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])

import requests
from openpyxl import load_workbook

TZ_ART = timezone(timedelta(hours=-3))
VERSION_BOT = "V7.6.0-PISO-SILENCIOSO-Y-REINTENTO"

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
    if val is None or isinstance(val, bool):
        return float(default)
    if isinstance(val, (int, float)):
        f = float(val)
        return f if math.isfinite(f) else float(default)
    s = str(val).replace("%", "").replace("+", "").replace("$", "").replace(",", ".").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return float(default)
    try:
        f = float(m.group(0))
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


def _parsear_topic_id(raw: str) -> int:
    s = str(raw or "").strip()
    if not s:
        return 0
    try:
        return int(s)
    except ValueError:
        return 0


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
    archivo_excel_registro: str = field(default_factory=lambda: (os.getenv("ARCHIVO_EXCEL_REGISTRO") or "REGISTRO_TRADER_IA_MAESTRO.xlsx").strip())
    archivo_excel_base: str = field(default_factory=lambda: (os.getenv("ARCHIVO_EXCEL_BASE") or "REGISTRO_TRADER_IA_MAESTRO-v4.xlsx").strip())

    # Doble llave de microestructura en vivo (/depth + /aggTrades)
    activar_filtro_microestructura: bool = field(default_factory=lambda: a_bool(os.getenv("ACTIVAR_FILTRO_MICROESTRUCTURA"), True))
    max_spread_pct: float = field(default_factory=lambda: float(os.getenv("MAX_SPREAD_PCT") or 0.15))
    min_taker_60s_pct: float = field(default_factory=lambda: float(os.getenv("MIN_TAKER_60S_PCT") or 60.0))
    min_bid_ask_ratio: float = field(default_factory=lambda: float(os.getenv("MIN_BID_ASK_RATIO") or 1.25))

    # Punto 1: Liquidez 24h flexible ($1.2M) para no descartar pisos tipo ZKC ($2.71M)
    min_vol_usdt_24h: float = field(default_factory=lambda: float(os.getenv("MIN_VOL_USDT_24H") or 1_200_000.0))
    max_antiguedad_pase_min: float = field(default_factory=lambda: float(os.getenv("MAX_ANTIGUEDAD_PASE_MIN") or 90.0))

    # Punto 1: Parámetros del piso silencioso 15m (confirmados en MIRA, BMT, GTC, ZKC)
    activar_piso_silencioso_15m: bool = field(default_factory=lambda: a_bool(os.getenv("ACTIVAR_PISO_SILENCIOSO_15M"), True))
    max_rango_vela_15m_pct: float = field(default_factory=lambda: float(os.getenv("MAX_RANGO_VELA_15M_PCT") or 1.10))
    max_spread_ma_15m_pct: float = field(default_factory=lambda: float(os.getenv("MAX_SPREAD_MA_15M_PCT") or 2.50))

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

    # Puntos 2, 5 y 6: Asimetría R/R, stop estructural de piso, parcial 50/50 y colchón de slippage en Tol.0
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
    # Punto 3: Re-intento rápido en monedas prioritarias tras 1 solo corte
    enfriamiento_reintento_prioritaria_min: float = field(default_factory=lambda: float(os.getenv("ENFRIAMIENTO_REINTENTO_PRIORITARIA_MIN") or 30.0))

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
    telegram_chat_id: str = field(default_factory=lambda: (os.getenv("TELEGRAM_CHAT_ID") or "").strip())
    telegram_topic_id: int = field(default_factory=lambda: _parsear_topic_id(os.getenv("TELEGRAM_TOPIC_ID") or ""))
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


def evaluar_microestructura_vivo(
    session: requests.Session,
    symbol: str,
    cfg: ConfiguracionCarrilRapido,
) -> dict:
    if session is None or not symbol:
        return {
            "micro_ok": True, "spread_pct": 0.0, "taker_60s_pct": 0.0,
            "bid_ask_ratio": 0.0, "vol_60s_usdt": 0.0, "detalle": "Sin sesión para microestructura",
        }

    depth = None
    for base in BINANCE_BASE_URLS:
        depth = _request_json_con_reintento(
            session, f"{base}/api/v3/depth", params={"symbol": symbol, "limit": 20}, timeout=2.5
        )
        if isinstance(depth, dict) and depth.get("bids") and depth.get("asks"):
            break

    spread_pct = 99.0
    bid_ask_ratio = 0.0
    if depth:
        bids = [(a_float(p), a_float(q)) for p, q in depth["bids"][:20]]
        asks = [(a_float(p), a_float(q)) for p, q in depth["asks"][:20]]
        best_bid = bids[0][0] if bids else 0.0
        best_ask = asks[0][0] if asks else 0.0
        if best_bid > 0 and best_ask > 0:
            spread_pct = round(((best_ask - best_bid) / best_bid) * 100.0, 4)
        bid_usdt = sum(p * q for p, q in bids)
        ask_usdt = sum(p * q for p, q in asks)
        bid_ask_ratio = round(bid_usdt / ask_usdt, 2) if ask_usdt > 0 else 0.0

    trades = None
    for base in BINANCE_BASE_URLS:
        trades = _request_json_con_reintento(
            session, f"{base}/api/v3/aggTrades", params={"symbol": symbol, "limit": 500}, timeout=2.5
        )
        if isinstance(trades, list) and trades:
            break

    taker_buy_usdt = 0.0
    total_usdt = 0.0
    if trades:
        ahora_ms = time.time() * 1000.0
        for tr in trades:
            ts_ms = a_float(tr.get("T"), 0.0)
            if ahora_ms - ts_ms > 60_000.0:
                continue
            monto = a_float(tr.get("p")) * a_float(tr.get("q"))
            total_usdt += monto
            if not tr.get("m", True):
                taker_buy_usdt += monto

    taker_60s_pct = round((taker_buy_usdt / total_usdt) * 100.0, 1) if total_usdt > 0 else 0.0
    motivos = []
    if spread_pct > cfg.max_spread_pct:
        motivos.append(f"Spread {spread_pct:.3f}%>{cfg.max_spread_pct:.2f}%")
    if taker_60s_pct < cfg.min_taker_60s_pct:
        motivos.append(f"Taker60s {taker_60s_pct:.1f}%<{cfg.min_taker_60s_pct:.0f}%")
    if bid_ask_ratio < cfg.min_bid_ask_ratio:
        motivos.append(f"Bid/Ask {bid_ask_ratio:.2f}<{cfg.min_bid_ask_ratio:.2f}")

    ok = len(motivos) == 0
    detalle = (
        f"OK [Spread {spread_pct:.3f}% | Taker60s {taker_60s_pct:.1f}% | B/A {bid_ask_ratio:.2f} | Vol60s ${total_usdt:,.0f}]"
        if ok
        else f"RECHAZO [{', '.join(motivos)} | Vol60s ${total_usdt:,.0f}]"
    )
    return {
        "micro_ok": ok, "spread_pct": spread_pct, "taker_60s_pct": taker_60s_pct,
        "bid_ask_ratio": bid_ask_ratio, "vol_60s_usdt": round(total_usdt, 2), "detalle": detalle,
    }


def consultar_precios_rapidos_abiertas(session: requests.Session, tickers: list) -> dict:
    objetivos = [tk for tk in dict.fromkeys(normalizar_ticker(x) for x in (tickers or [])) if tk]
    if not objetivos:
        return {}
    syms = set(f"{tk}USDT" for tk in objetivos)
    for base in BINANCE_BASE_URLS:
        data = _request_json_con_reintento(session, f"{base}/api/v3/ticker/price", timeout=3.0)
        if isinstance(data, list) and data:
            out = {}
            for row in data:
                if not isinstance(row, dict):
                    continue
                sym = str(row.get("symbol") or "").upper()
                if sym in syms:
                    p = a_float(row.get("price"), 0.0)
                    if p > 0:
                        out[sym[:-4]] = p
            if out:
                return out
    return {}


def _request_klines_con_fallback(
    session: requests.Session,
    bases_ordenadas: list,
    symbol: str,
    interval: str = "5m",
    limit: int = 40,
    timeout: float = 4.5,
) -> tuple:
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
    if not valores or len(valores) < periodo:
        return 0.0
    return sum(valores[-periodo:]) / float(periodo)


def _rsi_ultimo(cierres: list, periodo: int = 14) -> float:
    if len(cierres) < periodo + 1:
        return 50.0
    ganancias, perdidas = [], []
    for i in range(1, len(cierres)):
        diff = cierres[i] - cierres[i - 1]
        ganancias.append(max(0.0, diff))
        perdidas.append(max(0.0, -diff))
    avg_g = sum(ganancias[:periodo]) / periodo
    avg_p = sum(perdidas[:periodo]) / periodo
    for i in range(periodo, len(ganancias)):
        avg_g = (avg_g * (periodo - 1) + ganancias[i]) / periodo
        avg_p = (avg_p * (periodo - 1) + perdidas[i]) / periodo
    if avg_p == 0:
        return 100.0 if avg_g > 0 else 50.0
    return round(100.0 - (100.0 / (1.0 + (avg_g / avg_p))), 2)


def _evaluar_piso_silencioso_15m(klines_15m: list, cfg: ConfiguracionCarrilRapido) -> dict:
    """
    Punto 1: Detecta la firma real de piso silencioso en 15m (MIRA, BMT, GTC, ZKC):
    - Rango de la vela cerrada <= max_rango_vela_15m_pct (default 1.10%)
    - Spread entre MA(7), MA(25) y MA(99) <= max_spread_ma_15m_pct (default 2.50%)
    """
    if not isinstance(klines_15m, list) or len(klines_15m) < 100:
        return {"piso_15m_ok": False, "rango_15m_pct": 99.0, "spread_ma_15m_pct": 99.0, "detalle": "Velas 15m insuficientes"}
    validas = [k for k in klines_15m if isinstance(k, (list, tuple)) and len(k) >= 6]
    if len(validas) < 100:
        return {"piso_15m_ok": False, "rango_15m_pct": 99.0, "spread_ma_15m_pct": 99.0, "detalle": "Velas 15m incompletas"}

    closes = [a_float(k[4]) for k in validas]
    o_prev, h_prev, l_prev = a_float(validas[-2][1]), a_float(validas[-2][2]), a_float(validas[-2][3])
    rango_pct = round(((h_prev - l_prev) / o_prev) * 100.0, 2) if o_prev > 0 else 99.0

    ma7 = _sma_ultimo(closes[:-1], 7)
    ma25 = _sma_ultimo(closes[:-1], 25)
    ma99 = _sma_ultimo(closes[:-1], 99)
    ma_min = min(ma7, ma25, ma99)
    ma_max = max(ma7, ma25, ma99)
    spread_ma_pct = round(((ma_max - ma_min) / ma_min) * 100.0, 2) if ma_min > 0 else 99.0

    ok = (rango_pct <= cfg.max_rango_vela_15m_pct) and (spread_ma_pct <= cfg.max_spread_ma_15m_pct)
    return {
        "piso_15m_ok": ok,
        "rango_15m_pct": rango_pct,
        "spread_ma_15m_pct": spread_ma_pct,
        "detalle": f"Piso15m={'OK' if ok else 'NO'} (Rango {rango_pct:.2f}% | SpreadMA {spread_ma_pct:.2f}%)",
    }


def _construir_contrato_relevo(item: dict, cfg: ConfiguracionCarrilRapido) -> dict:
    fase_orig = str(item.get("fase_origen") or "ROJO").upper()
    es_salto = "VERDE" in fase_orig or "SALTO" in fase_orig
    p_gatillo = a_float(item.get("precio_gatillo") or item.get("precio_ref") or item.get("precio_actual"), 0.0)
    vol_base = cfg.min_vol_salto_verde_rojo_5m if es_salto else cfg.min_vol_surge_5m
    if es_horario_madrugada_art():
        vol_base = max(vol_base, cfg.min_vol_madrugada_5m)
    vol_min = max(vol_base, a_float(item.get("vol_min_relevo"), 0.0))
    taker_min = max(
        cfg.min_taker_salto_verde_rojo_pct if es_salto else cfg.min_taker_buy_5m_pct,
        a_float(item.get("taker_min_relevo"), 0.0),
    )
    condicion = str(item.get("condicion_entrada") or "").strip()
    if not condicion:
        lbl_tipo = "IGNICION_POOL_VERDE" if "POOL_VERDE" in fase_orig else ("SALTO_VERDE_ROJO" if es_salto else "PREGATILLO_5M")
        condicion = f"{lbl_tipo}: cierre>EMA7 | Vol>={vol_min:.2f}x | Taker>={taker_min:.0f}% | Ext<={cfg.max_extension_desde_base_5m_pct:.1f}%"

    expira_en = str(item.get("expira_en") or "").strip()
    if not expira_en:
        expira_en = (ahora_art() + timedelta(hours=cfg.vigencia_relevo_horas)).strftime("%Y-%m-%d %H:%M ART")

    return {
        "condicion_entrada": condicion,
        "precio_gatillo": round(p_gatillo, 8) if p_gatillo > 0 else 0.0,
        "vol_min_relevo": round(vol_min, 2),
        "taker_min_relevo": round(taker_min, 1),
        "expira_en": expira_en,
    }


def _evaluar_chispa_hibrida_5m(
    klines: list,
    cfg: ConfiguracionCarrilRapido,
    bb_1h_pct: float = 0.0,
    ind_comp: float = 0.0,
    origen_fase: str = "ROJO",
    vol_min_override: float = 0.0,
    taker_min_override: float = 0.0,
    precio_gatillo: float = 0.0,
) -> dict:
    if not isinstance(klines, list) or len(klines) < 25:
        return {
            "estado_grafico": "ESPERANDO_VELAS", "calor_relevo": 0, "alineacion_txt": "0/4",
            "vol_surge_5m": 1.0, "taker_buy_pct": 50.0, "rsi_5m": 50.0, "extension_base_pct": 0.0,
            "salto_verde_rojo": False, "disparo_quirurgico_ok": False, "velas_ok": False,
            "detalle": "Velas 5m insuficientes.",
        }

    validas = [k for k in klines if isinstance(k, (list, tuple)) and len(k) >= 10]
    if len(validas) < 25:
        return {
            "estado_grafico": "ESPERANDO_VELAS", "calor_relevo": 0, "alineacion_txt": "0/4",
            "vol_surge_5m": 1.0, "taker_buy_pct": 50.0, "rsi_5m": 50.0, "extension_base_pct": 0.0,
            "salto_verde_rojo": False, "disparo_quirurgico_ok": False, "velas_ok": False,
            "detalle": "Velas 5m incompletas.",
        }

    opens = [a_float(k[1]) for k in validas]
    highs = [a_float(k[2]) for k in validas]
    lows = [a_float(k[3]) for k in validas]
    closes = [a_float(k[4]) for k in validas]
    vols = [a_float(k[5]) for k in validas]
    taker_vols = [a_float(k[9]) for k in validas]

    c_act, o_act, h_act, l_act = closes[-1], opens[-1], highs[-1], lows[-1]
    c_prev, o_prev = closes[-2], opens[-2]
    vol_prev = vols[-2]

    ema7 = _ema_serie(closes, 7)[-1]
    ema25 = _ema_serie(closes, 25)[-1]

    ema12 = _ema_serie(closes, 12)
    ema26 = _ema_serie(closes, 26)
    macd_line = [a - b for a, b in zip(ema12, ema26)]
    sig_line = _ema_serie(macd_line, 9)
    macd_hist = macd_line[-1] - sig_line[-1]

    rsi_5m = _rsi_ultimo(closes, 14)
    vol_base = sum(vols[-21:-1]) / 20.0 if len(vols) >= 21 else (sum(vols[:-1]) / max(1, len(vols) - 1))
    vol_surge = round(vols[-1] / vol_base, 2) if vol_base > 0 else 1.0
    taker_buy_pct = round((taker_vols[-1] / vols[-1]) * 100.0, 1) if vols[-1] > 0 else 50.0

    vol_surge_prev = round(vol_prev / vol_base, 2) if vol_base > 0 else 1.0
    taker_prev_pct = round((taker_vols[-2] / vol_prev) * 100.0, 1) if vol_prev > 0 else 50.0

    min_base_1h = min(lows[-12:]) if len(lows) >= 12 else min(lows)
    extension_pct = round(((c_act - min_base_1h) / min_base_1h) * 100.0, 2) if min_base_1h > 0 else 0.0

    rango_vela = max(1e-12, h_act - l_act)
    mecha_sup_ratio = (h_act - max(o_act, c_act)) / rango_vela

    viene_de_verde = "VERDE" in str(origen_fase or "").upper()
    esta_comprimida = (0.0 < bb_1h_pct <= cfg.max_bb_1h_compresion_pct) or (ind_comp >= 70.0)

    vol_piso = cfg.min_vol_madrugada_5m if es_horario_madrugada_art() else cfg.min_vol_surge_5m
    vol_req = max(vol_piso, vol_min_override)
    taker_req = max(cfg.min_taker_buy_5m_pct, taker_min_override)
    cumple_gatillo = (precio_gatillo <= 0) or (c_act >= precio_gatillo * 0.997)

    vela_cerrada_confirma = (
        c_prev > o_prev
        and vol_surge_prev >= (vol_req * 0.85)
        and taker_prev_pct >= max(50.0, taker_req - 3.0)
    )
    vela_viva_fuerte = (vol_surge >= vol_req and taker_buy_pct >= taker_req)
    vela_viva_acompania = (vol_surge >= 0.35 and taker_buy_pct >= 50.0)

    c1_soporte_ema7 = c_act > ema7 and c_act > o_act and cumple_gatillo
    c2_flujo_real = vela_viva_fuerte or (vela_cerrada_confirma and vela_viva_acompania)
    c3_ventana_temprana = (0.0 <= extension_pct <= cfg.max_extension_desde_base_5m_pct) and (cfg.rsi_min_ignicion_5m <= rsi_5m <= cfg.rsi_max_ignicion_5m)
    c4_impulso_limpio = (mecha_sup_ratio < cfg.max_mecha_superior_ratio) and (ema7 >= ema25 * 0.998 or macd_hist > 0)

    vol_salto_req = max(cfg.min_vol_salto_verde_rojo_5m, vol_req)
    salto_verde_rojo_ok = (
        (viene_de_verde or esta_comprimida)
        and c1_soporte_ema7
        and c3_ventana_temprana
        and c4_impulso_limpio
        and (
            (vol_surge >= vol_salto_req and taker_buy_pct >= max(cfg.min_taker_salto_verde_rojo_pct, taker_min_override))
            or (vela_cerrada_confirma and vol_surge_prev >= vol_salto_req and vela_viva_acompania)
        )
    )

    score_4 = int(c1_soporte_ema7) + int(c2_flujo_real) + int(c3_ventana_temprana) + int(c4_impulso_limpio)
    es_rechazo = (c_act < o_act and mecha_sup_ratio > 0.65) or (mecha_sup_ratio > 0.78 and vol_surge >= 2.0)

    bonus_comp = 0.0
    if 0.0 < bb_1h_pct <= cfg.max_bb_1h_compresion_pct:
        bonus_comp += 6.0
    if ind_comp >= 70.0:
        bonus_comp += 4.0
    if salto_verde_rojo_ok:
        bonus_comp += 12.0

    calor = round(
        min(40.0, max(vol_surge, vol_surge_prev * 0.85) * 18.0)
        + min(30.0, max(0.0, max(taker_buy_pct, taker_prev_pct) - 45.0) * 1.5)
        + (20.0 if c1_soporte_ema7 else 0.0)
        + (10.0 if c3_ventana_temprana else 0.0)
        + bonus_comp,
        1,
    )

    if es_rechazo:
        estado = "RECHAZO_5M"
        calor = 0.0
    elif extension_pct > cfg.max_extension_desde_base_5m_pct or rsi_5m > cfg.rsi_max_ignicion_5m:
        estado = "EXTENDIDA"
        calor = min(calor, 25.0)
    elif salto_verde_rojo_ok:
        estado = "SALTO_VERDE_ROJO"
        calor = max(calor, 95.0)
    elif c1_soporte_ema7 and c2_flujo_real and c3_ventana_temprana and c4_impulso_limpio:
        estado = "LISTA_DISPARO"
        calor = max(calor, 90.0)
    elif c1_soporte_ema7 or c2_flujo_real:
        estado = "PRE_CALENTANDO"
    else:
        estado = "COMPRESION_LISTA"

    disparo_ok = estado in ("LISTA_DISPARO", "SALTO_VERDE_ROJO")
    tag_salto = " | ⚡SALTO_VERDE->ROJO" if salto_verde_rojo_ok else ""
    tag_prev = f" (prev {vol_surge_prev:.2f}x/{taker_prev_pct:.0f}%)" if vela_cerrada_confirma else ""

    return {
        "estado_grafico": estado, "calor_relevo": calor, "alineacion_txt": f"{score_4}/4",
        "vol_surge_5m": vol_surge, "taker_buy_pct": taker_buy_pct, "rsi_5m": rsi_5m,
        "extension_base_pct": extension_pct, "salto_verde_rojo": salto_verde_rojo_ok,
        "disparo_quirurgico_ok": disparo_ok, "velas_ok": True,
        "detalle": (
            f"[{estado} • Calor {calor:.0f}] Alin={score_4}/4 | Vol5m={vol_surge:.2f}x (min {vol_req:.2f}x){tag_prev} | "
            f"Taker={taker_buy_pct:.0f}% (min {taker_req:.0f}%) | RSI={rsi_5m:.1f} | Ext={extension_pct:+.2f}%{tag_salto}"
        ),
    }


def _cargar_hojas_matriz_central_xlsx(
    ruta_xlsx: str,
    rojas_map: dict,
    orden_rojas: list,
    cfg: ConfiguracionCarrilRapido,
) -> None:
    wb = None
    try:
        wb = load_workbook(ruta_xlsx, data_only=True)

        def _leer_tabla(h_name: str):
            if h_name not in wb.sheetnames:
                return [], {}
            ws = wb[h_name]
            header_row = None
            col_map = {}
            for r_idx in range(1, min(15, ws.max_row + 1)):
                vals = [str(ws.cell(r_idx, c_idx).value or "").strip() for c_idx in range(1, ws.max_column + 1)]
                lower_vals = [v.lower() for v in vals]
                if "moneda" in lower_vals:
                    header_row = r_idx
                    for c_idx, v in enumerate(vals, 1):
                        if v:
                            col_map[v] = c_idx
                    break
            if not header_row:
                return [], {}
            filas = []
            for r_idx in range(header_row + 1, ws.max_row + 1):
                tk = normalizar_ticker(ws.cell(r_idx, col_map["Moneda"]).value if "Moneda" in col_map else None)
                if not tk or tk == "BTC":
                    continue
                row = {}
                for k, c_idx in col_map.items():
                    row[k] = ws.cell(r_idx, c_idx).value
                row["_ticker"] = tk
                filas.append(row)
            return filas, col_map

        filas_e4, _ = _leer_tabla("4_ETAPA4_ROJAS_PREGATILLO")
        for r in filas_e4:
            tk = r["_ticker"]
            p_act = a_float(r.get("Precio ($)"), 0.0)
            bb_1h = a_float(r.get("BB 1H (%)"), 0.0)
            prio = a_float(r.get("Prioridad (%)"), 0.0)
            urg = a_float(r.get("Urgencia Explotar (%)"), 0.0)
            pot = a_float(r.get("Potencial Pregatillo"), 0.0)
            sl_sug = a_float(r.get("Stop Loss"), 0.0)
            tp1 = a_float(r.get("TP1"), 0.0)
            bloque = str(r.get("Bloque Origen") or "ROJA HOY").strip().upper()
            rol = str(r.get("Rol Pre-Gatillo") or "").strip()
            punteria = str(r.get("Puntería Trader 5m") or "").strip().upper()
            es_lista_activa = ("LISTA TRADER" in rol.upper()) or ("DISPARO" in punteria)
            score = max(prio, pot, urg, 75.0)
            if es_lista_activa:
                score = max(score, 95.0)
            fase_orig = "SALTO_VERDE_ROJO" if ("V->R" in bloque or "VERDE" in bloque) else "ROJO"
            origen_txt = f"E4 ({bloque} | {rol})"
            if tk not in rojas_map:
                orden_rojas.append(tk)
                rojas_map[tk] = {
                    "ticker": tk, "symbol": f"{tk}USDT", "rama": "ROJO", "fase_origen": fase_orig,
                    "score": round(min(99.5, score), 1), "precio_ref": p_act, "soporte_compresion": sl_sug,
                    "bb_1h_pct": bb_1h, "indice_compresion": round(pot or prio, 1), "tp1_precio": tp1,
                    "es_lista_activa": es_lista_activa, "origen_jefe": origen_txt,
                }
            else:
                rojas_map[tk]["score"] = max(rojas_map[tk]["score"], round(min(99.5, score), 1))
                if es_lista_activa:
                    rojas_map[tk]["es_lista_activa"] = True
                if p_act > 0:
                    rojas_map[tk]["precio_ref"] = p_act
                if bb_1h > 0:
                    rojas_map[tk]["bb_1h_pct"] = bb_1h
                if sl_sug > 0:
                    rojas_map[tk]["soporte_compresion"] = sl_sug
                if tp1 > 0:
                    rojas_map[tk]["tp1_precio"] = tp1

        # Punto 4: Puente prioritario en 5_CARRIL_VERDE_A_ROJA (salta "CUPO E4 LLENO" tipo AIGENSYN)
        filas_vr, _ = _leer_tabla("5_CARRIL_VERDE_A_ROJA")
        for r in filas_vr:
            tk = r["_ticker"]
            p_act = a_float(r.get("Precio ($)"), 0.0)
            bb_1h = a_float(r.get("BB 1H (%)"), 0.0)
            pot = a_float(r.get("Potencial Subida"), 0.0)
            carril = str(r.get("Carril V->R") or "VERDE_A_ROJA").strip()
            opc_preg = str(r.get("Opción Pregatillo") or "").strip().upper()
            bypass_cupo_e4 = ("CUPO E4 LLENO" in opc_preg) or (pot >= 70.0)
            score = max(96.0 if bypass_cupo_e4 else 72.0, min(98.5, pot))
            if tk not in rojas_map:
                orden_rojas.append(tk)
                rojas_map[tk] = {
                    "ticker": tk, "symbol": f"{tk}USDT", "rama": "ROJO", "fase_origen": "SALTO_VERDE_ROJO",
                    "score": round(score, 1), "precio_ref": p_act, "soporte_compresion": 0.0,
                    "bb_1h_pct": bb_1h, "indice_compresion": round(pot, 1), "tp1_precio": 0.0,
                    "es_lista_activa": bypass_cupo_e4,
                    "origen_jefe": f"5_CARRIL_V->R ({carril}{' | BYPASS_E4' if bypass_cupo_e4 else ''})",
                }
            else:
                rojas_map[tk]["score"] = max(rojas_map[tk]["score"], round(score, 1))
                rojas_map[tk]["fase_origen"] = "SALTO_VERDE_ROJO"
                if bypass_cupo_e4:
                    rojas_map[tk]["es_lista_activa"] = True
                if bb_1h > 0 and rojas_map[tk].get("bb_1h_pct", 0.0) <= 0:
                    rojas_map[tk]["bb_1h_pct"] = bb_1h

        filas_pe, _ = _leer_tabla("6_PRE_EXPLOSION_PROCESO")
        for r in filas_pe:
            tk = r["_ticker"]
            estado_pe = str(r.get("Estado") or "").strip().upper()
            if "DESCARTADA" in estado_pe or "GANADORA" in estado_pe:
                continue
            p_act = a_float(r.get("Precio Vivo ($)") or r.get("Precio Entrada ($)"), 0.0)
            score_pe = 72.0
            if tk not in rojas_map:
                orden_rojas.append(tk)
                rojas_map[tk] = {
                    "ticker": tk, "symbol": f"{tk}USDT", "rama": "ROJO", "fase_origen": "ROJO",
                    "score": score_pe, "precio_ref": p_act, "soporte_compresion": 0.0,
                    "bb_1h_pct": 0.0, "indice_compresion": score_pe, "tp1_precio": 0.0,
                    "es_lista_activa": False, "origen_jefe": f"6_PRE_EXPLOSION ({estado_pe})",
                }

        # Punto 7: Continuidad desde 1_POOL_VERDE_ACUMULATIVO sin depender de 5B_COMPRIMIDAS_TRADER
        filas_pv, _ = _leer_tabla("1_POOL_VERDE_ACUMULATIVO")
        for r in filas_pv:
            tk = r["_ticker"]
            vol_mult = a_float(r.get("Vol 5m Mult"), 0.0)
            taker_pct = a_float(r.get("Taker Buy (%)"), 0.0)
            var_24h = a_float(r.get("Var 24h (%)"), 0.0)
            pot = a_float(r.get("Potencial Subida"), 0.0)
            if var_24h > cfg.techo_cambio_24h_entrada_pct:
                continue
            ignicion_pv = (vol_mult >= cfg.min_vol_ignicion_pool_verde and taker_pct >= cfg.min_taker_ignicion_pool_verde)
            madura_pv = (pot >= cfg.min_potencial_pool_verde)
            if not (ignicion_pv or madura_pv):
                continue
            p_act = a_float(r.get("Precio ($)"), 0.0)
            bb_1h = a_float(r.get("BB 1H (%)"), 0.0)
            if tk not in rojas_map:
                orden_rojas.append(tk)
                rojas_map[tk] = {
                    "ticker": tk, "symbol": f"{tk}USDT", "rama": "ROJO", "fase_origen": "SALTO_POOL_VERDE",
                    "score": round(min(94.0, max(76.0, pot)), 1), "precio_ref": p_act, "soporte_compresion": 0.0,
                    "bb_1h_pct": bb_1h, "indice_compresion": round(pot, 1), "tp1_precio": 0.0,
                    "vol_min_relevo": cfg.min_vol_ignicion_pool_verde,
                    "taker_min_relevo": cfg.min_taker_ignicion_pool_verde,
                    "es_lista_activa": False,
                    "origen_jefe": f"1_POOL_VERDE (Pot {pot:.1f} | Vol {vol_mult:.1f}x | Taker {taker_pct:.0f}%)",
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
    rutas_validas = []
    for f in cfg.pase_jefe_fuentes:
        ruta = buscar_archivo_mas_reciente(f)
        if ruta and os.path.isfile(ruta):
            rutas_validas.append(ruta)

    if not rutas_validas:
        return [], "", "SIN_PASE_JEFE"

    rutas_validas = list(dict.fromkeys(rutas_validas))
    ahora_epoch = time.time()
    max_edad_s = cfg.max_antiguedad_pase_min * 60.0
    rutas_frescas = [p for p in rutas_validas if (ahora_epoch - os.path.getmtime(p)) <= max_edad_s]
    if not rutas_frescas:
        return [], "", "PASE_VENCIDO"

    rutas_validas = sorted(rutas_frescas, key=lambda p: os.path.getmtime(p))
    rojas_map = {}
    orden_rojas = []
    origenes = []
    ganadoras_hoy_excl = set()

    def _ingestar_roja(item: dict, fuente_tag: str):
        if not isinstance(item, dict):
            return
        tk = normalizar_ticker(item.get("ticker") or item.get("coin") or item.get("moneda") or item.get("symbol"))
        if not tk or tk == "BTC" or tk in ganadoras_hoy_excl:
            return
        carril = str(item.get("carril") or item.get("rama") or item.get("fase") or "ROJO").upper()
        motivo_raw = str(item.get("senales") or item.get("accion") or item.get("motivo") or item.get("estado") or "").upper()
        bb_1h = a_float(item.get("bb_1h") or item.get("BB_Width_1H_Pct") or item.get("BB 1H (%)"), 0.0)
        ind_comp = a_float(item.get("indice_compresion") or item.get("Indice_Compresion") or item.get("Potencial Pregatillo"), 0.0)

        es_lista_activa = ("listas_trader_activas" in fuente_tag) or ("LISTA TRADER" in motivo_raw) or ("DISPARO" in motivo_raw) or ("BYPASS_E4" in motivo_raw)
        es_salto_verde_rojo = any(
            k in (carril + " " + motivo_raw)
            for k in ("SALTO_VERDE_ROJO", "VERDE_A_ROJO", "VERDE_ROJO", "SALTO_DIRECTO", "IGNICION_DIRECTA", "COMPRIMIDA", "V->R")
        ) or (0.0 < bb_1h <= cfg.max_bb_1h_compresion_pct) or (ind_comp >= 70.0)

        if "VERDE" in carril and "ROJ" not in carril and not es_salto_verde_rojo:
            return

        score = a_float(
            item.get("prioridad_pct") or item.get("score") or item.get("prioridad") or item.get("precision_pct") or ind_comp,
            80.0,
        )
        if es_lista_activa:
            score = max(score, 95.0)
        p_ref = a_float(item.get("precio_entrada") or item.get("precio_ref") or item.get("precio_actual") or item.get("precio"), 0.0)
        sop = a_float(item.get("stop_loss") or item.get("soporte") or item.get("limit_2") or item.get("Stop Loss"), 0.0)
        motivo = str(item.get("senales") or item.get("accion") or item.get("motivo") or fuente_tag)
        fase_orig = "SALTO_VERDE_ROJO" if ("VERDE" in carril or es_salto_verde_rojo) else "ROJO"

        if tk not in rojas_map:
            orden_rojas.append(tk)
            rojas_map[tk] = {
                "ticker": tk, "symbol": f"{tk}USDT", "rama": "ROJO", "fase_origen": fase_orig,
                "score": round(min(99.5, score), 1), "precio_ref": p_ref, "soporte_compresion": sop,
                "bb_1h_pct": bb_1h, "indice_compresion": ind_comp, "origen_jefe": motivo,
                "es_lista_activa": es_lista_activa,
                "condicion_entrada": item.get("condicion_entrada") or "",
                "precio_gatillo": a_float(item.get("precio_gatillo"), 0.0),
                "vol_min_relevo": a_float(item.get("vol_min_relevo"), 0.0),
                "taker_min_relevo": a_float(item.get("taker_min_relevo"), 0.0),
                "expira_en": item.get("expira_en") or "",
            }
        else:
            rojas_map[tk]["score"] = max(rojas_map[tk]["score"], round(min(99.5, score), 1))
            if es_lista_activa:
                rojas_map[tk]["es_lista_activa"] = True
            if fase_orig == "SALTO_VERDE_ROJO":
                rojas_map[tk]["fase_origen"] = "SALTO_VERDE_ROJO"
            if rojas_map[tk]["precio_ref"] <= 0 and p_ref > 0:
                rojas_map[tk]["precio_ref"] = p_ref
            if bb_1h > 0 and rojas_map[tk].get("bb_1h_pct", 0.0) <= 0:
                rojas_map[tk]["bb_1h_pct"] = bb_1h
            if ind_comp > 0:
                rojas_map[tk]["indice_compresion"] = max(rojas_map[tk].get("indice_compresion", 0.0), ind_comp)

    for ruta in rutas_validas:
        mt = os.path.getmtime(ruta)
        stamp = datetime.fromtimestamp(mt, TZ_ART).strftime("%H:%M:%S")
        bn = os.path.basename(ruta)
        if ruta.lower().endswith(".xlsx"):
            _cargar_hojas_matriz_central_xlsx(ruta, rojas_map, orden_rojas, cfg)
            origenes.append(f"{bn} ({stamp} ART)")
        else:
            try:
                with open(ruta, "r", encoding="utf-8") as fp:
                    data = json.load(fp)
            except Exception:
                continue
            if not isinstance(data, dict):
                continue
            origenes.append(f"{bn} ({stamp} ART)")
            for g in (data.get("rojas_hoy_ya_ganadoras") or []):
                tk_g = normalizar_ticker(g.get("ticker") if isinstance(g, dict) else g)
                if tk_g:
                    ganadoras_hoy_excl.add(tk_g)
            for lista_key in (
                "ordenes_ejecutables", "listas_trader_activas", "relevos_urgentes_explotar",
                "relevos", "carril_verde_a_roja_pregatillo", "top_10_priorizadas", "ordenes_rojas",
                "comprimidas_pre_gatillo", "saltos_verde_a_rojo", "saltos_directos_verde_rojo",
            ):
                arr = data.get(lista_key)
                if isinstance(arr, list):
                    for it in arr:
                        _ingestar_roja(it, f"{bn}:{lista_key}")
            e4 = data.get("etapa_4_mesa_trader_rojas")
            if isinstance(e4, dict):
                for k_sub in ("ordenes_listas_p1_p2", "top_10_priorizadas"):
                    for it in (e4.get(k_sub) or []):
                        _ingestar_roja(it, f"{bn}:e4.{k_sub}")

    candidatos = [rojas_map[t] for t in orden_rojas if t not in ganadoras_hoy_excl]

    colchon_rojas = sorted(
        candidatos,
        key=lambda x: (
            -int(bool(x.get("es_lista_activa")) or ("LISTA TRADER" in str(x.get("origen_jefe") or "").upper())),
            -x["score"],
            -a_float(x.get("indice_compresion"), 0.0),
            x["ticker"],
        ),
    )[:20]

    for idx, item in enumerate(colchon_rojas, 1):
        item["rank_jefe"] = idx
        item.update(_construir_contrato_relevo(item, cfg))

    firma_raw = json.dumps([{"t": x["ticker"], "s": round(x["score"], 2)} for x in colchon_rojas], sort_keys=True)
    firma = hashlib.sha256(firma_raw.encode("utf-8")).hexdigest()[:16]
    return colchon_rojas, firma, " + ".join(origenes)


def consultar_radar_vivo_binance(
    session: requests.Session,
    tickers_precio: list,
    tickers_klines_5m: list,
    cfg: ConfiguracionCarrilRapido,
    meta_por_ticker: dict = None,
) -> dict:
    meta_por_ticker = meta_por_ticker or {}
    objetivos = set(t for t in (normalizar_ticker(x) for x in (tickers_precio or [])) if t)
    objetivos.add("BTC")

    base_activa = BINANCE_BASE_URLS[0]
    tickers_raw = None
    for base in BINANCE_BASE_URLS:
        data = _request_json_con_reintento(session, f"{base}/api/v3/ticker/24hr", timeout=10.0)
        if isinstance(data, list) and data:
            tickers_raw = data
            base_activa = base
            break

    bases_klines = [base_activa] + [b for b in BINANCE_BASE_URLS if b != base_activa]

    mapa = {}
    for t in (tickers_raw or []):
        if not isinstance(t, dict):
            continue
        sym = str(t.get("symbol") or "").upper()
        if not sym.endswith("USDT"):
            continue
        tk = normalizar_ticker(sym)
        if not tk or tk not in objetivos:
            continue
        precio = a_float(t.get("lastPrice"), 0.0)
        if precio <= 0:
            continue
        mapa[tk] = {
            "ticker": tk, "symbol": sym, "precio": precio,
            "cambio_24h": round(a_float(t.get("priceChangePercent"), 0.0), 2),
            "vol_usdt": round(a_float(t.get("quoteVolume"), 0.0), 2),
        }

    btc_var_5m = 0.0
    btc_24h = a_float((mapa.get("BTC") or {}).get("cambio_24h"), 0.0)
    kl_btc, base_btc = _request_klines_con_fallback(
        session, bases_klines, symbol="BTCUSDT", interval="5m", limit=4, timeout=4.5
    )
    if base_btc:
        bases_klines = [base_btc] + [b for b in bases_klines if b != base_btc]
    if isinstance(kl_btc, list) and len(kl_btc) >= 2:
        c_prev_btc = a_float(kl_btc[-2][4], 0.0)
        c_btc = a_float(kl_btc[-1][4], 0.0)
        if c_prev_btc > 0:
            btc_var_5m = round(((c_btc - c_prev_btc) / c_prev_btc) * 100.0, 2)

    escudo_btc_activo = (btc_var_5m <= cfg.escudo_btc_caida_5m_pct) or (btc_24h <= cfg.escudo_btc_caida_24h_pct)

    analisis_5m = {}
    lista_klines = [
        tk for tk in dict.fromkeys(normalizar_ticker(x) for x in (tickers_klines_5m or [])[:20])
        if tk and tk != "BTC" and tk in mapa
    ]
    klines_5m_ok = 0
    for tk in lista_klines:
        klines, base_ok = _request_klines_con_fallback(
            session, bases_klines, symbol=f"{tk}USDT", interval="5m", limit=40, timeout=4.5
        )
        if base_ok and base_ok != bases_klines[0]:
            bases_klines = [base_ok] + [b for b in bases_klines if b != base_ok]
        m_info = meta_por_ticker.get(tk) or {}
        ev = _evaluar_chispa_hibrida_5m(
            klines or [], cfg,
            bb_1h_pct=a_float(m_info.get("bb_1h_pct"), 0.0),
            ind_comp=a_float(m_info.get("indice_compresion"), 0.0),
            origen_fase=str(m_info.get("fase_origen") or "ROJO"),
            vol_min_override=a_float(m_info.get("vol_min_relevo"), 0.0),
            taker_min_override=a_float(m_info.get("taker_min_relevo"), 0.0),
            precio_gatillo=a_float(m_info.get("precio_gatillo"), 0.0),
        )
        # Punto 1: Telemetría de piso silencioso 15m solo cuando está habilitado
        piso_15m = {"piso_15m_ok": False, "rango_15m_pct": 99.0, "spread_ma_15m_pct": 99.0, "detalle": ""}
        if cfg.activar_piso_silencioso_15m:
            kl_15m, _ = _request_klines_con_fallback(
                session, bases_klines, symbol=f"{tk}USDT", interval="15m", limit=102, timeout=4.5
            )
            piso_15m = _evaluar_piso_silencioso_15m(kl_15m, cfg)
            ev["piso_15m_ok"] = piso_15m["piso_15m_ok"]
            ev["rango_15m_pct"] = piso_15m["rango_15m_pct"]
            ev["spread_ma_15m_pct"] = piso_15m["spread_ma_15m_pct"]
            if piso_15m["piso_15m_ok"]:
                ev["detalle"] = f"{ev['detalle']} | {piso_15m['detalle']}"

        if ev.get("velas_ok"):
            klines_5m_ok += 1
        analisis_5m[tk] = ev

    return {
        "mapa": mapa, "analisis_5m": analisis_5m, "btc_var_5m": btc_var_5m, "btc_var_24h": btc_24h,
        "escudo_btc_activo": escudo_btc_activo, "live_ok": bool(mapa),
        "klines_5m_ok": klines_5m_ok, "klines_5m_total": len(lista_klines),
    }


def actualizar_observacion_post_cierre(aprendizaje: dict, mapa_mercado: dict) -> int:
    cierres = aprendizaje.get("historial_cierres") or []
    actualizados = 0
    for c in cierres:
        if not isinstance(c, dict):
            continue
        tk = normalizar_ticker(c.get("ticker"))
        p_sal = a_float(c.get("precio_salida"), 0.0)
        if not tk or p_sal <= 0:
            continue
        m = mapa_mercado.get(tk) or {}
        p_vivo = a_float(m.get("precio"), 0.0)
        if p_vivo <= 0:
            continue
        var_post = round(((p_vivo - p_sal) / p_sal) * 100.0, 2)
        pico_post = max(a_float(c.get("pico_post_cierre"), p_sal), p_vivo, p_sal)
        c["precio_post"] = p_vivo
        c["var_post_pct"] = var_post
        c["pico_post_cierre"] = pico_post
        pnl_op = a_float(c.get("pnl_usd"), 0.0)
        if pnl_op <= 0:
            if var_post <= -0.35:
                c["veredicto_post"] = f"NOS_SALVO_CORTE ({var_post:+.2f}%)"
            elif var_post >= 1.50:
                c["veredicto_post"] = f"REBOTO_POST_CORTE ({var_post:+.2f}%)"
            else:
                c["veredicto_post"] = f"LATERAL_POST_CORTE ({var_post:+.2f}%)"
        else:
            if var_post <= -0.35:
                c["veredicto_post"] = f"BUENA_TOMA ({var_post:+.2f}%)"
            elif var_post >= 1.50:
                c["veredicto_post"] = f"SIGUIO_SUBIENDO ({var_post:+.2f}%)"
            else:
                c["veredicto_post"] = f"ESTABLE_POST_CIERRE ({var_post:+.2f}%)"
        actualizados += 1
    return actualizados


def evaluar_tolerancia_cero_y_trailing(
    precio_entrada: float, pico_subida: float, precio_actual: float,
    precio_anterior: float, cfg: ConfiguracionCarrilRapido,
    soporte_inicial: float = 0.0, es_piso_15m: bool = False, fraccion_viva: float = 1.0,
) -> dict:
    if precio_entrada <= 0 or precio_actual <= 0:
        return {
            "stop_activo": 0.0, "debe_cerrar": False, "es_parcial_50": False,
            "motivo_cierre": "", "tipo_salida": "", "etapa": "SIN_DATOS",
            "max_subida_pct": 0.0, "retroceso_pico_pct": 0.0, "rend_neto_pct": 0.0,
        }

    fee_pct = cfg.comision_ida_vuelta_pct
    max_subida_bruta_pct = max(0.0, ((pico_subida - precio_entrada) / precio_entrada) * 100.0)
    retroceso_pico_pct = max(0.0, ((pico_subida - precio_actual) / pico_subida) * 100.0) if pico_subida > 0 else 0.0
    rend_bruto_pct = ((precio_actual - precio_entrada) / precio_entrada) * 100.0
    rend_neto_pct = rend_bruto_pct - fee_pct

    # Punto 2: Stop separado según origen de la entrada
    stop_pct_activo = cfg.stop_estructural_piso_pct if es_piso_15m else cfg.stop_perdida_max_pct
    stop_duro = precio_entrada * (1.0 - stop_pct_activo / 100.0)
    if 0 < soporte_inicial < precio_entrada and not es_piso_15m:
        dist_sop = ((precio_entrada - soporte_inicial) / precio_entrada) * 100.0
        if 0.20 <= dist_sop <= stop_pct_activo:
            stop_duro = max(stop_duro, soporte_inicial)

    en_tramo_protegido = max_subida_bruta_pct >= cfg.activacion_tolerancia_cero_pct
    en_tramo_3 = max_subida_bruta_pct >= cfg.umbral_expansion_tramo3_pct
    en_tramo_4 = max_subida_bruta_pct >= cfg.umbral_expansion_tramo4_pct

    # Punto 6: Colchón de slippage real en Tolerancia 0
    piso_bruto_tol_cero = fee_pct + cfg.blindaje_piso_real_neto_pct + cfg.colchon_slippage_tol_cero_pct
    piso_tol_cero = precio_entrada * (1.0 + piso_bruto_tol_cero / 100.0) if en_tramo_protegido else stop_duro

    if en_tramo_4:
        retroceso_gatillo = cfg.retroceso_pico_tramo4_pct
        tramo_tag = "TRAMO_4_EXPLOSION"
    elif en_tramo_3:
        retroceso_gatillo = cfg.retroceso_pico_tramo3_pct
        tramo_tag = "TRAMO_3_EXPANSION"
    else:
        # Punto 5: Si ya se tomó el 50% parcial, dar más aire al 50% restante
        retroceso_gatillo = (
            cfg.retroceso_pico_tramo2_remanente_pct
            if (cfg.activar_toma_parcial_50_50 and fraccion_viva <= 0.55)
            else cfg.retroceso_pico_tramo2_pct
        )
        tramo_tag = "TRAMO_2_REMANENTE" if fraccion_viva <= 0.55 else "TRAMO_2_PROTEGIDO"

    nivel_salida_pico = pico_subida * (1.0 - retroceso_gatillo / 100.0)
    stop_activo = max(stop_duro, piso_tol_cero, nivel_salida_pico if en_tramo_protegido else stop_duro)
    no_sigue_subiendo = (precio_anterior <= 0) or (precio_actual <= precio_anterior)

    if precio_actual <= stop_duro:
        tag_corte = "CORTE_PISO_ESTRUCTURAL" if es_piso_15m else "CORTE_ERROR_045"
        return {
            "stop_activo": round(stop_duro, 8), "debe_cerrar": True, "es_parcial_50": False,
            "motivo_cierre": f"Corte -{stop_pct_activo:.2f}% (Neto: {rend_neto_pct:+.2f}%)",
            "tipo_salida": tag_corte, "etapa": tag_corte,
            "max_subida_pct": round(max_subida_bruta_pct, 2), "retroceso_pico_pct": round(retroceso_pico_pct, 2),
            "rend_neto_pct": round(rend_neto_pct, 2),
        }

    if en_tramo_protegido and precio_actual <= piso_tol_cero:
        return {
            "stop_activo": round(stop_activo, 8), "debe_cerrar": True, "es_parcial_50": False,
            "motivo_cierre": f"Tolerancia 0 Real (+{cfg.blindaje_piso_real_neto_pct:.2f}% neto + colchón {cfg.colchon_slippage_tol_cero_pct:.2f}% | Pico +{max_subida_bruta_pct:.2f}%)",
            "tipo_salida": "TOLERANCIA_CERO_NETA", "etapa": "CIERRE_TOLERANCIA_0",
            "max_subida_pct": round(max_subida_bruta_pct, 2), "retroceso_pico_pct": round(retroceso_pico_pct, 2),
            "rend_neto_pct": round(rend_neto_pct, 2),
        }

    if en_tramo_protegido and retroceso_pico_pct >= retroceso_gatillo and no_sigue_subiendo:
        hacer_parcial = (
            cfg.activar_toma_parcial_50_50
            and tramo_tag == "TRAMO_2_PROTEGIDO"
            and fraccion_viva > 0.55
            and rend_neto_pct > 0.10
        )
        return {
            "stop_activo": round(stop_activo, 8), "debe_cerrar": True, "es_parcial_50": hacer_parcial,
            "motivo_cierre": (
                f"{'Toma Parcial 50% ' if hacer_parcial else 'Salida limpia '}[{tramo_tag}]: "
                f"subió +{max_subida_bruta_pct:.2f}% y retrocedió -{retroceso_pico_pct:.2f}% -> Neto {rend_neto_pct:+.2f}%"
            ),
            "tipo_salida": f"{'PARCIAL_50_' if hacer_parcial else 'TRAILING_'}{tramo_tag}",
            "etapa": "TOMA_PARCIAL_50" if hacer_parcial else "CIERRE_MAXIMO_PICO",
            "max_subida_pct": round(max_subida_bruta_pct, 2), "retroceso_pico_pct": round(retroceso_pico_pct, 2),
            "rend_neto_pct": round(rend_neto_pct, 2),
        }

    if en_tramo_4:
        etapa = f"EXPLOSIÓN +8% (+{max_subida_bruta_pct:.2f}% | trailing -{cfg.retroceso_pico_tramo4_pct:.2f}%)"
    elif en_tramo_3:
        etapa = f"EXPANSIÓN (+{max_subida_bruta_pct:.2f}% | trailing -{cfg.retroceso_pico_tramo3_pct:.2f}%)"
    elif en_tramo_protegido:
        etapa = f"TOL.0 ACTIVA (+{max_subida_bruta_pct:.2f}% | trailing -{retroceso_gatillo:.2f}%)"
    else:
        etapa = f"DESPEGUE (corte -{stop_pct_activo:.2f}% | tol.0 al +{cfg.activacion_tolerancia_cero_pct:.2f}%)"

    return {
        "stop_activo": round(stop_activo, 8), "debe_cerrar": False, "es_parcial_50": False,
        "motivo_cierre": "", "tipo_salida": "", "etapa": etapa,
        "max_subida_pct": round(max_subida_bruta_pct, 2), "retroceso_pico_pct": round(retroceso_pico_pct, 2),
        "rend_neto_pct": round(rend_neto_pct, 2),
    }


def sanitizar_aprendizaje_rojo(aprendizaje_prev: dict, reset_total: bool = False) -> dict:
    traders_validos = [f"TRADER_ROJO_{n}" for n in (1, 2, 3)]
    if reset_total or not isinstance(aprendizaje_prev, dict):
        return {
            "trades_cerrados": 0, "ganadoras": 0, "perdedoras": 0, "pnl_cerrado_sprint_usd": 0.0,
            "pnl_cerrado_por_trader": {t: 0.0 for t in traders_validos},
            "deuda_recuperacion_trader": {t: 0.0 for t in traders_validos},
            "aprendizaje_por_moneda": {}, "perfil_ganadoras": {},
            "historial_cierres": [], "bitacora_perdidas_y_acciones": [], "rechazos_microestructura": [],
        }

    historial_limpio = [
        c for c in (aprendizaje_prev.get("historial_cierres") or [])
        if isinstance(c, dict) and str(c.get("trader") or "").startswith("TRADER_ROJO_")
        and bool(c.get("hora_cierre")) and bool(normalizar_ticker(c.get("ticker")))
    ]
    bitacora_limpia = [
        b for b in (aprendizaje_prev.get("bitacora_perdidas_y_acciones") or [])
        if isinstance(b, dict) and str(b.get("trader") or "").startswith("TRADER_ROJO_")
        and bool(b.get("hora")) and bool(normalizar_ticker(b.get("ticker")))
    ]
    rechazos_micro_limpios = [
        r for r in (aprendizaje_prev.get("rechazos_microestructura") or [])
        if isinstance(r, dict) and bool(r.get("hora")) and bool(normalizar_ticker(r.get("ticker")))
    ][:100]

    pnl_por_tr = {t: 0.0 for t in traders_validos}
    deuda_por_tr = {t: 0.0 for t in traders_validos}
    perfil_ganadoras = {}
    ganadoras = 0
    perdedoras = 0
    pnl_total = 0.0

    for c in reversed(historial_limpio):
        tid = str(c.get("trader") or "")
        tk = normalizar_ticker(c.get("ticker"))
        pnl = round(a_float(c.get("pnl_usd"), 0.0), 2)
        max_sub = a_float(c.get("max_subida_pct"), 0.0)
        pnl_total = round(pnl_total + pnl, 2)
        if tid in pnl_por_tr:
            pnl_por_tr[tid] = round(pnl_por_tr[tid] + pnl, 2)
        if pnl > 0:
            ganadoras += 1
            if tid in deuda_por_tr and deuda_por_tr[tid] > 0:
                deuda_por_tr[tid] = round(max(0.0, deuda_por_tr[tid] - pnl), 2)
            if tk:
                pg = perfil_ganadoras.setdefault(tk, {"ganadas": 0, "subidas_10pct": 0, "subidas_20pct": 0, "mejor_pico_pct": 0.0, "pnl_acum_usd": 0.0})
                pg["ganadas"] += 1
                if max_sub >= 10.0:
                    pg["subidas_10pct"] += 1
                if max_sub >= 20.0:
                    pg["subidas_20pct"] += 1
                pg["mejor_pico_pct"] = round(max(pg["mejor_pico_pct"], max_sub), 2)
                pg["pnl_acum_usd"] = round(pg["pnl_acum_usd"] + pnl, 2)
        else:
            perdedoras += 1
            if tid in deuda_por_tr:
                deuda_por_tr[tid] = round(deuda_por_tr[tid] + abs(pnl), 2)

    por_moneda_limpio = {}
    for tk, info in (aprendizaje_prev.get("aprendizaje_por_moneda") or {}).items():
        tk_norm = normalizar_ticker(tk)
        if tk_norm and isinstance(info, dict):
            por_moneda_limpio[tk_norm] = dict(info)

    apr = dict(aprendizaje_prev)
    apr["trades_cerrados"] = len(historial_limpio)
    apr["ganadoras"] = ganadoras
    apr["perdedoras"] = perdedoras
    apr["pnl_cerrado_sprint_usd"] = pnl_total
    apr["pnl_cerrado_por_trader"] = pnl_por_tr
    apr["deuda_recuperacion_trader"] = deuda_por_tr
    apr["aprendizaje_por_moneda"] = por_moneda_limpio
    apr["perfil_ganadoras"] = perfil_ganadoras
    apr["historial_cierres"] = historial_limpio
    apr["bitacora_perdidas_y_acciones"] = bitacora_limpia
    apr["rechazos_microestructura"] = rechazos_micro_limpios
    return apr


def _bonus_experiencia_ganadora(tk: str, aprendizaje: dict) -> float:
    pg = (aprendizaje.get("perfil_ganadoras") or {}).get(tk) or {}
    if not pg:
        return 0.0
    bonus = min(6.0, a_float(pg.get("ganadas"), 0.0) * 2.0)
    bonus += min(6.0, a_float(pg.get("subidas_10pct"), 0.0) * 3.0)
    bonus += min(8.0, a_float(pg.get("subidas_20pct"), 0.0) * 4.0)
    return round(bonus, 1)


def _moneda_en_enfriamiento_o_vetada(
    tk: str, aprendizaje: dict, cfg: ConfiguracionCarrilRapido, ahora_ts: float, es_prioritaria: bool = False
) -> tuple:
    penal = (aprendizaje.get("aprendizaje_por_moneda") or {}).get(tk) or {}
    cortes_prev = int(a_float(penal.get("cortes_contra"), 0))
    if cortes_prev >= cfg.max_cortes_veto_moneda or "VETADA" in str(penal.get("regla_aprendida") or "").upper():
        return True, f"VETADA ({cortes_prev}/{cfg.max_cortes_veto_moneda} cortes)"

    # Punto 3: Si es prioritaria del radar y lleva solo 1 corte, permitir 1 re-intento tras enfriamiento corto
    if es_prioritaria and cortes_prev == 1:
        ultimo_corte_epoch = a_float(penal.get("ultimo_corte_epoch"), 0.0)
        if ultimo_corte_epoch > 0:
            restante_min = (cfg.enfriamiento_reintento_prioritaria_min * 60.0 - (ahora_ts - ultimo_corte_epoch)) / 60.0
            if restante_min > 0:
                return True, f"Re-intento en {restante_min:.0f}m"
        return False, ""

    hoy_art = fecha_art_str()
    if str(penal.get("ultimo_corte_fecha_art") or "") == hoy_art:
        return True, f"Pausa diaria ({hoy_art})"

    ultimo_corte_epoch = a_float(penal.get("ultimo_corte_epoch"), 0.0)
    if ultimo_corte_epoch > 0:
        restante_min = (cfg.enfriamiento_corte_min * 60.0 - (ahora_ts - ultimo_corte_epoch)) / 60.0
        if restante_min > 0:
            return True, f"Enfriando {restante_min:.0f}m"
    return False, ""


def _registrar_cierre_operacion(
    aprendizaje: dict, trader_id: str, ticker: str, precio_entrada: float, pico_subida: float,
    precio_salida: float, pnl_neto_usd: float, rend_neto_pct: float, tipo_salida: str,
    detalle: str, ts_art: str, cfg: ConfiguracionCarrilRapido,
):
    max_subida_pct = round(max(0.0, ((pico_subida - precio_entrada) / precio_entrada) * 100.0), 2) if precio_entrada > 0 else 0.0
    es_ganancia = pnl_neto_usd > 0

    aprendizaje["trades_cerrados"] = int(a_float(aprendizaje.get("trades_cerrados"), 0)) + 1
    if es_ganancia:
        aprendizaje["ganadoras"] = int(a_float(aprendizaje.get("ganadoras"), 0)) + 1
    else:
        aprendizaje["perdedoras"] = int(a_float(aprendizaje.get("perdedoras"), 0)) + 1

    aprendizaje["pnl_cerrado_sprint_usd"] = round(a_float(aprendizaje.get("pnl_cerrado_sprint_usd"), 0.0) + pnl_neto_usd, 2)
    pnl_tr = aprendizaje.setdefault("pnl_cerrado_por_trader", {})
    pnl_tr[trader_id] = round(a_float(pnl_tr.get(trader_id), 0.0) + pnl_neto_usd, 2)

    if not es_ganancia:
        deudas = aprendizaje.setdefault("deuda_recuperacion_trader", {})
        deudas[trader_id] = round(a_float(deudas.get(trader_id), 0.0) + abs(pnl_neto_usd), 2)

        por_moneda = aprendizaje.setdefault("aprendizaje_por_moneda", {})
        info_m = dict(por_moneda.get(ticker) or {})
        cortes = int(a_float(info_m.get("cortes_contra"), 0)) + 1
        info_m["cortes_contra"] = cortes
        info_m["ultimo_corte_epoch"] = time.time()
        info_m["ultimo_corte_fecha_art"] = fecha_art_str()
        info_m["regla_aprendida"] = (
            f"VETADA tras {cortes} cortes ({rend_neto_pct:+.2f}%)"
            if cortes >= cfg.max_cortes_veto_moneda
            else f"Re-intento {cfg.enfriamiento_reintento_prioritaria_min:.0f}m (prioritarias) / Pausa {cfg.enfriamiento_corte_min:.0f}m ({cortes}/{cfg.max_cortes_veto_moneda})"
        )
        por_moneda[ticker] = info_m

        bitacora = aprendizaje.setdefault("bitacora_perdidas_y_acciones", [])
        bitacora.insert(0, {
            "hora": ts_art, "trader": trader_id, "ticker": ticker,
            "precio_entrada": precio_entrada, "pico": pico_subida,
            "precio_corte": precio_salida, "var_pct": rend_neto_pct,
            "pnl_usd": round(pnl_neto_usd, 2),
            "aprendizaje": f"{detalle} | {info_m['regla_aprendida']}",
        })
        del bitacora[100:]
    else:
        deudas = aprendizaje.setdefault("deuda_recuperacion_trader", {})
        if a_float(deudas.get(trader_id), 0.0) > 0:
            deudas[trader_id] = round(max(0.0, a_float(deudas.get(trader_id), 0.0) - pnl_neto_usd), 2)

        perfil = aprendizaje.setdefault("perfil_ganadoras", {})
        pg = dict(perfil.get(ticker) or {"ganadas": 0, "subidas_10pct": 0, "subidas_20pct": 0, "mejor_pico_pct": 0.0, "pnl_acum_usd": 0.0})
        pg["ganadas"] = int(a_float(pg.get("ganadas"), 0)) + 1
        if max_subida_pct >= 10.0:
            pg["subidas_10pct"] = int(a_float(pg.get("subidas_10pct"), 0)) + 1
        if max_subida_pct >= 20.0:
            pg["subidas_20pct"] = int(a_float(pg.get("subidas_20pct"), 0)) + 1
        pg["mejor_pico_pct"] = round(max(a_float(pg.get("mejor_pico_pct"), 0.0), max_subida_pct), 2)
        pg["pnl_acum_usd"] = round(a_float(pg.get("pnl_acum_usd"), 0.0) + pnl_neto_usd, 2)
        perfil[ticker] = pg

    historial = aprendizaje.setdefault("historial_cierres", [])
    historial.insert(0, {
        "hora_cierre": ts_art, "trader": trader_id, "ticker": ticker,
        "tipo_salida": tipo_salida, "precio_entrada": precio_entrada,
        "pico_subida": pico_subida, "max_subida_pct": max_subida_pct,
        "precio_salida": precio_salida, "rend_pct": rend_neto_pct,
        "pnl_usd": round(pnl_neto_usd, 2), "detalle": detalle,
        "precio_post": precio_salida, "var_post_pct": 0.0,
        "pico_post_cierre": precio_salida, "veredicto_post": "AUDITADO_POST_SALIDA",
    })
    del historial[150:]


def _capital_dinamico_cupo(nombre_tr: str, aprendizaje: dict, cfg: ConfiguracionCarrilRapido) -> float:
    pnl_acum = a_float((aprendizaje.get("pnl_cerrado_por_trader") or {}).get(nombre_tr), 0.0)
    return round(max(cfg.asignacion_base_trader_usd * 0.5, cfg.asignacion_base_trader_usd + pnl_acum), 2)


def _es_moneda_prioritaria_radar(item: dict) -> bool:
    if not isinstance(item, dict):
        return False
    return bool(
        item.get("es_lista_activa")
        or item.get("salto_verde_rojo")
        or "POOL_VERDE" in str(item.get("origen_jefe") or "").upper()
        or "BYPASS_E4" in str(item.get("origen_jefe") or "").upper()
    )


def _seleccionar_y_ordenar_3_relevos(
    relevos_previos: list, colchon_jefe: list, tickers_excluidos: set,
    analisis_5m: dict, aprendizaje: dict, cfg: ConfiguracionCarrilRapido, ahora_ts: float,
) -> list:
    mapa_jefe = {c["ticker"]: c for c in (colchon_jefe or []) if c.get("ticker")}
    elegidos = []
    vistos = set(tickers_excluidos)

    for tk_prev in (relevos_previos or []):
        tk = normalizar_ticker(tk_prev)
        if not tk or tk in vistos or tk not in mapa_jefe:
            continue
        es_prio = _es_moneda_prioritaria_radar(mapa_jefe[tk])
        bloq, _ = _moneda_en_enfriamiento_o_vetada(tk, aprendizaje, cfg, ahora_ts, es_prioritaria=es_prio)
        if bloq:
            continue
        cand = dict(mapa_jefe[tk])
        a5 = analisis_5m.get(tk) or {}
        if a5.get("estado_grafico") in ("RECHAZO_5M", "EXTENDIDA"):
            continue
        cand["bonus_ganadora"] = _bonus_experiencia_ganadora(tk, aprendizaje)
        cand["calor_relevo"] = a_float(a5.get("calor_relevo"), 10.0)
        cand["estado_5m"] = a5.get("estado_grafico", "COMPRESION_LISTA")
        cand["disparo_ok"] = bool(a5.get("disparo_quirurgico_ok"))
        cand["salto_verde_rojo"] = bool(a5.get("salto_verde_rojo"))
        cand["piso_15m_ok"] = bool(a5.get("piso_15m_ok"))
        elegidos.append(cand)
        vistos.add(tk)
        if len(elegidos) >= cfg.relevos_por_trader:
            break

    for cand_jefe in (colchon_jefe or []):
        if len(elegidos) >= cfg.relevos_por_trader:
            break
        tk = cand_jefe["ticker"]
        if tk in vistos:
            continue
        es_prio = _es_moneda_prioritaria_radar(cand_jefe)
        bloq, _ = _moneda_en_enfriamiento_o_vetada(tk, aprendizaje, cfg, ahora_ts, es_prioritaria=es_prio)
        if bloq:
            continue
        if a_float(cand_jefe.get("var_24h"), 0.0) > cfg.techo_cambio_24h_entrada_pct:
            continue
        a5 = analisis_5m.get(tk) or {}
        if a5.get("estado_grafico") in ("RECHAZO_5M", "EXTENDIDA"):
            continue
        cand = dict(cand_jefe)
        cand["bonus_ganadora"] = _bonus_experiencia_ganadora(tk, aprendizaje)
        cand["calor_relevo"] = a_float(a5.get("calor_relevo"), 10.0)
        cand["estado_5m"] = a5.get("estado_grafico", "COMPRESION_LISTA")
        cand["disparo_ok"] = bool(a5.get("disparo_quirurgico_ok"))
        cand["salto_verde_rojo"] = bool(a5.get("salto_verde_rojo"))
        cand["piso_15m_ok"] = bool(a5.get("piso_15m_ok"))
        elegidos.append(cand)
        vistos.add(tk)

    elegidos.sort(
        key=lambda x: (
            -int(x.get("disparo_ok", False)),
            -int(x.get("es_lista_activa", False)),
            -int(x.get("piso_15m_ok", False)),
            -int(x.get("salto_verde_rojo", False)),
            -(a_float(x.get("calor_relevo"), 0.0) + a_float(x.get("bonus_ganadora"), 0.0)),
            x.get("rank_jefe", 99),
        )
    )
    return elegidos[:cfg.relevos_por_trader]


def _formatear_relevos_detalle(relevos_vivos: list, mapa_mercado: dict) -> tuple:
    detalle = []
    partes = []
    for idx, r in enumerate(relevos_vivos):
        tk = r.get("ticker", "")
        p_live = a_float((mapa_mercado.get(tk) or {}).get("precio"), a_float(r.get("precio_actual"), 0.0))
        est_5m = r.get("estado_5m", "COMPRESION_LISTA")
        calor = a_float(r.get("calor_relevo"), 0.0)
        bonus_g = a_float(r.get("bonus_ganadora"), 0.0)
        piso_tag = "•P15" if r.get("piso_15m_ok") else ""
        detalle.append({
            "puesto": f"Relevo #{idx+1}", "ticker": tk, "estado_5m": est_5m,
            "calor": calor, "bonus_ganadora": bonus_g, "precio": p_live,
            "piso_15m_ok": bool(r.get("piso_15m_ok")),
            "precio_gatillo": a_float(r.get("precio_gatillo"), 0.0),
            "vol_min_relevo": a_float(r.get("vol_min_relevo"), 0.0),
            "taker_min_relevo": a_float(r.get("taker_min_relevo"), 0.0),
            "condicion_entrada": r.get("condicion_entrada", ""),
            "expira_en": r.get("expira_en", ""),
        })
        tag_g = f"+G{bonus_g:.0f}" if bonus_g > 0 else ""
        partes.append(f"R{idx+1}:{tk}[{est_5m}:{calor:.0f}{tag_g}{piso_tag}]")
    return detalle, (" | ".join(partes) or "Reponiendo relevos")


def gestionar_3_francotiradores_relevo_caliente(
    traders_previos: list, colchon_jefe: list, mapa_mercado: dict, analisis_5m: dict,
    escudo_btc_activo: bool, aprendizaje: dict, ts_art: str, cfg: ConfiguracionCarrilRapido,
    session: requests.Session = None,
) -> tuple:
    prev_por_nombre = {str(t.get("trader")): t for t in (traders_previos or []) if isinstance(t, dict) and t.get("trader")}
    ahora_ts = time.time()
    hubo_evento = False

    tickers_en_posicion = set()
    tickers_reservados_relevo = set()
    traders_salida = [None] * cfg.traders_rapidos

    for i in range(cfg.traders_rapidos):
        nombre_tr = f"TRADER_ROJO_{i + 1}"
        prev = prev_por_nombre.get(nombre_tr) or {}
        deuda_tr = a_float((aprendizaje.get("deuda_recuperacion_trader") or {}).get(nombre_tr), 0.0)
        relevos_prev_tks = [normalizar_ticker(x) for x in (prev.get("cola_cupo") or []) if normalizar_ticker(x)]

        tk_actual = normalizar_ticker(prev.get("ticker"))
        p_ent = a_float(prev.get("precio_entrada"), 0.0)
        fraccion_viva = a_float(prev.get("fraccion_viva"), 1.0 if (tk_actual and p_ent > 0) else 0.0)
        es_piso_prev = bool(prev.get("es_piso_15m", False))
        estado_prev = str(prev.get("estado") or "")

        esta_abierta = (
            bool(tk_actual) and p_ent > 0 and fraccion_viva > 0.01
            and estado_prev.startswith(("OPERANDO", "DISPARO_", "RELEVO_INMEDIATO"))
        )

        cerro_en_este_tick = False
        nota_relevo = ""

        if esta_abierta:
            m = mapa_mercado.get(tk_actual) or {}
            p_prev = a_float(prev.get("precio_actual"), p_ent)
            p_act = a_float(m.get("precio"), p_prev)
            var_24h = a_float(m.get("cambio_24h"), a_float(prev.get("var_24h"), 0.0))
            pico = max(a_float(prev.get("pico_subida"), p_ent), p_act, p_ent)
            sop_raw = a_float(prev.get("soporte_compresion"), 0.0)
            soporte_ini = sop_raw if 0 < sop_raw < p_ent else 0.0
            asig_usd = a_float(prev.get("asignacion_usd"), _capital_dinamico_cupo(nombre_tr, aprendizaje, cfg))

            eval_sal = evaluar_tolerancia_cero_y_trailing(
                p_ent, pico, p_act, p_prev, cfg, soporte_ini,
                es_piso_15m=es_piso_prev, fraccion_viva=fraccion_viva,
            )
            rend_neto_pct = eval_sal["rend_neto_pct"]

            if eval_sal["debe_cerrar"]:
                if eval_sal.get("es_parcial_50"):
                    frac_cierre = 0.5
                    frac_restante = round(max(0.0, fraccion_viva - frac_cierre), 2)
                    pnl_parcial = round((asig_usd * frac_cierre) * (rend_neto_pct / 100.0), 2)
                    _registrar_cierre_operacion(
                        aprendizaje, nombre_tr, tk_actual, p_ent, pico, p_act, pnl_parcial, rend_neto_pct,
                        eval_sal["tipo_salida"], eval_sal["motivo_cierre"], ts_art, cfg
                    )
                    fraccion_viva = frac_restante
                    hubo_evento = True
                else:
                    pnl_op = round((asig_usd * fraccion_viva) * (rend_neto_pct / 100.0), 2)
                    _registrar_cierre_operacion(
                        aprendizaje, nombre_tr, tk_actual, p_ent, pico, p_act, pnl_op, rend_neto_pct,
                        eval_sal["tipo_salida"], eval_sal["motivo_cierre"], ts_art, cfg
                    )
                    hubo_evento = True
                    cerro_en_este_tick = True
                    nota_relevo = f"Relevo tras cierre {tk_actual} ({rend_neto_pct:+.2f}%)"
                    esta_abierta = False

            if esta_abierta:
                excl = tickers_en_posicion | tickers_reservados_relevo | {tk_actual}
                relevos_vivos = _seleccionar_y_ordenar_3_relevos(
                    relevos_prev_tks, colchon_jefe, excl, analisis_5m, aprendizaje, cfg, ahora_ts
                )
                for r in relevos_vivos:
                    tickers_reservados_relevo.add(r["ticker"])
                tickers_en_posicion.add(tk_actual)

                pnl_vivo = round((asig_usd * fraccion_viva) * (rend_neto_pct / 100.0), 2)
                relevos_det, cola_str = _formatear_relevos_detalle(relevos_vivos, mapa_mercado)

                traders_salida[i] = {
                    "trader": nombre_tr, "ranking_opcion": i + 1,
                    "estado": f"OPERANDO_SIN_TECHO ({eval_sal['etapa']})",
                    "estado_grafico": "IGNICION_ACTIVA", "ticker": tk_actual, "symbol": f"{tk_actual}USDT",
                    "pct_vivo": f"{int(fraccion_viva * 100)}%", "fraccion_viva": fraccion_viva,
                    "es_piso_15m": es_piso_prev,
                    "fase": prev.get("fase", "ROJO"),
                    "score": a_float(prev.get("score"), 85.0), "alineacion_5m": prev.get("alineacion_5m", "3/4+"),
                    "lectura_tecnica_5m": f"Pico=+{eval_sal['max_subida_pct']:.2f}% | Retroceso={eval_sal['retroceso_pico_pct']:.2f}% | Neto={rend_neto_pct:+.2f}%",
                    "microestructura": prev.get("microestructura") or {},
                    "deuda_recuperacion_usd": a_float((aprendizaje.get("deuda_recuperacion_trader") or {}).get(nombre_tr), 0.0),
                    "precio_entrada": p_ent, "soporte_compresion": soporte_ini, "pico_subida": pico,
                    "max_subida_pct": eval_sal["max_subida_pct"], "retroceso_pico_pct": eval_sal["retroceso_pico_pct"],
                    "rend_actual_pct": rend_neto_pct, "precio_actual": p_act, "stop_loss": eval_sal["stop_activo"],
                    "pnl_vivo_usd": pnl_vivo, "cola_cupo": [r["ticker"] for r in relevos_vivos],
                    "relevos_detalle": relevos_det, "siguiente_relevo": cola_str,
                    "asignacion_usd": asig_usd, "var_24h": var_24h,
                }
                continue

        excl = tickers_en_posicion | tickers_reservados_relevo
        if cerro_en_este_tick and tk_actual:
            excl = excl | {tk_actual}

        relevos_vivos = _seleccionar_y_ordenar_3_relevos(
            relevos_prev_tks, colchon_jefe, excl, analisis_5m, aprendizaje, cfg, ahora_ts
        )

        elegido_disparo = None
        micro_elegido = {}
        bloqueo_micro_msg = ""

        if not escudo_btc_activo:
            for r in relevos_vivos:
                m_r = mapa_mercado.get(r["ticker"]) or {}
                var_r = a_float(m_r.get("cambio_24h"), a_float(r.get("var_24h"), 0.0))
                p_r = a_float(m_r.get("precio"), a_float(r.get("precio_actual"), 0.0))
                vol24_r = a_float(m_r.get("vol_usdt"), 0.0)
                if (
                    r.get("disparo_ok")
                    and var_r <= cfg.techo_cambio_24h_entrada_pct
                    and p_r > 0
                    and (vol24_r >= cfg.min_vol_usdt_24h)
                ):
                    micro = evaluar_microestructura_vivo(session, f"{r['ticker']}USDT", cfg)
                    if (not cfg.activar_filtro_microestructura) or micro.get("micro_ok"):
                        elegido_disparo = r
                        micro_elegido = micro
                        break
                    else:
                        bloqueo_micro_msg = f"MICRO_BLOQ {r['ticker']}: {micro.get('detalle', '')}"
                        bloq_list = aprendizaje.setdefault("rechazos_microestructura", [])
                        bloq_list.insert(0, {"hora": ts_art, "trader": nombre_tr, "ticker": r["ticker"], **micro})
                        del bloq_list[100:]
                        print(f"🛡️ [{ts_art}] {nombre_tr} {bloqueo_micro_msg}", flush=True)

        if elegido_disparo is not None:
            hubo_evento = True
            tk_nuevo = elegido_disparo["ticker"]
            tickers_en_posicion.add(tk_nuevo)
            m_n = mapa_mercado.get(tk_nuevo) or {}
            p_ent_nuevo = a_float(m_n.get("precio"), a_float(elegido_disparo.get("precio_actual"), 0.0))
            sop_raw_n = a_float(elegido_disparo.get("soporte_compresion"), 0.0)
            sop_nuevo = sop_raw_n if 0 < sop_raw_n < p_ent_nuevo else 0.0
            es_piso_n = bool(elegido_disparo.get("piso_15m_ok", False))
            eval_ini = evaluar_tolerancia_cero_y_trailing(
                p_ent_nuevo, p_ent_nuevo, p_ent_nuevo, p_ent_nuevo, cfg, sop_nuevo, es_piso_15m=es_piso_n
            )
            asig_usd = _capital_dinamico_cupo(nombre_tr, aprendizaje, cfg)
            pnl_ini_neto = round(asig_usd * (-cfg.comision_ida_vuelta_pct / 100.0), 2)
            a5_nuevo = analisis_5m.get(tk_nuevo) or {}
            es_salto_vr = bool(a5_nuevo.get("salto_verde_rojo") or elegido_disparo.get("salto_verde_rojo"))

            nuevos_3_relevos = _seleccionar_y_ordenar_3_relevos(
                [r["ticker"] for r in relevos_vivos if r["ticker"] != tk_nuevo],
                colchon_jefe, tickers_en_posicion | tickers_reservados_relevo,
                analisis_5m, aprendizaje, cfg, ahora_ts,
            )
            for r in nuevos_3_relevos:
                tickers_reservados_relevo.add(r["ticker"])

            relevos_det, cola_str = _formatear_relevos_detalle(nuevos_3_relevos, mapa_mercado)
            salto_lbl = " • ⚡SALTO_VERDE->ROJO" if es_salto_vr else ""
            piso_lbl = " • 🟢PISO_15M" if es_piso_n else ""
            tag_entrada = (
                f"RELEVO_INMEDIATO ({nota_relevo}{salto_lbl}{piso_lbl})"
                if cerro_en_este_tick
                else f"DISPARO_QUIRURGICO (Rank #{elegido_disparo.get('rank_jefe', 1)}{salto_lbl}{piso_lbl})"
            )
            micro_txt = micro_elegido.get("detalle", "")
            traders_salida[i] = {
                "trader": nombre_tr, "ranking_opcion": i + 1, "estado": tag_entrada,
                "estado_grafico": "SALTO_VERDE_ROJO" if es_salto_vr else "LISTA_DISPARO",
                "ticker": tk_nuevo, "symbol": f"{tk_nuevo}USDT", "pct_vivo": "100%", "fraccion_viva": 1.0,
                "es_piso_15m": es_piso_n,
                "fase": "SALTO_VERDE_ROJO" if es_salto_vr else "ROJO",
                "score": elegido_disparo["score"], "alineacion_5m": a5_nuevo.get("alineacion_txt", "3/4"),
                "lectura_tecnica_5m": f"{a5_nuevo.get('detalle', 'Chispa 5m confirmada')} | Micro: {micro_txt}",
                "microestructura": micro_elegido,
                "condicion_entrada": elegido_disparo.get("condicion_entrada", ""),
                "deuda_recuperacion_usd": deuda_tr, "precio_entrada": p_ent_nuevo,
                "soporte_compresion": sop_nuevo, "pico_subida": p_ent_nuevo,
                "max_subida_pct": 0.0, "retroceso_pico_pct": 0.0,
                "rend_actual_pct": round(-cfg.comision_ida_vuelta_pct, 2),
                "precio_actual": p_ent_nuevo, "stop_loss": eval_ini["stop_activo"],
                "pnl_vivo_usd": pnl_ini_neto, "cola_cupo": [r["ticker"] for r in nuevos_3_relevos],
                "relevos_detalle": relevos_det, "siguiente_relevo": cola_str,
                "asignacion_usd": asig_usd,
                "var_24h": a_float(m_n.get("cambio_24h"), a_float(elegido_disparo.get("var_24h"), 0.0)),
            }
        else:
            for r in relevos_vivos:
                tickers_reservados_relevo.add(r["ticker"])
            relevos_det, cola_str = _formatear_relevos_detalle(relevos_vivos, mapa_mercado)

            if escudo_btc_activo:
                est_txt = "ESCUDO_BTC_ACTIVO (Pausa entradas por caída BTC 5m/24h)"
            elif bloqueo_micro_msg:
                est_txt = f"EN_GUARDIA_3X3 ({bloqueo_micro_msg})"
            elif relevos_vivos:
                top_r = relevos_vivos[0]
                est_txt = f"EN_GUARDIA_3X3 (Apuntando R1 {top_r['ticker']} • Calor {top_r['calor_relevo']:.0f})"
            else:
                est_txt = "ESPERANDO_COLCHON_JEFE"

            top_ref = relevos_vivos[0] if relevos_vivos else {}
            p_top = a_float((mapa_mercado.get(top_ref.get("ticker") or "") or {}).get("precio"), a_float(top_ref.get("precio_actual"), 0.0))
            traders_salida[i] = {
                "trader": nombre_tr, "ranking_opcion": i + 1, "estado": est_txt,
                "estado_grafico": top_ref.get("estado_5m", "COMPRESION_LISTA"),
                "ticker": top_ref.get("ticker", "—"),
                "symbol": f"{top_ref['ticker']}USDT" if top_ref.get("ticker") else "—",
                "pct_vivo": "0%", "fraccion_viva": 0.0, "es_piso_15m": False,
                "fase": top_ref.get("fase_origen", "ROJO"),
                "score": a_float(top_ref.get("score"), 0.0),
                "alineacion_5m": (analisis_5m.get(top_ref.get("ticker") or "") or {}).get("alineacion_txt", "—"),
                "lectura_tecnica_5m": f"3 Relevos en recámara: {cola_str}",
                "microestructura": {},
                "condicion_entrada": top_ref.get("condicion_entrada", ""),
                "deuda_recuperacion_usd": deuda_tr, "precio_entrada": 0.0,
                "soporte_compresion": a_float(top_ref.get("soporte_compresion"), 0.0),
                "pico_subida": 0.0, "max_subida_pct": 0.0, "retroceso_pico_pct": 0.0,
                "rend_actual_pct": 0.0, "precio_actual": p_top, "stop_loss": 0.0, "pnl_vivo_usd": 0.0,
                "cola_cupo": [r["ticker"] for r in relevos_vivos], "relevos_detalle": relevos_det,
                "siguiente_relevo": cola_str, "asignacion_usd": _capital_dinamico_cupo(nombre_tr, aprendizaje, cfg),
                "var_24h": a_float(top_ref.get("var_24h"), 0.0),
            }

    return traders_salida, hubo_evento


def vigilar_salidas_en_vivo(
    session: requests.Session,
    estado_actual: dict,
    cfg: ConfiguracionCarrilRapido,
) -> bool:
    traders = ((estado_actual.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or [])
    abiertos = [
        t for t in traders
        if isinstance(t, dict)
        and normalizar_ticker(t.get("ticker"))
        and a_float(t.get("precio_entrada"), 0.0) > 0
        and a_float(t.get("fraccion_viva"), 0.0) > 0.01
        and str(t.get("estado") or "").startswith(("OPERANDO", "DISPARO_", "RELEVO_INMEDIATO"))
    ]
    if not abiertos:
        return False

    precios_vivo = consultar_precios_rapidos_abiertas(session, [t["ticker"] for t in abiertos])
    if not precios_vivo:
        return False

    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    apr = ((estado_actual.get("vineta_4_aprendizaje_y_calculadora") or {}).get("aprendizaje") or {})
    cerro_algo = False

    for t in abiertos:
        tk = normalizar_ticker(t["ticker"])
        p_act = a_float(precios_vivo.get(tk), 0.0)
        if p_act <= 0:
            continue
        p_ent = a_float(t.get("precio_entrada"), 0.0)
        p_prev = a_float(t.get("precio_actual"), p_ent)
        pico = max(a_float(t.get("pico_subida"), p_ent), p_act, p_ent)
        sop_raw = a_float(t.get("soporte_compresion"), 0.0)
        soporte_ini = sop_raw if 0 < sop_raw < p_ent else 0.0
        asig_usd = a_float(t.get("asignacion_usd"), cfg.asignacion_base_trader_usd)
        frac = a_float(t.get("fraccion_viva"), 1.0)
        es_piso = bool(t.get("es_piso_15m", False))

        eval_sal = evaluar_tolerancia_cero_y_trailing(
            p_ent, pico, p_act, p_prev, cfg, soporte_ini,
            es_piso_15m=es_piso, fraccion_viva=frac,
        )
        rend_neto_pct = eval_sal["rend_neto_pct"]

        t["precio_actual"] = p_act
        t["pico_subida"] = pico
        t["max_subida_pct"] = eval_sal["max_subida_pct"]
        t["retroceso_pico_pct"] = eval_sal["retroceso_pico_pct"]
        t["rend_actual_pct"] = rend_neto_pct
        t["stop_loss"] = eval_sal["stop_activo"]

        if eval_sal["debe_cerrar"]:
            if eval_sal.get("es_parcial_50"):
                frac_cierre = 0.5
                frac_rest = round(max(0.0, frac - frac_cierre), 2)
                pnl_parcial = round((asig_usd * frac_cierre) * (rend_neto_pct / 100.0), 2)
                _registrar_cierre_operacion(
                    apr, t["trader"], tk, p_ent, pico, p_act, pnl_parcial, rend_neto_pct,
                    eval_sal["tipo_salida"], eval_sal["motivo_cierre"], ts_art, cfg
                )
                t["fraccion_viva"] = frac_rest
                t["pct_vivo"] = f"{int(frac_rest * 100)}%"
                t["pnl_vivo_usd"] = round((asig_usd * frac_rest) * (rend_neto_pct / 100.0), 2)
                t["estado"] = f"OPERANDO_SIN_TECHO (PARCIAL 50% TOMADO | trail -{cfg.retroceso_pico_tramo2_remanente_pct:.2f}%)"
                cerro_algo = True
                print(
                    f"🟢 [{ts_art}] PARCIAL 50% EN VIVO {t['trader']} {tk} @ {fmt_precio(p_act)} "
                    f"({rend_neto_pct:+.2f}% | {pnl_parcial:+.2f} USD)",
                    flush=True,
                )
            else:
                pnl_op = round((asig_usd * frac) * (rend_neto_pct / 100.0), 2)
                _registrar_cierre_operacion(
                    apr, t["trader"], tk, p_ent, pico, p_act, pnl_op, rend_neto_pct,
                    eval_sal["tipo_salida"], eval_sal["motivo_cierre"], ts_art, cfg
                )
                t["estado"] = f"CERRADA_VIVO ({eval_sal['tipo_salida']})"
                t["fraccion_viva"] = 0.0
                t["pct_vivo"] = "0%"
                t["pnl_vivo_usd"] = 0.0
                t["precio_entrada"] = 0.0
                cerro_algo = True
                print(
                    f"⚡ [{ts_art}] SALIDA EN VIVO {t['trader']} {tk} @ {fmt_precio(p_act)} "
                    f"({rend_neto_pct:+.2f}% | {pnl_op:+.2f} USD) • {eval_sal['tipo_salida']}",
                    flush=True,
                )
        else:
            t["pnl_vivo_usd"] = round((asig_usd * frac) * (rend_neto_pct / 100.0), 2)
            t["estado"] = f"OPERANDO_SIN_TECHO ({eval_sal['etapa']})"

    estado_actual["actualizado_art"] = ts_art
    pnl_cerrado = a_float(apr.get("pnl_cerrado_sprint_usd"), 0.0)
    pnl_flotante = round(sum(a_float(x.get("pnl_vivo_usd")) for x in traders), 2)
    calc = (estado_actual.get("vineta_4_aprendizaje_y_calculadora") or {}).get("calculadora_meta") or {}
    calc["pnl_cerrado_sprint_usd"] = pnl_cerrado
    calc["pnl_flotante_vivo_usd"] = pnl_flotante
    calc["pnl_neto_semana_usd"] = round(pnl_cerrado + pnl_flotante, 2)
    estado_actual["vineta_5_ejecucion_pre_gatillo_y_ganancias"] = {"historial_cierres": apr.get("historial_cierres") or []}
    estado_actual["vineta_7_bitacora_perdidas_ia"] = {"registros": apr.get("bitacora_perdidas_y_acciones") or []}
    escribir_json_atomico(cfg.archivo_salida_trader, estado_actual)
    return cerro_algo


def construir_resumen_ejecutivo_html(est: dict, cfg: ConfiguracionCarrilRapido) -> str:
    ts_art = html.escape(str(est.get("actualizado_art") or ""))
    apr = ((est.get("vineta_4_aprendizaje_y_calculadora") or {}).get("aprendizaje") or {})
    rojas = (est.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
    cierres = (est.get("vineta_5_ejecucion_pre_gatillo_y_ganancias") or {}).get("historial_cierres") or []
    pnl_por_tr = apr.get("pnl_cerrado_por_trader") or {}
    fuentes = est.get("fuentes_vivo") or {}

    cobrado_3_tr = round(sum(a_float(pnl_por_tr.get(t.get("trader")), 0.0) for t in rojas), 2)
    vivo_3_tr = round(sum(a_float(t.get("pnl_vivo_usd"), 0.0) for t in rojas), 2)
    acumulado_total = round(cobrado_3_tr + vivo_3_tr, 2)
    perdidas_3_tr = round(sum(
        a_float(c.get("pnl_usd"), 0.0) for c in cierres
        if str(c.get("trader") or "").startswith("TRADER_ROJO") and a_float(c.get("pnl_usd"), 0.0) < 0
    ), 2)

    meta = cfg.meta_semanal_usd
    meta_dia = cfg.meta_diaria_usd
    falta_meta = max(0.0, round(meta - acumulado_total, 2))
    btc_5m = a_float(fuentes.get("btc_var_5m"), 0.0)
    btc_24h = a_float(fuentes.get("btc_var_24h"), 0.0)
    escudo_txt = f"🛡️ ACTIVO (5m {btc_5m:+.2f}% | 24h {btc_24h:+.2f}%)" if fuentes.get("escudo_btc_activo") else f"✅ OK (5m {btc_5m:+.2f}% | 24h {btc_24h:+.2f}%)"
    kl_ok = int(a_float(fuentes.get("klines_5m_ok"), 0))
    kl_tot = int(a_float(fuentes.get("klines_5m_total"), 0))
    velas_txt = f"{kl_ok}/{kl_tot}" if kl_tot > 0 else "0/0"
    micro_modo = "ACTIVO" if cfg.activar_filtro_microestructura else "SOMBRA"

    bloque_top = [
        f"⚡ <b>CARRIL RÁPIDO RELEVO 3x3 + PISO 15M</b> • Capital: <b>${cfg.capital_rapido_usd:,.0f} USD</b> | BTC: <b>{escudo_txt}</b>",
        f"📡 <b>VELAS 5m:</b> <b>{velas_txt}</b> | Salida viva: <b>{cfg.poll_vivo_segundos:.1f}s</b> | Liq min: <b>${cfg.min_vol_usdt_24h/1e6:.1f}M</b>",
        f"🔬 <b>MICROESTRUCTURA ({micro_modo}):</b> Spread≤<b>{cfg.max_spread_pct:.2f}%</b> | Taker60s≥<b>{cfg.min_taker_60s_pct:.0f}%</b> | B/A≥<b>{cfg.min_bid_ask_ratio:.2f}</b>",
        f"🎯 <b>META SEMANAL: ${meta:,.2f} USDT</b> (<b>${meta_dia:,.2f}/día</b>)",
        f"💰 <b>ACUMULADO NETO: {acumulado_total:+.2f} USD</b> (Cobrado: {cobrado_3_tr:+.2f}$ | Vivo: {vivo_3_tr:+.2f}$)",
        (
            f"🛡️ <b>SALIDA V7.6:</b> Corte <b>-{cfg.stop_perdida_max_pct:.2f}%</b> (Piso15m <b>-{cfg.stop_estructural_piso_pct:.1f}%</b>) | "
            f"Tol.0 al <b>+{cfg.activacion_tolerancia_cero_pct:.2f}%</b> (+slip {cfg.colchon_slippage_tol_cero_pct:.2f}%) | Parcial <b>50/50</b>"
        ),
        f"📉 <b>PÉRDIDAS NETAS: {perdidas_3_tr:+.2f} USD</b> | ⏳ <b>FALTA META: ${falta_meta:,.2f} USD</b>",
    ]

    traders_lines = ["", "🎯 <b>FRANCOTIRADORES ROJOS + 3 RELEVOS EN RECÁMARA:</b>"]
    for t in rojas:
        tid = str(t.get("trader") or "")
        tot_t = round(a_float(pnl_por_tr.get(tid), 0.0) + a_float(t.get("pnl_vivo_usd"), 0.0), 2)
        color_emoji = "🔴" if tot_t < 0 else "🟢"
        tk = html.escape(str(t.get("ticker") or "—"))
        relevo_txt = html.escape(str(t.get("siguiente_relevo") or "—"))
        salto_badge = " ⚡<i>[SALTO VERDE→ROJO]</i>" if str(t.get("fase") or "") == "SALTO_VERDE_ROJO" else ""
        cond_txt = html.escape(str(t.get("condicion_entrada") or ""))
        micro = t.get("microestructura") or {}
        micro_line = ""
        if micro and micro.get("detalle"):
            micro_line = f"\n   ↳ <i>Micro entrada:</i> {html.escape(str(micro.get('detalle')))}"

        if str(t.get("estado") or "").startswith(("OPERANDO", "DISPARO_", "RELEVO_INMEDIATO")) and tk != "—":
            p_ent = fmt_precio(t.get("precio_entrada"))
            p_act = fmt_precio(t.get("precio_actual"))
            rend = a_float(t.get("rend_actual_pct"), 0.0)
            pico = a_float(t.get("max_subida_pct"), 0.0)
            pct_v = html.escape(str(t.get("pct_vivo") or "100%"))
            traders_lines.append(
                f"{color_emoji} <b>{html.escape(tid)}</b>: <b>{tot_t:+.2f} USD</b>{salto_badge} | "
                f"<code>{tk}</code> ({pct_v}) Ent <code>{p_ent}</code> → Act <code>{p_act}</code> (Neto <b>{rend:+.2f}%</b> | Pico +{pico:.2f}%){micro_line}\n"
                f"   ↳ <i>Recámara 3x3:</i> {relevo_txt}"
            )
        else:
            est_txt = html.escape(str(t.get("estado") or "En guardia"))
            linea_cond = f"\n   ↳ <i>Orden R1:</i> {cond_txt}" if cond_txt else ""
            traders_lines.append(
                f"{color_emoji} <b>{html.escape(tid)}</b>: <b>{tot_t:+.2f} USD</b> | {est_txt}{linea_cond}\n"
                f"   ↳ <i>Recámara 3x3:</i> {relevo_txt}"
            )

    lines = [
        f"🤖 <b>TRADER IA CARRIL RÁPIDO {html.escape(VERSION_BOT)}</b> • <code>{ts_art}</code>",
        "",
        "<blockquote>" + "\n".join(bloque_top) + "</blockquote>",
    ] + traders_lines
    return "\n".join(lines)


def escribir_json_atomico(ruta: str, payload: dict) -> None:
    tmp = f"{ruta}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp"
    carpeta = os.path.dirname(os.path.abspath(ruta))
    if carpeta and not os.path.exists(carpeta):
        os.makedirs(carpeta, exist_ok=True)
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, ruta)
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except Exception:
                pass


def escribir_texto_atomico(ruta: str, texto: str) -> None:
    tmp = f"{ruta}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp"
    carpeta = os.path.dirname(os.path.abspath(ruta))
    if carpeta and not os.path.exists(carpeta):
        os.makedirs(carpeta, exist_ok=True)
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            f.write(texto)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, ruta)
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except Exception:
                pass


def invocar_constructor_maestro_9_vinetas(estado_nuevo: dict, cfg: ConfiguracionCarrilRapido) -> str:
    ruta_base_v4 = buscar_archivo_mas_reciente(cfg.archivo_excel_base)
    ruta_lento = buscar_archivo_mas_reciente("estado_trader_lento.json") or "estado_trader_lento.json"
    ruta_pase = buscar_archivo_mas_reciente("pase_trader_ia.json") or "pase_trader_ia.json"
    ruta_boveda = buscar_archivo_mas_reciente("historial_maestro_blindado.json") or "historial_maestro_blindado.json"

    for mod_name in ("constructor_excel_unificado_v2", "constructor_excel_unificado"):
        try:
            mod = __import__(mod_name)
            fn = getattr(mod, "generar_excel_maestro_unificado", None)
            if callable(fn):
                return fn(
                    ruta_estado_rapido=cfg.archivo_salida_trader,
                    ruta_estado_lento=ruta_lento,
                    ruta_pase_jefe=ruta_pase,
                    ruta_boveda=ruta_boveda,
                    ruta_excel_salida=cfg.archivo_excel_registro,
                    estado_rapido_override=estado_nuevo,
                    ruta_excel_base=ruta_base_v4,
                )
        except TypeError:
            try:
                mod = __import__(mod_name)
                fn = getattr(mod, "generar_excel_maestro_unificado", None)
                if callable(fn):
                    return fn(
                        ruta_estado_rapido=cfg.archivo_salida_trader,
                        ruta_estado_lento=ruta_lento,
                        ruta_pase_jefe=ruta_pase,
                        ruta_boveda=ruta_boveda,
                        ruta_excel_salida=cfg.archivo_excel_registro,
                        estado_rapido_override=estado_nuevo,
                    )
            except Exception as e:
                print(f"⚠️ Error al invocar {mod_name}: {e}", flush=True)
        except ImportError:
            continue
        except Exception as e:
            print(f"⚠️ Error ejecutando {mod_name}: {e}", flush=True)

    raise RuntimeError(
        "No se encontró constructor_excel_unificado_v2.py ni constructor_excel_unificado.py con generar_excel_maestro_unificado."
    )


def _post_tg_con_429(session: requests.Session, url: str, **kwargs):
    for intento in range(4):
        r = session.post(url, **kwargs)
        if r.status_code == 429 and intento < 3:
            espera = 15
            try:
                ra = r.json().get("parameters", {}).get("retry_after")
                if ra is not None:
                    espera = max(2, int(ra)) + 2
            except Exception:
                pass
            time.sleep(espera)
            continue
        return r
    return None


def enviar_telegram_si_configurado(session: requests.Session, texto_html: str, cfg: ConfiguracionCarrilRapido, ruta_excel: str = "", incluir_excel: bool = False) -> bool:
    if not cfg.telegram_bot_token or not cfg.telegram_chat_id:
        return False
    try:
        payload = {
            "chat_id": cfg.telegram_chat_id,
            "text": texto_html[:4000],
            "parse_mode": "HTML",
            "disable_web_page_preview": True,
        }
        if cfg.telegram_topic_id > 0:
            payload["message_thread_id"] = cfg.telegram_topic_id
        r = _post_tg_con_429(session, f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendMessage", json=payload, timeout=12)
        if r is None or r.status_code != 200:
            return False
        if incluir_excel and ruta_excel and os.path.isfile(ruta_excel):
            data_doc = {"chat_id": cfg.telegram_chat_id}
            if "message_thread_id" in payload:
                data_doc["message_thread_id"] = payload["message_thread_id"]
            with open(ruta_excel, "rb") as f_xlsx:
                _post_tg_con_429(
                    session,
                    f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendDocument",
                    data=data_doc,
                    files={"document": (os.path.basename(ruta_excel), f_xlsx)},
                    timeout=35,
                )
        return True
    except Exception:
        return False


def ejecutar_ciclo_carril_rapido(
    session: requests.Session,
    cfg: ConfiguracionCarrilRapido,
    ciclo: int = 1,
    forzar_excel: bool = False,
) -> tuple:
    ahora_dt = ahora_art()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    sem_iso = semana_iso_art(ahora_dt)

    estado_previo = {}
    ruta_previa = buscar_archivo_mas_reciente(cfg.archivo_salida_trader)
    if ruta_previa:
        try:
            with open(ruta_previa, "r", encoding="utf-8") as f:
                d = json.load(f)
                if isinstance(d, dict):
                    estado_previo = d
        except Exception:
            estado_previo = {}

    prev_v4 = (estado_previo.get("vineta_4_aprendizaje_y_calculadora") or {})
    prev_apr = prev_v4.get("aprendizaje") or {}

    colchon_rojas_raw, firma_jefe, origen_pase = recibir_colchon_rojas_del_jefe(cfg)
    meta_por_ticker = {x["ticker"]: x for x in colchon_rojas_raw if x.get("ticker")}
    tickers_precio = [x["ticker"] for x in colchon_rojas_raw]
    tickers_klines = [x["ticker"] for x in colchon_rojas_raw]

    for tr in ((estado_previo.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []):
        if not isinstance(tr, dict):
            continue
        tk = normalizar_ticker(tr.get("ticker"))
        if tk:
            tickers_precio.append(tk)
        for r_tk in (tr.get("cola_cupo") or []):
            rt = normalizar_ticker(r_tk)
            if rt:
                tickers_precio.append(rt)
                tickers_klines.append(rt)

    for c_prev in (prev_apr.get("historial_cierres") or [])[:50]:
        tk_c = normalizar_ticker(c_prev.get("ticker") if isinstance(c_prev, dict) else "")
        if tk_c:
            tickers_precio.append(tk_c)

    mercado = consultar_radar_vivo_binance(
        session=session, tickers_precio=tickers_precio, tickers_klines_5m=tickers_klines,
        cfg=cfg, meta_por_ticker=meta_por_ticker,
    )
    mapa_mercado = mercado.get("mapa") or {}
    analisis_5m = mercado.get("analisis_5m") or {}
    btc_var_5m = a_float(mercado.get("btc_var_5m"), 0.0)
    btc_var_24h = a_float(mercado.get("btc_var_24h"), 0.0)
    escudo_btc_activo = bool(mercado.get("escudo_btc_activo"))
    klines_5m_ok = int(a_float(mercado.get("klines_5m_ok"), 0))
    klines_5m_total = int(a_float(mercado.get("klines_5m_total"), 0))

    colchon_jefe = []
    for item in colchon_rojas_raw:
        tk = item["ticker"]
        m = mapa_mercado.get(tk) or {}
        p = a_float(m.get("precio"), a_float(item.get("precio_ref"), 0.0))
        if p <= 0:
            continue
        a5 = analisis_5m.get(tk) or {}
        copia = dict(item)
        copia["precio_actual"] = round(p, 8)
        copia["var_24h"] = a_float(m.get("cambio_24h"), 0.0)
        copia["vol_usdt"] = a_float(m.get("vol_usdt"), 0.0)
        copia["estado_grafico"] = a5.get("estado_grafico", "COMPRESION_LISTA")
        copia["calor_relevo"] = a_float(a5.get("calor_relevo"), 10.0)
        copia["alineacion_5m"] = a5.get("alineacion_txt", "—")
        copia["vol_surge_5m"] = a5.get("vol_surge_5m", 1.0)
        copia["taker_buy_pct"] = a5.get("taker_buy_pct", 50.0)
        copia["rsi_5m"] = a5.get("rsi_5m", 50.0)
        copia["salto_verde_rojo"] = bool(a5.get("salto_verde_rojo"))
        copia["piso_15m_ok"] = bool(a5.get("piso_15m_ok"))
        colchon_jefe.append(copia)

    semana_prev = str(prev_apr.get("semana_activa") or estado_previo.get("semana") or "").strip()
    cambio_semana = bool(semana_prev and semana_prev != sem_iso)

    aprendizaje = sanitizar_aprendizaje_rojo(
        prev_apr,
        reset_total=(ciclo == 1 and cfg.reset_historial_rojo),
    )

    if cambio_semana and cfg.auto_reset_semanal and not cfg.reset_historial_rojo:
        traders_ids = [f"TRADER_ROJO_{n}" for n in range(1, cfg.traders_rapidos + 1)]
        aprendizaje["trades_cerrados"] = 0
        aprendizaje["ganadoras"] = 0
        aprendizaje["perdedoras"] = 0
        aprendizaje["pnl_cerrado_sprint_usd"] = 0.0
        aprendizaje["pnl_cerrado_por_trader"] = {t: 0.0 for t in traders_ids}
        aprendizaje["deuda_recuperacion_trader"] = {t: 0.0 for t in traders_ids}
        aprendizaje["historial_cierres"] = []
        aprendizaje["bitacora_perdidas_y_acciones"] = []
        aprendizaje["rechazos_microestructura"] = []
        print(
            f"🗓️ Cambio de semana detectado ({semana_prev} -> {sem_iso}): contadores semanales reiniciados a $0.00.",
            flush=True,
        )

    aprendizaje.update({
        "version_activa": VERSION_BOT,
        "carril": "CARRIL_RAPIDO_SALTO_VERDE_ROJO_3X3",
        "semana_activa": sem_iso,
        "comision_ida_vuelta_pct": cfg.comision_ida_vuelta_pct,
        "firma_cadena_sincronizada": firma_jefe,
    })

    traders_rojos, hubo_evento = gestionar_3_francotiradores_relevo_caliente(
        ((estado_previo.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []),
        colchon_jefe, mapa_mercado, analisis_5m, escudo_btc_activo, aprendizaje, ts_art, cfg,
        session=session,
    )

    actualizar_observacion_post_cierre(aprendizaje, mapa_mercado)

    pnl_cerrado = a_float(aprendizaje.get("pnl_cerrado_sprint_usd"), 0.0)
    pnl_flotante = round(sum(a_float(t.get("pnl_vivo_usd")) for t in traders_rojos), 2)
    deuda_total = round(sum(a_float(v) for v in (aprendizaje.get("deuda_recuperacion_trader") or {}).values()), 2)

    estado_nuevo = {
        "bot": "TRADER IA CARRIL RÁPIDO • RELEVO CALIENTE 3x3 + PISO 15M + PARCIAL 50/50",
        "version": VERSION_BOT, "actualizado_art": ts_art, "semana": sem_iso, "firma_cadena": firma_jefe,
        "fuentes_vivo": {
            "pase_jefe": origen_pase,
            "binance_live_ok": bool(mercado.get("live_ok")),
            "klines_5m_ok": klines_5m_ok,
            "klines_5m_total": klines_5m_total,
            "btc_var_5m": btc_var_5m,
            "btc_var_24h": btc_var_24h,
            "escudo_btc_activo": escudo_btc_activo,
            "microestructura_activa": cfg.activar_filtro_microestructura,
        },
        "vineta_2_grupo_trader_rojo": {"traders_count": cfg.traders_rapidos, "traders": traders_rojos},
        "vineta_3_mesa_limpia_jefe": {"rojas": colchon_jefe},
        "vineta_4_aprendizaje_y_calculadora": {
            "aprendizaje": aprendizaje,
            "calculadora_meta": {
                "carril": "CARRIL_RAPIDO_RELEVO_3X3 (Hot-Swap + Piso 15m + Bypass E4 + Parcial 50/50)",
                "comision_spot_ida_vuelta_pct": cfg.comision_ida_vuelta_pct,
                "regla_tolerancia_cero": (
                    f"Corte -{cfg.stop_perdida_max_pct:.2f}% (Piso15m -{cfg.stop_estructural_piso_pct:.1f}%) | "
                    f"Tol.0 al +{cfg.activacion_tolerancia_cero_pct:.2f}% (+{cfg.blindaje_piso_real_neto_pct:.2f}% neto + slip {cfg.colchon_slippage_tol_cero_pct:.2f}%) | "
                    f"Parcial 50/50 en T2 (remanente -{cfg.retroceso_pico_tramo2_remanente_pct:.2f}%)"
                ),
                "capital_rapido_usd": cfg.capital_rapido_usd, "capital_base_por_trader_usd": cfg.asignacion_base_trader_usd,
                "meta_semanal_usd": cfg.meta_semanal_usd, "meta_diaria_usd": cfg.meta_diaria_usd,
                "pnl_cerrado_sprint_usd": pnl_cerrado, "pnl_flotante_vivo_usd": pnl_flotante,
                "pnl_neto_semana_usd": round(pnl_cerrado + pnl_flotante, 2),
                "deuda_recuperacion_activa_usd": deuda_total,
            },
        },
        "vineta_5_ejecucion_pre_gatillo_y_ganancias": {"historial_cierres": aprendizaje.get("historial_cierres") or []},
        "vineta_7_bitacora_perdidas_ia": {"registros": aprendizaje.get("bitacora_perdidas_y_acciones") or []},
    }

    escribir_json_atomico(cfg.archivo_salida_trader, estado_nuevo)
    if forzar_excel or hubo_evento:
        try:
            invocar_constructor_maestro_9_vinetas(estado_nuevo, cfg)
        except Exception as e:
            print(f"⚠️ Excel no actualizado: {e}", flush=True)

    resumen_html = construir_resumen_ejecutivo_html(estado_nuevo, cfg)
    escribir_texto_atomico(cfg.archivo_reporte_txt, resumen_html + "\n")

    if cfg.enviar_telegram_cada_ciclo:
        enviar_telegram_si_configurado(session, resumen_html, cfg, cfg.archivo_excel_registro, cfg.enviar_excel_telegram)

    return estado_nuevo, (forzar_excel or hubo_evento)


def main():
    cfg = ConfiguracionCarrilRapido()
    modo_continuo = a_bool(os.getenv("TRADER_CONTINUO") or os.getenv("MODO_CONTINUO_VIVO"), True)
    max_ciclos = int(float(os.getenv("TRADER_MAX_CICLOS") or 0))
    modo_rapido = a_bool(os.getenv("MODO_RAPIDO_2M"), False)

    if os.getenv("DURACION_RAPIDA_SEGUNDOS") not in (None, ""):
        duracion_max_s = max(0.0, float(os.getenv("DURACION_RAPIDA_SEGUNDOS") or 0.0))
    else:
        duracion_max_s = 300.0 if modo_rapido else 0.0

    inicio_mono = time.monotonic()
    ultimo_radar_mono = 0.0
    ultimo_excel_mono = 0.0
    session = requests.Session()
    session.headers.update({"User-Agent": f"TraderRelevoCaliente/{VERSION_BOT}"})

    ciclo = 0
    ultimo_estado = None
    print(
        f"⚡ Iniciando {VERSION_BOT} | Meta=${cfg.meta_semanal_usd:.0f}/sem | "
        f"LiqMin=${cfg.min_vol_usdt_24h/1e6:.1f}M | Piso15m={'ON' if cfg.activar_piso_silencioso_15m else 'OFF'} | "
        f"Parcial50/50={'ON' if cfg.activar_toma_parcial_50_50 else 'OFF'} | ReintentoPrio={cfg.enfriamiento_reintento_prioritaria_min:.0f}m",
        flush=True,
    )

    try:
        while True:
            t0 = time.monotonic()
            toca_radar = (ultimo_state_none := (ultimo_estado is None)) or ((t0 - ultimo_radar_mono) >= cfg.intervalo_radar_5m_seg)
            toca_excel = (ultimo_state_none) or ((t0 - ultimo_excel_mono) >= cfg.intervalo_excel_seg)

            try:
                if not toca_radar and ultimo_estado is not None:
                    cerro_vivo = vigilar_salidas_en_vivo(session, ultimo_estado, cfg)
                    if cerro_vivo:
                        ultimo_radar_mono = 0.0
                else:
                    ciclo += 1
                    est, actualizo_excel = ejecutar_ciclo_carril_rapido(
                        session, cfg, ciclo=ciclo, forzar_excel=toca_excel
                    )
                    ultimo_estado = est
                    ultimo_radar_mono = time.monotonic()
                    if actualizo_excel:
                        ultimo_excel_mono = ultimo_radar_mono
                    rojas = (est.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
                    det = " | ".join(f"{t['trader']}:{t['ticker']}[Relevos:{','.join(t.get('cola_cupo') or [])}]" for t in rojas)
                    fuentes = est.get("fuentes_vivo") or {}
                    print(
                        f"[{est['actualizado_art']}] Radar #{ciclo} | "
                        f"BTC5m={fuentes.get('btc_var_5m')}% BTC24h={fuentes.get('btc_var_24h')}% | "
                        f"Velas5m={fuentes.get('klines_5m_ok', 0)}/{fuentes.get('klines_5m_total', 0)} | {det}",
                        flush=True,
                    )
            except Exception as e:
                print(f"⚠️ Error en loop: {e}", flush=True)

            transcurrido = time.monotonic() - inicio_mono
            if not modo_continuo or (max_ciclos > 0 and ciclo >= max_ciclos) or (duracion_max_s > 0 and transcurrido >= duracion_max_s):
                break

            restante = max(0.2, cfg.poll_vivo_segundos - (time.monotonic() - t0))
            if duracion_max_s > 0:
                restante_rapida = max(0.0, duracion_max_s - (time.monotonic() - inicio_mono))
                if restante_rapida <= 0:
                    break
                restante = min(restante, restante_rapida)
            time.sleep(restante)

        if ultimo_estado is not None:
            try:
                invocar_constructor_maestro_9_vinetas(ultimo_estado, cfg)
            except Exception:
                pass
            if not cfg.enviar_telegram_cada_ciclo:
                resumen_final = construir_resumen_ejecutivo_html(ultimo_estado, cfg)
                tg_ok = enviar_telegram_si_configurado(
                    session, resumen_final, cfg,
                    ruta_excel=cfg.archivo_excel_registro, incluir_excel=cfg.enviar_excel_telegram,
                )
                print(f"📨 Reporte final Telegram: {'OK' if tg_ok else 'NO_ENVIADO'}", flush=True)
    finally:
        session.close()


if __name__ == "__main__":
    main()
