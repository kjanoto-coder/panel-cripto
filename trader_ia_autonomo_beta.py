#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTÓNOMO • V7.0-FRANCOTIRADOR-PURO
==========================================
Arquitectura de separación estricta de roles:
  1. ASISTENTE (Pre-Explosión + Bóveda Blindada) + JEFE (Matriz Central):
     Hacen todo el análisis, filtrado histórico y selección -> entregan `pase_trader_ia.json`.
  2. TRADER IA (Este módulo):
     NO analiza Excels ni escanea el mercado. Lee exclusivamente las órdenes masticadas
     del Jefe (`pase_trader_ia.json`), vigila precio y velas 5m de esos tickers puntuales,
     ejecuta la ENTRADA QUIRÚRGICA y gestiona la SALIDA EN SUBIDA MÁXIMA con Trailing
     por Tramos y comisiones Spot reales descontadas (0.20% ida y vuelta).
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
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

TZ_ART = timezone(timedelta(hours=-3))
VERSION_BOT = "V7.0-FRANCOTIRADOR-PURO"

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "BUSD",
    "USD1", "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "PAXG", "XAUT", "GUSD", "SUSD", "FRAX",
}

BINANCE_BASE_URLS = [
    "https://api.binance.com",
    "https://api1.binance.com",
    "https://api2.binance.com",
    "https://data-api.binance.vision",
]


def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def semana_iso_art(dt: datetime = None) -> str:
    d = dt or ahora_art()
    iso_y, iso_w, _ = d.isocalendar()
    return f"{iso_y}-W{iso_w:02d}"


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
    if not s or s in EXCL_BASE or s.isdigit() or not re.match(r"^[A-Z0-9]+$", s):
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
    for pat in (patron_o_nombre, f"**/{patron_o_nombre}", f"**/{base}*{ext}" if ext else f"**/{base}*"):
        for p in glob.glob(pat, recursive=True):
            if os.path.isfile(p) and not os.path.basename(p).startswith("~$") and ".tmp" not in os.path.basename(p):
                candidatos.append(os.path.abspath(p))
    if not candidatos:
        return ""
    candidatos.sort(key=lambda p: -os.path.getmtime(p))
    return candidatos[0]


@dataclass
class ConfiguracionV70:
    # Entradas únicas desde el Jefe (Matriz Central + Asistente Pre-Explosión)
    pase_jefe_fuentes: list = field(default_factory=lambda: [
        p.strip() for p in (
            os.getenv("PASE_JEFE_FUENTES")
            or "pase_trader_ia.json,estado_matriz_central.json"
        ).split(",") if p.strip()
    ])

    # Salidas propias del Trader
    archivo_salida_trader: str = field(default_factory=lambda: (os.getenv("ARCHIVO_SALIDA_TRADER") or "estado_trader_ia_autonomo.json").strip())
    archivo_reporte_txt: str = field(default_factory=lambda: (os.getenv("ARCHIVO_REPORTE_TXT") or "reporte_trader_ia_autonomo.txt").strip())
    archivo_excel_registro: str = field(default_factory=lambda: (os.getenv("ARCHIVO_EXCEL_REGISTRO") or os.getenv("ARCHIVO_EXCEL_TRADER") or "registro_trader_ia_autonomo.xlsx").strip())

    # Gatillo quirúrgico 5m (sobre las monedas ya aprobadas por Jefe/Asistente)
    min_alineacion_5m: int = field(default_factory=lambda: int(float(os.getenv("MIN_ALINEACION_5M") or 2)))
    min_vol_surge_5m: float = field(default_factory=lambda: float(os.getenv("MIN_VOL_SURGE_5M") or 1.50))
    rsi_max_ignicion_5m: float = field(default_factory=lambda: float(os.getenv("RSI_MAX_IGNICION_5M") or 78.0))
    rsi_min_ignicion_5m: float = field(default_factory=lambda: float(os.getenv("RSI_MIN_IGNICION_5M") or 42.0))
    max_extension_desde_base_5m_pct: float = field(default_factory=lambda: float(os.getenv("MAX_EXTENSION_DESDE_BASE_5M_PCT") or 5.0))
    techo_cambio_24h_entrada_pct: float = field(default_factory=lambda: float(os.getenv("TECHO_CAMBIO_24H_ENTRADA_PCT") or 20.0))

    # Trailing por Tramos + Comisiones Spot Reales (0.10% compra + 0.10% venta = 0.20%)
    comision_ida_vuelta_pct: float = field(default_factory=lambda: float(os.getenv("COMISION_IDA_VUELTA_PCT") or 0.20))
    stop_perdida_max_pct: float = field(default_factory=lambda: min(1.0, max(0.2, float(os.getenv("STOP_PERDIDA_MAX_PCT") or 1.0))))
    activacion_tolerancia_cero_pct: float = field(default_factory=lambda: float(os.getenv("ACTIVACION_TOLERANCIA_CERO_PCT") or 0.80))
    blindaje_piso_real_neto_pct: float = field(default_factory=lambda: float(os.getenv("BLINDAJE_PISO_REAL_NETO_PCT") or 0.35))
    retroceso_pico_tramo2_pct: float = field(default_factory=lambda: float(os.getenv("RETROCESO_PICO_TRAMO2_PCT") or 0.55))
    umbral_expansion_tramo3_pct: float = field(default_factory=lambda: float(os.getenv("UMBRAL_EXPANSION_TRAMO3_PCT") or 2.50))
    retroceso_pico_tramo3_pct: float = field(default_factory=lambda: float(os.getenv("RETROCESO_PICO_TRAMO3_PCT") or 0.45))

    # Cola por cupo y enfriamiento tras corte
    cola_monedas_por_cupo: int = 3
    max_cortes_veto_moneda: int = field(default_factory=lambda: int(float(os.getenv("MAX_CORTES_VETO_MONEDA") or 2)))
    enfriamiento_corte_min: float = field(default_factory=lambda: float(os.getenv("ENFRIAMIENTO_CORTE_MIN") or 30.0))

    # Capital y Telegram
    capital_base_usd: float = field(default_factory=lambda: float(os.getenv("CAPITAL_BASE_USD") or 3500.0))
    traders_por_grupo: int = 3
    meta_semanal_usd: float = field(default_factory=lambda: float(os.getenv("META_SEMANAL_USD") or 600.0))
    poll_vivo_segundos: float = field(default_factory=lambda: max(2.0, float(os.getenv("POLL_VIVO_SEGUNDOS") or 4.0)))

    telegram_bot_token: str = field(default_factory=lambda: (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN_TRADER") or "").strip())
    telegram_chat_id: str = field(default_factory=lambda: (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("TELEGRAM_CHAT_ID_TRADER") or "").strip())
    telegram_topic_id: int = field(default_factory=lambda: _parsear_topic_id(os.getenv("TELEGRAM_TOPIC_ID") or ""))
    enviar_telegram_cada_ciclo: bool = field(default_factory=lambda: a_bool(os.getenv("ENVIAR_TELEGRAM_CADA_CICLO"), False))
    enviar_excel_telegram: bool = field(default_factory=lambda: a_bool(os.getenv("ENVIAR_EXCEL_TELEGRAM"), True))

    @property
    def asignacion_usd_default(self) -> float:
        return round(self.capital_base_usd / max(1, self.traders_por_grupo), 2)


def _request_json_con_reintento(session: requests.Session, url: str, params: dict = None, timeout: float = 6.0):
    for intento, espera in enumerate((0.4, 0.9, 1.4)):
        try:
            r = session.get(url, params=params, timeout=timeout)
            if r.status_code == 200:
                data = r.json()
                if data is not None:
                    return data
        except Exception:
            pass
        if intento < 2:
            time.sleep(espera)
    return None


def _ema_serie(valores: list, periodo: int) -> list:
    if not valores:
        return []
    k = 2.0 / (periodo + 1.0)
    emas = [valores[0]]
    for v in valores[1:]:
        emas.append(v * k + emas[-1] * (1.0 - k))
    return emas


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


def _evaluar_gatillo_quirurgico_5m(klines: list, cfg: ConfiguracionV70) -> dict:
    """Evalúa únicamente las velas 5m de las monedas entregadas por el Jefe."""
    if not isinstance(klines, list) or len(klines) < 30:
        return {
            "estado_grafico": "ESPERANDO_VELAS",
            "alineacion_score": 0,
            "alineacion_txt": "0/4",
            "vol_surge_5m": 1.0,
            "taker_buy_pct": 50.0,
            "rsi_5m": 50.0,
            "extension_base_pct": 0.0,
            "disparo_quirurgico_ok": False,
            "detalle": "Velas 5m insuficientes; armada en espera.",
        }

    opens = [a_float(k[1]) for k in klines]
    highs = [a_float(k[2]) for k in klines]
    lows = [a_float(k[3]) for k in klines]
    closes = [a_float(k[4]) for k in klines]
    vols = [a_float(k[5]) for k in klines]
    taker_vols = [a_float(k[9]) for k in klines]

    c_act, o_act, h_act, l_act = closes[-1], opens[-1], highs[-1], lows[-1]
    ema7 = _ema_serie(closes, 7)[-1]
    ema25 = _ema_serie(closes, 25)[-1]
    ema99 = _ema_serie(closes, min(99, len(closes)))[-1]

    ema12 = _ema_serie(closes, 12)
    ema26 = _ema_serie(closes, 26)
    macd_line = [a - b for a, b in zip(ema12, ema26)]
    sig_line = _ema_serie(macd_line, 9)
    macd_hist = macd_line[-1] - sig_line[-1]

    rsi_5m = _rsi_ultimo(closes, 14)
    vol_base = sum(vols[-21:-1]) / 20.0 if len(vols) >= 21 else (sum(vols[:-1]) / max(1, len(vols) - 1))
    vol_surge = round(vols[-1] / vol_base, 2) if vol_base > 0 else 1.0
    taker_buy_pct = round((taker_vols[-1] / vols[-1]) * 100.0, 1) if vols[-1] > 0 else 50.0

    min_base_1h = min(lows[-12:]) if len(lows) >= 12 else min(lows)
    max_prev_6 = max(highs[-7:-1]) if len(highs) >= 7 else max(highs[:-1])
    extension_pct = round(((c_act - min_base_1h) / min_base_1h) * 100.0, 2) if min_base_1h > 0 else 0.0

    c1_ema = c_act > ema7 and ema7 >= ema25
    c2_macd = macd_hist > 0 and macd_line[-1] >= macd_line[-2]
    c3_ruptura = c_act >= max_prev_6 or (c_act > o_act and c_act > ema99)
    c4_flujo = vol_surge >= cfg.min_vol_surge_5m and taker_buy_pct >= 50.0
    score_4 = int(c1_ema) + int(c2_macd) + int(c3_ruptura) + int(c4_flujo)

    rango_vela = max(1e-12, h_act - l_act)
    mecha_sup_ratio = (h_act - max(o_act, c_act)) / rango_vela
    es_rechazo = (c_act < o_act and mecha_sup_ratio > 0.68) or (mecha_sup_ratio > 0.80 and vol_surge >= 2.0)

    if es_rechazo:
        estado = "RUIDO_O_CORTE"
    elif extension_pct > cfg.max_extension_desde_base_5m_pct or rsi_5m > cfg.rsi_max_ignicion_5m:
        estado = "EXTENDIDA"
    elif (
        score_4 >= cfg.min_alineacion_5m
        and vol_surge >= cfg.min_vol_surge_5m
        and cfg.rsi_min_ignicion_5m <= rsi_5m <= cfg.rsi_max_ignicion_5m
        and c_act >= o_act
    ):
        estado = "IGNICION_TEMPRANA"
    else:
        estado = "COMPRESION"

    return {
        "estado_grafico": estado,
        "alineacion_score": score_4,
        "alineacion_txt": f"{score_4}/4",
        "vol_surge_5m": vol_surge,
        "taker_buy_pct": taker_buy_pct,
        "rsi_5m": rsi_5m,
        "extension_base_pct": extension_pct,
        "disparo_quirurgico_ok": (estado == "IGNICION_TEMPRANA"),
        "detalle": (
            f"[{estado}] Alin={score_4}/4 | Vol5m={vol_surge:.2f}x | "
            f"Taker={taker_buy_pct:.0f}% | RSI={rsi_5m:.1f} | Ext={extension_pct:+.2f}%"
        ),
    }


def recibir_ordenes_del_jefe(cfg: ConfiguracionV70) -> tuple:
    """
    Lee exclusivamente `pase_trader_ia.json` (generado por Jefe Matriz Central + Asistente).
    Cero escaneo histórico, cero lectura de Excels pesados.
    """
    mejor_ruta = ""
    mejor_mtime = -1.0
    for f in cfg.pase_jefe_fuentes:
        ruta = buscar_archivo_mas_reciente(f)
        if ruta and os.path.isfile(ruta):
            mt = os.path.getmtime(ruta)
            if mt > mejor_mtime:
                mejor_mtime = mt
                mejor_ruta = ruta

    if not mejor_ruta:
        return {"rojas": [], "verdes": [], "habilitados": [], "firma_cadena": ""}, "SIN_PASE_JEFE"

    try:
        with open(mejor_ruta, "r", encoding="utf-8") as fp:
            data = json.load(fp)
    except Exception:
        return {"rojas": [], "verdes": [], "habilitados": [], "firma_cadena": ""}, "ERROR_LECTURA_PASE"

    stamp = datetime.fromtimestamp(mejor_mtime, TZ_ART).strftime("%H:%M:%S")
    origen_label = f"{os.path.basename(mejor_ruta)} ({stamp} ART)"

    rojas_map, verdes_map = {}, {}
    orden_rojas, orden_verdes = [], []

    def _ingestar(item: dict, rama_default: str):
        if not isinstance(item, dict):
            return
        tk = normalizar_ticker(item.get("ticker") or item.get("coin") or item.get("moneda") or item.get("symbol"))
        if not tk:
            return
        carril = str(item.get("carril") or item.get("rama") or item.get("fase") or rama_default).upper()
        es_verde = ("VERDE" in carril) and ("ROJ" not in carril)
        score = a_float(item.get("score") or item.get("prioridad") or item.get("precision_pct"), 85.0)
        p_ref = a_float(item.get("precio_entrada") or item.get("precio_ref") or item.get("precio_actual") or item.get("precio"), 0.0)
        sop = a_float(item.get("stop_loss") or item.get("soporte") or item.get("limit_2"), 0.0)
        motivo = str(item.get("senales") or item.get("accion") or item.get("motivo") or item.get("estado_cazador") or "ORDEN_JEFE")

        dest = verdes_map if es_verde else rojas_map
        ord_l = orden_verdes if es_verde else orden_rojas
        if tk not in dest:
            ord_l.append(tk)
            dest[tk] = {
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "rama": "VERDE" if es_verde else "ROJO",
                "score": score,
                "precio_ref": p_ref,
                "soporte_compresion": sop,
                "origen_jefe": motivo,
            }
        else:
            dest[tk]["score"] = max(dest[tk]["score"], score)
            if dest[tk]["precio_ref"] <= 0 and p_ref > 0:
                dest[tk]["precio_ref"] = p_ref

    for lista_key, rama in (
        ("ordenes_ejecutables", "ROJO"),
        ("listas_trader_activas", "ROJO"),
        ("relevos_urgentes_explotar", "ROJO"),
        ("top_10_priorizadas", "ROJO"),
        ("etapa_3_mesa_trader_verdes", "VERDE"),
    ):
        arr = data.get(lista_key)
        if isinstance(arr, list):
            for it in arr:
                _ingestar(it, rama)

    e4 = data.get("etapa_4_mesa_trader_rojas")
    if isinstance(e4, dict):
        for k_sub in ("ordenes_listas_p1_p2", "top_10_priorizadas"):
            for it in (e4.get(k_sub) or []):
                _ingestar(it, "ROJO")

    lista_rojas = sorted([rojas_map[t] for t in orden_rojas], key=lambda x: (-x["score"], x["ticker"]))[:12]
    lista_verdes = sorted([verdes_map[t] for t in orden_verdes], key=lambda x: (-x["score"], x["ticker"]))[:12]
    habilitados = list(dict.fromkeys([x["ticker"] for x in lista_rojas] + [x["ticker"] for x in lista_verdes]))

    firma_raw = json.dumps(
        [{"t": x["ticker"], "r": x["rama"], "s": round(x["score"], 2)} for x in lista_rojas + lista_verdes],
        sort_keys=True,
    )
    firma = hashlib.sha256(firma_raw.encode("utf-8")).hexdigest()[:16]
    return {
        "rojas": lista_rojas,
        "verdes": lista_verdes,
        "habilitados": habilitados,
        "firma_cadena": firma,
    }, origen_label


def consultar_solo_objetivos_jefe_binance(
    session: requests.Session,
    tickers_precio: list,
    tickers_klines_5m: list,
    cfg: ConfiguracionV70,
) -> dict:
    """Consulta únicamente los tickers enviados por el Jefe (petición puntual rápida, sin bajar todo el mercado)."""
    objetivos = [t for t in dict.fromkeys(normalizar_ticker(x) for x in (tickers_precio or [])) if t]
    if not objetivos:
        return {"mapa": {}, "analisis_5m": {}, "live_ok": False}

    base_activa = BINANCE_BASE_URLS[0]
    tickers_raw = None
    syms_json = json.dumps([f"{t}USDT" for t in objetivos[:30]])
    for base in BINANCE_BASE_URLS:
        data = _request_json_con_reintento(session, f"{base}/api/v3/ticker/24hr", params={"symbols": syms_json}, timeout=6.0)
        if isinstance(data, list) and data:
            tickers_raw = data
            base_activa = base
            break

    mapa = {}
    for t in (tickers_raw or []):
        if not isinstance(t, dict):
            continue
        tk = normalizar_ticker(t.get("symbol"))
        precio = a_float(t.get("lastPrice"), 0.0)
        if not tk or precio <= 0:
            continue
        mapa[tk] = {
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "precio": precio,
            "cambio_24h": round(a_float(t.get("priceChangePercent"), 0.0), 2),
            "vol_usdt": round(a_float(t.get("quoteVolume"), 0.0), 2),
        }

    analisis_5m = {}
    for tk in dict.fromkeys(normalizar_ticker(x) for x in (tickers_klines_5m or [])[:12]):
        if not tk or tk not in mapa:
            continue
        klines = _request_json_con_reintento(
            session,
            f"{base_activa}/api/v3/klines",
            params={"symbol": f"{tk}USDT", "interval": "5m", "limit": 60},
            timeout=5.0,
        )
        analisis_5m[tk] = _evaluar_gatillo_quirurgico_5m(klines or [], cfg)

    return {"mapa": mapa, "analisis_5m": analisis_5m, "live_ok": bool(mapa)}


def evaluar_trailing_por_tramos_neto(
    precio_entrada: float,
    pico_subida: float,
    precio_actual: float,
    precio_anterior: float,
    cfg: ConfiguracionV70,
    soporte_inicial: float = 0.0,
) -> dict:
    """
    Gestión de salida en subida máxima con Trailing por Tramos y comisiones reales (0.20%):
      - Tramo 1 (< +0.80% bruto): Stop duro -1.00% (no ahoga respiraciones de 5m).
      - Tramo 2 (+0.80% a +2.50% bruto): Activa Tolerancia Cero Real (+0.35% neto asegurado,
        cubriendo el 0.20% de comisiones Binance) y trailing de -0.55% desde pico.
      - Tramo 3 (> +2.50% bruto): Sin techo de subida, trailing ajustado a -0.45% desde pico.
    """
    if precio_entrada <= 0 or precio_actual <= 0:
        return {
            "stop_activo": 0.0, "debe_cerrar": False, "motivo_cierre": "", "tipo_salida": "",
            "etapa": "SIN_DATOS", "max_subida_pct": 0.0, "retroceso_pico_pct": 0.0,
            "rend_neto_pct": 0.0,
        }

    fee_pct = cfg.comision_ida_vuelta_pct
    max_subida_bruta_pct = max(0.0, ((pico_subida - precio_entrada) / precio_entrada) * 100.0)
    retroceso_pico_pct = max(0.0, ((pico_subida - precio_actual) / pico_subida) * 100.0) if pico_subida > 0 else 0.0
    rend_bruto_pct = ((precio_actual - precio_entrada) / precio_entrada) * 100.0
    rend_neto_pct = rend_bruto_pct - fee_pct

    stop_duro = precio_entrada * (1.0 - cfg.stop_perdida_max_pct / 100.0)
    if 0 < soporte_inicial < precio_entrada:
        dist_sop = ((precio_entrada - soporte_inicial) / precio_entrada) * 100.0
        if 0.25 <= dist_sop <= cfg.stop_perdida_max_pct:
            stop_duro = max(stop_duro, soporte_inicial)

    en_tramo_protegido = max_subida_bruta_pct >= cfg.activacion_tolerancia_cero_pct
    en_tramo_expansion = max_subida_bruta_pct >= cfg.umbral_expansion_tramo3_pct

    # Piso real que asegura ganancia neta después de pagar 0.20% de comisión
    piso_bruto_necesario = fee_pct + cfg.blindaje_piso_real_neto_pct
    piso_tol_cero = precio_entrada * (1.0 + piso_bruto_necesario / 100.0) if en_tramo_protegido else stop_duro

    retroceso_gatillo = cfg.retroceso_pico_tramo3_pct if en_tramo_expansion else cfg.retroceso_pico_tramo2_pct
    nivel_salida_pico = pico_subida * (1.0 - retroceso_gatillo / 100.0)
    stop_activo = max(stop_duro, piso_tol_cero, nivel_salida_pico if en_tramo_protegido else stop_duro)
    no_sigue_subiendo = (precio_anterior <= 0) or (precio_actual <= precio_anterior)

    if precio_actual <= stop_duro:
        return {
            "stop_activo": round(stop_duro, 8),
            "debe_cerrar": True,
            "motivo_cierre": f"Stop máximo -{cfg.stop_perdida_max_pct:.2f}% (Neto: {rend_neto_pct:+.2f}%)",
            "tipo_salida": "STOP_MAX_1PCT",
            "etapa": "CORTE_TOPE_1PCT",
            "max_subida_pct": round(max_subida_bruta_pct, 2),
            "retroceso_pico_pct": round(retroceso_pico_pct, 2),
            "rend_neto_pct": round(rend_neto_pct, 2),
        }

    if en_tramo_protegido and precio_actual <= piso_tol_cero:
        return {
            "stop_activo": round(stop_activo, 8),
            "debe_cerrar": True,
            "motivo_cierre": f"Tolerancia 0 Real (+{cfg.blindaje_piso_real_neto_pct:.2f}% neto tras fees | Pico +{max_subida_bruta_pct:.2f}%)",
            "tipo_salida": "TOLERANCIA_CERO_NETA",
            "etapa": "CIERRE_TOLERANCIA_0",
            "max_subida_pct": round(max_subida_bruta_pct, 2),
            "retroceso_pico_pct": round(retroceso_pico_pct, 2),
            "rend_neto_pct": round(rend_neto_pct, 2),
        }

    if en_tramo_protegido and retroceso_pico_pct >= retroceso_gatillo and no_sigue_subiendo:
        tramo_tag = "TRAMO_3_EXPANSION" if en_tramo_expansion else "TRAMO_2_PROTEGIDO"
        return {
            "stop_activo": round(stop_activo, 8),
            "debe_cerrar": True,
            "motivo_cierre": (
                f"Salida máxima [{tramo_tag}]: tocó +{max_subida_bruta_pct:.2f}% y retrocedió -{retroceso_pico_pct:.2f}% "
                f"(>= -{retroceso_gatillo:.2f}%) -> Cierra Neto {rend_neto_pct:+.2f}%"
            ),
            "tipo_salida": f"TRAILING_{tramo_tag}",
            "etapa": "CIERRE_MAXIMO_PICO",
            "max_subida_pct": round(max_subida_bruta_pct, 2),
            "retroceso_pico_pct": round(retroceso_pico_pct, 2),
            "rend_neto_pct": round(rend_neto_pct, 2),
        }

    if en_tramo_expansion:
        etapa = f"TRAMO 3 EXPANSIÓN (+{max_subida_bruta_pct:.2f}% | trailing -{cfg.retroceso_pico_tramo3_pct:.2f}%)"
    elif en_tramo_protegido:
        etapa = f"TRAMO 2 BLINDADO (+{max_subida_bruta_pct:.2f}% | tol.0 +{cfg.blindaje_piso_real_neto_pct:.2f}% neto | trailing -{cfg.retroceso_pico_tramo2_pct:.2f}%)"
    else:
        etapa = f"TRAMO 1 DESPEGUE (stop -{cfg.stop_perdida_max_pct:.2f}% | blindaje al +{cfg.activacion_tolerancia_cero_pct:.2f}%)"

    return {
        "stop_activo": round(stop_activo, 8),
        "debe_cerrar": False,
        "motivo_cierre": "",
        "tipo_salida": "",
        "etapa": etapa,
        "max_subida_pct": round(max_subida_bruta_pct, 2),
        "retroceso_pico_pct": round(retroceso_pico_pct, 2),
        "rend_neto_pct": round(rend_neto_pct, 2),
    }


def _moneda_en_enfriamiento_o_vetada(tk: str, aprendizaje: dict, cfg: ConfiguracionV70, ahora_ts: float) -> tuple:
    penal = (aprendizaje.get("aprendizaje_por_moneda") or {}).get(tk) or {}
    cortes_prev = int(a_float(penal.get("cortes_contra"), 0))
    if cortes_prev >= cfg.max_cortes_veto_moneda or "VETADA" in str(penal.get("regla_aprendida") or "").upper():
        return True, f"VETADA ({cortes_prev}/{cfg.max_cortes_veto_moneda} cortes)"
    ultimo_corte_epoch = a_float(penal.get("ultimo_corte_epoch"), 0.0)
    if ultimo_corte_epoch > 0:
        restante_min = (cfg.enfriamiento_corte_min * 60.0 - (ahora_ts - ultimo_corte_epoch)) / 60.0
        if restante_min > 0:
            return True, f"Enfriando {restante_min:.0f}m tras corte"
    return False, ""


def _registrar_cierre_operacion(
    aprendizaje: dict,
    trader_id: str,
    ticker: str,
    precio_entrada: float,
    pico_subida: float,
    precio_salida: float,
    pnl_neto_usd: float,
    rend_neto_pct: float,
    tipo_salida: str,
    detalle: str,
    ts_art: str,
    cfg: ConfiguracionV70,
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
        info_m["regla_aprendida"] = (
            f"VETADA tras {cortes} cortes ({rend_neto_pct:+.2f}%)"
            if cortes >= cfg.max_cortes_veto_moneda
            else f"Enfriamiento {cfg.enfriamiento_corte_min:.0f}m ({cortes}/{cfg.max_cortes_veto_moneda} cortes)"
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

    historial = aprendizaje.setdefault("historial_cierres", [])
    historial.insert(0, {
        "hora_cierre": ts_art, "trader": trader_id, "ticker": ticker,
        "tipo_salida": tipo_salida, "precio_entrada": precio_entrada,
        "pico_subida": pico_subida, "max_subida_pct": max_subida_pct,
        "precio_salida": precio_salida, "rend_pct": rend_neto_pct,
        "pnl_usd": round(pnl_neto_usd, 2), "detalle": detalle,
    })
    del historial[150:]


def gestionar_traders_francotirador(
    traders_previos: list,
    ordenes_jefe: list,
    mapa_mercado: dict,
    analisis_5m: dict,
    aprendizaje: dict,
    es_carril_rojo: bool,
    ts_art: str,
    cfg: ConfiguracionV70,
) -> list:
    prefijo = "TRADER_ROJO" if es_carril_rojo else "TRADER_VERDE"
    prev_por_nombre = {str(t.get("trader")): t for t in (traders_previos or []) if isinstance(t, dict) and t.get("trader")}
    ahora_ts = time.time()

    tickers_en_uso = set()
    traders_actualizados = [None] * cfg.traders_por_grupo

    # 1. Vigilar y gestionar salida de posiciones ya abiertas
    for i in range(cfg.traders_por_grupo):
        nombre_tr = f"{prefijo}_{i + 1}"
        prev = prev_por_nombre.get(nombre_tr) or {}
        tk = normalizar_ticker(prev.get("ticker"))
        p_ent = a_float(prev.get("precio_entrada"), 0.0)
        fraccion_viva = a_float(prev.get("fraccion_viva"), 1.0 if (tk and p_ent > 0) else 0.0)
        estado_prev = str(prev.get("estado") or "")

        esta_abierta = (
            bool(tk)
            and p_ent > 0
            and fraccion_viva > 0.01
            and not estado_prev.startswith(("COMPRESION", "EXTENDIDA", "RUIDO_O_CORTE", "ESPERANDO_"))
        )
        if not esta_abierta:
            continue

        m = mapa_mercado.get(tk) or {}
        p_prev = a_float(prev.get("precio_actual"), p_ent)
        p_act = a_float(m.get("precio"), p_prev)
        var_24h = a_float(m.get("cambio_24h"), a_float(prev.get("var_24h"), 0.0))
        pico = max(a_float(prev.get("pico_subida"), p_ent), p_act, p_ent)
        soporte_ini = a_float(prev.get("soporte_compresion"), 0.0)
        asig_usd = a_float(prev.get("asignacion_usd"), cfg.asignacion_usd_default)

        eval_sal = evaluar_trailing_por_tramos_neto(p_ent, pico, p_act, p_prev, cfg, soporte_ini)
        rend_neto_pct = eval_sal["rend_neto_pct"]

        if eval_sal["debe_cerrar"]:
            pnl_op = round((asig_usd * fraccion_viva) * (rend_neto_pct / 100.0), 2)
            _registrar_cierre_operacion(
                aprendizaje, nombre_tr, tk, p_ent, pico, p_act, pnl_op, rend_neto_pct,
                eval_sal["tipo_salida"], eval_sal["motivo_cierre"], ts_art, cfg
            )
            continue

        pnl_vivo = round((asig_usd * fraccion_viva) * (rend_neto_pct / 100.0), 2)
        tickers_en_uso.add(tk)
        traders_actualizados[i] = {
            "trader": nombre_tr,
            "ranking_opcion": i + 1,
            "estado": f"OPERANDO_SIN_TECHO ({eval_sal['etapa']})",
            "estado_grafico": "IGNICION_ACTIVA",
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "pct_vivo": "100%",
            "fraccion_viva": 1.0,
            "fase": "ROJO" if es_carril_rojo else "VERDE",
            "score": a_float(prev.get("score"), 85.0),
            "alineacion_5m": prev.get("alineacion_5m", "2/4+"),
            "lectura_tecnica_5m": f"Pico=+{eval_sal['max_subida_pct']:.2f}% | Retroceso={eval_sal['retroceso_pico_pct']:.2f}% | Neto={rend_neto_pct:+.2f}%",
            "deuda_recuperacion_usd": a_float((aprendizaje.get("deuda_recuperacion_trader") or {}).get(nombre_tr), 0.0),
            "precio_entrada": p_ent,
            "soporte_compresion": soporte_ini,
            "pico_subida": pico,
            "max_subida_pct": eval_sal["max_subida_pct"],
            "retroceso_pico_pct": eval_sal["retroceso_pico_pct"],
            "rend_actual_pct": rend_neto_pct,
            "precio_actual": p_act,
            "stop_loss": eval_sal["stop_activo"],
            "pnl_vivo_usd": pnl_vivo,
            "cola_cupo": prev.get("cola_cupo", []),
            "siguiente_relevo": "",
            "asignacion_usd": asig_usd,
            "var_24h": var_24h,
        }

    # 2. Asignar entrada quirúrgica desde las órdenes ya masticadas por el Jefe
    disponibles = [c for c in (ordenes_jefe or []) if c.get("ticker") and c["ticker"] not in tickers_en_uso]
    cursor = 0
    for i in range(cfg.traders_por_grupo):
        nombre_tr = f"{prefijo}_{i + 1}"
        deuda_tr = a_float((aprendizaje.get("deuda_recuperacion_trader") or {}).get(nombre_tr), 0.0)

        cola_cupo = []
        while len(cola_cupo) < cfg.cola_monedas_por_cupo and cursor < len(disponibles):
            cand = disponibles[cursor]
            cursor += 1
            if cand["ticker"] not in tickers_en_uso:
                cola_cupo.append(cand)

        cola_txt = " -> ".join(f"#{idx+1} {c['ticker']}" for idx, c in enumerate(cola_cupo)) or "Sin órdenes del Jefe"

        if traders_actualizados[i] is not None:
            traders_actualizados[i]["cola_cupo"] = [c["ticker"] for c in cola_cupo]
            traders_actualizados[i]["siguiente_relevo"] = (
                f"{cola_cupo[0]['ticker']} @ {fmt_precio(cola_cupo[0]['precio_actual'])}" if cola_cupo else "Esperando pase Jefe"
            )
            continue

        asignada = None
        en_espera_cand = None
        estado_espera = "ESPERANDO_ORDEN_JEFE"
        detalle_espera = "En guardia esperando pase de Matriz Central"

        for idx_c, cand in enumerate(cola_cupo):
            tk = cand["ticker"]
            if tk in tickers_en_uso:
                continue
            bloqueada, mot_bloq = _moneda_en_enfriamiento_o_vetada(tk, aprendizaje, cfg, ahora_ts)
            if bloqueada:
                estado_espera = mot_bloq
                detalle_espera = mot_bloq
                continue

            if es_carril_rojo and a_float(cand.get("var_24h"), 0.0) > cfg.techo_cambio_24h_entrada_pct:
                estado_espera = f"EXTENDIDA: {tk} (+{a_float(cand.get('var_24h')):.1f}% 24h)"
                detalle_espera = f"Anti-FOMO: {tk} superó techo 24h ({cfg.techo_cambio_24h_entrada_pct}%)"
                continue

            info_5m = analisis_5m.get(tk) or {
                "estado_grafico": "COMPRESION",
                "alineacion_txt": "—",
                "disparo_quirurgico_ok": False,
                "detalle": "Esperando vela 5m",
            }
            est_g = info_5m["estado_grafico"]

            if est_g == "IGNICION_TEMPRANA" and info_5m.get("disparo_quirurgico_ok"):
                asignada = (cand, info_5m, idx_c + 1)
                break
            elif est_g == "COMPRESION" and en_espera_cand is None:
                en_espera_cand = (cand, info_5m, idx_c + 1)
            else:
                estado_espera = f"{est_g}: {tk}"
                detalle_espera = info_5m.get("detalle", est_g)

        if asignada:
            cand, info_5m, pos_cola = asignada
            tk = cand["ticker"]
            tickers_en_uso.add(tk)
            p_ent = a_float(cand["precio_actual"], 0.0)
            soporte_ini = a_float(cand.get("soporte_compresion"), 0.0)
            eval_ini = evaluar_trailing_por_tramos_neto(p_ent, p_ent, p_ent, p_ent, cfg, soporte_ini)
            relevos_cola = [c for c in cola_cupo if c["ticker"] != tk]
            asig_usd = cfg.asignacion_usd_default
            pnl_ini_neto = round(asig_usd * (-cfg.comision_ida_vuelta_pct / 100.0), 2)

            traders_actualizados[i] = {
                "trader": nombre_tr,
                "ranking_opcion": i + 1,
                "estado": f"DISPARO_QUIRURGICO (#{pos_cola} {tk})",
                "estado_grafico": "IGNICION_TEMPRANA",
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "pct_vivo": "100%",
                "fraccion_viva": 1.0,
                "fase": "ROJO" if es_carril_rojo else "VERDE",
                "score": cand["score"],
                "alineacion_5m": info_5m["alineacion_txt"],
                "lectura_tecnica_5m": info_5m["detalle"],
                "deuda_recuperacion_usd": deuda_tr,
                "precio_entrada": p_ent,
                "soporte_compresion": soporte_ini,
                "pico_subida": p_ent,
                "max_subida_pct": 0.0,
                "retroceso_pico_pct": 0.0,
                "rend_actual_pct": round(-cfg.comision_ida_vuelta_pct, 2),
                "precio_actual": p_ent,
                "stop_loss": eval_ini["stop_activo"],
                "pnl_vivo_usd": pnl_ini_neto,
                "cola_cupo": [c["ticker"] for c in cola_cupo],
                "siguiente_relevo": f"{relevos_cola[0]['ticker']} @ {fmt_precio(relevos_cola[0]['precio_actual'])}" if relevos_cola else "Cola completa",
                "asignacion_usd": asig_usd,
                "var_24h": a_float(cand.get("var_24h"), 0.0),
            }
        elif en_espera_cand:
            cand, info_5m, pos_cola = en_espera_cand
            tk = cand["ticker"]
            tickers_en_uso.add(tk)
            traders_actualizados[i] = {
                "trader": nombre_tr,
                "ranking_opcion": i + 1,
                "estado": f"EN_MIRA_QUIRURGICA (#{pos_cola} {tk} esperando vela 5m)",
                "estado_grafico": "COMPRESION",
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "pct_vivo": "0%",
                "fraccion_viva": 0.0,
                "fase": "ROJO" if es_carril_rojo else "VERDE",
                "score": cand["score"],
                "alineacion_5m": info_5m["alineacion_txt"],
                "lectura_tecnica_5m": f"{info_5m['detalle']} | Cola Jefe: {cola_txt}",
                "deuda_recuperacion_usd": deuda_tr,
                "precio_entrada": 0.0,
                "soporte_compresion": a_float(cand.get("soporte_compresion"), 0.0),
                "pico_subida": 0.0,
                "max_subida_pct": 0.0,
                "retroceso_pico_pct": 0.0,
                "rend_actual_pct": 0.0,
                "precio_actual": a_float(cand.get("precio_actual"), 0.0),
                "stop_loss": 0.0,
                "pnl_vivo_usd": 0.0,
                "cola_cupo": [c["ticker"] for c in cola_cupo],
                "siguiente_relevo": cola_txt,
                "asignacion_usd": cfg.asignacion_usd_default,
                "var_24h": a_float(cand.get("var_24h"), 0.0),
            }
        else:
            traders_actualizados[i] = {
                "trader": nombre_tr,
                "ranking_opcion": i + 1,
                "estado": estado_espera,
                "estado_grafico": "ESPERANDO_COLA",
                "ticker": "—",
                "symbol": "—",
                "pct_vivo": "0%",
                "fraccion_viva": 0.0,
                "fase": "ROJO" if es_carril_rojo else "VERDE",
                "score": 0.0,
                "alineacion_5m": "—",
                "lectura_tecnica_5m": f"{detalle_espera} | Cola Jefe: {cola_txt}",
                "deuda_recuperacion_usd": deuda_tr,
                "precio_entrada": 0.0,
                "soporte_compresion": 0.0,
                "pico_subida": 0.0,
                "max_subida_pct": 0.0,
                "retroceso_pico_pct": 0.0,
                "rend_actual_pct": 0.0,
                "precio_actual": 0.0,
                "stop_loss": 0.0,
                "pnl_vivo_usd": 0.0,
                "cola_cupo": [c["ticker"] for c in cola_cupo],
                "siguiente_relevo": cola_txt,
                "asignacion_usd": cfg.asignacion_usd_default,
                "var_24h": 0.0,
            }

    return traders_actualizados


def construir_resumen_ejecutivo_html(est: dict, cfg: ConfiguracionV70) -> str:
    ts_art = html.escape(str(est.get("actualizado_art") or ""))
    apr = ((est.get("vineta_4_aprendizaje_y_calculadora") or {}).get("aprendizaje") or {})
    rojas = (est.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
    cierres = (est.get("vineta_5_ejecucion_pre_gatillo_y_ganancias") or {}).get("historial_cierres") or []
    pnl_por_tr = apr.get("pnl_cerrado_por_trader") or {}

    cobrado_3_tr = round(sum(a_float(pnl_por_tr.get(t.get("trader")), 0.0) for t in rojas), 2)
    vivo_3_tr = round(sum(a_float(t.get("pnl_vivo_usd"), 0.0) for t in rojas), 2)
    acumulado_total = round(cobrado_3_tr + vivo_3_tr, 2)
    perdidas_3_tr = round(sum(
        a_float(c.get("pnl_usd"), 0.0) for c in cierres
        if str(c.get("trader") or "").startswith("TRADER_ROJO") and a_float(c.get("pnl_usd"), 0.0) < 0
    ), 2)

    meta = cfg.meta_semanal_usd
    falta_meta = max(0.0, round(meta - acumulado_total, 2))

    bloque_top = [
        f"🎯 <b>MONTO META: ${meta:,.2f} USD</b>",
        f"💰 <b>ACUMULADO NETO (3 TRADERS): {acumulado_total:+.2f} USD</b> (Cobrado: {cobrado_3_tr:+.2f}$ | Vivo: {vivo_3_tr:+.2f}$)",
        f"📉 <b>PÉRDIDAS NETAS: {perdidas_3_tr:+.2f} USD</b> (Fees 0.20% descontados)",
        f"⏳ <b>FALTA PARA LA META: ${falta_meta:,.2f} USD</b>",
    ]

    traders_lines = ["", "🎯 <b>ESTADO DE LOS 3 FRANCOTIRADORES ROJOS:</b>"]
    for t in rojas:
        tid = str(t.get("trader") or "")
        tot_t = round(a_float(pnl_por_tr.get(tid), 0.0) + a_float(t.get("pnl_vivo_usd"), 0.0), 2)
        color_emoji = "🔴" if tot_t < 0 else "🟢"
        tk = html.escape(str(t.get("ticker") or "—"))

        if str(t.get("estado") or "").startswith(("OPERANDO", "DISPARO_")) and tk != "—":
            p_ent = fmt_precio(t.get("precio_entrada"))
            p_act = fmt_precio(t.get("precio_actual"))
            rend = a_float(t.get("rend_actual_pct"), 0.0)
            pico = a_float(t.get("max_subida_pct"), 0.0)
            traders_lines.append(
                f"{color_emoji} <b>{html.escape(tid)}</b>: <b>{tot_t:+.2f} USD</b> | "
                f"<code>{tk}</code> Ent <code>{p_ent}</code> → Act <code>{p_act}</code> (Neto <b>{rend:+.2f}%</b> | Pico +{pico:.2f}%)"
            )
        else:
            est_txt = html.escape(str(t.get("estado") or "En guardia"))
            relevo = html.escape(str(t.get("siguiente_relevo") or "—"))
            traders_lines.append(
                f"{color_emoji} <b>{html.escape(tid)}</b>: <b>{tot_t:+.2f} USD</b> | {est_txt} (Cola Jefe: {relevo})"
            )

    lines = [
        f"🤖 <b>TRADER IA FRANCOTIRADOR V7.0</b> • <code>{ts_art}</code>",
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


def generar_excel_limpio(est: dict, ruta_excel: str) -> str:
    wb = Workbook()
    wb.remove(wb.active)
    ts_art = str(est.get("actualizado_art") or ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"))

    font_banner = Font(name="Calibri", size=11, bold=True, color="FFFFFFFF")
    fill_banner = PatternFill(fill_type="solid", start_color="FF0F172A", end_color="FF0F172A")
    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFFFF")
    fill_header = PatternFill(fill_type="solid", start_color="FF1E293B", end_color="FF1E293B")
    font_data = Font(name="Calibri", size=10, bold=False, color="FF0F172A")
    fill_amarillo = PatternFill(fill_type="solid", start_color="FFFEF3C7", end_color="FFFEF3C7")
    fill_verde = PatternFill(fill_type="solid", start_color="FFDCFCE7", end_color="FFDCFCE7")
    fill_rojo = PatternFill(fill_type="solid", start_color="FFFEE2E2", end_color="FFFEE2E2")
    thin_side = Side(style="thin", color="FFCBD5E1")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    def _hoja(nombre: str, banner: str, headers: list, filas: list, fill=None):
        ws = wb.create_sheet(nombre)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
        c = ws.cell(1, 1, banner)
        c.font = font_banner
        c.fill = fill_banner
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        for idx, h in enumerate(headers, 1):
            ch = ws.cell(3, idx, h)
            ch.font = font_header
            ch.fill = fill_header
            ch.alignment = Alignment(horizontal="center", vertical="center")
            ch.border = border_cell
        for r_idx, fila in enumerate(filas or [["Sin registros"] + [""] * (len(headers) - 1)], 4):
            for c_idx in range(1, len(headers) + 1):
                cc = ws.cell(r_idx, c_idx, fila[c_idx - 1] if c_idx - 1 < len(fila) else "")
                cc.font = font_data
                if fill:
                    cc.fill = fill
                cc.border = border_cell
        for i in range(1, len(headers) + 1):
            ws.column_dimensions[ws.cell(3, i).column_letter].width = 20

    v2 = (est.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
    _hoja(
        "1_FRANCOTIRADORES_ROJOS",
        f"TRADER IA V7.0 • FRANCOTIRADORES ROJOS (TRAILING POR TRAMOS + FEES REALES) • {ts_art}",
        ["Trader", "Estado Gráfico", "Estado", "Moneda", "Alin 5m", "Entrada ($)", "Pico ($)", "Max %", "Actual ($)", "Stop Activo ($)", "PnL Neto ($)", "Cola Jefe"],
        [
            [
                t.get("trader"), t.get("estado_grafico"), t.get("estado"), t.get("ticker"),
                t.get("alineacion_5m"), t.get("precio_entrada"), t.get("pico_subida"),
                t.get("max_subida_pct"), t.get("precio_actual"), t.get("stop_loss"),
                t.get("pnl_vivo_usd"), ", ".join(t.get("cola_cupo") or []),
            ]
            for t in v2
        ],
        fill_amarillo,
    )

    hist = ((est.get("vineta_5_ejecucion_pre_gatillo_y_ganancias") or {}).get("historial_cierres") or [])
    _hoja(
        "2_HISTORIAL_CIERRES_NETO",
        f"HISTORIAL DE CIERRES NETOS (DESCONTANDO 0.20% COMISIONES BINANCE) • {ts_art}",
        ["Hora", "Trader", "Moneda", "Tipo Salida", "Entrada ($)", "Pico ($)", "Max %", "Salida ($)", "Rend Neto %", "PnL Neto ($)", "Detalle"],
        [
            [
                h.get("hora_cierre"), h.get("trader"), h.get("ticker"), h.get("tipo_salida"),
                h.get("precio_entrada"), h.get("pico_subida"), h.get("max_subida_pct"),
                h.get("precio_salida"), h.get("rend_pct"), h.get("pnl_usd"), h.get("detalle"),
            ]
            for h in hist
        ],
        fill_verde,
    )

    bit = ((est.get("vineta_7_bitacora_perdidas_ia") or {}).get("registros") or [])
    _hoja(
        "3_BITACORA_CORTES",
        f"BITÁCORA DE CORTES Y ENFRIAMIENTO • {ts_art}",
        ["Hora", "Trader", "Moneda", "Entrada ($)", "Pico ($)", "Corte ($)", "Var Neto %", "PnL Neto ($)", "Regla"],
        [
            [
                b.get("hora"), b.get("trader"), b.get("ticker"), b.get("precio_entrada"),
                b.get("pico"), b.get("precio_corte"), b.get("var_pct"), b.get("pnl_usd"), b.get("aprendizaje"),
            ]
            for b in bit
        ],
        fill_rojo,
    )

    tmp_xlsx = f"{ruta_excel}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp.xlsx"
    try:
        wb.save(tmp_xlsx)
        os.replace(tmp_xlsx, ruta_excel)
    finally:
        if os.path.exists(tmp_xlsx):
            try:
                os.remove(tmp_xlsx)
            except Exception:
                pass
    return ruta_excel


def enviar_telegram_si_configurado(session: requests.Session, texto_html: str, cfg: ConfiguracionV70, ruta_excel: str = "", incluir_excel: bool = False) -> bool:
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
        r = session.post(f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendMessage", json=payload, timeout=10)
        if r.status_code != 200:
            return False
        if incluir_excel and ruta_excel and os.path.isfile(ruta_excel):
            data_doc = {"chat_id": cfg.telegram_chat_id}
            if "message_thread_id" in payload:
                data_doc["message_thread_id"] = payload["message_thread_id"]
            with open(ruta_excel, "rb") as f_xlsx:
                session.post(
                    f"https://api.telegram.org/bot{cfg.telegram_bot_token}/sendDocument",
                    data=data_doc,
                    files={"document": (os.path.basename(ruta_excel), f_xlsx)},
                    timeout=20,
                )
        return True
    except Exception:
        return False


def ejecutar_ciclo_trader_ia(session: requests.Session, cfg: ConfiguracionV70, ciclo: int = 1) -> dict:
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

    paquete_jefe, origen_pase = recibir_ordenes_del_jefe(cfg)
    habilitados_jefe = set(paquete_jefe.get("habilitados") or [])

    tickers_precio = list(habilitados_jefe)
    for v_key in ("vineta_1_grupo_trader_verde", "vineta_2_grupo_trader_rojo"):
        for tr in ((estado_previo.get(v_key) or {}).get("traders") or []):
            tk = normalizar_ticker(tr.get("ticker"))
            p_ent = a_float(tr.get("precio_entrada"), 0.0)
            est_tr = str(tr.get("estado") or "")
            if tk and p_ent > 0 and est_tr.startswith(("OPERANDO", "DISPARO_")):
                tickers_precio.append(tk)

    mercado = consultar_solo_objetivos_jefe_binance(
        session=session,
        tickers_precio=tickers_precio,
        tickers_klines_5m=list(habilitados_jefe),
        cfg=cfg,
    )
    mapa_mercado = mercado.get("mapa") or {}
    analisis_5m = mercado.get("analisis_5m") or {}

    def _enriquecer(lista_raw: list) -> list:
        res = []
        for item in lista_raw:
            tk = item["ticker"]
            m = mapa_mercado.get(tk) or {}
            p = a_float(m.get("precio"), a_float(item.get("precio_ref"), 0.0))
            if p <= 0:
                continue
            a5 = analisis_5m.get(tk) or {}
            copia = dict(item)
            copia["precio_actual"] = round(p, 8)
            copia["var_24h"] = a_float(m.get("cambio_24h"), 0.0)
            copia["estado_grafico"] = a5.get("estado_grafico", "COMPRESION")
            copia["alineacion_5m"] = a5.get("alineacion_txt", "—")
            copia["vol_surge_5m"] = a5.get("vol_surge_5m", 1.0)
            copia["rsi_5m"] = a5.get("rsi_5m", 50.0)
            res.append(copia)
        return res

    rojas_jefe = _enriquecer(paquete_jefe.get("rojas") or [])
    verdes_jefe = _enriquecer(paquete_jefe.get("verdes") or [])

    prev_v4 = (estado_previo.get("vineta_4_aprendizaje_y_calculadora") or {})
    aprendizaje = dict(prev_v4.get("aprendizaje") or {})
    aprendizaje.update({
        "version_activa": VERSION_BOT,
        "semana_activa": sem_iso,
        "comision_ida_vuelta_pct": cfg.comision_ida_vuelta_pct,
        "firma_cadena_sincronizada": paquete_jefe.get("firma_cadena", ""),
    })
    aprendizaje.setdefault("trades_cerrados", 0)
    aprendizaje.setdefault("ganadoras", 0)
    aprendizaje.setdefault("perdedoras", 0)
    aprendizaje.setdefault("pnl_cerrado_sprint_usd", 0.0)
    aprendizaje.setdefault("pnl_cerrado_por_trader", {f"TRADER_{g}_{n}": 0.0 for g in ("ROJO", "VERDE") for n in (1, 2, 3)})
    aprendizaje.setdefault("deuda_recuperacion_trader", {f"TRADER_{g}_{n}": 0.0 for g in ("ROJO", "VERDE") for n in (1, 2, 3)})
    aprendizaje.setdefault("aprendizaje_por_moneda", {})
    aprendizaje.setdefault("historial_cierres", [])
    aprendizaje.setdefault("bitacora_perdidas_y_acciones", [])

    traders_rojos = gestionar_traders_francotirador(
        ((estado_previo.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []),
        rojas_jefe, mapa_mercado, analisis_5m, aprendizaje, True, ts_art, cfg
    )
    traders_verdes = gestionar_traders_francotirador(
        ((estado_previo.get("vineta_1_grupo_trader_verde") or {}).get("traders") or []),
        verdes_jefe, mapa_mercado, analisis_5m, aprendizaje, False, ts_art, cfg
    )

    pnl_cerrado = a_float(aprendizaje.get("pnl_cerrado_sprint_usd"), 0.0)
    pnl_flotante = round(sum(a_float(t.get("pnl_vivo_usd")) for t in traders_rojos + traders_verdes), 2)
    deuda_total = round(sum(a_float(v) for v in (aprendizaje.get("deuda_recuperacion_trader") or {}).values()), 2)

    estado_nuevo = {
        "bot": "TRADER IA FRANCOTIRADOR",
        "version": VERSION_BOT,
        "actualizado_art": ts_art,
        "semana": sem_iso,
        "firma_cadena": paquete_jefe.get("firma_cadena", ""),
        "fuentes_vivo": {
            "pase_jefe": origen_pase,
            "binance_live_ok": bool(mercado.get("live_ok")),
        },
        "vineta_1_grupo_trader_verde": {"traders_count": cfg.traders_por_grupo, "traders": traders_verdes},
        "vineta_2_grupo_trader_rojo": {"traders_count": cfg.traders_por_grupo, "traders": traders_rojos},
        "vineta_3_mesa_limpia_jefe": {"rojas": rojas_jefe, "verdes": verdes_jefe},
        "vineta_4_aprendizaje_y_calculadora": {
            "aprendizaje": aprendizaje,
            "calculadora_meta": {
                "modo": "FRANCOTIRADOR_PURO (Solo ejecuta órdenes masticadas del Jefe)",
                "comision_spot_ida_vuelta_pct": cfg.comision_ida_vuelta_pct,
                "regla_salida": f"Tramo1 Stop -{cfg.stop_perdida_max_pct:.1f}% | Tramo2 (+{cfg.activacion_tolerancia_cero_pct:.2f}%) Tol.0 +{cfg.blindaje_piso_real_neto_pct:.2f}% neto & -{cfg.retroceso_pico_tramo2_pct:.2f}% | Tramo3 (>+{cfg.umbral_expansion_tramo3_pct:.1f}%) -{cfg.retroceso_pico_tramo3_pct:.2f}%",
                "capital_base_usd": cfg.capital_base_usd,
                "capital_por_trader_usd": cfg.asignacion_usd_default,
                "meta_semanal_usd": cfg.meta_semanal_usd,
                "pnl_cerrado_sprint_usd": pnl_cerrado,
                "pnl_flotante_vivo_usd": pnl_flotante,
                "pnl_neto_semana_usd": round(pnl_cerrado + pnl_flotante, 2),
                "deuda_recuperacion_activa_usd": deuda_total,
            },
        },
        "vineta_5_ejecucion_pre_gatillo_y_ganancias": {"historial_cierres": aprendizaje.get("historial_cierres") or []},
        "vineta_7_bitacora_perdidas_ia": {"registros": aprendizaje.get("bitacora_perdidas_y_acciones") or []},
    }

    escribir_json_atomico(cfg.archivo_salida_trader, estado_nuevo)
    generar_excel_limpio(estado_nuevo, cfg.archivo_excel_registro)

    resumen_html = construir_resumen_ejecutivo_html(estado_nuevo, cfg)
    escribir_texto_atomico(cfg.archivo_reporte_txt, resumen_html + "\n")

    if cfg.enviar_telegram_cada_ciclo:
        enviar_telegram_si_configurado(session, resumen_html, cfg, cfg.archivo_excel_registro, cfg.enviar_excel_telegram)

    return estado_nuevo


def main():
    cfg = ConfiguracionV70()
    modo_continuo = a_bool(os.getenv("TRADER_CONTINUO") or os.getenv("MODO_CONTINUO_VIVO"), True)
    max_ciclos = int(float(os.getenv("TRADER_MAX_CICLOS") or 0))
    modo_rapido = a_bool(os.getenv("MODO_RAPIDO_2M"), False)

    if os.getenv("DURACION_RAPIDA_SEGUNDOS") not in (None, ""):
        duracion_max_s = max(0.0, float(os.getenv("DURACION_RAPIDA_SEGUNDOS") or 0.0))
    else:
        duracion_max_s = 120.0 if modo_rapido else 0.0

    inicio_mono = time.monotonic()
    session = requests.Session()
    session.headers.update({"User-Agent": f"TraderIA/{VERSION_BOT}"})

    ciclo = 0
    ultimo_estado = None
    print(f"🎯 Iniciando {VERSION_BOT} | Poll={cfg.poll_vivo_segundos}s | DuracionMax={duracion_max_s:.0f}s", flush=True)

    while True:
        ciclo += 1
        t0 = time.monotonic()
        try:
            est = ejecutar_ciclo_trader_ia(session, cfg, ciclo=ciclo)
            ultimo_estado = est
            rojas = (est.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
            det = " | ".join(f"{t['trader']}:{t['ticker']}[{t['estado_grafico']}]" for t in rojas)
            fuentes = est.get("fuentes_vivo") or {}
            print(f"[{est['actualizado_art']}] Ciclo #{ciclo} | PaseJefe={fuentes.get('pase_jefe')} | {det}", flush=True)
        except Exception as e:
            print(f"⚠️ Error en ciclo #{ciclo}: {e}", flush=True)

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

    if ultimo_estado is not None and not cfg.enviar_telegram_cada_ciclo:
        resumen_final = construir_resumen_ejecutivo_html(ultimo_estado, cfg)
        tg_ok = enviar_telegram_si_configurado(
            session,
            resumen_final,
            cfg,
            ruta_excel=cfg.archivo_excel_registro,
            incluir_excel=cfg.enviar_excel_telegram,
        )
        print(f"📨 Reporte final Telegram: {'OK' if tg_ok else 'NO_ENVIADO'}", flush=True)


if __name__ == "__main__":
    main()
