#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOT ETAPA 2: PRE-EXPLOSIÓN UNIFICADO + AUTOPSIA FORENSE 24H + DOBLE CARRIL 5M
================================================================================
Versión: v3.8-PREGATILLO-CONTRATO-MATRIZ
Destino Telegram configurado por defecto:
- Enlace tema: https://t.me/c/3937091631/2464
- Chat ID Supergrupo: -1003937091631
- Topic / Thread ID ("Pre explosion"): 2464

Mejoras aplicadas sobre v3.7-AUTOPSIA-SOLIDIFICADA:
1. Definición unificada y explícita de `pregatillo` (5m + 15m + compresión BB/EMA
   + OB ratio + Taker Buy) para cada candidata, evitando estados dispersos.
2. Bloque dedicado y estructurado de `monedas_comprimidas_en_rojo` (todas las
   monedas en etapa ROJO comprimidas sin extensión/caída extrema, con detalle
   completo de caja, compresión 1h/15m, pregatillo 5m, SL/TP1 y ventana ideal).
3. Contrato de salida limpio y estandarizado en `reporte_ia_pre_explosion.json`
   (`matriz_central_sync`) listo para que `matriz_central` lo tome en espejo
   sin ambigüedad y lo entregue en detalle al Asistente, Jefe y Trader IA.
4. Persistencia atómica también para archivos JSON (evita lecturas parciales o
   corruptas cuando `matriz_central` lee en paralelo en modo continuo).
"""

import os
import re
import json
import math
import time
import html
import random
import shutil
import logging
import tempfile
import threading
from datetime import datetime, timedelta, timezone
from concurrent.futures import ThreadPoolExecutor, as_completed

import requests
import openpyxl

# ==============================================================================
# 1. CONFIGURACIÓN GLOBAL, TELEGRAM TARGET Y CACHÉS EN MEMORIA
# ==============================================================================
VERSION_TAG = "v3.8-PREGATILLO-CONTRATO-MATRIZ"
TZ_ART = timezone(timedelta(hours=-3))


def _ruta_segura_archivo(env_var: str, defecto: str) -> str:
    raw = os.getenv(env_var, defecto).strip() or defecto
    limpio = re.sub(r'[\x00-\x1f<>:"|?*]', "_", raw)
    return limpio or defecto


EXCEL_PRE_FILE = _ruta_segura_archivo("EXCEL_PRE_FILE", "AUDITORIA_PRE_EXPLOSION_UNIFICADA_COMPLETA-v3.xlsx")
REPORTE_IA_PRE_FILE = _ruta_segura_archivo("REPORTE_IA_PRE_FILE", "reporte_ia_pre_explosion.json")
HISTORIAL_PATRONES_ROJAS_FILE = _ruta_segura_archivo("HISTORIAL_PATRONES_ROJAS_FILE", "historial_patrones_rojas.json")
HISTORIAL_GANADORAS_FILE = _ruta_segura_archivo("HISTORIAL_GANADORAS_FILE", "historial_ganadoras.json")
PUENTE_CAZADOR_FILE = _ruta_segura_archivo("PUENTE_CAZADOR_FILE", "puente_cazador_pre_explosion.json")

# Destino Telegram fijado según captura: t.me/c/3937091631/2464 ("Pre explosion")
DEFAULT_TELEGRAM_CHAT_ID = "-1003937091631"
DEFAULT_TELEGRAM_TOPIC_ID = "2464"

TELEGRAM_BOT_TOKEN = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID", "").strip() or DEFAULT_TELEGRAM_CHAT_ID)
TELEGRAM_TOPIC_ID = (os.getenv("TELEGRAM_TOPIC_ID", "").strip() or DEFAULT_TELEGRAM_TOPIC_ID)

BINANCE_SPOT_ENDPOINTS = [
    "https://api.binance.com",
    "https://api1.binance.com",
    "https://api2.binance.com",
    "https://api3.binance.com",
    "https://data-api.binance.vision",
]

MAX_WORKERS_BINANCE = max(1, min(16, int(os.getenv("MAX_WORKERS_BINANCE", "8"))))
UMBRAL_GANADORA_PCT = 8.0
MIN_VOL_USDT_24H = float(os.getenv("MIN_VOL_USDT_24H", "250000"))

HOJA_GANADORAS_HIST = "3_GANADORAS_HOY"
HOJA_AUTOPSIA_12 = "12_AUTOPSIA_GANADORAS"
HOJA_ORDEN_AMARILLAS = "14_HISTORIAL_AMARILLAS"
HOJA_ORDEN_ROJAS = "15_HISTORIAL_ROJAS"
HOJA_PATRONES_16 = "16_PATRONES_GANADORAS_VS_ROJAS"
HOJA_CARRIL2_5M = "17_PRE_GATILLO_5M_ROJAS"
HOJA_CARRIL1_AUTOPSIA = "18_AUTOPSIA_GANADORAS_24H"
HOJA_CALIBRACION_5M = "19_CALIBRACION_5M"

HOJAS_LEGADAS_DUPLICADAS = {
    "14_HISTORIAL_ORDEN_AMARILLAS",
    "15_HISTORIAL_ORDEN_ROJAS",
    "17_PREGATILLO_5M_FUTURO",
    "19_CALIBRACION_PATRON_5M",
    "AUDIT_DIAGNOSTICO",
}

STABLE_BASES = {
    "USDC", "FDUSD", "TUSD", "BUSD", "USDP", "DAI", "EUR", "AEUR",
    "USD1", "USDE", "PYUSD", "RLUSD", "PAXG", "XAUT", "WBTC", "WETH"
}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
log = logging.getLogger("PRE_EXPLOSION")

_CACHE_LOCK = threading.Lock()
_CACHE_KLINES_HIST = {}
_CACHE_BTC_1H = {}


# ==============================================================================
# 2. UTILIDADES DE TIEMPO, RED, FORMATEO, INDICADORES Y PERSISTENCIA ATÓMICA
# ==============================================================================
def ahora_art() -> datetime:
    return datetime.now(timezone.utc).astimezone(TZ_ART)


def _extraer_dt_art(ctx: dict) -> datetime:
    dt = ctx.get("dt_art")
    if isinstance(dt, datetime):
        return dt if dt.tzinfo else dt.replace(tzinfo=TZ_ART)
    return ahora_art()


def _a_float_seguro(val, default: float = 0.0) -> float:
    if val is None or isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        return default if math.isnan(float(val)) or math.isinf(float(val)) else float(val)
    try:
        s = str(val).strip().replace("%", "").replace("x", "").replace("$", "").replace(",", "")
        if not s or s.upper() in ("N/A", "NONE", "NULL", "-", "NAN"):
            return default
        f = float(s)
        return default if math.isnan(f) or math.isinf(f) else f
    except Exception:
        return default


def _valor_celda_seguro(val):
    if val is None:
        return ""
    if isinstance(val, (int, float, bool)):
        if isinstance(val, float) and (math.isnan(val) or math.isinf(val)):
            return 0.0
        return val
    s = str(val)
    if s.startswith(("=", "+", "-", "@")) and not isinstance(val, (int, float)):
        try:
            float(s)
        except Exception:
            if not s.startswith(("+", "-")):
                return "'" + s
    return s


def _normalizar_sym_base(ticker_or_sym: str) -> tuple:
    raw = str(ticker_or_sym or "").strip().upper().replace("/", "").replace("-", "")
    if not raw:
        return "", ""
    if raw.endswith("USDT") and len(raw) > 4:
        return raw, raw[:-4]
    return f"{raw}USDT", raw


def _normalizar_telegram_target(chat_id_raw: str, topic_id_raw: str) -> tuple:
    cid = str(chat_id_raw or "").strip()
    tid = str(topic_id_raw or "").strip()

    m_link = re.search(r"t\.me/c/(\d+)(?:/(\d+))?", cid)
    if m_link:
        cid = f"-100{m_link.group(1)}"
        if m_link.group(2) and not tid:
            tid = m_link.group(2)
    elif cid.isdigit() and not cid.startswith("-100"):
        cid = f"-100{cid}"

    if not cid:
        cid = DEFAULT_TELEGRAM_CHAT_ID
    if not tid:
        tid = DEFAULT_TELEGRAM_TOPIC_ID

    return cid, tid


def formatear_precio(precio: float) -> str:
    p = _a_float_seguro(precio, 0.0)
    if p <= 0:
        return "0"
    if p >= 100:
        return f"{p:,.2f}"
    if p >= 1:
        return f"{p:.4f}"
    if p >= 0.01:
        return f"{p:.6f}"
    return f"{p:.8f}"


def _limpiar_html_seguro(texto: str) -> str:
    return str(texto or "").replace("\x00", "")


def _peticion_binance_con_reintento(
    session: requests.Session,
    path: str,
    params: dict = None,
    timeout: float = 8.0,
    max_reintentos_por_host: int = 2,
):
    if session is None:
        return None
    endpoints = list(BINANCE_SPOT_ENDPOINTS)
    if len(endpoints) > 2:
        random.shuffle(endpoints[1:])

    for base_url in endpoints:
        url = f"{base_url.rstrip('/')}{path}"
        for intento in range(max_reintentos_por_host):
            try:
                resp = session.get(url, params=params, timeout=timeout)
                if resp.status_code == 200:
                    return resp.json()
                if resp.status_code == 429:
                    espera = min(2.5, 0.35 * (2 ** intento) + random.uniform(0.05, 0.25))
                    time.sleep(espera)
                    continue
                if resp.status_code >= 500:
                    time.sleep(0.15 * (intento + 1))
                    continue
                break
            except Exception:
                time.sleep(0.12 * (intento + 1))
    return None


def _calcular_ema_serie(vals: list, period: int) -> list:
    if not vals:
        return []
    k = 2.0 / (period + 1.0)
    emas = [float(vals[0])]
    for v in vals[1:]:
        emas.append(float(v) * k + emas[-1] * (1.0 - k))
    return emas


def calcular_rsi(closes: list, period: int = 14) -> float:
    if not closes or len(closes) <= period:
        return 50.0
    deltas = [float(closes[i]) - float(closes[i - 1]) for i in range(1, len(closes))]
    gains = [max(d, 0.0) for d in deltas[:period]]
    losses = [max(-d, 0.0) for d in deltas[:period]]
    avg_gain = sum(gains) / period
    avg_loss = sum(losses) / period
    for d in deltas[period:]:
        avg_gain = (avg_gain * (period - 1) + max(d, 0.0)) / period
        avg_loss = (avg_loss * (period - 1) + max(-d, 0.0)) / period
    if avg_loss == 0:
        return 100.0 if avg_gain > 0 else 50.0
    rs = avg_gain / avg_loss
    return round(100.0 - (100.0 / (1.0 + rs)), 2)


def _cargar_json_seguro(path: str, default):
    if not path or not os.path.exists(path):
        return default
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
        if type(default) is dict and not isinstance(data, dict):
            return default
        if type(default) is list and not isinstance(data, list):
            return default
        return data
    except Exception as e:
        log.warning(f"No se pudo leer JSON '{path}': {e}")
        return default


def _guardar_json_atomico(path: str, payload) -> None:
    """Escribe JSON de forma atómica para evitar lecturas parciales por Matriz Central."""
    if not path:
        return
    dir_dest = os.path.dirname(os.path.abspath(path)) or "."
    fd, tmp_path = tempfile.mkstemp(prefix=".tmp_json_", suffix=".json", dir=dir_dest)
    os.close(fd)
    try:
        with open(tmp_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        shutil.move(tmp_path, path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass


def _purgar_hojas_legadas(wb: openpyxl.Workbook) -> list:
    eliminadas = []
    for sh in list(wb.sheetnames):
        if sh in HOJAS_LEGADAS_DUPLICADAS and len(wb.sheetnames) > 1:
            del wb[sh]
            eliminadas.append(sh)
    return eliminadas


def _guardar_workbook_atomico(wb: openpyxl.Workbook, excel_path: str) -> None:
    dir_dest = os.path.dirname(os.path.abspath(excel_path)) or "."
    fd, tmp_path = tempfile.mkstemp(prefix=".tmp_pre_exp_", suffix=".xlsx", dir=dir_dest)
    os.close(fd)
    try:
        wb.save(tmp_path)
        shutil.move(tmp_path, excel_path)
    finally:
        if os.path.exists(tmp_path):
            try:
                os.remove(tmp_path)
            except Exception:
                pass


def _asegurar_excel_pre_file() -> str:
    if os.path.exists(EXCEL_PRE_FILE):
        return EXCEL_PRE_FILE

    ts_now = ahora_art().strftime("%Y-%m-%d %H:%M")
    wb = openpyxl.Workbook()
    ws0 = wb.active
    ws0.title = "0_PORTADA_CONTROL"
    ws0["A1"] = f"SISTEMA INTEGRADO PRE-EXPLOSIÓN {VERSION_TAG} ({ts_now} ART)"
    ws0["A2"] = "Pipeline unificado Etapa 1 (Cazador) -> Etapa 2 (Pre-Explosión + Autopsia Forense + Doble Carril 5m)"

    ws1 = wb.create_sheet("1_RESUMEN_EJECUTIVO")
    ws1["A1"] = f"RESUMEN EJECUTIVO PRE-EXPLOSIÓN — 0 MONEDAS ({ts_now} ART)"
    ws1["A2"] = f"Actualizado: {ts_now} ART | Modo: ESPEJO {VERSION_TAG}"
    ws1["A5"] = "Universo Spot Activo"
    ws1["A6"] = "Candidatas Aptas"
    ws1["A7"] = "Gatillos 15m Activos"
    ws1["A8"] = "Ganadoras Hoy (00h ART)"
    ws1["A10"] = "Diagnóstico Ejecutivo"

    ws2 = wb.create_sheet("2_CANDIDATAS_PRE_EXPLOSION")
    ws2["A1"] = f"CANDIDATAS TÉCNICAS PRE-EXPLOSIÓN ({ts_now} ART)"
    headers_2 = [
        "Moneda", "Etapa", "Apta", "Score", "Precio", "Var_24h_%",
        "RSI_1h", "Vol_1h", "Gatillo_15m", "OB_Ratio", "Checks", "Faltantes", "SL", "TP1"
    ]
    for idx, h in enumerate(headers_2, 1):
        ws2.cell(4, idx, h)

    ws3 = wb.create_sheet(HOJA_GANADORAS_HIST)
    ws3["A1"] = f"GANADORAS HISTÓRICAS Y DEL DÍA >= +8% ({ts_now} ART)"
    headers_3 = [
        "Fecha Ganadora", "Fecha Verde", "Moneda", "Precio Entrada",
        "Max Subida %", "En_Pre_Explosion", "Estado_Radar", "Observacion"
    ]
    for idx, h in enumerate(headers_3, 1):
        ws3.cell(4, idx, h)

    for titulo in [
        "4_TOP_OPERATIVO_PANEL",
        "5_SEGUIMIENTO_CAZADOR_E1",
        "6_FILTROS_Y_REGLAS",
        "7_METRICAS_VOLUMEN_OB",
        "8_ALERTAS_ENVIADAS",
        "9_BITACORA_CORRIDAS",
        "10_PARAMETROS_SISTEMA",
        "11_PRECISION_ROJAS",
        HOJA_AUTOPSIA_12,
        "13_CONSOLIDADO_DIARIO",
        HOJA_ORDEN_AMARILLAS,
        HOJA_ORDEN_ROJAS,
        HOJA_PATRONES_16,
        HOJA_CARRIL2_5M,
        HOJA_CARRIL1_AUTOPSIA,
        HOJA_CALIBRACION_5M,
    ]:
        ws_x = wb.create_sheet(titulo)
        ws_x["A1"] = f"{titulo} ({ts_now} ART)"

    _guardar_workbook_atomico(wb, EXCEL_PRE_FILE)
    return EXCEL_PRE_FILE


# ==============================================================================
# 3. PASO 1 Y PASO 2: HIDRATACIÓN DE REGISTRO E1 Y UNIVERSO SPOT BINANCE ACTIVO
# ==============================================================================
def paso_1_hidratar_registro(ctx: dict) -> dict:
    dt_art = _extraer_dt_art(ctx)
    ctx["ts_now"] = dt_art.strftime("%Y-%m-%d %H:%M")
    ctx["fecha_hoy"] = dt_art.strftime("%Y-%m-%d")

    session = requests.Session()
    session.headers.update({"User-Agent": f"PreExplosionBot/{VERSION_TAG}"})
    ctx["session"] = session

    data_g = _cargar_json_seguro(HISTORIAL_GANADORAS_FILE, {})
    reg = data_g.get("registro_verdes")
    if not isinstance(reg, dict):
        reg = {}
        data_g["registro_verdes"] = reg
    ctx["data_ganadoras"] = data_g

    puente_raw = _cargar_json_seguro(PUENTE_CAZADOR_FILE, {})
    puente = {}
    ultimas_syms = set()
    if isinstance(puente_raw, dict):
        items_p = puente_raw.get("monedas") or puente_raw.get("activas") or puente_raw
        if isinstance(items_p, dict):
            for k, v in items_p.items():
                if not isinstance(v, dict):
                    continue
                sym, base = _normalizar_sym_base(v.get("symbol") or k)
                if not sym:
                    continue
                puente[sym] = {
                    "symbol": sym,
                    "ticker": base,
                    "color": str(v.get("color") or v.get("estado") or "VERDE").upper(),
                    "prob_e1": _a_float_seguro(v.get("prob_e1") or v.get("score"), 65.0),
                    "rep_e1": int(_a_float_seguro(v.get("rep_e1") or v.get("repeticiones"), 1)),
                    "activo_hoy": bool(v.get("activo_hoy", True)),
                }
                if puente[sym]["activo_hoy"]:
                    ultimas_syms.add(sym)

    for sym, info in reg.items():
        if not isinstance(info, dict):
            continue
        sym_n, base_n = _normalizar_sym_base(sym)
        if not sym_n:
            continue
        if sym_n not in puente:
            puente[sym_n] = {
                "symbol": sym_n,
                "ticker": base_n,
                "color": str(info.get("color_actual") or "VERDE").upper(),
                "prob_e1": _a_float_seguro(info.get("prob_e1"), 60.0),
                "rep_e1": int(_a_float_seguro(info.get("apariciones"), 1)),
                "activo_hoy": str(info.get("ultima_fecha", ""))[:10] == ctx["fecha_hoy"],
            }
        if str(info.get("ultima_fecha", ""))[:10] == ctx["fecha_hoy"]:
            ultimas_syms.add(sym_n)

    memoria_60d = {}
    for sym, info in reg.items():
        if not isinstance(info, dict):
            continue
        sym_n, _ = _normalizar_sym_base(sym)
        if not sym_n:
            continue
        memoria_60d[sym_n] = {
            "apariciones_reg": int(_a_float_seguro(info.get("apariciones"), 1)),
            "fue_invalidada": bool(info.get("fue_invalidada", False)),
            "ult_invalidada": bool(info.get("ult_invalidada", False)),
        }

    ctx["puente_cazador"] = puente
    ctx["ultimas_cazador_syms"] = ultimas_syms
    ctx["memoria_radar_60d"] = memoria_60d
    ctx["auditoria_amarillas"] = {}
    ctx["auditoria_rojas"] = {}
    log.info(f"[PASO 1/6] Registro hidratado | Puente E1: {len(puente)} | Activas hoy: {len(ultimas_syms)}.")
    return ctx


def paso_2_obtener_mercado(ctx: dict) -> dict:
    session = ctx.get("session") or requests.Session()
    raw_24h = _peticion_binance_con_reintento(session, "/api/v3/ticker/24hr", timeout=12.0)
    tickers_24h = raw_24h if isinstance(raw_24h, list) else []
    symbols_trading = set()

    if tickers_24h:
        raw_info = _peticion_binance_con_reintento(session, "/api/v3/exchangeInfo", timeout=10.0)
        if isinstance(raw_info, dict):
            for s_obj in raw_info.get("symbols") or []:
                if (
                    str(s_obj.get("quoteAsset") or "").upper() == "USDT"
                    and str(s_obj.get("status") or "").upper() == "TRADING"
                ):
                    symbols_trading.add(str(s_obj.get("symbol") or "").upper())

    now_ms = int(datetime.now(timezone.utc).timestamp() * 1000)
    max_antiguedad_close_ms = 36 * 3600 * 1000

    mapa_mkt = {}
    activos = set()
    descartados_inactivos = 0

    for t in tickers_24h:
        if not isinstance(t, dict):
            continue
        sym = str(t.get("symbol") or "").upper()
        if not sym.endswith("USDT"):
            continue
        if symbols_trading and sym not in symbols_trading:
            descartados_inactivos += 1
            continue

        base = sym[:-4]
        if not base or base in STABLE_BASES or base.endswith(("UP", "DOWN", "BULL", "BEAR")):
            continue

        last_p = _a_float_seguro(t.get("lastPrice"), 0.0)
        open_p = _a_float_seguro(t.get("openPrice"), 0.0)
        high_p = _a_float_seguro(t.get("highPrice"), last_p)
        low_p = _a_float_seguro(t.get("lowPrice"), last_p)
        pct_24h = _a_float_seguro(t.get("priceChangePercent"), 0.0)
        vol_usdt = _a_float_seguro(t.get("quoteVolume"), 0.0)
        trades_cnt = int(_a_float_seguro(t.get("count"), 0))
        close_time_ms = int(_a_float_seguro(t.get("closeTime"), 0))

        if last_p <= 0 or vol_usdt <= 0 or trades_cnt <= 0:
            descartados_inactivos += 1
            continue
        if close_time_ms > 0 and (now_ms - close_time_ms) > max_antiguedad_close_ms:
            descartados_inactivos += 1
            continue

        mapa_mkt[sym] = {
            "symbol": sym,
            "base": base,
            "precio_f": last_p,
            "open_f": open_p,
            "high_f": high_p,
            "low_f": low_p,
            "pct_24h": pct_24h,
            "vol_usdt": vol_usdt,
            "trades_24h": trades_cnt,
            "close_time_ms": close_time_ms,
        }
        activos.add(sym)

    ctx["mapa_mkt"] = mapa_mkt
    ctx["activos"] = activos
    log.info(
        f"[PASO 2/6] Universo Spot Binance USDT activo: {len(mapa_mkt)} pares "
        f"(deslistados/pausados filtrados: {descartados_inactivos})."
    )
    return ctx


# ==============================================================================
# 4. PASO 3: EVALUACIÓN TÉCNICA DE CANDIDATAS PRE-EXPLOSIÓN (1H / 15M / OB)
# ==============================================================================
def _obtener_ob_ratio_spot(session: requests.Session, symbol: str, precio_ref: float) -> float:
    data = _peticion_binance_con_reintento(
        session,
        "/api/v3/depth",
        params={"symbol": symbol, "limit": 20},
        timeout=6.0,
        max_reintentos_por_host=1,
    )
    if not isinstance(data, dict):
        return 1.0
    bids = data.get("bids") or []
    asks = data.get("asks") or []
    bid_vol = sum(float(p) * float(q) for p, q in bids[:15] if len(p) >= 0 and len(q) >= 0)
    ask_vol = sum(float(p) * float(q) for p, q in asks[:15] if len(p) >= 0 and len(q) >= 0)
    if ask_vol > 0:
        return round(bid_vol / ask_vol, 2)
    return 1.0


def _analizar_par_pre_explosion(session: requests.Session, info_mkt: dict, puente_item: dict, reg_item: dict) -> dict:
    sym = info_mkt["symbol"]
    base = info_mkt["base"]
    precio = info_mkt["precio_f"]
    pct_24h = info_mkt["pct_24h"]

    k1h = _peticion_binance_con_reintento(
        session, "/api/v3/klines", params={"symbol": sym, "interval": "1h", "limit": 40}, timeout=7.0, max_reintentos_por_host=1
    )
    k15 = _peticion_binance_con_reintento(
        session, "/api/v3/klines", params={"symbol": sym, "interval": "15m", "limit": 40}, timeout=7.0, max_reintentos_por_host=1
    )
    if not isinstance(k1h, list) or not isinstance(k15, list) or len(k1h) < 15 or len(k15) < 15:
        return {}

    k1h_cerradas = k1h[:-1] if len(k1h) > 16 else k1h
    k15_cerradas = k15[:-1] if len(k15) > 16 else k15

    closes_1h = [float(x[4]) for x in k1h_cerradas]
    vols_1h = [float(x[7]) for x in k1h_cerradas]
    rsi_1h = calcular_rsi(closes_1h, 14)

    # Compresión Bollinger 1h (BB Width) y ancho de caja reciente 15m para detectar compresión en rojo
    c1h_bb = closes_1h[-20:] if len(closes_1h) >= 20 else closes_1h
    sma20_1h = sum(c1h_bb) / len(c1h_bb) if c1h_bb else precio
    std20_1h = math.sqrt(sum((v - sma20_1h) ** 2 for v in c1h_bb) / len(c1h_bb)) if c1h_bb else 0.0
    bb_width_1h_pct = round(((4.0 * std20_1h) / sma20_1h) * 100.0, 2) if sma20_1h > 0 else 10.0

    v1h_now = vols_1h[-1]
    v1h_ma = sum(vols_1h[-11:-1]) / 10.0 if len(vols_1h) >= 11 else (sum(vols_1h[:-1]) / max(1, len(vols_1h) - 1))
    vol_surge_1h = round(v1h_now / v1h_ma, 2) if v1h_ma > 0 else 1.0

    closes_15 = [float(x[4]) for x in k15_cerradas] + [float(k15[-1][4])]
    highs_15_prev = [float(x[2]) for x in k15_cerradas]
    lows_15_prev = [float(x[3]) for x in k15_cerradas]
    vols_15_prev = [float(x[7]) for x in k15_cerradas]
    v15_now = max(float(k15[-1][7]), vols_15_prev[-1])
    v15_ma = sum(vols_15_prev[-9:-1]) / 8.0 if len(vols_15_prev) >= 9 else (sum(vols_15_prev[:-1]) / max(1, len(vols_15_prev) - 1))
    vol_ratio_15m = round(v15_now / v15_ma, 2) if v15_ma > 0 else 1.0

    ema7_15 = _calcular_ema_serie(closes_15, 7)[-1]
    ema25_15 = _calcular_ema_serie(closes_15, 25)[-1]
    techo_15 = max(highs_15_prev[-9:]) if len(highs_15_prev) >= 9 else max(highs_15_prev)
    piso_15 = min(lows_15_prev[-9:]) if len(lows_15_prev) >= 9 else min(lows_15_prev)
    rango_caja_15m_pct = round(((techo_15 - piso_15) / piso_15) * 100.0, 2) if piso_15 > 0 else 99.0
    gatillo_15m = (closes_15[-1] > techo_15) and (vol_ratio_15m >= 1.45)

    ob_ratio = _obtener_ob_ratio_spot(session, sym, precio)

    c1_rsi = 45.0 <= rsi_1h <= 70.0
    c2_vol1h = vol_surge_1h >= 1.25
    c3_vol15 = vol_ratio_15m >= 1.30
    c4_ema = ema7_15 > ema25_15
    c5_ob = ob_ratio >= 1.25
    c6_rango = -5.5 <= pct_24h <= 11.8

    checks = [c1_rsi, c2_vol1h, c3_vol15, c4_ema, c5_ob, c6_rango]
    checks_ok = sum(int(x) for x in checks)
    faltantes = []
    if not c1_rsi:
        faltantes.append("RSI1h")
    if not c2_vol1h:
        faltantes.append("Vol1h")
    if not c3_vol15:
        faltantes.append("Vol15m")
    if not c4_ema:
        faltantes.append("EMA15m")
    if not c5_ob:
        faltantes.append("OB")
    if not c6_rango:
        faltantes.append("Rango24h")

    prob_e1 = _a_float_seguro((puente_item or {}).get("prob_e1"), 55.0)
    rep_e1 = int(_a_float_seguro((puente_item or {}).get("rep_e1"), 1))
    en_cazador = bool(puente_item or reg_item)
    es_radar_e1 = bool((puente_item or {}).get("activo_hoy", False))

    score_comb = round(
        checks_ok * 11.5
        + min(vol_surge_1h, 4.0) * 4.5
        + min(vol_ratio_15m, 4.0) * 4.5
        + min(ob_ratio, 3.0) * 4.0
        + (prob_e1 * 0.15 if en_cazador else 0.0),
        1,
    )
    precision_pct = min(98, int(42 + checks_ok * 8 + (6 if gatillo_15m else 0)))

    if checks_ok >= 5 and (gatillo_15m or ob_ratio >= 1.35):
        etapa = "ROJO"
    elif checks_ok >= 4:
        etapa = "AMARILLO" if en_cazador else "INVESTIGACION_AMARILLA"
    else:
        etapa = "VERDE"

    extendida_24h = pct_24h > 12.0
    caida_fuerte_24h = pct_24h < -6.0
    comprimida_bb_o_caja = (bb_width_1h_pct <= 8.5) or (rango_caja_15m_pct <= 4.5)
    es_comprimida_en_rojo = (
        (etapa == "ROJO")
        and (not extendida_24h)
        and (not caida_fuerte_24h)
    )

    sl_prec = round(precio * 0.965, 8)
    tp1_prec = round(precio * 1.155, 8)

    # Definición preliminar de pregatillo (se completa con el zoom 5m cuando aplica)
    if etapa == "ROJO" and gatillo_15m and ob_ratio >= 1.35:
        pregatillo_estado = "DISPARO_15M_ACTIVO"
        pregatillo_activo = True
    elif es_comprimida_en_rojo and (comprimida_bb_o_caja or ob_ratio >= 1.43):
        pregatillo_estado = "PRE_GATILLO_COMPRIMIDO"
        pregatillo_activo = True
    elif etapa in ("AMARILLO", "INVESTIGACION_AMARILLA"):
        pregatillo_estado = "VIGILANCIA_AMARILLA"
        pregatillo_activo = False
    else:
        pregatillo_estado = "EN_ESPERA"
        pregatillo_activo = False

    return {
        "symbol": sym,
        "base": base,
        "etapa": etapa,
        "apta": "SÍ" if checks_ok >= 5 else ("PARCIAL" if checks_ok == 4 else "NO"),
        "precio": precio,
        "pct_24h": round(pct_24h, 2),
        "rsi_1h": rsi_1h,
        "bb_width_1h_pct": bb_width_1h_pct,
        "rango_caja_15m_pct": rango_caja_15m_pct,
        "techo_caja_15m": round(techo_15, 8),
        "piso_caja_15m": round(piso_15, 8),
        "vol_surge": vol_surge_1h,
        "vol_ratio_15m": vol_ratio_15m,
        "ob_ratio": ob_ratio,
        "gatillo_15m": gatillo_15m,
        "checks_ok": checks_ok,
        "faltantes_txt": "6/6 DISPARO LISTO" if not faltantes else ", ".join(faltantes),
        "score_comb": score_comb,
        "precision_pct": precision_pct,
        "prob_e1": prob_e1,
        "rep_e1": rep_e1,
        "en_cazador": en_cazador,
        "es_radar_e1": es_radar_e1,
        "via_rapida_verde": bool((reg_item or {}).get("via_rapida_verde", False)),
        "centinela_spot": not en_cazador,
        "extendida_24h": extendida_24h,
        "caida_fuerte_24h": caida_fuerte_24h,
        "comprimida_bb_o_caja": comprimida_bb_o_caja,
        "comprimida_en_rojo": es_comprimida_en_rojo,
        "modo_descuento": -5.5 <= pct_24h <= -1.5 and c5_ob,
        "modo_rebote": pct_24h > 4.0 and gatillo_15m,
        "sl_dinamico_pct": -3.5,
        "sl_prec": sl_prec,
        "tp1_prec": tp1_prec,
        "pregatillo": {
            "activo": pregatillo_activo,
            "estado": pregatillo_estado,
            "gatillo_15m": gatillo_15m,
            "alineacion_5m": 0,
            "alineacion_5m_txt": "0/4",
            "ema_5m": "PENDIENTE",
            "macd_5m": "PENDIENTE",
            "vol_surge_5m": 0.0,
            "taker_buy_5m_pct": 50.0,
            "rsi_5m": 50.0,
            "ruptura_5m": False,
            "bb_width_1h_pct": bb_width_1h_pct,
            "rango_caja_15m_pct": rango_caja_15m_pct,
            "ob_ratio": ob_ratio,
            "precio_entrada_ref": precio,
            "sl_prec": sl_prec,
            "tp1_prec": tp1_prec,
        },
    }


def _registrar_snapshot_vivo(reg: dict, sym: str, res: dict, ts_now: str) -> None:
    ob_val = _a_float_seguro(res.get("ob_ratio"), 0.0)
    if ob_val <= 0:
        return
    r_entry = reg.setdefault(sym, {})
    snaps = r_entry.setdefault("snapshots_entrada_roja", [])
    ts_epoch_s = int(time.time())
    if snaps and str(snaps[0].get("ts_art")) == ts_now:
        return
    snaps.insert(0, {
        "ts_art": ts_now,
        "ts_epoch_s": ts_epoch_s,
        "etapa": res.get("etapa", "VERDE"),
        "precio": res["precio"],
        "ob_ratio": round(ob_val, 2),
        "rsi_1h": res["rsi_1h"],
        "vol_surge_1h": res["vol_surge"],
        "vol_ratio_15m": res["vol_ratio_15m"],
    })
    del snaps[12:]


def _seleccionar_ob_antes_previo(snaps: list, ms_t0: int, es_hoy: bool):
    if not snaps:
        return "N/A (SIN_SNAP_VIVO)" if es_hoy else "N/A (HIST_BINANCE)"

    t0_s = int(ms_t0 // 1000) if ms_t0 else 0
    previos_validos = []
    fallback_valido = None

    for s in snaps:
        if not isinstance(s, dict):
            continue
        ob_v = _a_float_seguro(s.get("ob_ratio"), 0.0)
        if ob_v <= 0:
            continue
        if fallback_valido is None:
            fallback_valido = round(ob_v, 2)
        s_epoch = int(_a_float_seguro(s.get("ts_epoch_s"), 0))
        if s_epoch <= 0 and s.get("ts_art"):
            try:
                dt_s = datetime.strptime(str(s["ts_art"])[:16], "%Y-%m-%d %H:%M").replace(tzinfo=TZ_ART)
                s_epoch = int(dt_s.timestamp())
            except Exception:
                s_epoch = 0
        if t0_s > 0 and s_epoch > 0 and s_epoch <= t0_s + 300:
            previos_validos.append((abs(t0_s - s_epoch), round(ob_v, 2)))

    if previos_validos:
        previos_validos.sort(key=lambda x: x[0])
        return previos_validos[0][1]
    if fallback_valido is not None:
        return fallback_valido
    return "N/A (SIN_SNAP_VIVO)" if es_hoy else "N/A (HIST_BINANCE)"


def _evaluar_candidatos_tecnicos(ctx: dict) -> list:
    session = ctx.get("session")
    mapa_mkt = ctx.get("mapa_mkt") or {}
    puente = ctx.get("puente_cazador") or {}
    reg = (ctx.get("data_ganadoras") or {}).get("registro_verdes") or {}
    aud_ama = ctx.setdefault("auditoria_amarillas", {})
    aud_roj = ctx.setdefault("auditoria_rojas", {})
    ts_now = ctx.get("ts_now") or ahora_art().strftime("%Y-%m-%d %H:%M")

    syms_eval = set(puente.keys())
    top_spot = sorted(
        [v for v in mapa_mkt.values() if v["vol_usdt"] >= MIN_VOL_USDT_24H and -7.0 <= v["pct_24h"] <= 18.0],
        key=lambda x: (x["pct_24h"] > 0, x["vol_usdt"]),
        reverse=True,
    )[:45]
    for it in top_spot:
        syms_eval.add(it["symbol"])

    candidatos = []
    if syms_eval and session:
        with ThreadPoolExecutor(max_workers=MAX_WORKERS_BINANCE) as ex:
            futs = {
                ex.submit(_analizar_par_pre_explosion, session, mapa_mkt[s], puente.get(s, {}), reg.get(s, {})): s
                for s in syms_eval
                if s in mapa_mkt
            }
            for fut in as_completed(futs):
                try:
                    res = fut.result()
                except Exception:
                    res = {}
                if not res:
                    continue
                candidatos.append(res)
                sym = res["symbol"]
                if res["etapa"] == "ROJO":
                    aud_roj[sym] = {
                        "Moneda": res["base"],
                        "Symbol": sym,
                        "Patron_Evolucion": "ROJA_DIRECTA" if not res["en_cazador"] else "ESCALADA_E1_A_ROJA",
                        "Total_Regs": res["rep_e1"],
                        "OB_Ratio": res["ob_ratio"],
                        "BB_Width_1h": res["bb_width_1h_pct"],
                        "Rango_Caja_15m": res["rango_caja_15m_pct"],
                        "Comprimida_En_Rojo": res["comprimida_en_rojo"],
                        "Checks": f"{res['checks_ok']}/6",
                        "Ultima_Vez_ART": ts_now,
                        "prio_ord": 1,
                    }
                    _registrar_snapshot_vivo(reg, sym, res, ts_now)
                elif res["etapa"] in ("AMARILLO", "INVESTIGACION_AMARILLA"):
                    aud_ama[sym] = {
                        "Moneda": res["base"],
                        "Symbol": sym,
                        "Clasificacion_Historial": res["etapa"],
                        "Checks": f"{res['checks_ok']}/6",
                        "OB_Ratio": res["ob_ratio"],
                        "Ultima_Vez_ART": ts_now,
                    }
                    if res["pct_24h"] < UMBRAL_GANADORA_PCT:
                        _registrar_snapshot_vivo(reg, sym, res, ts_now)
                elif res.get("es_radar_e1") and res["pct_24h"] < UMBRAL_GANADORA_PCT:
                    _registrar_snapshot_vivo(reg, sym, res, ts_now)

    candidatos.sort(key=lambda x: (x["etapa"] == "ROJO", x["score_comb"]), reverse=True)
    ctx["amarillas_investigacion"] = [
        {"ticker": c["base"], "symbol": c["symbol"], "score": c["score_comb"]}
        for c in candidatos
        if c["etapa"] == "INVESTIGACION_AMARILLA"
    ]
    ctx["metricas_etapas"] = {
        "rojas": sum(1 for c in candidatos if c["etapa"] == "ROJO"),
        "rojas_comprimidas": sum(1 for c in candidatos if c.get("comprimida_en_rojo")),
        "amarillas": sum(1 for c in candidatos if c["etapa"] in ("AMARILLO", "INVESTIGACION_AMARILLA")),
        "verdes": sum(1 for c in candidatos if c["etapa"] == "VERDE"),
    }
    return candidatos


def _construir_resumen_rojas_comprimidas_y_pregatillos(candidatos: list, carril2_rows: list) -> dict:
    """
    Consolida de forma explícita las monedas comprimidas en rojo y el estado
    de su pregatillo para consumo directo de Matriz Central y Telegram.
    """
    mapa_c2 = {r["symbol"]: r for r in (carril2_rows or [])}
    cand_por_sym = {c["symbol"]: c for c in (candidatos or [])}

    for sym, r2 in mapa_c2.items():
        c = cand_por_sym.get(sym)
        if not c:
            continue
        alin = int(r2.get("alin_num", 0))
        vol5 = float(r2.get("vol_5m", 0.0))
        ob_v = float(c.get("ob_ratio", 1.0))
        bb1h = float(r2.get("bb_1h", c.get("bb_width_1h_pct", 10.0)))

        if c.get("gatillo_15m") and alin >= 3 and vol5 >= 1.50:
            est_pg = "IGNICION_5M_Y_15M_ACTIVA"
            act_pg = True
        elif alin >= 3 and vol5 >= 1.50 and ob_v >= 1.43:
            est_pg = "IGNICION_5M_ALINEADA"
            act_pg = True
        elif alin >= 2 or (bb1h <= 8.0 and ob_v >= 1.43) or c.get("gatillo_15m"):
            est_pg = "PRE_GATILLO_5M_LISTO"
            act_pg = True
        else:
            est_pg = "EN_CAJA_ROJA_COMPRIMIDA"
            act_pg = False

        c["pregatillo"].update({
            "activo": act_pg,
            "estado": est_pg,
            "estado_5m_label": r2.get("estado_5m", ""),
            "alineacion_5m": alin,
            "alineacion_5m_txt": r2.get("alin_txt", f"{alin}/4"),
            "ema_5m": r2.get("ema_lbl", "SIN_DATO"),
            "macd_5m": r2.get("macd_lbl", "SIN_DATO"),
            "vol_surge_5m": vol5,
            "taker_buy_5m_pct": r2.get("taker_5m", 50.0),
            "rsi_5m": r2.get("rsi_5m", 50.0),
            "ruptura_5m": bool(r2.get("ruptura_5m", False)),
            "bb_width_1h_pct": bb1h,
        })

    rojas_comp_detalle = []
    pregatillos_activos = []

    for c in (candidatos or []):
        pg = c.get("pregatillo") or {}
        if c.get("comprimida_en_rojo"):
            item_rc = {
                "symbol": c["symbol"],
                "base": c["base"],
                "etapa": c["etapa"],
                "apta": c["apta"],
                "precio": c["precio"],
                "pct_24h": c["pct_24h"],
                "score_comb": c["score_comb"],
                "precision_pct": c["precision_pct"],
                "checks_ok": c["checks_ok"],
                "faltantes": c["faltantes_txt"],
                "rsi_1h": c["rsi_1h"],
                "bb_width_1h_pct": c["bb_width_1h_pct"],
                "rango_caja_15m_pct": c["rango_caja_15m_pct"],
                "techo_caja_15m": c["techo_caja_15m"],
                "piso_caja_15m": c["piso_caja_15m"],
                "vol_surge_1h": c["vol_surge"],
                "vol_ratio_15m": c["vol_ratio_15m"],
                "ob_ratio": c["ob_ratio"],
                "gatillo_15m": c["gatillo_15m"],
                "en_cazador": c["en_cazador"],
                "es_radar_e1": c["es_radar_e1"],
                "prob_e1": c["prob_e1"],
                "rep_e1": c["rep_e1"],
                "sl_dinamico_pct": c["sl_dinamico_pct"],
                "sl_prec": c["sl_prec"],
                "tp1_prec": c["tp1_prec"],
                "pregatillo": dict(pg),
            }
            rojas_comp_detalle.append(item_rc)

        if pg.get("activo"):
            pregatillos_activos.append({
                "symbol": c["symbol"],
                "base": c["base"],
                "etapa": c["etapa"],
                "comprimida_en_rojo": bool(c.get("comprimida_en_rojo")),
                "estado_pregatillo": pg.get("estado"),
                "alineacion_5m": pg.get("alineacion_5m", 0),
                "alineacion_5m_txt": pg.get("alineacion_5m_txt", "0/4"),
                "ema_5m": pg.get("ema_5m", "SIN_DATO"),
                "macd_5m": pg.get("macd_5m", "SIN_DATO"),
                "vol_surge_5m": pg.get("vol_surge_5m", 0.0),
                "taker_buy_5m_pct": pg.get("taker_buy_5m_pct", 50.0),
                "gatillo_15m": bool(c.get("gatillo_15m")),
                "ob_ratio": c["ob_ratio"],
                "bb_width_1h_pct": c["bb_width_1h_pct"],
                "rango_caja_15m_pct": c["rango_caja_15m_pct"],
                "precio_entrada_ref": c["precio"],
                "sl_prec": c["sl_prec"],
                "tp1_prec": c["tp1_prec"],
                "score_comb": c["score_comb"],
                "precision_pct": c["precision_pct"],
            })

    rojas_comp_detalle.sort(
        key=lambda x: (
            bool((x.get("pregatillo") or {}).get("activo")),
            int((x.get("pregatillo") or {}).get("alineacion_5m", 0)),
            x["score_comb"],
        ),
        reverse=True,
    )
    pregatillos_activos.sort(
        key=lambda x: (
            x["estado_pregatillo"] == "IGNICION_5M_Y_15M_ACTIVA",
            x["alineacion_5m"],
            x["score_comb"],
        ),
        reverse=True,
    )

    return {
        "monedas_comprimidas_en_rojo": rojas_comp_detalle,
        "pregatillos_activos": pregatillos_activos,
    }


# ==============================================================================
# 5. PASO 4: SINCRONIZACIÓN DE HOJAS DEL EXCEL UNIFICADO (HOJAS 1 A 16 + DIAG)
# ==============================================================================
def _cargar_historial_ganadoras_excel(reg: dict, mapa_mkt: dict) -> list:
    out = []
    if os.path.exists(EXCEL_PRE_FILE):
        try:
            wb = openpyxl.load_workbook(EXCEL_PRE_FILE, data_only=True)
            if HOJA_GANADORAS_HIST in wb.sheetnames:
                ws = wb[HOJA_GANADORAS_HIST]
                headers = [str(ws.cell(4, c).value or "").strip() for c in range(1, ws.max_column + 1)]
                for r in range(5, ws.max_row + 1):
                    row_vals = [ws.cell(r, c).value for c in range(1, len(headers) + 1)]
                    if not any(row_vals):
                        continue
                    item = {headers[i]: row_vals[i] for i in range(len(headers)) if headers[i]}
                    if item.get("Moneda"):
                        out.append(item)
        except Exception:
            pass

    vistos = {(str(x.get("Moneda", "")).upper(), str(x.get("Fecha Ganadora", ""))[:10]) for x in out}
    for sym, info in (reg or {}).items():
        if not isinstance(info, dict):
            continue
        _, base = _normalizar_sym_base(sym)
        max_sub = _a_float_seguro(info.get("max_subida_pct"), 0.0)
        f_gan = str(info.get("fecha_ganadora") or info.get("ultima_fecha") or "")[:10]
        if base and max_sub >= UMBRAL_GANADORA_PCT and f_gan and (base, f_gan) not in vistos:
            vistos.add((base, f_gan))
            out.append({
                "Fecha Ganadora": f_gan,
                "Fecha Verde": str(info.get("fecha_verde") or f_gan)[:10],
                "Moneda": base,
                "Precio Entrada": _a_float_seguro(info.get("precio_entrada"), 0.0),
                "Max Subida %": round(max_sub, 2),
                "En_Pre_Explosion": "SÍ" if info.get("en_pre_explosion") else "NO",
                "Estado_Radar": str(info.get("estado_radar") or "CAPTURADA_EN_TOP"),
                "Observacion": "Sincronizado desde registro_verdes",
            })
    return out


def _calcular_ganadoras_dia_unificadas(ctx: dict, ganadoras_hist: list) -> list:
    fecha_hoy = str(ctx.get("fecha_hoy") or ahora_art().strftime("%Y-%m-%d"))
    mapa_mkt = ctx.get("mapa_mkt") or {}
    puente = ctx.get("puente_cazador") or {}
    reg = (ctx.get("data_ganadoras") or {}).get("registro_verdes") or {}

    unif = []
    vistos = set()

    for sym, m in mapa_mkt.items():
        if m["vol_usdt"] < MIN_VOL_USDT_24H or int(m.get("trades_24h", 0)) <= 0:
            continue
        open_p = m["open_f"] if m["open_f"] > 0 else m["precio_f"]
        high_p = max(m["high_f"], m["precio_f"])
        sub_hoy = ((high_p - open_p) / open_p) * 100.0 if open_p > 0 else m["pct_24h"]
        sub_ref = max(sub_hoy, m["pct_24h"])
        if sub_ref >= UMBRAL_GANADORA_PCT:
            base = m["base"]
            vistos.add(base)
            en_radar = (sym in puente or sym in reg)
            est_rad = "CAPTURADA_EN_TOP" if en_radar else "FUERA_DE_RADAR"
            unif.append({
                "Fecha": fecha_hoy,
                "Moneda": base,
                "Symbol": sym,
                "Precio_Inicio_00h": round(open_p, 8),
                "Precio_Actual": round(m["precio_f"], 8),
                "Max_Subida_Hoy_Pct": round(sub_ref, 2),
                "Estado_Radar": est_rad,
                "En_Pre_Explosion": "SÍ" if en_radar else "NO",
                "Fuente": "BINANCE_SPOT_24H + RADAR_E1" if en_radar else "BINANCE_SPOT_24H",
            })

    for g in ganadoras_hist:
        f_g = str(g.get("Fecha Ganadora") or "")[:10]
        base = str(g.get("Moneda") or "").strip().upper()
        sub = _a_float_seguro(g.get("Max Subida %"), 0.0)
        sym, _ = _normalizar_sym_base(base)
        if f_g == fecha_hoy and base and base not in vistos and sub >= UMBRAL_GANADORA_PCT and sym in mapa_mkt:
            vistos.add(base)
            p_act = mapa_mkt[sym]["precio_f"]
            est_r = str(g.get("Estado_Radar") or "CAPTURADA_EN_TOP")
            en_pre = "SÍ" if (str(g.get("En_Pre_Explosion") or "").upper() in ("SÍ", "SI") or est_r == "CAPTURADA_EN_TOP") else "NO"
            unif.append({
                "Fecha": fecha_hoy,
                "Moneda": base,
                "Symbol": sym,
                "Precio_Inicio_00h": _a_float_seguro(g.get("Precio Entrada"), p_act),
                "Precio_Actual": p_act,
                "Max_Subida_Hoy_Pct": round(sub, 2),
                "Estado_Radar": est_r,
                "En_Pre_Explosion": en_pre,
                "Fuente": "HISTORIAL_CONSOLIDADO + RADAR_E1" if en_pre == "SÍ" else "HISTORIAL_CONSOLIDADO",
            })

    unif.sort(key=lambda x: x["Max_Subida_Hoy_Pct"], reverse=True)
    ctx["ganadoras_dia_unificadas"] = unif
    return unif


def _enriquecer_auditorias_con_resultados(aud_ama: dict, aud_roj: dict, reg: dict, mapa_mkt: dict, excel_path: str, ganadoras_hist: list) -> None:
    gan_set = {str(x.get("Moneda", "")).upper() for x in ganadoras_hist}
    for sym, item in aud_roj.items():
        base = item.get("Moneda", "")
        item["Exploto_8pct"] = "SÍ" if base in gan_set else "EN_SEGUIMIENTO"
    for sym, item in aud_ama.items():
        base = item.get("Moneda", "")
        item["Exploto_8pct"] = "SÍ" if base in gan_set else "EN_OBSERVACION"


def _limpiar_y_deduplicar_hoja_candidatas(ws2, candidatos: list, aud_ama: dict, reg: dict, puente: dict, activos: set) -> list:
    if ws2.max_row >= 5:
        ws2.delete_rows(5, ws2.max_row - 4)
    clean_rows = []
    vistos = set()
    for c in candidatos:
        base = c["base"]
        if base in vistos:
            continue
        vistos.add(base)
        row = [
            base, c["etapa"], c["apta"], c["score_comb"], c["precio"], c["pct_24h"],
            c["rsi_1h"], c["vol_surge"], "SÍ" if c["gatillo_15m"] else "NO",
            c["ob_ratio"], f"{c['checks_ok']}/6", c["faltantes_txt"], c["sl_prec"], c["tp1_prec"]
        ]
        clean_rows.append(row)
        r_idx = len(clean_rows) + 4
        for col_i, val in enumerate(row, 1):
            ws2.cell(r_idx, col_i, _valor_celda_seguro(val))
    return clean_rows


def _actualizar_hoja_ganadoras_hoy(wb, ganadoras_hist: list, candidatos: list, reg: dict, ts_now: str, fecha_hoy: str, ganadoras_dia_unif: list) -> dict:
    if HOJA_GANADORAS_HIST not in wb.sheetnames:
        ws3 = wb.create_sheet(HOJA_GANADORAS_HIST)
    else:
        ws3 = wb[HOJA_GANADORAS_HIST]
    ws3["A1"] = f"GANADORAS HISTÓRICAS Y DEL DÍA >= +8% ({ts_now} ART)"
    if ws3.max_row >= 5:
        ws3.delete_rows(5, ws3.max_row - 4)

    combinadas = []
    vistos = set()
    for g in ganadoras_dia_unif:
        key = (g["Moneda"], fecha_hoy)
        vistos.add(key)
        combinadas.append([
            fecha_hoy, fecha_hoy, g["Moneda"], g["Precio_Inicio_00h"],
            g["Max_Subida_Hoy_Pct"], "SÍ" if g["Estado_Radar"] == "CAPTURADA_EN_TOP" else "NO",
            g["Estado_Radar"], "Ganadora intradía >= +8% (00h ART)"
        ])
    for g in ganadoras_hist:
        base = str(g.get("Moneda") or "").upper()
        fg = str(g.get("Fecha Ganadora") or "")[:10]
        if (base, fg) in vistos:
            continue
        vistos.add((base, fg))
        combinadas.append([
            fg, str(g.get("Fecha Verde") or fg)[:10], base,
            _a_float_seguro(g.get("Precio Entrada"), 0.0),
            _a_float_seguro(g.get("Max Subida %"), 0.0),
            str(g.get("En_Pre_Explosion") or "NO"),
            str(g.get("Estado_Radar") or "CAPTURADA_EN_TOP"),
            str(g.get("Observacion") or "Histórico consolidado"),
        ])

    for idx, row in enumerate(combinadas, start=5):
        for c_i, val in enumerate(row, start=1):
            ws3.cell(idx, c_i, _valor_celda_seguro(val))

    tot_gan = len(combinadas)
    fechas_unicas = {r[0] for r in combinadas if r[0]}
    dias_cnt = max(1, len(fechas_unicas))
    capturadas = sum(1 for r in combinadas if str(r[5]).upper() == "SÍ")
    cob_pct = round((capturadas / tot_gan) * 100.0, 1) if tot_gan > 0 else 0.0
    efec_pct = round(min(100.0, cob_pct * 0.85), 1)
    return {
        "tot_gan": tot_gan,
        "prom_gan_dia": round(tot_gan / dias_cnt, 1),
        "rojas_compresion": sum(1 for c in candidatos if c.get("comprimida_en_rojo")),
        "cobertura_pre_pct": cob_pct,
        "efectividad_pre_pct": efec_pct,
        "vacia_en_corte": len(ganadoras_dia_unif) == 0,
    }


def _sincronizar_top_operativo_y_paneles(wb, candidatos, clean_rows, mapa_mkt, puente, reg, aud_ama) -> None:
    if "4_TOP_OPERATIVO_PANEL" in wb.sheetnames:
        ws4 = wb["4_TOP_OPERATIVO_PANEL"]
        if ws4.max_row >= 5:
            ws4.delete_rows(5, ws4.max_row - 4)
        ws4["A4"] = "Rank"
        ws4["B4"] = "Moneda"
        ws4["C4"] = "Etapa"
        ws4["D4"] = "Score"
        ws4["E4"] = "Precio"
        ws4["F4"] = "OB_Ratio"
        ws4["G4"] = "SL"
        ws4["H4"] = "TP1"
        for idx, c in enumerate(candidatos[:15], start=1):
            r = idx + 4
            ws4.cell(r, 1, idx)
            ws4.cell(r, 2, c["base"])
            ws4.cell(r, 3, c["etapa"])
            ws4.cell(r, 4, c["score_comb"])
            ws4.cell(r, 5, c["precio"])
            ws4.cell(r, 6, c["ob_ratio"])
            ws4.cell(r, 7, c["sl_prec"])
            ws4.cell(r, 8, c["tp1_prec"])


def _actualizar_hoja_12_autopsia_ganadoras(wb, ganadoras_dia_unif: list, ganadoras_hist: list, ts_now: str) -> None:
    if HOJA_AUTOPSIA_12 not in wb.sheetnames:
        ws12 = wb.create_sheet(HOJA_AUTOPSIA_12)
    else:
        ws12 = wb[HOJA_AUTOPSIA_12]
    ws12["A1"] = f"RESUMEN EJECUTIVO DE GANADORAS HOY 00H ART ({ts_now} ART)"
    ws12["A2"] = "Actualizada en vivo en cada corrida: explosiones del día desde 00:00 ART (>= +8%) con trazabilidad completa de radar."
    if ws12.max_row >= 5:
        ws12.delete_rows(5, ws12.max_row - 4)

    headers_12 = [
        "Fecha", "Moneda", "Precio_Inicio_00h", "Precio_Actual",
        "Subida_Hoy_%", "Estado_Radar", "Max_Subida_Hoy_Pct",
        "En_Pre_Explosion", "Fuente"
    ]
    for c_i, h in enumerate(headers_12, start=1):
        ws12.cell(4, c_i, h)

    for idx, g in enumerate(ganadoras_dia_unif, start=5):
        p_ini = _a_float_seguro(g.get("Precio_Inicio_00h"), 0.0)
        p_act = _a_float_seguro(g.get("Precio_Actual"), p_ini)
        max_sub = _a_float_seguro(g.get("Max_Subida_Hoy_Pct"), 0.0)
        sub_actual = round(((p_act - p_ini) / p_ini) * 100.0, 2) if p_ini > 0 else max_sub
        est_radar = str(g.get("Estado_Radar") or "FUERA_DE_RADAR")
        en_pre = str(g.get("En_Pre_Explosion") or ("SÍ" if est_radar == "CAPTURADA_EN_TOP" else "NO"))
        fuente = str(g.get("Fuente") or ("BINANCE_SPOT_24H + RADAR_E1" if en_pre == "SÍ" else "BINANCE_SPOT_24H"))

        vals_12 = [
            g["Fecha"],
            g["Moneda"],
            p_ini,
            p_act,
            sub_actual,
            est_radar,
            max_sub,
            en_pre,
            fuente,
        ]
        for c_i, val in enumerate(vals_12, start=1):
            ws12.cell(idx, c_i, _valor_celda_seguro(val))


def _sincronizar_hoja_precision_rojas(wb, candidatos: list, puente: dict) -> None:
    if "11_PRECISION_ROJAS" in wb.sheetnames:
        ws11 = wb["11_PRECISION_ROJAS"]
        rojas = [c for c in candidatos if c.get("etapa") == "ROJO"]
        rojas_comp = [c for c in rojas if c.get("comprimida_en_rojo")]
        ws11["A3"] = f"Rojas activas en ventana: {len(rojas)} (Comprimidas: {len(rojas_comp)}) | Puente E1 total: {len(puente)}"


def _actualizar_hoja_historial_amarillas(wb, aud_ama: dict, ts_now: str) -> None:
    if HOJA_ORDEN_AMARILLAS not in wb.sheetnames:
        ws14 = wb.create_sheet(HOJA_ORDEN_AMARILLAS)
    else:
        ws14 = wb[HOJA_ORDEN_AMARILLAS]
    ws14["A1"] = f"HISTORIAL AMARILLAS AUDITADAS ({ts_now} ART)"
    if ws14.max_row >= 5:
        ws14.delete_rows(5, ws14.max_row - 4)
    ws14["A4"] = "Moneda"
    ws14["B4"] = "Clasificacion"
    ws14["C4"] = "Checks"
    ws14["D4"] = "OB_Ratio"
    ws14["E4"] = "Ultima_Vez_ART"
    for idx, item in enumerate(aud_ama.values(), start=5):
        ws14.cell(idx, 1, item.get("Moneda"))
        ws14.cell(idx, 2, item.get("Clasificacion_Historial"))
        ws14.cell(idx, 3, item.get("Checks"))
        ws14.cell(idx, 4, item.get("OB_Ratio"))
        ws14.cell(idx, 5, item.get("Ultima_Vez_ART"))


def _actualizar_hoja_historial_rojas(wb, aud_roj: dict, ts_now: str) -> None:
    if HOJA_ORDEN_ROJAS not in wb.sheetnames:
        ws15 = wb.create_sheet(HOJA_ORDEN_ROJAS)
    else:
        ws15 = wb[HOJA_ORDEN_ROJAS]
    ws15["A1"] = f"HISTORIAL ROJAS AUDITADAS ({ts_now} ART)"
    if ws15.max_row >= 5:
        ws15.delete_rows(5, ws15.max_row - 4)
    ws15["A4"] = "Moneda"
    ws15["B4"] = "Patron_Evolucion"
    ws15["C4"] = "Checks"
    ws15["D4"] = "OB_Ratio"
    ws15["E4"] = "Ultima_Vez_ART"
    for idx, item in enumerate(aud_roj.values(), start=5):
        ws15.cell(idx, 1, item.get("Moneda"))
        ws15.cell(idx, 2, item.get("Patron_Evolucion"))
        ws15.cell(idx, 3, item.get("Checks"))
        ws15.cell(idx, 4, item.get("OB_Ratio"))
        ws15.cell(idx, 5, item.get("Ultima_Vez_ART"))


def _actualizar_hoja_patrones_ganadoras_vs_rojas(wb, aud_roj: dict, ganadoras_hist: list, reg: dict, ts_now: str) -> dict:
    if HOJA_PATRONES_16 not in wb.sheetnames:
        ws16 = wb.create_sheet(HOJA_PATRONES_16)
    else:
        ws16 = wb[HOJA_PATRONES_16]
    snaps_cnt = sum(
        1 for info in (reg or {}).values()
        if isinstance(info, dict) and len(info.get("snapshots_entrada_roja") or []) > 0
    )
    ws16["A1"] = f"PATRONES GANADORAS VS ROJAS ({ts_now} ART)"
    ws16["A3"] = f"Rojas únicas: {len(aud_roj)} | Rojas/Radar con snapshot técnico vivo: {snaps_cnt} | Ganadoras hist: {len(ganadoras_hist)}"
    return {"rojas_con_snapshot_tecnico": snaps_cnt}


# ==============================================================================
# 6. DIAGNÓSTICO DE INTEGRIDAD, EXPORTACIÓN JSON Y REPORTE TELEGRAM
# ==============================================================================
def _actualizar_hoja_diagnostico_integridad(wb: openpyxl.Workbook, ts_now: str, integ: dict) -> None:
    hoja_diag = "20_DIAGNOSTICO_INTEGRIDAD"
    if hoja_diag in wb.sheetnames:
        del wb[hoja_diag]
    ws_d = wb.create_sheet(title=hoja_diag)
    ws_d["A1"] = f"AUDITORÍA DE INTEGRIDAD DEL LIBRO ({VERSION_TAG} • {ts_now} ART)"
    ws_d["A2"] = "Hoja"
    ws_d["B2"] = "Filas"
    ws_d["C2"] = "Columnas"
    ws_d["D2"] = "Estado / Control Reloj"

    r_ptr = 3
    for sname in wb.sheetnames:
        if sname == hoja_diag:
            continue
        s_ws = wb[sname]
        estado_s = "OK — Sincronizada"
        if sname == HOJA_GANADORAS_HIST:
            estado_s = f"OK — {integ.get('ganadoras_3_hoy', 0)} hist | {integ.get('ganadoras_dia_00h', 0)} hoy (00h ART)"
        elif sname == "2_CANDIDATAS_PRE_EXPLOSION":
            estado_s = f"OK — {integ.get('candidatas_2', 0)} candidatas únicas deduplicadas"
        elif sname == HOJA_ORDEN_AMARILLAS:
            estado_s = f"OK — {integ.get('amarillas_14', 0)} amarillas auditadas"
        elif sname == HOJA_ORDEN_ROJAS:
            estado_s = f"OK — {integ.get('rojas_15', 0)} rojas únicas ({integ.get('rojas_con_snapshot_16', 0)} con snapshot)"
        ws_d.cell(r_ptr, 1, sname)
        ws_d.cell(r_ptr, 2, s_ws.max_row)
        ws_d.cell(r_ptr, 3, s_ws.max_column)
        ws_d.cell(r_ptr, 4, estado_s)
        r_ptr += 1


def _actualizar_excel_sincronizado(ctx: dict, candidatos: list) -> None:
    excel_path = _asegurar_excel_pre_file()
    if not os.path.exists(excel_path):
        log.warning(f"No existe {excel_path} para actualizar.")
        return

    ts_now = str(ctx.get("ts_now") or ahora_art().strftime("%Y-%m-%d %H:%M"))
    fecha_hoy = str(ctx.get("fecha_hoy") or ahora_art().strftime("%Y-%m-%d"))
    mapa_mkt = ctx.get("mapa_mkt") or {}
    activos = ctx.get("activos") or set()
    n_spot = len(mapa_mkt)
    aud_ama = ctx.get("auditoria_amarillas") or {}
    aud_roj = ctx.get("auditoria_rojas") or {}
    reg = (ctx.get("data_ganadoras") or {}).get("registro_verdes") or {}
    puente = ctx.get("puente_cazador") or {}

    ganadoras_hist = _cargar_historial_ganadoras_excel(reg, mapa_mkt)
    ctx["ganadoras_hist"] = ganadoras_hist
    ganadoras_dia_unif = _calcular_ganadoras_dia_unificadas(ctx, ganadoras_hist)
    _enriquecer_auditorias_con_resultados(aud_ama, aud_roj, reg, mapa_mkt, excel_path, ganadoras_hist)

    try:
        wb = openpyxl.load_workbook(excel_path)
        purgadas = _purgar_hojas_legadas(wb)
        if purgadas:
            log.info(f"Pestañas legadas duplicadas purgadas del libro: {purgadas}")

        for sh_name in wb.sheetnames:
            ws = wb[sh_name]
            val_a1 = ws["A1"].value
            if isinstance(val_a1, str) and "ART" in val_a1:
                nuevo_a1 = re.sub(r"\d{4}-\d{2}-\d{2}\s+\d{2}:\d{2}(?::\d{2})?\s+ART", f"{ts_now} ART", val_a1)
                nuevo_a1 = re.sub(r"\d+\s+MONEDAS", f"{n_spot} MONEDAS", nuevo_a1)
                ws["A1"].value = nuevo_a1

        clean_rows = []
        if "2_CANDIDATAS_PRE_EXPLOSION" in wb.sheetnames:
            ws2 = wb["2_CANDIDATAS_PRE_EXPLOSION"]
            clean_rows = _limpiar_y_deduplicar_hoja_candidatas(ws2, candidatos, aud_ama, reg, puente, activos)

        stats_gan = _actualizar_hoja_ganadoras_hoy(wb, ganadoras_hist, candidatos, reg, ts_now, fecha_hoy, ganadoras_dia_unif)
        ctx["stats_ganadoras"] = stats_gan

        aptas_dedup = sum(1 for r in clean_rows if str(r[2] or "").strip().upper() in ("SÍ", "SI", "PARCIAL"))
        gatillos_15m_cnt = sum(1 for r in clean_rows if str(r[8] or "").strip().upper() in ("SÍ", "SI"))
        ganadoras_hoy_cnt = len(ganadoras_dia_unif)

        if "1_RESUMEN_EJECUTIVO" in wb.sheetnames:
            ws1 = wb["1_RESUMEN_EJECUTIVO"]
            ws1["A2"].value = f"Actualizado: {ts_now} ART | Modo: ESPEJO {VERSION_TAG}"
            if n_spot > 0:
                ws1["B5"].value = n_spot
            ws1["B6"].value = aptas_dedup
            ws1["B7"].value = gatillos_15m_cnt
            ws1["B8"].value = ganadoras_hoy_cnt

            top_validas = sorted(
                [r for r in clean_rows if str(r[1] or "").strip().upper() != "INVESTIGACION_AMARILLA"],
                key=lambda x: _a_float_seguro(x[3], 0.0),
                reverse=True,
            )[:5]
            top_txt = ", ".join(f"{r[0]} ({_a_float_seguro(r[3], 0.0):.1f})" for r in top_validas) if top_validas else "Sin confluencias activas"
            ws1["B10"].value = (
                f"Se detectaron {aptas_dedup} monedas aptas y {gatillos_15m_cnt} gatillos 15m activos. "
                f"Enlace Ganadoras: {stats_gan['tot_gan']} registros ({stats_gan['prom_gan_dia']}/día | Hoy 00h: {ganadoras_hoy_cnt} | Cobertura Pre-Exp: {stats_gan['cobertura_pre_pct']}% | Efectividad: {stats_gan['efectividad_pre_pct']}%). "
                f"Mayor confluencia en: {top_txt}."
            )

        _sincronizar_top_operativo_y_paneles(wb, candidatos, clean_rows, mapa_mkt, puente, reg, aud_ama)
        _actualizar_hoja_12_autopsia_ganadoras(wb, ganadoras_dia_unif, ganadoras_hist, ts_now)
        _sincronizar_hoja_precision_rojas(wb, candidatos, puente)
        _actualizar_hoja_historial_amarillas(wb, aud_ama, ts_now)
        _actualizar_hoja_historial_rojas(wb, aud_roj, ts_now)
        stats_pat = _actualizar_hoja_patrones_ganadoras_vs_rojas(wb, aud_roj, ganadoras_hist, reg, ts_now)

        ctx["integridad"] = {
            "timestamp_art": ts_now,
            "spot_cargadas": n_spot,
            "puente_e1": len(puente),
            "candidatas_2": len(clean_rows),
            "ganadoras_3_hoy": stats_gan["tot_gan"],
            "ganadoras_dia_00h": ganadoras_hoy_cnt,
            "amarillas_14": len(aud_ama),
            "rojas_15": len(aud_roj),
            "rojas_comprimidas": sum(1 for c in candidatos if c.get("comprimida_en_rojo")),
            "rojas_con_snapshot_16": stats_pat["rojas_con_snapshot_tecnico"],
            "aviso_ganadoras_vacio": stats_gan["vacia_en_corte"],
        }

        _actualizar_hoja_diagnostico_integridad(wb, ts_now, ctx["integridad"])
        _guardar_workbook_atomico(wb, excel_path)
        log.info(
            f"Excel '{excel_path}' sincronizado ({ts_now} ART) | "
            f"Ganadoras Hoy 00h: {ganadoras_hoy_cnt} | Hist: {stats_gan['tot_gan']} | Amarillas: {len(aud_ama)} | Rojas: {len(aud_roj)} | Snapshots vivos: {stats_pat['rojas_con_snapshot_tecnico']}."
        )
    except Exception as e:
        log.warning(f"No se pudo actualizar '{excel_path}': {e}")


def _guardar_reporte_json(ctx: dict, candidatos: list) -> None:
    radar_activos_bases = []
    puente = ctx.get("puente_cazador") or {}
    for s in sorted(ctx.get("ultimas_cazador_syms") or []):
        base = puente.get(s, {}).get("ticker") or s.replace("USDT", "")
        if base not in radar_activos_bases:
            radar_activos_bases.append(base)

    dc5 = ctx.get("resumen_doble_carril") or {}
    carril2_rows = dc5.get("carril2_todas") or dc5.get("carril2_top") or []
    resumen_rc_pg = _construir_resumen_rojas_comprimidas_y_pregatillos(candidatos, carril2_rows)
    rojas_comprimidas = resumen_rc_pg["monedas_comprimidas_en_rojo"]
    pregatillos_activos = resumen_rc_pg["pregatillos_activos"]

    ctx["monedas_comprimidas_en_rojo"] = rojas_comprimidas
    ctx["pregatillos_activos"] = pregatillos_activos

    chat_id_norm, topic_id_norm = _normalizar_telegram_target(TELEGRAM_CHAT_ID, TELEGRAM_TOPIC_ID)

    # Contrato limpio en espejo para que Matriz Central lo tome sin ambigüedad
    contrato_matriz = {
        "fuente": "ETAPA_2_PRE_EXPLOSION",
        "version": VERSION_TAG,
        "fecha_art": ctx.get("fecha_hoy"),
        "timestamp_art": ctx.get("ts_now"),
        "excel": EXCEL_PRE_FILE,
        "universo_spot": len(ctx.get("mapa_mkt") or {}),
        "puente_e1": len(puente),
        "radar_activo_e1": radar_activos_bases,
        "stats_ganadoras": ctx.get("stats_ganadoras") or {},
        "ganadoras_dia_00h_count": len(ctx.get("ganadoras_dia_unificadas") or []),
        "integridad": ctx.get("integridad") or {},
        "metricas_etapas": ctx.get("metricas_etapas") or {},
        "resumen_pregatillo": {
            "total_pregatillos_activos": len(pregatillos_activos),
            "total_rojas_comprimidas": len(rojas_comprimidas),
            "ignicion_5m_y_15m_count": sum(1 for p in pregatillos_activos if p.get("estado_pregatillo") == "IGNICION_5M_Y_15M_ACTIVA"),
            "ignicion_5m_count": sum(1 for p in pregatillos_activos if "IGNICION_5M" in str(p.get("estado_pregatillo"))),
            "pregatillo_5m_count": sum(1 for p in pregatillos_activos if p.get("estado_pregatillo") == "PRE_GATILLO_5M_LISTO"),
            "top_pregatillo": pregatillos_activos[0] if pregatillos_activos else None,
        },
        "pregatillos_activos": pregatillos_activos,
        "monedas_comprimidas_en_rojo": rojas_comprimidas,
        "candidatos_operativos": candidatos[:15],
    }

    payload = {
        "version": VERSION_TAG,
        "fecha_art": ctx.get("fecha_hoy"),
        "timestamp_art": ctx.get("ts_now"),
        "telegram_target": {
            "chat_id": chat_id_norm,
            "topic_id": topic_id_norm,
            "link_ref": "https://t.me/c/3937091631/2464",
        },
        "excel_sync": EXCEL_PRE_FILE,
        "integridad": ctx.get("integridad") or {},
        "metricas_etapas": ctx.get("metricas_etapas") or {},
        "universo_spot": len(ctx.get("mapa_mkt") or {}),
        "puente_consolidado": len(puente),
        "stats_ganadoras": ctx.get("stats_ganadoras") or {},
        "ganadoras_dia_unificadas": ctx.get("ganadoras_dia_unificadas") or [],
        "radar_activo_e1": radar_activos_bases,
        "amarillas_investigacion": ctx.get("amarillas_investigacion") or [],
        "pregatillos_activos": pregatillos_activos,
        "monedas_comprimidas_en_rojo": rojas_comprimidas,
        "doble_carril_5m": dc5,
        "top_candidatos": candidatos[:15],
        "matriz_central_sync": contrato_matriz,
    }
    try:
        _guardar_json_atomico(REPORTE_IA_PRE_FILE, payload)
    except Exception as e:
        log.warning(f"No se pudo guardar {REPORTE_IA_PRE_FILE}: {e}")

    aud_roj = ctx.get("auditoria_rojas") or {}
    if aud_roj:
        try:
            filas_roj = sorted(
                aud_roj.values(),
                key=lambda d: (d.get("prio_ord", 9), -int(d.get("Total_Regs", 0)), str(d.get("Moneda", ""))),
            )
            resumen_pat = {}
            for it in filas_roj:
                p = it["Patron_Evolucion"]
                resumen_pat[p] = resumen_pat.get(p, 0) + 1
            payload_rojas = {
                "version": f"{VERSION_TAG}-HISTORIAL-ROJAS",
                "generado_art": ctx.get("ts_now"),
                "monedas_rojas_unicas": len(filas_roj),
                "rojas_comprimidas_activas": len(rojas_comprimidas),
                "conteo_patrones": resumen_pat,
                "monedas_comprimidas_en_rojo": rojas_comprimidas,
                "historial_monedas_rojas": [
                    {k: v for k, v in it.items() if k != "prio_ord"} for it in filas_roj
                ],
            }
            _guardar_json_atomico(HISTORIAL_PATRONES_ROJAS_FILE, payload_rojas)
        except Exception as e:
            log.warning(f"No se pudo guardar {HISTORIAL_PATRONES_ROJAS_FILE}: {e}")

    try:
        data_g = ctx.get("data_ganadoras") or {}
        data_g["ultima_actualizacion"] = ctx.get("ts_now")
        _guardar_json_atomico(HISTORIAL_GANADORAS_FILE, data_g)
    except Exception as e:
        log.warning(f"No se pudo guardar {HISTORIAL_GANADORAS_FILE}: {e}")


def _construir_mensaje_telegram(ctx: dict, candidatos: list) -> str:
    ts_now = ctx.get("ts_now") or ahora_art().strftime("%Y-%m-%d %H:%M")
    n_spot = len(ctx.get("mapa_mkt") or {})
    n_puente = len(ctx.get("puente_cazador") or {})
    puente = ctx.get("puente_cazador") or {}
    radar_bases = sorted([
        puente.get(s, {}).get("ticker") or s.replace("USDT", "")
        for s in (ctx.get("ultimas_cazador_syms") or [])
    ])
    radar_txt = ", ".join(radar_bases[:25]) if radar_bases else "Sin activas en radar hoy"
    if len(radar_bases) > 25:
        radar_txt += f" (+{len(radar_bases) - 25} más)"
    top5 = candidatos[:5]

    inv_ama = ctx.get("amarillas_investigacion") or []
    inv_txt = ", ".join(sorted({x.get("ticker", "") for x in inv_ama if x.get("ticker")}))
    st_g = ctx.get("stats_ganadoras") or {}
    gan_dia = ctx.get("ganadoras_dia_unificadas") or []
    integ = ctx.get("integridad") or {}
    dc5 = ctx.get("resumen_doble_carril") or {}
    rojas_comp = ctx.get("monedas_comprimidas_en_rojo") or []
    pregatillos = ctx.get("pregatillos_activos") or []

    lineas = [
        f"<b>⚡ PRE-EXPLOSIÓN {html.escape(VERSION_TAG)}</b>",
        f"🕒 <code>{html.escape(str(ts_now))} ART</code> | Spot: <b>{n_spot}</b> | Puente E1: <b>{n_puente}</b>",
        f"🎯 Espejo E1 hoy ({len(radar_bases)}): <code>{html.escape(radar_txt)}</code>",
        f"🧨 Pregatillos activos: <b>{len(pregatillos)}</b> | 🔴 Rojas comprimidas: <b>{len(rojas_comp)}</b>",
    ]
    if st_g:
        lineas.append(
            f"🏆 Ganadoras hoy (00h): <b>{len(gan_dia)}</b> | Hist: <b>{st_g.get('tot_gan', 0)}</b> ({st_g.get('prom_gan_dia', 0)}/día vs {st_g.get('rojas_compresion', 0)} rojas comp) | Cob: <b>{st_g.get('cobertura_pre_pct', 0)}%</b> | Efect: <b>{st_g.get('efectividad_pre_pct', 0)}%</b>"
        )
    if integ:
        alerta_v = " | ⚠ 3_GANADORAS_HOY vacía en corte" if integ.get("aviso_ganadoras_vacio") else ""
        lineas.append(
            f"🛡️ Integridad: Rojas <code>{integ.get('rojas_15', 0)}</code> (Comp <code>{len(rojas_comp)}</code> | Snap <code>{integ.get('rojas_con_snapshot_16', 0)}</code>) | Ama <code>{integ.get('amarillas_14', 0)}</code>{html.escape(alerta_v)}"
        )
    if inv_txt:
        lineas.append(f"🔎 Amarillas en investigación (sin VERDE previo): <code>{html.escape(inv_txt)}</code>")
    lineas.append("")

    if not top5:
        lineas.append("<i>Sin candidatos técnicos activos en esta corrida.</i>")
    else:
        for idx, c in enumerate(top5, 1):
            if c["etapa"] == "ROJO":
                ico = "🔴"
            elif c["etapa"] == "AMARILLO":
                ico = "🟡"
            elif c["etapa"] == "INVESTIGACION_AMARILLA":
                ico = "🔎🟡"
            else:
                ico = "🟢"
            if c.get("via_rapida_verde"):
                tag_e1 = " [VÍA RÁPIDA VERDE]"
            elif c.get("centinela_spot"):
                tag_e1 = " [CENTINELA SPOT]"
            elif c["es_radar_e1"]:
                tag_e1 = " [ESPEJO E1]"
            elif c["en_cazador"]:
                tag_e1 = " [HISTÓRICO E1]"
            else:
                tag_e1 = ""
            ext_tag = " ⚠EXT+12%" if c["extendida_24h"] else (" ⚠CAÍDA<-6%" if c["caida_fuerte_24h"] else "")
            desc_tag = " 🏷️DESCUENTO" if c.get("modo_descuento") else (" 🔁2DO-IMPULSO" if c.get("modo_rebote") else "")
            gat = " ⚡GATILLO 15M" if c["gatillo_15m"] else ""
            pg_estado = (c.get("pregatillo") or {}).get("estado") or "EN_ESPERA"
            lineas.append(
                f"<b>{idx}. {html.escape(c['base'])}</b> {ico}<code>{html.escape(c['etapa'])}</code>{html.escape(tag_e1)}{html.escape(ext_tag)}{html.escape(desc_tag)}{gat} | Prec <b>{c['precision_pct']}%</b> | Sc <b>{c['score_comb']:.1f}</b>"
            )
            lineas.append(
                f"   • <code>{formatear_precio(c['precio'])}</code> (24h: <code>{c['pct_24h']:+.2f}%</code>) | Pregatillo: <code>{html.escape(pg_estado)}</code> | Blind E1: <code>{c['prob_e1']:.0f}%</code>"
            )
            lineas.append(
                f"   • RSI1h <code>{c['rsi_1h']:.1f}</code> | BB1h <code>{c.get('bb_width_1h_pct', 0.0):.1f}%</code> | V1h/15m <code>{c['vol_surge']:.2f}x</code>/<code>{c['vol_ratio_15m']:.2f}x</code> | OB <code>{c['ob_ratio']:.2f}x</code> | ({c['checks_ok']}/6)"
            )
            estado_falta_lbl = (
                f"Estado: <b>{html.escape(c['faltantes_txt'])}</b>"
                if c.get("checks_ok", 0) >= 6 or "6/6 DISPARO LISTO" in str(c.get("faltantes_txt", ""))
                else f"Falta: <i>{html.escape(c['faltantes_txt'])}</i>"
            )
            lineas.append(
                f"   • {estado_falta_lbl} | SL <code>{formatear_precio(c['sl_prec'])}</code> (<code>{c.get('sl_dinamico_pct', -3.5):.1f}%</code>) | TP1 <code>{formatear_precio(c['tp1_prec'])}</code>"
            )

    if dc5:
        c2_top = dc5.get("carril2_top") or []
        c1_top = dc5.get("carril1_top") or []
        lineas.append("")
        lineas.append("🔭 <b>Carril 2 (Zoom 5m Rojas Comprimidas):</b>")
        if c2_top:
            for item2 in c2_top[:3]:
                lineas.append(
                    f"   • <b>{html.escape(item2['base'])}</b> [{html.escape(item2['alin_txt'])}] EMA: <code>{html.escape(item2['ema_lbl'])}</code> | MACD: <code>{html.escape(item2['macd_lbl'])}</code> | V5m: <code>{item2['vol_5m']:.2f}x</code> | BB1H: <code>{item2['bb_1h']:.1f}%</code>"
                )
        else:
            lineas.append("   • <i>Sin rojas comprimidas en ventana.</i>")

        if c1_top:
            lineas.append("🔬 <b>Carril 1 (Autopsia Ganadoras Activas / Hoy 00h):</b>")
            for item1 in c1_top[:3]:
                pat_short = str(item1.get("patron_detectado") or item1.get("ruta") or "")[:36]
                lineas.append(
                    f"   • <b>{html.escape(item1['base'])}</b> <code>+{item1['ret_real']:.1f}%</code> ({html.escape(pat_short)}) | T0: <code>{html.escape(str(item1.get('hora_ignicion_art') or '-'))}</code> | V5m: <code>{item1['v5m']:.2f}x</code>"
                )

    lineas.append("")
    lineas.append(
        f"📁 Sync Matriz: <code>{html.escape(REPORTE_IA_PRE_FILE)}</code> | Excel: <code>{html.escape(EXCEL_PRE_FILE)}</code>"
    )
    return "\n".join(lineas)


def enviar_reporte_telegram(ctx: dict, candidatos: list) -> None:
    if not TELEGRAM_BOT_TOKEN:
        log.warning("TELEGRAM_BOT_TOKEN vacío en variables de entorno. Se omite envío a Telegram.")
        return

    chat_id_norm, topic_id_norm = _normalizar_telegram_target(TELEGRAM_CHAT_ID, TELEGRAM_TOPIC_ID)
    texto = _limpiar_html_seguro(_construir_mensaje_telegram(ctx, candidatos))
    base_api = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}"
    payload = {
        "chat_id": chat_id_norm,
        "text": texto,
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    usar_topic = bool(topic_id_norm and str(topic_id_norm).isdigit() and str(topic_id_norm) != "1")
    if usar_topic:
        payload["message_thread_id"] = int(topic_id_norm)

    log.info(f"Enviando reporte Telegram a chat_id={chat_id_norm} | topic_id={topic_id_norm} (t.me/c/3937091631/2464)...")
    try:
        r = requests.post(f"{base_api}/sendMessage", data=payload, timeout=12)
        if r.status_code != 200 and "message_thread_id" in payload and "thread not found" in r.text.lower():
            payload.pop("message_thread_id", None)
            usar_topic = False
            r = requests.post(f"{base_api}/sendMessage", data=payload, timeout=12)
        if r.status_code == 200:
            log.info(f"Mensaje sincronizado de Pre-Explosión {VERSION_TAG} enviado a Telegram (Topic {topic_id_norm}).")
        else:
            log.warning(f"Fallo al enviar mensaje a Telegram ({r.status_code}): {r.text[:250]}")
    except Exception as e:
        log.error(f"Error de red enviando mensaje a Telegram: {e}")

    if os.path.exists(EXCEL_PRE_FILE):
        try:
            doc_payload = {
                "chat_id": chat_id_norm,
                "caption": f"📊 {EXCEL_PRE_FILE} — {ctx.get('ts_now', '')} ART ({VERSION_TAG})",
            }
            if usar_topic:
                doc_payload["message_thread_id"] = int(topic_id_norm)
            with open(EXCEL_PRE_FILE, "rb") as f_doc:
                rd = requests.post(
                    f"{base_api}/sendDocument",
                    data=doc_payload,
                    files={"document": (EXCEL_PRE_FILE, f_doc, "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
                    timeout=25,
                )
            if rd.status_code == 200:
                log.info(f"Archivo Excel sincronizado enviado a Telegram (Topic {topic_id_norm}).")
            else:
                log.warning(f"Fallo al enviar Excel a Telegram ({rd.status_code}): {rd.text[:250]}")
        except Exception as e:
            log.error(f"Error de red enviando Excel a Telegram: {e}")


# ==============================================================================
# 7. MÓDULO ADICIONAL EN CADENA: PRE-GATILLO 5M (FUTURO) + AUTOPSIA FORENSE (18)
# ==============================================================================
def _calcular_alineacion_5m_desde_klines(k5: list, k1h: list) -> dict:
    k5_base = k5[:-1] if len(k5) > 25 else k5
    closes5 = [float(x[4]) for x in k5_base]
    highs5 = [float(x[2]) for x in k5_base]
    vols5 = [float(x[5]) for x in k5_base]

    ema7 = _calcular_ema_serie(closes5, 7)
    ema25 = _calcular_ema_serie(closes5, 25)
    ema99 = _calcular_ema_serie(closes5, 99)

    e7_now, e7_prev = ema7[-1], ema7[-2]
    e25_now, e25_prev = ema25[-1], ema25[-2]
    e99_now = ema99[-1]

    ema_alineada = (e7_now > e25_now > e99_now) and (e7_now > e7_prev) and (e25_now >= e25_prev)
    ema_cruce_inicial = (e7_now > e25_now) and (e7_now > e7_prev)

    e12 = _calcular_ema_serie(closes5, 12)
    e26 = _calcular_ema_serie(closes5, 26)
    dif = [a - b for a, b in zip(e12, e26)]
    dea = _calcular_ema_serie(dif, 9)
    hist = [d - s for d, s in zip(dif, dea)]
    macd_cruce = (dif[-1] > dea[-1]) and (hist[-1] > 0) and (hist[-1] > hist[-2])
    macd_hist_pos = (hist[-1] > 0) or (hist[-1] > hist[-2] and dif[-1] > dif[-2])

    vol_now5 = max(vols5[-3:]) if len(vols5) >= 3 else (max(vols5[-2:]) if len(vols5) >= 2 else vols5[-1])
    vol_ma5 = sum(vols5[-8:-3]) / 5.0 if len(vols5) >= 8 else (sum(vols5[-6:-1]) / 5.0 if len(vols5) >= 6 else vol_now5)
    vol_surge_5m = round(vol_now5 / vol_ma5, 2) if vol_ma5 > 0 else 1.0
    rsi_5m = calcular_rsi(closes5, 14)

    taker_ratios = [
        (float(x[9]) / float(x[5])) * 100.0
        for x in k5_base[-3:]
        if len(x) > 9 and float(x[5]) > 0
    ]
    taker_buy_5m_pct = round(sum(taker_ratios) / len(taker_ratios), 1) if taker_ratios else 50.0

    techo_5m = max(highs5[-14:-2]) if len(highs5) >= 14 else max(highs5[:-1])
    ruptura_5m = closes5[-1] > techo_5m if techo_5m > 0 else False

    k1h_base = k1h[:-1] if len(k1h) > 6 else k1h
    c1h_slice = [float(x[4]) for x in k1h_base[-20:]]
    if c1h_slice:
        sma20_1h = sum(c1h_slice) / len(c1h_slice)
        std20_1h = math.sqrt(sum((v - sma20_1h) ** 2 for v in c1h_slice) / len(c1h_slice))
        bb_width_1h_pct = round(((4.0 * std20_1h) / sma20_1h) * 100.0, 2) if sma20_1h > 0 else 10.0
    else:
        bb_width_1h_pct = 10.0

    c1 = ema_alineada
    c2 = macd_cruce
    c3 = vol_surge_5m >= 1.50
    c4 = (45.0 <= rsi_5m <= 72.0) and ruptura_5m
    alineacion_5m = int(c1) + int(c2) + int(c3) + int(c4)

    if ema_alineada:
        ema_lbl = "ALINEADA"
    elif ema_cruce_inicial:
        ema_lbl = "CRUCE 7>25"
    elif bb_width_1h_pct <= 8.5:
        ema_lbl = "NUDO COMPRIMIDO"
    else:
        ema_lbl = "PLANA"

    if macd_cruce:
        macd_lbl = "CRUCE ALCISTA"
    elif macd_hist_pos:
        macd_lbl = "HISTOGRAMA +"
    else:
        macd_lbl = "NEUTRO / BAJISTA"

    return {
        "ok": True,
        "alineacion_5m": alineacion_5m,
        "ema_alineada_5m": ema_alineada,
        "ema_cruce_5m": ema_cruce_inicial,
        "ema_lbl_5m": ema_lbl,
        "macd_cruce_5m": macd_cruce,
        "macd_lbl_5m": macd_lbl,
        "vol_surge_5m": vol_surge_5m,
        "taker_buy_5m_pct": taker_buy_5m_pct,
        "rsi_5m": rsi_5m,
        "ruptura_5m": ruptura_5m,
        "bb_width_1h_pct": bb_width_1h_pct,
    }


def _evaluar_pregatillo_5m(session: requests.Session, symbol: str) -> dict:
    k5 = _peticion_binance_con_reintento(
        session, "/api/v3/klines", params={"symbol": symbol, "interval": "5m", "limit": 110}, timeout=8.0, max_reintentos_por_host=1
    )
    k1h = _peticion_binance_con_reintento(
        session, "/api/v3/klines", params={"symbol": symbol, "interval": "1h", "limit": 30}, timeout=8.0, max_reintentos_por_host=1
    )
    if isinstance(k5, list) and isinstance(k1h, list) and len(k5) >= 102 and len(k1h) >= 20:
        return _calcular_alineacion_5m_desde_klines(k5, k1h)

    return {
        "ok": False,
        "alineacion_5m": 0,
        "ema_alineada_5m": False,
        "ema_cruce_5m": False,
        "ema_lbl_5m": "SIN_DATO",
        "macd_cruce_5m": False,
        "macd_lbl_5m": "SIN_DATO",
        "vol_surge_5m": 0.0,
        "taker_buy_5m_pct": 50.0,
        "rsi_5m": 50.0,
        "ruptura_5m": False,
        "bb_width_1h_pct": 10.0,
    }


def _evaluar_rojas_comprimidas_carril2(session: requests.Session, candidatos: list) -> list:
    rojas_comprimidas = [
        c for c in (candidatos or [])
        if c.get("comprimida_en_rojo")
    ][:18]

    carril2_rows = []
    if not session or not rojas_comprimidas:
        return carril2_rows

    with ThreadPoolExecutor(max_workers=MAX_WORKERS_BINANCE) as ex:
        futs = {ex.submit(_evaluar_pregatillo_5m, session, c["symbol"]): c for c in rojas_comprimidas}
        for fut in as_completed(futs):
            c = futs[fut]
            try:
                st5 = fut.result()
            except Exception:
                st5 = {"ok": False}

            alin = int(st5.get("alineacion_5m", 0))
            vol5 = float(st5.get("vol_surge_5m", 0.0))
            bb1h = float(st5.get("bb_width_1h_pct", c.get("bb_width_1h_pct", 10.0)))
            ob_v = float(c.get("ob_ratio", 1.0))

            if alin >= 3 and vol5 >= 1.50 and ob_v >= 1.43:
                estado_5m = "🚀 IGNICIÓN 5M ACTIVA (ALINEADA)"
            elif alin >= 2 or (bb1h <= 8.0 and ob_v >= 1.43):
                estado_5m = "🟡 PRE-GATILLO 5M (VIGILAR CRUCE)"
            else:
                estado_5m = "🔴 EN CAJA 5M (ESPERAR VOLUMEN)"

            carril2_rows.append({
                "base": c["base"],
                "symbol": c["symbol"],
                "precio": c["precio"],
                "checks_15m": f"{c['checks_ok']}/6",
                "ob_ratio": ob_v,
                "bb_1h": bb1h,
                "alin_num": alin,
                "alin_txt": f"{alin}/4",
                "ema_lbl": st5.get("ema_lbl_5m", "SIN_DATO"),
                "macd_lbl": st5.get("macd_lbl_5m", "SIN_DATO"),
                "vol_5m": vol5,
                "taker_5m": st5.get("taker_buy_5m_pct", 50.0),
                "rsi_5m": st5.get("rsi_5m", 50.0),
                "ruptura_5m": bool(st5.get("ruptura_5m", False)),
                "estado_5m": estado_5m,
                "sl": round(c["sl_prec"], 8),
                "tp1": round(c["tp1_prec"], 8),
            })

    carril2_rows.sort(
        key=lambda x: (x["alin_num"], x["vol_5m"], x["ob_ratio"]),
        reverse=True,
    )
    return carril2_rows


def _descargar_klines_paginados(
    session: requests.Session,
    symbol: str,
    interval: str,
    start_ms: int,
    end_ms: int,
    max_llamadas: int = 6,
) -> list:
    cache_key = (symbol, interval, int(start_ms // 3600000), int(end_ms // 3600000))
    with _CACHE_LOCK:
        if cache_key in _CACHE_KLINES_HIST:
            return list(_CACHE_KLINES_HIST[cache_key])

    out = []
    cur_start = int(start_ms)
    llamadas = 0
    while cur_start < end_ms and llamadas < max_llamadas:
        llamadas += 1
        chunk = _peticion_binance_con_reintento(
            session,
            "/api/v3/klines",
            params={
                "symbol": symbol,
                "interval": interval,
                "startTime": cur_start,
                "endTime": int(end_ms),
                "limit": 1000,
            },
            timeout=9.0,
            max_reintentos_por_host=1,
        )
        if not isinstance(chunk, list) or not chunk:
            break
        out.extend(chunk)
        last_open_ms = int(chunk[-1][0])
        if len(chunk) < 1000 or last_open_ms <= cur_start:
            break
        cur_start = last_open_ms + 1

    with _CACHE_LOCK:
        _CACHE_KLINES_HIST[cache_key] = list(out)
    return out


def _obtener_contexto_btc_en_t0(session: requests.Session, t0_ms: int) -> tuple:
    if not session or not t0_ms:
        return 0.0, "BTC_NEUTRO (0.0%)"
    hora_key = int(t0_ms // 3600000)
    with _CACHE_LOCK:
        if hora_key in _CACHE_BTC_1H:
            return _CACHE_BTC_1H[hora_key]

    start_ms = t0_ms - 3 * 3600 * 1000
    end_ms = t0_ms + 3600 * 1000
    k_btc = _descargar_klines_paginados(session, "BTCUSDT", "1h", start_ms, end_ms, max_llamadas=1)
    var_btc = 0.0
    if k_btc:
        vela_t0 = min(k_btc, key=lambda x: abs(int(x[0]) - t0_ms))
        o_b = float(vela_t0[1])
        c_b = float(vela_t0[4])
        if o_b > 0:
            var_btc = round(((c_b - o_b) / o_b) * 100.0, 2)

    if var_btc <= -1.0:
        est = f"BTC_CAYENDO ({var_btc:+.2f}%)"
    elif var_btc >= 1.0:
        est = f"BTC_REBOTE ({var_btc:+.2f}%)"
    else:
        est = f"BTC_LATERAL ({var_btc:+.2f}%)"

    with _CACHE_LOCK:
        _CACHE_BTC_1H[hora_key] = (var_btc, est)
    return var_btc, est


def _ms_a_hora_art_str(ms_val: int, incluir_fecha: bool = False) -> str:
    try:
        dt = datetime.fromtimestamp(int(ms_val) / 1000.0, tz=timezone.utc).astimezone(TZ_ART)
        return dt.strftime("%Y-%m-%d %H:%M") if incluir_fecha else dt.strftime("%H:%M")
    except Exception:
        return "-"


def _mediana_lista(vals: list, default: float = 0.0) -> float:
    clean = sorted([float(v) for v in vals if v is not None and not math.isnan(float(v))])
    if not clean:
        return default
    n = len(clean)
    mid = n // 2
    if n % 2 == 1:
        return round(clean[mid], 2)
    return round((clean[mid - 1] + clean[mid]) / 2.0, 2)


def _reconstruir_autopsia_24h_ganadora(
    session: requests.Session,
    symbol: str,
    base: str,
    p_ref: float,
    p_pico: float,
    fecha_evento: str = "",
    dt_art_actual: datetime = None,
    mem_60d: dict = None,
    historial_eventos_moneda: list = None,
    es_evento_hoy: bool = False,
) -> dict:
    dt_now_art = dt_art_actual or ahora_art()
    fecha_ev = (fecha_evento or dt_now_art.strftime("%Y-%m-%d"))[:10]
    mem = mem_60d or {}

    out = {
        "ok": False,
        "fecha_evento": fecha_ev,
        "hora_inicio_compresion_art": "-",
        "horas_lateralizando": 0.0,
        "hora_ignicion_art": "-",
        "ms_ignicion": 0,
        "precio_base_ignicion": p_ref,
        "hora_pico_art": "-",
        "subida_desde_base_pct": 0.0,
        "horas_mantenida_subida": 0.0,
        "retencion_desde_pico_pct": 0.0,
        "tiempo_sobre_tp1_min": 0,
        "calidad_vela_explosion": "SIN_DATO",
        "barrida_previa_pct": 0.0,
        "taker_buy_ratio_t0_pct": 50.0,
        "ventana_entrada_ideal_min": 0,
        "riesgo_fomo_entry_pct": 0.0,
        "var_btc_1h_t0": 0.0,
        "btc_estado_t0": "BTC_NEUTRO",
        "estado_radar_previo": "FUERA",
        "apariciones_60d": int(mem.get("apariciones_reg", 0)),
        "ganadoras_60d": 0,
        "caida_desde_techo_oct_nov_pct": 0.0,
        "dias_en_piso": 0,
        "dias_entre_explosiones": -1,
        "repitio_subida_7d": "NO",
        "bb_width_1h_t1": 0.0,
        "spread_ma_15m_t1": 0.0,
        "rsi_1h_t1": 50.0,
        "vol_5m_t0": 0.0,
        "vol_15m_t0": 0.0,
        "vol_1h_prev": 0.0,
        "max_drawdown_post_t0_pct": 0.0,
        "alineacion_5m_prev": 1,
        "precio_ref_24h": p_ref,
        "precio_pico_24h": p_pico,
        "retorno_24h_real": 0.0,
        "toco_sl_antes": "NO",
        "estructura_1d": "Suelo / Base 1d",
        "patron_entrada_detectado": "P6: IGNICION_VOLUMEN_5M",
    }
    if not session:
        return out

    try:
        dt_ev_naive = datetime.strptime(fecha_ev, "%Y-%m-%d")
    except Exception:
        dt_ev_naive = datetime(dt_now_art.year, dt_now_art.month, dt_now_art.day)

    inicio_dia_ev_art = datetime(dt_ev_naive.year, dt_ev_naive.month, dt_ev_naive.day, 0, 0, tzinfo=TZ_ART)
    fin_dia_ev_art = inicio_dia_ev_art + timedelta(hours=24)
    fin_ventana_art = dt_now_art if (es_evento_hoy and dt_now_art < fin_dia_ev_art) else fin_dia_ev_art

    ms_fin_ev = int(fin_ventana_art.astimezone(timezone.utc).timestamp() * 1000)
    ms_ini_ev = int(inicio_dia_ev_art.astimezone(timezone.utc).timestamp() * 1000)

    ms_60d = ms_fin_ev - 65 * 86400 * 1000
    k1d = _descargar_klines_paginados(session, symbol, "1d", ms_60d, ms_fin_ev, max_llamadas=1)
    ms_72h = ms_ini_ev - 48 * 3600 * 1000
    k1h = _descargar_klines_paginados(session, symbol, "1h", ms_72h, ms_fin_ev, max_llamadas=1)
    ms_48h_5m = ms_fin_ev - 48 * 3600 * 1000
    k5 = _descargar_klines_paginados(session, symbol, "5m", ms_48h_5m, ms_fin_ev, max_llamadas=1)
    ms_60h_15m = ms_fin_ev - 60 * 3600 * 1000
    k15 = _descargar_klines_paginados(session, symbol, "15m", ms_60h_15m, ms_fin_ev, max_llamadas=1)

    if len(k5) < 10:
        return out

    es_listado_reciente = (len(k15) < 40) or (len(k1h) < 40) or (len(k1d) <= 2)

    techo_60d = max([float(x[2]) for x in k1d] + [p_pico, 0.0]) if k1d else p_pico
    piso_60d = min([float(x[3]) for x in k1d if float(x[3]) > 0] + ([p_ref] if p_ref > 0 else [1e9])) if k1d else p_ref
    dias_en_piso = 0
    if len(k1d) >= 2 and piso_60d > 0:
        umbral_piso = piso_60d * 1.18
        for x in reversed(k1d[:-1]):
            if float(x[4]) <= umbral_piso:
                dias_en_piso += 1
            else:
                break

    ev_list = sorted({str(d)[:10] for d in (historial_eventos_moneda or []) if str(d)[:10]})
    ev_previos = [d for d in ev_list if d < fecha_ev]
    ev_posteriores = [d for d in ev_list if d > fecha_ev]
    ganadoras_60d = len(ev_previos)
    dias_entre_explosiones = -1
    repitio_7d = "NO"
    if ev_previos:
        try:
            d_prev = datetime.strptime(ev_previos[-1], "%Y-%m-%d")
            dias_entre_explosiones = max(0, (dt_ev_naive - d_prev).days)
            if 1 <= dias_entre_explosiones <= 7:
                repitio_7d = "SI"
        except Exception:
            pass
    if ev_posteriores and repitio_7d == "NO":
        try:
            d_post = datetime.strptime(ev_posteriores[0], "%Y-%m-%d")
            if 1 <= (d_post - dt_ev_naive).days <= 7:
                repitio_7d = "SI"
        except Exception:
            pass

    k5_dia = [x for x in k5 if int(x[0]) >= ms_ini_ev]
    if len(k5_dia) < 4:
        k5_dia = k5[-min(len(k5), 72):]

    vela_pico = max(k5_dia, key=lambda x: float(x[2]))
    idx_pico_5m = k5.index(vela_pico)
    p_pico_5m = max(float(vela_pico[2]), p_pico)
    ms_pico = int(vela_pico[0])

    idx_inicio_dia_5m = next((i for i, v in enumerate(k5) if int(v[0]) >= ms_ini_ev), 0)
    lookback_start = max(idx_inicio_dia_5m, idx_pico_5m - 96)
    if lookback_start > idx_pico_5m:
        lookback_start = idx_pico_5m
    vols_5m_all = [float(x[5]) for x in k5]

    tramo_pre = k5[lookback_start:idx_pico_5m + 1]
    idx_min_pre = lookback_start
    if tramo_pre:
        v_min_pre = min(tramo_pre, key=lambda x: float(x[3]))
        idx_min_pre = k5.index(v_min_pre)

    idx_t0 = idx_min_pre
    for j in range(idx_pico_5m, max(lookback_start, idx_min_pre) - 1, -1):
        sub_caja = k5[max(lookback_start, j - 16):j]
        if len(sub_caja) < 4:
            continue
        hi_c = max(float(v[2]) for v in sub_caja)
        lo_c = min(float(v[3]) for v in sub_caja)
        med_v = sorted([float(v[5]) for v in sub_caja])[len(sub_caja) // 2] or 1.0
        vol_j = float(k5[j][5])
        cierre_j = float(k5[j][4])
        aper_j = float(k5[j][1])
        rango_caja_pct = ((hi_c - lo_c) / lo_c * 100.0) if lo_c > 0 else 99.0
        if (
            cierre_j > hi_c
            and cierre_j > aper_j
            and aper_j <= (p_pico_5m * 0.94)
            and (vol_j / med_v) >= 1.8
            and rango_caja_pct <= 7.5
        ):
            idx_t0 = j
            break
    else:
        for j in range(idx_min_pre, idx_pico_5m + 1):
            if float(k5[j][4]) > float(k5[j][1]) and float(k5[j][1]) <= (p_pico_5m * 0.94):
                idx_t0 = j
                break

    vela_t0 = k5[idx_t0]
    ms_t0 = int(vela_t0[0])
    p_base_t0 = float(vela_t0[1]) if float(vela_t0[1]) > 0 else (p_ref or float(k5_dia[0][1]))

    if p_pico_5m > 0 and (p_base_t0 <= 0 or p_base_t0 > p_pico_5m * 0.94):
        candidatos_piso = [float(v[3]) for v in tramo_pre if 0 < float(v[3]) <= p_pico_5m * 0.94]
        if candidatos_piso:
            p_base_t0 = min(candidatos_piso)
            for j in range(idx_min_pre, idx_pico_5m + 1):
                if float(k5[j][3]) <= p_pico_5m * 0.94 and float(k5[j][4]) >= float(k5[j][1]):
                    idx_t0 = j
                    vela_t0 = k5[idx_t0]
                    ms_t0 = int(vela_t0[0])
                    p_base_t0 = min(float(vela_t0[1]), p_pico_5m * 0.94)
                    break
        else:
            p_base_t0 = round(p_pico_5m * 0.92, 8)

    sub_tentativa = ((p_pico_5m - p_base_t0) / p_base_t0) * 100.0 if p_base_t0 > 0 else 0.0
    if sub_tentativa < UMBRAL_GANADORA_PCT and k5_dia:
        tramo_dia_hasta_pico = k5[idx_inicio_dia_5m:idx_pico_5m + 1]
        if tramo_dia_hasta_pico:
            v_min_dia = min(tramo_dia_hasta_pico, key=lambda x: float(x[3]))
            idx_min_dia = k5.index(v_min_dia)
            p_min_dia = float(v_min_dia[3])
            if p_min_dia > 0 and ((p_pico_5m - p_min_dia) / p_min_dia) * 100.0 >= UMBRAL_GANADORA_PCT:
                idx_t0_imp = idx_min_dia
                for j in range(idx_min_dia, idx_pico_5m + 1):
                    if float(k5[j][4]) > float(k5[j][1]) and float(k5[j][1]) <= p_pico_5m / 1.08:
                        idx_t0_imp = j
                        break
                idx_t0 = idx_t0_imp
                vela_t0 = k5[idx_t0]
                ms_t0 = int(vela_t0[0])
                p_base_t0 = min(float(vela_t0[1]), p_pico_5m / 1.08)

    vol_t0_raw = float(vela_t0[5])
    taker_t0_raw = float(vela_t0[9]) if len(vela_t0) > 9 else 0.0
    taker_buy_ratio_t0_pct = round((taker_t0_raw / vol_t0_raw) * 100.0, 1) if vol_t0_raw > 0 else 50.0

    cierre_t0 = float(vela_t0[4])
    riesgo_fomo_entry = round(((cierre_t0 - p_base_t0) / p_base_t0) * 100.0, 2) if p_base_t0 > 0 else 0.0

    velas_hasta_5pct = 0
    for v_post in k5[idx_t0:idx_pico_5m + 1]:
        if p_base_t0 > 0 and float(v_post[2]) >= p_base_t0 * 1.05:
            break
        velas_hasta_5pct += 1
    ventana_entrada_min = int(max(5, velas_hasta_5pct * 5))

    idx_comp_ini = idx_t0
    for j in range(idx_t0 - 1, max(0, idx_t0 - 144), -1):
        c_j = float(k5[j][4])
        if p_base_t0 > 0 and abs((c_j - p_base_t0) / p_base_t0) <= 0.032:
            idx_comp_ini = j
        else:
            break
    ms_comp_ini = int(k5[idx_comp_ini][0])
    horas_lat = round(max(0.1, (ms_t0 - ms_comp_ini) / 3600000.0), 1)

    inicio_pre_barrida = max(idx_inicio_dia_5m if es_evento_hoy else 0, idx_t0 - 24)
    pre_2h = k5[inicio_pre_barrida:idx_t0]
    if pre_2h and p_base_t0 > 0:
        min_pre_2h = min(float(v[3]) for v in pre_2h if float(v[3]) > 0)
        barrida_raw = ((min_pre_2h - p_base_t0) / p_base_t0) * 100.0
        barrida_pct = round(max(-25.0, min(5.0, barrida_raw)), 2)
    else:
        barrida_pct = 0.0

    velas_imp = k5[idx_t0:min(len(k5), idx_t0 + 3)]
    cuerpos_pct, mechas_sup_pct = [], []
    for vi in velas_imp:
        o_i, h_i, l_i, c_i = float(vi[1]), float(vi[2]), float(vi[3]), float(vi[4])
        rng_i = max(h_i - l_i, 1e-12)
        cuerpos_pct.append(abs(c_i - o_i) / rng_i)
        mechas_sup_pct.append((h_i - max(o_i, c_i)) / rng_i)
    avg_cuerpo = sum(cuerpos_pct) / len(cuerpos_pct) if cuerpos_pct else 0.5
    avg_mecha = sum(mechas_sup_pct) / len(mechas_sup_pct) if mechas_sup_pct else 0.3
    if avg_cuerpo >= 0.62 and avg_mecha <= 0.25:
        calidad_vela = f"LIMPIA_SOLIDA (Cuerpo {avg_cuerpo*100:.0f}%)"
    elif avg_mecha >= 0.45:
        calidad_vela = f"MECHA_RECHAZO_SUP (Mecha {avg_mecha*100:.0f}%)"
    else:
        calidad_vela = f"MIXTA_ESCALONADA (Cuerpo {avg_cuerpo*100:.0f}%)"

    post_t0 = k5[idx_t0:]
    umbral_8 = p_base_t0 * 1.08
    umbral_tp1 = p_base_t0 * 1.155
    velas_sobre_8 = sum(1 for v in post_t0 if float(v[4]) >= umbral_8)
    velas_sobre_tp1 = sum(1 for v in post_t0 if float(v[2]) >= umbral_tp1)
    horas_mantenida = round((velas_sobre_8 * 5.0) / 60.0, 1)
    tiempo_tp1_min = int(velas_sobre_tp1 * 5)

    p_cierre_post = float(k5_dia[-1][4]) if k5_dia else p_pico_5m
    subida_desde_base = round(((p_pico_5m - p_base_t0) / p_base_t0) * 100.0, 2) if p_base_t0 > 0 else 0.0
    if subida_desde_base > 0 and p_pico_5m > p_base_t0:
        gan_actual = max(0.0, p_cierre_post - p_base_t0)
        retencion_pico_pct = round(min(100.0, (gan_actual / (p_pico_5m - p_base_t0)) * 100.0), 1)
    else:
        retencion_pico_pct = 0.0

    idx_1h_t0 = 0
    for idx_h, vh in enumerate(k1h):
        if int(vh[0]) <= ms_t0:
            idx_1h_t0 = idx_h
        else:
            break
    k1h_prev = k1h[max(0, idx_1h_t0 - 20):idx_1h_t0] if idx_1h_t0 >= 5 else k1h[:max(1, idx_1h_t0)]
    if len(k1h_prev) >= 5:
        c1h_p = [float(x[4]) for x in k1h_prev]
        sma20 = sum(c1h_p) / len(c1h_p)
        std20 = math.sqrt(sum((v - sma20) ** 2 for v in c1h_p) / len(c1h_p))
        bb_width_t1 = round(((4.0 * std20) / sma20) * 100.0, 2) if sma20 > 0 else 10.0
        rsi_1h_t1 = calcular_rsi(c1h_p, min(14, len(c1h_p) - 1))
        v_rec_1h = sum(float(x[7]) for x in k1h_prev[-2:]) / min(2, len(k1h_prev))
        v_ant_1h = sum(float(x[7]) for x in k1h_prev[:-2]) / max(1, len(k1h_prev) - 2) if len(k1h_prev) > 2 else v_rec_1h
        vol_1h_prev = round(v_rec_1h / v_ant_1h, 2) if v_ant_1h > 0 else 1.0
    else:
        bb_width_t1, rsi_1h_t1, vol_1h_prev = 0.0, 50.0, 1.0

    idx_15_t0 = 0
    for idx_q, vq in enumerate(k15):
        if int(vq[0]) <= ms_t0:
            idx_15_t0 = idx_q
        else:
            break
    k15_prev = k15[:max(1, idx_15_t0)]
    if len(k15_prev) >= 15:
        c15_p = [float(x[4]) for x in k15_prev]
        n99 = min(99, len(c15_p))
        ma7 = sum(c15_p[-min(7, len(c15_p)):]) / float(min(7, len(c15_p)))
        ma25 = sum(c15_p[-min(25, len(c15_p)):]) / float(min(25, len(c15_p)))
        ma99 = sum(c15_p[-n99:]) / float(n99)
        spread_15m_t1 = round(((max(ma7, ma25, ma99) - min(ma7, ma25, ma99)) / ma99) * 100.0, 2) if ma99 > 0 else 9.99
        v15_now = float(k15[idx_15_t0][5]) if idx_15_t0 < len(k15) else 0.0
        v15_ma = sum(float(x[5]) for x in k15_prev[-6:-1]) / 5.0 if len(k15_prev) >= 6 else v15_now
        vol_15m_t0 = round(v15_now / v15_ma, 2) if v15_ma > 0 else 1.0
    else:
        spread_15m_t1, vol_15m_t0 = 0.0, 1.0

    if k1d:
        l1d = [float(x[3]) for x in k1d]
        h1d = [float(x[2]) for x in k1d]
        lo, hi = min(l1d), max(h1d)
        pos_1d = ((p_base_t0 - lo) / (hi - lo)) * 100.0 if (hi - lo) > 0 else 50.0
    else:
        pos_1d = 50.0

    caida_techo_pct = round(((p_base_t0 - techo_60d) / techo_60d) * 100.0, 2) if techo_60d > 0 else 0.0
    if es_listado_reciente:
        est_1d = "Listado Reciente (<40v)"
    elif pos_1d <= 35.0:
        est_1d = "Suelo / Base 1d"
    elif pos_1d <= 65.0:
        est_1d = "Recuperación 1d"
    else:
        est_1d = "Tramo Alto 1d"

    v_t0 = float(k5[idx_t0][5])
    base_v_slice = vols_5m_all[max(0, idx_t0 - 12):idx_t0]
    v_prev5 = (sum(base_v_slice) / len(base_v_slice)) if base_v_slice else v_t0
    vol_5m_t0 = round(v_t0 / v_prev5, 2) if v_prev5 > 0 else 1.0

    post_hasta_pico = k5[idx_t0:idx_pico_5m + 1]
    min_post_t0 = min([float(x[3]) for x in post_hasta_pico] + [p_base_t0])
    dd_post_t0 = round(((min_post_t0 - p_base_t0) / p_base_t0) * 100.0, 2) if p_base_t0 > 0 else 0.0
    toco_sl = "SÍ" if dd_post_t0 <= -3.5 else "NO"

    if idx_t0 >= 102 and len(k1h_prev) >= 10:
        st_5m_t1 = _calcular_alineacion_5m_desde_klines(k5[:idx_t0], k1h_prev)
        alin_5m_prev = int(st_5m_t1.get("alineacion_5m", 1))
    else:
        alin_5m_prev = 2 if (vol_5m_t0 >= 2.0 and taker_buy_ratio_t0_pct >= 65.0) else 1

    var_btc_t0, btc_est_t0 = _obtener_contexto_btc_en_t0(session, ms_t0)

    if es_listado_reciente:
        patron_det = "P0: LISTADO_RECIENTE_BINANCE"
    elif repitio_7d == "SI" and horas_lat >= 2.0:
        patron_det = "P1: REPETICION_7D_CON_CAJA"
    elif bb_width_t1 > 0 and bb_width_t1 <= 6.5 and horas_lat >= 3.0:
        patron_det = "P2: COMPRESION_BB_EXTREMA (<6.5%)"
    elif barrida_pct <= -1.2 and vol_5m_t0 >= 2.5:
        patron_det = "P3: STOP_HUNT_Y_REBOTE_5M"
    elif dias_en_piso >= 7 and caida_techo_pct <= -45.0:
        patron_det = "P4: CAPITULACION_60D_EN_PISO"
    elif spread_15m_t1 > 0 and spread_15m_t1 <= 1.5 and vol_15m_t0 >= 1.5:
        patron_det = "P5: NUDO_MA_15M_LIMPIO"
    else:
        patron_det = "P6: IGNICION_VOLUMEN_5M"

    ret_real = round(subida_desde_base, 2)
    out.update({
        "ok": True,
        "fecha_evento": fecha_ev,
        "hora_inicio_compresion_art": _ms_a_hora_art_str(ms_comp_ini, incluir_fecha=(ms_comp_ini < ms_ini_ev)),
        "horas_lateralizando": horas_lat,
        "hora_ignicion_art": _ms_a_hora_art_str(ms_t0, incluir_fecha=False),
        "ms_ignicion": ms_t0,
        "precio_base_ignicion": round(p_base_t0, 8),
        "hora_pico_art": _ms_a_hora_art_str(ms_pico, incluir_fecha=False),
        "subida_desde_base_pct": ret_real,
        "horas_mantenida_subida": horas_mantenida,
        "retencion_desde_pico_pct": retencion_pico_pct,
        "tiempo_sobre_tp1_min": tiempo_tp1_min,
        "calidad_vela_explosion": calidad_vela,
        "barrida_previa_pct": barrida_pct,
        "taker_buy_ratio_t0_pct": taker_buy_ratio_t0_pct,
        "ventana_entrada_ideal_min": ventana_entrada_min,
        "riesgo_fomo_entry_pct": riesgo_fomo_entry,
        "var_btc_1h_t0": var_btc_t0,
        "btc_estado_t0": btc_est_t0,
        "apariciones_60d": int(mem.get("apariciones_reg", 0)),
        "ganadoras_60d": ganadoras_60d,
        "caida_desde_techo_oct_nov_pct": caida_techo_pct,
        "dias_en_piso": dias_en_piso,
        "dias_entre_explosiones": dias_entre_explosiones,
        "repitio_subida_7d": repitio_7d,
        "bb_width_1h_t1": bb_width_t1,
        "spread_ma_15m_t1": spread_15m_t1,
        "rsi_1h_t1": rsi_1h_t1,
        "vol_5m_t0": vol_5m_t0,
        "vol_15m_t0": vol_15m_t0,
        "vol_1h_prev": vol_1h_prev,
        "max_drawdown_post_t0_pct": dd_post_t0,
        "alineacion_5m_prev": alin_5m_prev,
        "precio_ref_24h": round(p_base_t0, 8),
        "precio_pico_24h": round(p_pico_5m, 8),
        "retorno_24h_real": ret_real,
        "toco_sl_antes": toco_sl,
        "estructura_1d": est_1d,
        "patron_entrada_detectado": patron_det,
    })
    return out


def ejecutar_doble_carril_5m_y_autopsia(ctx: dict, candidatos: list) -> None:
    excel_path = _asegurar_excel_pre_file()
    if not os.path.exists(excel_path):
        return

    session = ctx.get("session")
    mapa_mkt = ctx.get("mapa_mkt") or {}
    puente = ctx.get("puente_cazador") or {}
    reg = (ctx.get("data_ganadoras") or {}).get("registro_verdes") or {}
    aud_ama = ctx.get("auditoria_amarillas") or {}
    aud_roj = ctx.get("auditoria_rojas") or {}
    mem_60d_map = ctx.get("memoria_radar_60d") or {}
    ganadoras_hist = ctx.get("ganadoras_hist") or []
    ganadoras_dia_unif = ctx.get("ganadoras_dia_unificadas") or []
    dt_art = _extraer_dt_art(ctx)
    ts_now = str(ctx.get("ts_now") or dt_art.strftime("%Y-%m-%d %H:%M"))
    fecha_hoy = str(ctx.get("fecha_hoy") or dt_art.strftime("%Y-%m-%d"))

    if not session:
        return

    carril2_rows = _evaluar_rojas_comprimidas_carril2(session, candidatos)

    eventos_autopsia = []
    vistos_ev = set()
    historial_fechas_por_base = {}

    for g_hoy in ganadoras_dia_unif:
        b_h = str(g_hoy.get("Moneda") or "").strip().upper()
        f_h = str(g_hoy.get("Fecha") or fecha_hoy)[:10]
        if b_h:
            historial_fechas_por_base.setdefault(b_h, []).append(f_h)

    for g_it in ganadoras_hist:
        b_it = str(g_it.get("Moneda") or "").strip().upper()
        f_it = str(g_it.get("Fecha Ganadora") or g_it.get("Fecha Verde") or "")[:10]
        max_it = _a_float_seguro(g_it.get("Max Subida %"), 0.0)
        if b_it and f_it and max_it >= UMBRAL_GANADORA_PCT:
            historial_fechas_por_base.setdefault(b_it, []).append(f_it)

    for g_hoy in ganadoras_dia_unif:
        base_h = str(g_hoy.get("Moneda") or "").strip().upper()
        sym_h, _ = _normalizar_sym_base(base_h)
        if not sym_h or sym_h not in mapa_mkt:
            continue
        f_h = str(g_hoy.get("Fecha") or fecha_hoy)[:10]
        clave_ev = (sym_h, f_h)
        if clave_ev in vistos_ev:
            continue
        vistos_ev.add(clave_ev)
        p_act_h = float(mapa_mkt[sym_h]["precio_f"])
        p_ini_h = _a_float_seguro(g_hoy.get("Precio_Inicio_00h"), p_act_h)
        eventos_autopsia.append({
            "symbol": sym_h,
            "base": base_h,
            "fecha_evento": f_h,
            "es_hoy": True,
            "p_ref": p_ini_h,
            "p_pico": max(p_act_h, float(mapa_mkt[sym_h].get("high_f", p_act_h))),
            "ret_hint": _a_float_seguro(g_hoy.get("Max_Subida_Hoy_Pct"), 0.0),
            "estado_radar_hint": g_hoy.get("Estado_Radar", "FUERA_DE_RADAR"),
        })

    for g_it in ganadoras_hist:
        if len(eventos_autopsia) >= 60:
            break
        base_it = str(g_it.get("Moneda") or "").strip().upper()
        sym_it, _ = _normalizar_sym_base(base_it)
        max_it = _a_float_seguro(g_it.get("Max Subida %"), 0.0)
        f_it = str(g_it.get("Fecha Ganadora") or g_it.get("Fecha Verde") or "")[:10]
        if not sym_it or sym_it not in mapa_mkt or max_it < UMBRAL_GANADORA_PCT or not f_it:
            continue
        clave_ev = (sym_it, f_it)
        if clave_ev in vistos_ev:
            continue
        vistos_ev.add(clave_ev)
        p_ent_it = _a_float_seguro(g_it.get("Precio Entrada"), 0.0)
        p_act_it = float(mapa_mkt[sym_it]["precio_f"])
        eventos_autopsia.append({
            "symbol": sym_it,
            "base": base_it,
            "fecha_evento": f_it,
            "es_hoy": (f_it == fecha_hoy),
            "p_ref": p_ent_it if p_ent_it > 0 else p_act_it,
            "p_pico": p_act_it,
            "ret_hint": max_it,
            "estado_radar_hint": "CAPTURADA_EN_TOP" if g_it.get("En_Pre_Explosion") == "SÍ" else "FUERA_DE_RADAR",
        })

    carril1_rows = []
    if eventos_autopsia:
        with ThreadPoolExecutor(max_workers=MAX_WORKERS_BINANCE) as ex:
            futs_aut = {
                ex.submit(
                    _reconstruir_autopsia_24h_ganadora,
                    session,
                    ev["symbol"],
                    ev["base"],
                    ev["p_ref"],
                    ev["p_pico"],
                    ev["fecha_evento"],
                    dt_art,
                    mem_60d_map.get(ev["symbol"], {}),
                    historial_fechas_por_base.get(ev["base"], []),
                    ev["es_hoy"],
                ): ev
                for ev in eventos_autopsia
            }
            for fut in as_completed(futs_aut):
                ev = futs_aut[fut]
                sym = ev["symbol"]
                base = ev["base"]
                f_ev = ev["fecha_evento"]
                es_hoy = ev["es_hoy"]
                try:
                    aut = fut.result()
                except Exception:
                    aut = {"ok": False}

                if not aut.get("ok"):
                    continue

                r_reg = reg.get(sym, {})
                mem = mem_60d_map.get(sym, {})
                snaps = r_reg.get("snapshots_entrada_roja") or []
                ob_antes = _seleccionar_ob_antes_previo(snaps, aut.get("ms_ignicion", 0), es_hoy)

                est_hint = str(ev.get("estado_radar_hint") or "").upper()
                estaba_en_radar = bool(
                    sym in puente
                    or sym in aud_ama
                    or sym in aud_roj
                    or r_reg.get("en_cazador")
                    or mem.get("apariciones_reg", 0) > 0
                )
                escalo_pre_exp = bool(
                    sym in aud_roj
                    or r_reg.get("via_rapida_verde")
                    or r_reg.get("seguimiento_obligatorio_aprobada")
                    or str(r_reg.get("color_actual") or "").upper() == "ROJO"
                    or est_hint == "CAPTURADA_EN_TOP"
                )

                if mem.get("fue_invalidada") and mem.get("ult_invalidada"):
                    estado_radar_previo = "INVALIDADA_EN_RADAR"
                elif est_hint == "APROBADA_EN_SEGUIMIENTO" or r_reg.get("seguimiento_obligatorio_aprobada"):
                    estado_radar_previo = "APROBADA_E1_EN_SEGUIMIENTO"
                elif estaba_en_radar:
                    estado_radar_previo = "CAPTURADA_EN_TOP"
                else:
                    estado_radar_previo = "FUERA_DE_RADAR"

                falso_pos_radar = (
                    "CAPTURADA_PERO_NO_ALERTADA"
                    if (estaba_en_radar and not escalo_pre_exp)
                    else ("ALERTADA_EN_PRE_EXP" if escalo_pre_exp else "NO_CAPTADA_E1")
                )

                if sym in aud_roj:
                    ruta = aud_roj[sym].get("Patron_Evolucion", "ROJA_DIRECTA")
                elif sym in aud_ama:
                    ruta = aud_ama[sym].get("Clasificacion_Historial", "AMARILLA")
                elif r_reg.get("via_rapida_verde"):
                    ruta = "VIA_RAPIDA_VERDE_E1"
                elif estado_radar_previo == "INVALIDADA_EN_RADAR":
                    ruta = "INVALIDADA_REBOTO_EN_PISO"
                elif estaba_en_radar:
                    ruta = "RADAR_VERDE_NO_ESCALO"
                else:
                    ruta = "EXPLOSION_SIN_ALERTA_E1"

                ret_calc = _a_float_seguro(aut.get("subida_desde_base_pct"), ev["ret_hint"])
                ret_final = round(ret_calc, 2)

                carril1_rows.append({
                    "fecha_evento": f_ev,
                    "es_hoy": es_hoy,
                    "base": base,
                    "estado_radar_previo": estado_radar_previo,
                    "falso_positivo_radar": falso_pos_radar,
                    "ruta": ruta,
                    "patron_detectado": aut.get("patron_entrada_detectado", "P6: IGNICION_VOLUMEN_5M"),
                    "hora_comp_art": aut.get("hora_inicio_compresion_art", "-"),
                    "horas_lat": aut.get("horas_lateralizando", 0.0),
                    "hora_ignicion_art": aut.get("hora_ignicion_art", "-"),
                    "p_base_ignicion": aut.get("precio_base_ignicion", ev["p_ref"]),
                    "hora_pico_art": aut.get("hora_pico_art", "-"),
                    "p_pico": aut.get("precio_pico_24h", ev["p_pico"]),
                    "ret_real": ret_final,
                    "horas_mantenida": aut.get("horas_mantenida_subida", 0.0),
                    "retencion_pico_pct": aut.get("retencion_desde_pico_pct", 0.0),
                    "tiempo_tp1_min": aut.get("tiempo_sobre_tp1_min", 0),
                    "calidad_vela": aut.get("calidad_vela_explosion", "SIN_DATO"),
                    "barrida_previa_pct": aut.get("barrida_previa_pct", 0.0),
                    "taker_buy_ratio_t0_pct": aut.get("taker_buy_ratio_t0_pct", 50.0),
                    "ventana_entrada_min": aut.get("ventana_entrada_ideal_min", 0),
                    "riesgo_fomo_pct": aut.get("riesgo_fomo_entry_pct", 0.0),
                    "var_btc_t0": aut.get("var_btc_1h_t0", 0.0),
                    "btc_estado_t0": aut.get("btc_estado_t0", "BTC_NEUTRO"),
                    "apariciones_60d": aut.get("apariciones_60d", 0),
                    "ganadoras_60d": aut.get("ganadoras_60d", 0),
                    "caida_techo_60d_pct": aut.get("caida_desde_techo_oct_nov_pct", 0.0),
                    "dias_en_piso": aut.get("dias_en_piso", 0),
                    "dias_entre_explosiones": aut.get("dias_entre_explosiones", -1),
                    "repitio_7d": aut.get("repitio_subida_7d", "NO"),
                    "bb_width_t1": aut.get("bb_width_1h_t1", 0.0),
                    "spread_15m_t1": aut.get("spread_ma_15m_t1", 0.0),
                    "rsi_1h_t1": aut.get("rsi_1h_t1", 50.0),
                    "ob_antes": ob_antes,
                    "v5m": aut.get("vol_5m_t0", 0.0),
                    "v15m": aut.get("vol_15m_t0", 0.0),
                    "v1h": aut.get("vol_1h_prev", 0.0),
                    "dd_post_t0": aut.get("max_drawdown_post_t0_pct", 0.0),
                    "alin_5m_prev": f"{aut.get('alineacion_5m_prev', 1)}/4",
                    "toco_sl": aut.get("toco_sl_antes", "NO"),
                    "est_1d": aut.get("estructura_1d", "Suelo / Base 1d"),
                })

        carril1_rows.sort(
            key=lambda x: (x["es_hoy"], x["fecha_evento"], x["ret_real"]),
            reverse=True,
        )

    med_lat_h = _mediana_lista([x["horas_lat"] for x in carril1_rows if x["horas_lat"] > 0], 3.0)
    med_bb_t1 = _mediana_lista([x["bb_width_t1"] for x in carril1_rows if x["bb_width_t1"] > 0], 6.5)
    med_v5m_t0 = _mediana_lista([x["v5m"] for x in carril1_rows if x["v5m"] > 0], 2.5)
    med_taker_t0 = _mediana_lista([x["taker_buy_ratio_t0_pct"] for x in carril1_rows if x["taker_buy_ratio_t0_pct"] > 0], 65.0)
    med_vent_min = _mediana_lista([x["ventana_entrada_min"] for x in carril1_rows if x["ventana_entrada_min"] > 0], 10.0)
    med_mant_h = _mediana_lista([x["horas_mantenida"] for x in carril1_rows if x["horas_mantenida"] > 0], 2.0)
    pct_sin_sl = round(
        (sum(1 for x in carril1_rows if x["toco_sl"] == "NO") / len(carril1_rows)) * 100.0, 1
    ) if carril1_rows else 0.0
    pct_rep_7d = round(
        (sum(1 for x in carril1_rows if x["repitio_7d"] == "SI") / len(carril1_rows)) * 100.0, 1
    ) if carril1_rows else 0.0
    hoy_aut_cnt = sum(1 for x in carril1_rows if x["es_hoy"])
    falsos_pos_cnt = sum(1 for x in carril1_rows if x["falso_positivo_radar"] == "CAPTURADA_PERO_NO_ALERTADA")

    try:
        wb = openpyxl.load_workbook(excel_path)
        _purgar_hojas_legadas(wb)

        if HOJA_CARRIL2_5M in wb.sheetnames:
            del wb[HOJA_CARRIL2_5M]
        ws17 = wb.create_sheet(title=HOJA_CARRIL2_5M)
        ws17["A1"] = f"CARRIL 2 (FUTURO): PRE-GATILLO 5M EN ROJAS COMPRIMIDAS ({ts_now} ART)"
        ws17["A2"] = "Detecta alineación temprana EMA7>25>99 + cruce MACD + volumen en 5m ANTES de que cierre la vela de 15m."

        headers_17 = [
            "Moneda", "Precio Actual", "Checks 15m", "OB Ratio", "BB Width 1h %",
            "Alineación 5m", "EMAs 5m (7/25/99)", "MACD 5m", "Vol Surge 5m",
            "Taker Buy 5m %", "RSI 5m", "Estado Pre-Gatillo 5m", "Stop Loss", "TP1 (+15.5%)"
        ]
        for c_i, h in enumerate(headers_17, start=1):
            ws17.cell(4, c_i, h)

        for idx_r, r2 in enumerate(carril2_rows, start=5):
            vals_17 = [
                r2["base"], r2["precio"], r2["checks_15m"], r2["ob_ratio"], r2["bb_1h"],
                r2["alin_txt"], r2["ema_lbl"], r2["macd_lbl"], r2["vol_5m"],
                r2["taker_5m"], r2["rsi_5m"], r2["estado_5m"], r2["sl"], r2["tp1"]
            ]
            for c_i, v in enumerate(vals_17, start=1):
                ws17.cell(idx_r, c_i, _valor_celda_seguro(v))

        if HOJA_CARRIL1_AUTOPSIA in wb.sheetnames:
            del wb[HOJA_CARRIL1_AUTOPSIA]
        ws18 = wb.create_sheet(title=HOJA_CARRIL1_AUTOPSIA)
        ws18["A1"] = f"CARRIL 1 (PASADO / AUTOPSIA FORENSE 30-60D): GANADORAS >= +8% ({ts_now} ART)"
        ws18["A2"] = (
            f"Hoy (00h ART): {hoy_aut_cnt} | Auditadas totales: {len(carril1_rows)} | "
            f"Capturadas no alertadas (E1->E2): {falsos_pos_cnt} | "
            f"Mediana Lateralización: {med_lat_h}h | BB 1h T-1: {med_bb_t1}% | Vol 5m T0: {med_v5m_t0}x | "
            f"Taker Buy T0: {med_taker_t0}% | Ventana Entrada Ideal: {med_vent_min:.0f}m | Sin tocar SL: {pct_sin_sl}%"
        )

        headers_18 = [
            "Fecha_Evento", "Moneda", "Estado_Radar_Previo", "Falso_Positivo_Radar", "Ruta_Previa_E1", "Patron_Entrada_Detectado",
            "Hora_Compresion_ART", "Horas_Lateralizando", "Hora_Ignicion_ART",
            "Precio_Base_Ignicion", "Hora_Pico_ART", "Precio_Pico", "Subida_Desde_Base_%",
            "Horas_Mantenida_Subida", "Retencion_Desde_Pico_%", "Tiempo_Sobre_TP1_Min",
            "Calidad_Vela_Explosion", "Barrida_Previa_%", "Taker_Buy_Ratio_T0_%",
            "Ventana_Entrada_Ideal_Min", "Riesgo_FOMO_Entry_Pct",
            "Var_BTC_1h_En_T0_%", "BTC_Estado_En_T0",
            "Apariciones_60d", "Ganadoras_60d", "Caida_Desde_Techo_60d_%",
            "Dias_En_Piso", "Dias_Entre_Explosiones", "Repitio_Subida_7d",
            "BB_Width_1h_T1_%", "Spread_MA_15m_T1_%", "RSI_1h_T1",
            "OB_Antes", "Vol_5m_T0", "Vol_15m_T0", "Vol_1h_Prev",
            "Max_Drawdown_Post_T0_%", "Alineacion_5m_Prev", "Toco_SL_Antes", "Estructura_1d"
        ]
        for c_i, h in enumerate(headers_18, start=1):
            ws18.cell(4, c_i, h)

        for idx_r, r1 in enumerate(carril1_rows, start=5):
            vals_18 = [
                r1["fecha_evento"], r1["base"], r1["estado_radar_previo"], r1["falso_positivo_radar"], r1["ruta"], r1["patron_detectado"],
                r1["hora_comp_art"], r1["horas_lat"], r1["hora_ignicion_art"],
                r1["p_base_ignicion"], r1["hora_pico_art"], r1["p_pico"], r1["ret_real"],
                r1["horas_mantenida"], r1["retencion_pico_pct"], r1["tiempo_tp1_min"],
                r1["calidad_vela"], r1["barrida_previa_pct"], r1["taker_buy_ratio_t0_pct"],
                r1["ventana_entrada_min"], r1["riesgo_fomo_pct"],
                r1["var_btc_t0"], r1["btc_estado_t0"],
                r1["apariciones_60d"], r1["ganadoras_60d"], r1["caida_techo_60d_pct"],
                r1["dias_en_piso"], r1["dias_entre_explosiones"], r1["repitio_7d"],
                r1["bb_width_t1"], r1["spread_15m_t1"], r1["rsi_1h_t1"],
                r1["ob_antes"], r1["v5m"], r1["v15m"], r1["v1h"],
                r1["dd_post_t0"], r1["alin_5m_prev"], r1["toco_sl"], r1["est_1d"]
            ]
            for c_i, v in enumerate(vals_18, start=1):
                ws18.cell(idx_r, c_i, _valor_celda_seguro(v))

        if HOJA_CALIBRACION_5M in wb.sheetnames:
            del wb[HOJA_CALIBRACION_5M]
        ws19 = wb.create_sheet(title=HOJA_CALIBRACION_5M)
        ws19["A1"] = f"CALIBRACIÓN Y RETROALIMENTACIÓN: AUTOPSIA FORENSE (18) -> PRE-GATILLO 5M (17) ({ts_now} ART)"
        ws19["A2"] = "Parámetros reales medidos sobre ganadoras >= +8% para calibrar caja de compresión, ventana de entrada limpia y gatillo 5m."

        ws19["A4"] = "PARÁMETRO CALIBRADO"
        ws19["B4"] = "VALOR ACTUAL"
        ws19["C4"] = "EVIDENCIA REAL AUTOPSIA (HOJA 18)"
        ws19["D4"] = "ACCIÓN EN CARRIL 2 (HOJA 17)"

        cal_rows = [
            ("1. Ganadoras del día (desde 00:00 ART)", hoy_aut_cnt, f"{len(carril1_rows)} eventos >= +8% reconstruidos", "Sincronizado con Hoja 1, 3 y 12"),
            ("2. Mediana horas lateralizando antes de T0", f"{med_lat_h} h", "Compresión previa antes del disparo 5m", "Priorizar cajas >= 2.0h en piso 1d"),
            ("3. Mediana BB Width 1h en T-1", f"{med_bb_t1}%", "Estrechamiento de bandas previo a ignición", "Alertar compresión extrema cuando BB 1h <= 6.5%"),
            ("4. Mediana Volumen 5m + Taker Buy en T0", f"{med_v5m_t0}x | {med_taker_t0}%", "Agresión compradora real (>65% ballena barriendo asks)", "Exigir Vol 5m >= 1.50x + Taker Buy > 65%"),
            ("5. Ventana de entrada ideal (< +5% desde T0)", f"{med_vent_min:.0f} min", "Tiempo disponible antes de que el precio se escape", "Si Vela 1 supera +5%, entrar con Limit retroceso"),
            ("6. Puente Cazador -> Pre-Explosión (Falsos Positivos)", f"{falsos_pos_cnt} sin escalar", "Monedas en VERDE E1 que explotaron sin pasar a E2", "Revisar puente E1->E2 para capturar rupturas tempranas"),
            ("7. Supervivencia SL -3.5% y repetición 7d", f"{pct_sin_sl}% sin SL | {pct_rep_7d}% rep 7d", f"Mediana retención sobre +8%: {med_mant_h}h", "Mantener SL -3.5% y vigilar re-entradas 7d"),
        ]
        for idx_c, (p_lbl, v_act, ev_txt, acc_txt) in enumerate(cal_rows, start=5):
            ws19.cell(idx_c, 1, p_lbl)
            ws19.cell(idx_c, 2, _valor_celda_seguro(v_act))
            ws19.cell(idx_c, 3, ev_txt)
            ws19.cell(idx_c, 4, acc_txt)

        _actualizar_hoja_diagnostico_integridad(wb, ts_now, ctx.get("integridad") or {})
        _guardar_workbook_atomico(wb, excel_path)

        ctx["resumen_doble_carril"] = {
            "carril2_total": len(carril2_rows),
            "carril2_ignicion": sum(1 for x in carril2_rows if x["alin_num"] >= 3),
            "carril2_todas": carril2_rows,
            "carril2_top": carril2_rows[:5],
            "carril1_total": len(carril1_rows),
            "carril1_hoy": hoy_aut_cnt,
            "carril1_top": carril1_rows[:5],
            "mediana_lateralizacion_h": med_lat_h,
            "mediana_bb_1h_t1": med_bb_t1,
            "mediana_vol_5m_t0": med_v5m_t0,
            "mediana_taker_buy_t0": med_taker_t0,
            "mediana_ventana_entrada_min": med_vent_min,
            "falsos_positivos_radar": falsos_pos_cnt,
            "pct_sin_sl": pct_sin_sl,
        }
        log.info(
            f"Doble Carril 5m completado | Carril 2 (Rojas 5m): {len(carril2_rows)} | "
            f"Carril 1 (Autopsia Hoy/Hist): {hoy_aut_cnt}/{len(carril1_rows)} | Mediana BB1h T-1: {med_bb_t1}%."
        )
    except Exception as e:
        log.warning(f"No se pudo escribir Doble Carril 5m en '{excel_path}': {e}")


# ==============================================================================
# 8. ORQUESTADOR PRINCIPAL (EJECUCIÓN EN VIVO DESACOPLADA + REPORTE INFORMATIVO)
# ==============================================================================
def _a_float(val, defecto: float = 0.0) -> float:
    try:
        if val is None or isinstance(val, bool):
            return float(defecto)
        f = float(str(val).strip().replace(",", "."))
        return f if math.isfinite(f) else float(defecto)
    except Exception:
        return float(defecto)


PRE_EXPLOSION_TICK_SEC = max(2.0, _a_float(os.getenv("PRE_EXPLOSION_TICK_SEC"), 15.0))
PRE_EXPLOSION_REPORT_SEC = max(10.0, _a_float(os.getenv("PRE_EXPLOSION_REPORT_SEC"), 900.0))
PRE_EXPLOSION_EXCEL_EVERY_TICKS = max(1, int(_a_float(os.getenv("PRE_EXPLOSION_EXCEL_EVERY_TICKS"), 4.0)))
PRE_EXPLOSION_AUTOPSIA_EVERY_TICKS = max(1, int(_a_float(os.getenv("PRE_EXPLOSION_AUTOPSIA_EVERY_TICKS"), 4.0)))

_PRE_LOCK = threading.Lock()
_PRE_ULTIMO_ESTADO = {"ctx": None, "candidatos": []}


def _evaluar_carril2_5m_rapido(ctx: dict, candidatos: list) -> dict:
    """Evalúa en vivo el Carril 2 (5m) en rojas comprimidas sin reescribir el Excel completo."""
    session = ctx.get("session")
    if not session:
        return ctx.get("resumen_doble_carril") or {}

    carril2_rows = _evaluar_rojas_comprimidas_carril2(session, candidatos)

    prev = dict(ctx.get("resumen_doble_carril") or {})
    prev.update({
        "carril2_total": len(carril2_rows),
        "carril2_ignicion": sum(1 for x in carril2_rows if x["alin_num"] >= 3),
        "carril2_todas": carril2_rows,
        "carril2_top": carril2_rows[:5],
    })
    ctx["resumen_doble_carril"] = prev
    return prev


def ejecutar_ciclo_pre_explosion_vivo(
    actualizar_excel: bool = True,
    ejecutar_autopsia_pesada: bool = True,
    ctx_base: dict = None,
) -> tuple:
    with _PRE_LOCK:
        dt_inicio = ahora_art()
        ctx = dict(ctx_base) if isinstance(ctx_base, dict) else {}
        ctx["dt_art"] = dt_inicio
        ctx["ts_now"] = dt_inicio.strftime("%Y-%m-%d %H:%M:%S")
        ctx["fecha_hoy"] = dt_inicio.strftime("%Y-%m-%d")

        ctx = paso_1_hidratar_registro(ctx)
        ctx = paso_2_obtener_mercado(ctx)

        candidatos = _evaluar_candidatos_tecnicos(ctx)
        log.info(f"[VIVO] Candidatos técnicos evaluados: {len(candidatos)} (Top: {[c['base'] for c in candidatos[:5]]}).")

        if ejecutar_autopsia_pesada:
            if actualizar_excel:
                _actualizar_excel_sincronizado(ctx, candidatos)
            ejecutar_doble_carril_5m_y_autopsia(ctx, candidatos)
        else:
            if actualizar_excel:
                _actualizar_excel_sincronizado(ctx, candidatos)
            _evaluar_carril2_5m_rapido(ctx, candidatos)

        _guardar_reporte_json(ctx, candidatos)

        _PRE_ULTIMO_ESTADO["ctx"] = ctx
        _PRE_ULTIMO_ESTADO["candidatos"] = candidatos
        return ctx, candidatos


def generar_reporte_informativo_pre_explosion(enviar_telegram: bool = True) -> dict:
    with _PRE_LOCK:
        ctx = _PRE_ULTIMO_ESTADO.get("ctx")
        candidatos = list(_PRE_ULTIMO_ESTADO.get("candidatos") or [])

    if not isinstance(ctx, dict):
        ctx = _cargar_json_seguro(REPORTE_IA_PRE_FILE, {})
    if not candidatos and isinstance(ctx, dict):
        candidatos = list(ctx.get("top_candidatos") or [])

    if not isinstance(ctx, dict) or not ctx:
        return {"rol": "REPORTE_SOLO_LECTURA", "disponible": False}

    if enviar_telegram:
        enviar_reporte_telegram(ctx, candidatos)

    return {
        "rol": "REPORTE_SOLO_LECTURA",
        "disponible": True,
        "version": VERSION_TAG,
        "timestamp_art": ctx.get("ts_now", ""),
        "candidatos_count": len(candidatos),
        "pregatillos_activos_count": len(ctx.get("pregatillos_activos") or []),
        "rojas_comprimidas_count": len(ctx.get("monedas_comprimidas_en_rojo") or []),
        "doble_carril_5m": ctx.get("resumen_doble_carril") or {},
    }


def iniciar_pre_explosion_en_vivo(
    tick_sec: float = PRE_EXPLOSION_TICK_SEC,
    report_sec: float = PRE_EXPLOSION_REPORT_SEC,
    duracion_sec: float = 0.0,
    enviar_telegram_reporte: bool = False,
) -> None:
    stop_event = threading.Event()
    ciclo_idx = 0

    def _bucle_vivo():
        nonlocal ciclo_idx
        while not stop_event.is_set():
            t0 = time.monotonic()
            ciclo_idx += 1
            toca_excel = (ciclo_idx == 1) or (ciclo_idx % PRE_EXPLOSION_EXCEL_EVERY_TICKS == 0)
            toca_autopsia = (ciclo_idx == 1) or (ciclo_idx % PRE_EXPLOSION_AUTOPSIA_EVERY_TICKS == 0)
            try:
                ejecutar_ciclo_pre_explosion_vivo(
                    actualizar_excel=toca_excel,
                    ejecutar_autopsia_pesada=toca_autopsia,
                )
            except Exception as exc:
                log.warning(f"Error no fatal en bucle vivo Pre-Explosión: {exc}")
            restante = max(0.5, tick_sec - (time.monotonic() - t0))
            stop_event.wait(restante)

    def _bucle_reporte():
        while not stop_event.is_set():
            stop_event.wait(max(5.0, report_sec))
            if stop_event.is_set():
                break
            try:
                generar_reporte_informativo_pre_explosion(enviar_telegram=enviar_telegram_reporte)
            except Exception as exc:
                log.warning(f"Error no fatal en reporte informativo Pre-Explosión: {exc}")

    h_vivo = threading.Thread(target=_bucle_vivo, name="PreExplosionVivoLoop", daemon=True)
    h_rep = threading.Thread(target=_bucle_reporte, name="PreExplosionReporteInfoLoop", daemon=True)
    h_vivo.start()
    h_rep.start()
    log.info(f"Pre-Explosión en vivo iniciado (tick={tick_sec}s | reporte_info={report_sec}s).")
    try:
        if duracion_sec > 0:
            time.sleep(duracion_sec)
        else:
            while not stop_event.is_set():
                time.sleep(1.0)
    finally:
        stop_event.set()
        h_vivo.join(timeout=5.0)
        h_rep.join(timeout=5.0)


def ejecutar_etapa2_pre_explosion() -> dict:
    dt_inicio = ahora_art()
    log.info(f"=== INICIANDO BOT PRE-EXPLOSIÓN {VERSION_TAG} ({dt_inicio.strftime('%Y-%m-%d %H:%M:%S')} ART) ===")

    notificar = (os.getenv("NOTIFICAR_TELEGRAM") or "1").strip() in {"1", "true", "TRUE", "yes"}
    modo_continuo = (os.getenv("PRE_EXPLOSION_CONTINUO") or "0").strip() in {"1", "true", "TRUE", "yes"}
    duracion_seg = _a_float(os.getenv("PRE_EXPLOSION_RUN_SECONDS"), 0.0)

    ctx, _ = ejecutar_ciclo_pre_explosion_vivo(actualizar_excel=True, ejecutar_autopsia_pesada=True)
    generar_reporte_informativo_pre_explosion(enviar_telegram=notificar)

    if modo_continuo:
        iniciar_pre_explosion_en_vivo(
            tick_sec=PRE_EXPLOSION_TICK_SEC,
            report_sec=PRE_EXPLOSION_REPORT_SEC,
            duracion_sec=duracion_seg,
            enviar_telegram_reporte=notificar,
        )

    dt_fin = ahora_art()
    dur_s = round((dt_fin - dt_inicio).total_seconds(), 1)
    log.info(f"=== FIN BOT PRE-EXPLOSIÓN {VERSION_TAG} (Duración: {dur_s}s) ===")
    return ctx


if __name__ == "__main__":
    ejecutar_etapa2_pre_explosion()
