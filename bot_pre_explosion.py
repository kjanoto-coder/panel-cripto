#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
bot_pre_explosion.py
Pipeline en cadena de Pre-Explosión (Etapa 2):
1. Hidrata el registro de verdes desde historial_ganadoras.json e inyecciones de historial_perlas.json.
2. Consulta Binance Spot y Futuros para detectar ganadoras 24h y monedas en maduración.
3. Evalúa evolución real de las señales verdes (subida acumulada, drawdown y confirmación ganadora >= +8%).
4. Cruza con monedas perdedoras y métricas técnicas (1D / 4H / 1H / 15m + Order Book).
5. Genera el dictamen IA de Pre-Explosión, actualiza el Excel semanal y envía alertas/reportes a Telegram.
"""

import os
import re
import sys
import json
import time
import html
import shutil
import logging
import subprocess
from datetime import datetime, date, timezone, timedelta

# ==============================================================================
# AUTO-INSTALACIÓN SEGURA DE DEPENDENCIAS
# ==============================================================================
for mod, pkg in [
    ("requests", "requests"),
    ("matplotlib", "matplotlib"),
    ("openpyxl", "openpyxl"),
    ("google.genai", "google-genai"),
]:
    try:
        __import__(mod)
    except ImportError:
        try:
            subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])
        except Exception:
            pass

import requests
import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

try:
    from google import genai
except Exception:
    genai = None

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
log = logging.getLogger("bot_pre_explosion")

# ==============================================================================
# 1. CONFIGURACIÓN GLOBAL Y VARIABLES DE ENTORNO
# ==============================================================================
TZ_ART = timezone(timedelta(hours=-3))
TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
TELEGRAM_TOPIC_ID = (
    os.getenv("TOPIC_ID_PRE_EXPLOSION")
    or os.getenv("TELEGRAM_MESSAGE_THREAD_ID")
    or os.getenv("TOPIC_ID_CENTRAL")
    or "1"
).strip()
GEMINI_API_KEY = (os.getenv("GEMINI_API_KEY") or "").strip()
BASE_URL_NETLIFY = "https://gregarious-frangollo-0346c5.netlify.app"

HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
HISTORIAL_PERLAS_FILE = "historial_perlas.json"
REPORTE_IA_PRE_FILE = "reporte_ia_pre_explosion.json"
EXCEL_PRE_FILE = "AUDITORIA_PRE_EXPLOSION.xlsx"

MODELOS_GEMINI = ["gemini-2.5-flash", "gemini-2.5-flash-lite", "gemini-1.5-flash"]

UMBRAL_GANADORA_PCT = 8.0
UMBRAL_STOP_INVALIDACION_PCT = -7.0
VENTANA_MADURACION_DIAS = 20

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "BUSD", "AEUR", "EURI",
    "USD1", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "PAXG", "XAUT", "U", "USDG",
    "USDS", "PYUSD", "GUSD", "SUSD", "FRAX", "CREAM", "EPX", "FOR", "VGX", "WNXM",
    "BOND", "LOOM", "OAX", "MULTI", "KP3R", "AKRO", "BLZ", "WRX", "SNXXB", "MSTRB",
    "GBP", "TRY", "BRL", "ARS",
}

_CACHE_TECNICO = {}


# ==============================================================================
# 2. UTILIDADES DE FECHA Y FORMATO
# ==============================================================================
def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def _extraer_dt_art(ctx_o_dt) -> datetime:
    """Garantiza obtener un datetime válido tanto si recibe el dict ctx como un datetime directo."""
    if isinstance(ctx_o_dt, dict):
        dt = ctx_o_dt.get("dt_art")
        return dt if isinstance(dt, datetime) else ahora_art()
    if isinstance(ctx_o_dt, datetime):
        return ctx_o_dt
    return ahora_art()


def _parsear_fecha(val) -> date:
    if isinstance(val, datetime):
        return val.date()
    if isinstance(val, date):
        return val
    if isinstance(val, str):
        s = val.strip()
        for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y/%m/%d", "%d-%m-%Y"):
            try:
                return datetime.strptime(s[:10], fmt).date()
            except ValueError:
                continue
    return ahora_art().date()


def formatear_precio(p) -> str:
    if p is None or p <= 0:
        return "$0.00"
    if p >= 100:
        return f"${p:,.2f}"
    if p >= 1.0:
        return f"${p:.4f}"
    if p >= 0.01:
        return f"${p:.5f}"
    if p >= 0.0001:
        return f"${p:.6f}"
    return f"${p:.8f}"


# ==============================================================================
# 3. CONEXIÓN A BINANCE Y ANÁLISIS TÉCNICO
# ==============================================================================
def crear_sesion_binance() -> requests.Session:
    s = requests.Session()
    s.headers.update({
        "User-Agent": "Mozilla/5.0",
        "Accept": "application/json",
        "Cache-Control": "no-cache",
    })
    return s


def obtener_datos_binance(session: requests.Session):
    _CACHE_TECNICO.clear()
    spot_activos, tickers_spot, vol_futuros = set(), [], {}

    for url in [
        "https://api.binance.com/api/v3/exchangeInfo",
        "https://data-api.binance.vision/api/v3/exchangeInfo",
    ]:
        try:
            res = session.get(url, timeout=12)
            if res.status_code == 200:
                spot_activos = {
                    s["symbol"]
                    for s in res.json().get("symbols", [])
                    if s.get("status") == "TRADING" and s.get("quoteAsset") == "USDT"
                }
                if spot_activos:
                    break
        except Exception:
            continue

    for url in [
        "https://api.binance.com/api/v3/ticker/24hr",
        "https://data-api.binance.vision/api/v3/ticker/24hr",
    ]:
        try:
            r = session.get(url, timeout=15)
            if r.status_code == 200 and isinstance(r.json(), list) and r.json():
                tickers_spot = r.json()
                break
        except Exception:
            continue

    try:
        rf = session.get("https://fapi.binance.com/fapi/v1/ticker/24hr", timeout=10)
        if rf.status_code == 200 and isinstance(rf.json(), list):
            for item in rf.json():
                sym = item.get("symbol", "")
                if sym.endswith("USDT"):
                    vol_futuros[sym] = float(item.get("quoteVolume", 0))
    except Exception:
        pass

    return spot_activos, tickers_spot, vol_futuros


def calcular_rsi(cierres: list, p: int = 14) -> float:
    if len(cierres) <= p:
        return 50.0
    deltas = [cierres[i] - cierres[i - 1] for i in range(1, len(cierres))]
    g = [d if d > 0 else 0.0 for d in deltas]
    per = [-d if d < 0 else 0.0 for d in deltas]
    ag, ap = sum(g[:p]) / p, sum(per[:p]) / p
    for i in range(p, len(g)):
        ag = (ag * (p - 1) + g[i]) / p
        ap = (ap * (p - 1) + per[i]) / p
    return 100.0 if ap == 0 else round(100.0 - (100.0 / (1.0 + (ag / ap))), 1)


def auditar_order_book(session: requests.Session, symbol: str) -> dict:
    for base_url in ["https://api.binance.com", "https://data-api.binance.vision"]:
        try:
            r = session.get(f"{base_url}/api/v3/depth", params={"symbol": symbol, "limit": 20}, timeout=5)
            if r.status_code == 200:
                d = r.json()
                bids, asks = d.get("bids", []), d.get("asks", [])
                if not bids or not asks:
                    continue
                b0, a0 = float(bids[0][0]), float(asks[0][0])
                spread = ((a0 - b0) / b0) * 100 if b0 > 0 else 99.0
                vb = sum(float(x[0]) * float(x[1]) for x in bids)
                va = sum(float(x[0]) * float(x[1]) for x in asks)
                ratio = round(vb / va, 2) if va > 0 else 1.0
                return {
                    "ok": True,
                    "spread_pct": round(spread, 3),
                    "ratio_ba": ratio,
                    "sano": (spread <= 0.50 and ratio >= 0.75),
                }
        except Exception:
            continue
    return {"ok": False, "spread_pct": 0.1, "ratio_ba": 1.0, "sano": True}


def analizar_tecnico_pre_explosion(session: requests.Session, symbol: str) -> dict:
    if symbol in _CACHE_TECNICO:
        return dict(_CACHE_TECNICO[symbol])

    for base_url in ["https://api.binance.com", "https://data-api.binance.vision"]:
        try:
            r1d = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "1d", "limit": 90}, timeout=7)
            r1h = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "1h", "limit": 25}, timeout=7)
            r15 = session.get(f"{base_url}/api/v3/klines", params={"symbol": symbol, "interval": "15m", "limit": 12}, timeout=7)
            if r1d.status_code == 200 and r1h.status_code == 200 and r15.status_code == 200:
                k1d, k1h, k15 = r1d.json(), r1h.json(), r15.json()
                if len(k1d) < 15 or len(k1h) < 15:
                    continue
                c1d = [float(x[4]) for x in k1d]
                l1d = [float(x[3]) for x in k1d]
                h1d = [float(x[2]) for x in k1d]
                p_act = c1d[-1]
                lo, hi = min(l1d), max(h1d)
                pos_rango = round(((p_act - lo) / (hi - lo)) * 100, 1) if (hi - lo) > 0 else 50.0
                caida_3d = round(((c1d[-1] - c1d[-4]) / c1d[-4]) * 100, 2) if len(c1d) >= 4 and c1d[-4] > 0 else 0.0

                c1h = [float(x[4]) for x in k1h]
                o1h, cl1h = float(k1h[-1][1]), c1h[-1]
                o15, cl15 = float(k15[-1][1]), float(k15[-1][4])
                var_1h = round(((cl1h - o1h) / o1h) * 100, 2) if o1h > 0 else 0.0
                var_15m = round(((cl15 - o15) / o15) * 100, 2) if o15 > 0 else 0.0
                rsi_1h = calcular_rsi(c1h, 14)

                v_rec = sum(float(x[7]) for x in k1h[-2:]) / 2.0
                v_prev = sum(float(x[7]) for x in k1h[-12:-2]) / 10.0 if len(k1h) >= 12 else v_rec
                vol_surge = round(v_rec / v_prev, 2) if v_prev > 0 else 1.0

                if caida_3d <= -12.0:
                    est_1d = "Caída Libre 1d"
                elif pos_rango <= 35:
                    est_1d = "Suelo / Base 1d"
                elif pos_rango <= 65:
                    est_1d = "Recuperación 1d"
                else:
                    est_1d = "Tramo Alto 1d"

                score = 35
                if vol_surge >= 1.6:
                    score += 22
                elif vol_surge >= 1.2:
                    score += 14
                if 45.0 <= rsi_1h <= 68.0:
                    score += 15
                if var_1h > 0 and var_15m >= 0:
                    score += 12
                if est_1d in ("Suelo / Base 1d", "Recuperación 1d"):
                    score += 10
                if est_1d == "Caída Libre 1d":
                    score -= 30

                out = {
                    "ok": True,
                    "score_tecnico": max(10, min(98, score)),
                    "var_1h": var_1h,
                    "var_15m": var_15m,
                    "rsi_1h": rsi_1h,
                    "vol_surge": vol_surge,
                    "pos_rango_1d": pos_rango,
                    "estructura_1d": est_1d,
                }
                _CACHE_TECNICO[symbol] = out
                return dict(out)
        except Exception:
            continue
    return {"ok": False, "score_tecnico": 0}


# ==============================================================================
# 4. PASOS DEL PIPELINE EN CADENA (TODOS RECIBEN Y DEVUELVEN ctx: dict)
# ==============================================================================
def paso_1_hidratar_registro(ctx: dict) -> dict:
    """Paso 1: Carga historial_ganadoras.json y sincroniza inyecciones desde historial_perlas.json."""
    dt_art = _extraer_dt_art(ctx)
    ctx["dt_art"] = dt_art
    fecha_hoy = dt_art.strftime("%Y-%m-%d")
    ts_now = dt_art.strftime("%Y-%m-%d %H:%M")

    log.info(f"[PASO 1/6] Hidratando registro Pre-Explosión ({fecha_hoy})...")
    data = {
        "ultima_actualizacion": ts_now,
        "dias": {},
        "ultimo_reporte_semanal": "",
        "registro_verdes": {},
    }

    if os.path.exists(HISTORIAL_GANADORAS_FILE):
        try:
            with open(HISTORIAL_GANADORAS_FILE, "r", encoding="utf-8") as f:
                loaded = json.load(f)
            if isinstance(loaded, dict):
                data.update(loaded)
                if not isinstance(data.get("dias"), dict):
                    data["dias"] = {}
                if not isinstance(data.get("registro_verdes"), dict):
                    data["registro_verdes"] = {}
        except Exception as e:
            log.warning(f"Error leyendo {HISTORIAL_GANADORAS_FILE}: {e}")

    # Sincronizar graduadas desde historial_perlas.json (Cazador Táctico)
    if os.path.exists(HISTORIAL_PERLAS_FILE):
        try:
            with open(HISTORIAL_PERLAS_FILE, "r", encoding="utf-8") as f:
                dp = json.load(f)
            grad = dp.get("graduadas_pre_explosion") if isinstance(dp, dict) else {}
            if isinstance(grad, dict):
                reg = data["registro_verdes"]
                for sym, info in grad.items():
                    if sym not in reg:
                        base = str(info.get("base") or sym.replace("USDT", "")).upper()
                        reg[sym] = {
                            "symbol": sym,
                            "ticker": base,
                            "fecha_verde": str(info.get("fecha_iso") or fecha_hoy)[:10],
                            "ts_verde": ts_now,
                            "precio_verde": float(info.get("precio_ref") or 0.0),
                            "es_oro": bool(info.get("estrellas", 0) >= 3),
                            "origen": str(info.get("origen") or "CAZADOR_TACTICO"),
                            "estado": "PENDIENTE",
                            "cumple_ley1": bool(info.get("cumple_ley1", True)),
                            "recurrencia_cazador": int(info.get("recurrencia_cazador", 1)),
                            "ventana_tiempo_est": str(info.get("ventana_tiempo_est") or "2-4 días"),
                            "dias_subida_est": float(info.get("dias_subida_est") or 3.0),
                            "score_ley6": float(info.get("score_ley6", 65.0)),
                            "conv_historica_pct": float(info.get("prob_conv_est", 65.5)),
                            "motivo_pase_etapa1": "Sincronizada desde Cazador Táctico",
                            "fecha_ganadora": "",
                            "precio_ganadora": 0.0,
                            "subida_real_pct": 0.0,
                            "subida_24h_dia_pct": 0.0,
                            "dias_demora": None,
                        }
        except Exception as e:
            log.warning(f"Error sincronizando {HISTORIAL_PERLAS_FILE}: {e}")

    data["ultima_actualizacion"] = ts_now
    ctx["data_ganadoras"] = data
    ctx["fecha_hoy"] = fecha_hoy
    ctx["ts_now"] = ts_now
    return ctx


def paso_2_obtener_mercado(ctx: dict) -> dict:
    """Paso 2: Descarga precios vivos de Binance Spot y volumen de Futuros."""
    log.info("[PASO 2/6] Consultando mercado en Binance...")
    session = crear_sesion_binance()
    activos, tickers, vol_fut = obtener_datos_binance(session)
    ctx["session"] = session
    ctx["activos"] = activos
    ctx["vol_fut"] = vol_fut

    mapa_mkt = {}
    web_spot = []
    for t in tickers:
        sym = t.get("symbol", "")
        if not sym.endswith("USDT") or sym not in activos:
            continue
        base = sym[:-4]
        if base in EXCL_BASE or any(x in base for x in ["UP", "DOWN", "BULL", "BEAR"]):
            continue
        try:
            lp = float(t["lastPrice"])
            pct = float(t["priceChangePercent"])
            vq = float(t["quoteVolume"])
            hp = float(t["highPrice"])
            lowp = float(t["lowPrice"])
            if lp <= 0:
                continue
            rango = hp - lowp
            pos_rango = ((lp - lowp) / rango) if rango > 0 else 0.5
            item = {
                "symbol": sym,
                "base": base,
                "precio_f": lp,
                "pct_24h": pct,
                "vol_spot": vq,
                "vol_total": vq + vol_fut.get(sym, 0.0),
                "high_f": hp,
                "low_f": lowp,
                "pos_rango_24h": pos_rango,
            }
            mapa_mkt[sym] = item
            if item["vol_total"] >= 200_000:
                web_spot.append(item)
        except Exception:
            continue

    ctx["mapa_mkt"] = mapa_mkt
    ctx["web_spot"] = web_spot
    ctx["mercado_ok"] = bool(mapa_mkt)
    return ctx


def paso_3_evaluar_verdes_y_perdedoras(ctx: dict) -> dict:
    """Paso 3: Evalúa evolución de señales verdes, detecta ganadoras y filtra perdedoras."""
    if not ctx.get("mercado_ok"):
        return ctx

    log.info("[PASO 3/6] Evaluando evolución de verdes, ganadoras y perdedoras...")
    data = ctx["data_ganadoras"]
    reg = data.setdefault("registro_verdes", {})
    mapa_mkt = ctx["mapa_mkt"]
    web_spot = ctx["web_spot"]
    fecha_hoy = ctx["fecha_hoy"]
    hoy_dt = _extraer_dt_art(ctx).date()

    # Clasificar perdedoras para cruce anti-trampa / rebote
    perdedoras = sorted([x for x in web_spot if x["pct_24h"] < 0], key=lambda k: k["pct_24h"])[:10]
    mapa_perdedoras = {}
    for p in perdedoras:
        if p["pct_24h"] <= -10.0 or p["pos_rango_24h"] <= 0.12:
            p["estado_perd"] = "CAÍDA LIBRE"
        elif p["pos_rango_24h"] <= 0.30:
            p["estado_perd"] = "ZONA DE PISO / REBOTE"
        else:
            p["estado_perd"] = "RETROCESO CONTENIDO"
        mapa_perdedoras[p["symbol"]] = p

    ganadoras_24h = sorted([x for x in web_spot if x["pct_24h"] >= UMBRAL_GANADORA_PCT], key=lambda k: k["pct_24h"], reverse=True)[:10]

    alertas_disparo = []
    activas_ranking = []

    for sym, info in list(reg.items()):
        mkt = mapa_mkt.get(sym)
        if not mkt:
            continue

        p_ini = float(info.get("precio_verde") or 0.0)
        p_act = float(mkt["precio_f"])
        if p_ini <= 0:
            info["precio_verde"] = p_act
            p_ini = p_act

        subida_acum = round(((p_act - p_ini) / p_ini) * 100, 2)
        f_verde = _parsear_fecha(info.get("fecha_verde", fecha_hoy))
        dias_trans = max(0, (hoy_dt - f_verde).days)
        estado_prev = str(info.get("estado") or "PENDIENTE").upper()
        perd_info = mapa_perdedoras.get(sym)

        info["precio_actual"] = p_act
        info["subida_real_pct"] = max(float(info.get("subida_real_pct") or 0.0), subida_acum)
        info["subida_24h_dia_pct"] = round(mkt["pct_24h"], 2)

        if subida_acum >= UMBRAL_GANADORA_PCT or mkt["pct_24h"] >= UMBRAL_GANADORA_PCT:
            if estado_prev != "GANADORA":
                info["estado"] = "GANADORA"
                info["fecha_ganadora"] = fecha_hoy
                info["precio_ganadora"] = p_act
                info["dias_demora"] = dias_trans
                alertas_disparo.append({
                    "ticker": info.get("ticker", sym[:-4]),
                    "symbol": sym,
                    "p_ini": p_ini,
                    "p_act": p_act,
                    "subida_acum": subida_acum,
                    "pct_24h": mkt["pct_24h"],
                    "dias": dias_trans,
                })
        elif subida_acum <= UMBRAL_STOP_INVALIDACION_PCT or (perd_info and perd_info["estado_perd"] == "CAÍDA LIBRE"):
            info["estado"] = "INVALIDADA"
        elif dias_trans > VENTANA_MADURACION_DIAS and estado_prev == "PENDIENTE":
            info["estado"] = "EXPIRADA"

        if info.get("estado") in ("PENDIENTE", "GANADORA"):
            tec = analizar_tecnico_pre_explosion(ctx["session"], sym)
            if tec.get("ok"):
                info["score_tecnico"] = tec["score_tecnico"]
                info["rsi_1h"] = tec["rsi_1h"]
                info["vol_surge"] = tec["vol_surge"]
                info["estructura_1d"] = tec["estructura_1d"]
            activas_ranking.append(info)

    # Registrar ganadoras del día en data["dias"][fecha_hoy]
    lista_dia = []
    for g in ganadoras_24h:
        sym = g["symbol"]
        en_verdes = sym in reg
        lista_dia.append({
            "symbol": sym,
            "ticker": g["base"],
            "precio": g["precio_f"],
            "subida_24h_pct": round(g["pct_24h"], 2),
            "detectada_previa": en_verdes,
            "es_oro": bool(reg.get(sym, {}).get("es_oro", False)),
        })
    data.setdefault("dias", {})[fecha_hoy] = lista_dia

    activas_ranking.sort(
        key=lambda x: (
            x.get("estado") == "GANADORA",
            bool(x.get("es_oro")),
            float(x.get("score_ley6", 0)),
            float(x.get("subida_real_pct", 0)),
        ),
        reverse=True,
    )

    ctx["perdedoras"] = perdedoras
    ctx["ganadoras_24h"] = ganadoras_24h
    ctx["activas_ranking"] = activas_ranking
    ctx["alertas_disparo"] = alertas_disparo
    return ctx


def paso_4_dictamen_ia(ctx: dict) -> dict:
    """Paso 4: Genera diagnóstico IA combinando Pre-Explosión, Cazador Táctico y Perdedoras."""
    if not ctx.get("mercado_ok"):
        return ctx

    log.info("[PASO 4/6] Generando dictamen IA de Pre-Explosión...")
    activas = ctx.get("activas_ranking", [])
    perdedoras = ctx.get("perdedoras", [])
    ganadoras_24h = ctx.get("ganadoras_24h", [])

    top_pre = activas[:6]
    rebotes_perd = [p["base"] for p in perdedoras if p.get("estado_perd") == "ZONA DE PISO / REBOTE"]
    caidas_libres = [p["base"] for p in perdedoras if p.get("estado_perd") == "CAÍDA LIBRE"]

    dictamen = (
        f"Pre-Explosión activo: {len(activas)} señales en seguimiento | "
        f"Top radar: {', '.join(x.get('ticker', '') for x in top_pre[:4]) or 'sin activas'} | "
        f"Perdedoras en piso/rebote: {', '.join(rebotes_perd[:4]) or 'ninguna'} | "
        f"Caídas libres bloqueadas: {', '.join(caidas_libres[:4]) or 'ninguna'}."
    )

    if GEMINI_API_KEY and genai is not None and top_pre:
        try:
            client = genai.Client(api_key=GEMINI_API_KEY)
            resumen = "
".join([
                f"- {x.get('ticker')}: estado={x.get('estado')}, var_desde_verde={x.get('subida_real_pct', 0):+.2f}%, "
                f"var_24h={x.get('subida_24h_dia_pct', 0):+.2f}%, rep={x.get('recurrencia_cazador', 1)}, "
                f"score_tec={x.get('score_tecnico', 50)}, est_1d={x.get('estructura_1d', 'N/D')}"
                for x in top_pre
            ])
            prompt = (
                "Analista cuantitativo Binance Spot (Pre-Explosión Etapa 2). Resume en máximo 2 líneas qué monedas "
                "tienen mejor tracción real sin perseguir velas agotadas:
" + resumen
            )
            for mod in MODELOS_GEMINI:
                try:
                    res = client.models.generate_content(model=mod, contents=prompt)
                    if res and res.text:
                        dictamen = res.text.strip().replace("
", " ")[:240]
                        break
                except Exception:
                    continue
        except Exception as e:
            log.warning(f"Fallback Gemini Pre-Explosión: {e}")

    reporte = {
        "actualizado_art": _extraer_dt_art(ctx).strftime("%Y-%m-%d %H:%M:%S ART"),
        "total_en_registro": len(ctx["data_ganadoras"].get("registro_verdes", {})),
        "total_activas": len(activas),
        "ganadoras_hoy": len(ganadoras_24h),
        "diagnostico_ia": dictamen,
        "top_pre_explosion": top_pre,
        "perdedoras_vigiladas": perdedoras[:7],
    }

    try:
        with open(HISTORIAL_GANADORAS_FILE, "w", encoding="utf-8") as f:
            json.dump(ctx["data_ganadoras"], f, ensure_ascii=False, indent=2)
        with open(REPORTE_IA_PRE_FILE, "w", encoding="utf-8") as f:
            json.dump(reporte, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning(f"Error guardando JSONs de Pre-Explosión: {e}")

    ctx["reporte_pre"] = reporte
    return ctx


def paso_5_actualizar_excel(ctx: dict) -> dict:
    """Paso 5: Genera/actualiza AUDITORIA_PRE_EXPLOSION.xlsx."""
    if not ctx.get("mercado_ok"):
        return ctx

    log.info("[PASO 5/6] Actualizando Excel de Pre-Explosión...")
    wb = openpyxl.Workbook()
    ws1 = wb.active
    ws1.title = "1_PRE_EXPLOSION_ACTIVO"
    ws2 = wb.create_sheet("2_PERDEDORAS_CRUCE")

    hdr_fill = PatternFill("solid", fgColor="1E293B")
    hdr_font = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    body_font = Font(name="Calibri", size=10, color="0F172A")
    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    headers_1 = [
        "Ticker", "Fecha Verde", "Estado", "Precio Verde ($)", "Precio Actual ($)",
        "Subida Desde Verde (%)", "Var 24h (%)", "Recurrencia", "Score Técnico",
        "Estructura 1D", "Ventana Est.", "Origen"
    ]
    for ci, h in enumerate(headers_1, 1):
        c = ws1.cell(1, ci, h)
        c.fill, c.font, c.border = hdr_fill, hdr_font, border
        c.alignment = Alignment(horizontal="center", vertical="center")

    for idx, it in enumerate(ctx.get("activas_ranking", [])[:150], 2):
        ws1.cell(idx, 1, it.get("ticker"))
        ws1.cell(idx, 2, it.get("fecha_verde"))
        ws1.cell(idx, 3, it.get("estado"))
        c_pi = ws1.cell(idx, 4, float(it.get("precio_verde") or 0.0))
        c_pa = ws1.cell(idx, 5, float(it.get("precio_actual") or 0.0))
        c_sub = ws1.cell(idx, 6, round(float(it.get("subida_real_pct") or 0.0) / 100.0, 4))
        c_24 = ws1.cell(idx, 7, round(float(it.get("subida_24h_dia_pct") or 0.0) / 100.0, 4))
        ws1.cell(idx, 8, int(it.get("recurrencia_cazador") or 1))
        ws1.cell(idx, 9, int(it.get("score_tecnico") or 50))
        ws1.cell(idx, 10, it.get("estructura_1d", "1d"))
        ws1.cell(idx, 11, it.get("ventana_tiempo_est", "2-4 días"))
        ws1.cell(idx, 12, it.get("origen", "PRE_EXPLOSION"))

        c_pi.number_format = "$#,##0.00000"
        c_pa.number_format = "$#,##0.00000"
        c_sub.number_format = "+0.00%;-0.00%;0.00%"
        c_24.number_format = "+0.00%;-0.00%;0.00%"
        for ci in range(1, 13):
            ws1.cell(idx, ci).font = body_font
            ws1.cell(idx, ci).border = border

    headers_2 = ["Ticker", "Precio Actual ($)", "Var 24h (%)", "Pos. Rango 24h (%)", "Clasificación", "Volumen Total ($)"]
    for ci, h in enumerate(headers_2, 1):
        c = ws2.cell(1, ci, h)
        c.fill, c.font, c.border = hdr_fill, hdr_font, border
        c.alignment = Alignment(horizontal="center", vertical="center")

    for idx, p in enumerate(ctx.get("perdedoras", []), 2):
        ws2.cell(idx, 1, p.get("base"))
        c_p = ws2.cell(idx, 2, float(p.get("precio_f") or 0.0))
        c_v = ws2.cell(idx, 3, round(float(p.get("pct_24h") or 0.0) / 100.0, 4))
        c_r = ws2.cell(idx, 4, round(float(p.get("pos_rango_24h") or 0.5), 4))
        ws2.cell(idx, 5, p.get("estado_perd", ""))
        c_vol = ws2.cell(idx, 6, float(p.get("vol_total") or 0.0))

        c_p.number_format = "$#,##0.00000"
        c_v.number_format = "+0.00%;-0.00%;0.00%"
        c_r.number_format = "0.0%"
        c_vol.number_format = "$#,##0"
        for ci in range(1, 7):
            ws2.cell(idx, ci).font = body_font
            ws2.cell(idx, ci).border = border

    for ws in wb.worksheets:
        for col in ws.columns:
            letter = get_column_letter(col[0].column)
            ws.column_dimensions[letter].width = 18

    wb.save(EXCEL_PRE_FILE)
    ctx["excel_pre_path"] = EXCEL_PRE_FILE
    return ctx


def _enviar_telegram(texto: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    tid = int(TELEGRAM_TOPIC_ID) if TELEGRAM_TOPIC_ID.isdigit() else None
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "text": texto[:4000],
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    if tid:
        payload["message_thread_id"] = tid
    try:
        r = requests.post(url, json=payload, timeout=15).json()
        if not r.get("ok") and "thread not found" in str(r.get("description", "")).lower():
            payload.pop("message_thread_id", None)
            requests.post(url, json=payload, timeout=15)
    except Exception as e:
        log.warning(f"Error enviando Telegram: {e}")


def paso_6_notificar_telegram(ctx: dict) -> dict:
    """Paso 6: Envía alertas de disparo Pre-Explosión y resumen IA a Telegram."""
    if not ctx.get("mercado_ok"):
        log.error("Sin datos de mercado de Binance; se omite notificación.")
        return ctx

    log.info("[PASO 6/6] Enviando notificación de Pre-Explosión a Telegram...")
    dt_art = _extraer_dt_art(ctx)
    reporte = ctx.get("reporte_pre", {})

    for al in ctx.get("alertas_disparo", []):
        _enviar_telegram(
            f"⚡ <b>DISPARO PRE-EXPLOSIÓN (ETAPA 2) • {html.escape(al['ticker'])}</b>
"
            f"💰 Base Verde: <code>{formatear_precio(al['p_ini'])}</code> ➔ Actual: <code>{formatear_precio(al['p_act'])}</code>
"
            f"📈 Acumulado: <b>{al['subida_acum']:+.2f}%</b> | 24h: <b>{al['pct_24h']:+.2f}%</b> ({al['dias']}d)"
        )
        time.sleep(0.8)

    top_items = reporte.get("top_pre_explosion", [])[:5]
    lineas_top = ""
    for it in top_items:
        tk = it.get("ticker", "")
        u_tr = f"https://www.binance.com/es/trade/{tk}_USDT"
        lineas_top += (
            f"• <b>{tk}</b> [{it.get('estado')}] | <code>{formatear_precio(it.get('precio_actual'))}</code> "
            f"(<b>{it.get('subida_real_pct', 0):+.2f}%</b>) • <a href="{u_tr}">Tradear</a>
"
        )

    msg = (
        f"⚡ <b>RADAR PRE-EXPLOSIÓN IA (ETAPA 2)</b>
"
        f"📅 <code>{dt_art.strftime('%Y-%m-%d %H:%M ART')}</code>
"
        f"<i>{html.escape(reporte.get('diagnostico_ia', ''))}</i>

"
        f"{lineas_top or '• Sin señales activas en este ciclo.'}"
    )
    _enviar_telegram(msg)
    return ctx


# ==============================================================================
# 5. ORQUESTADOR EN CADENA
# ==============================================================================
def ejecutar_cadena(pipeline: list, dt_art: datetime) -> dict:
    estado = {"dt_art": dt_art, "mercado_ok": True}
    for paso in pipeline:
        estado = paso(estado)
        if not estado.get("mercado_ok", True):
            break
    return estado


def main():
    dt_art = ahora_art()
    log.info(f"Iniciando cadena bot_pre_explosion ({dt_art.strftime('%Y-%m-%d %H:%M:%S')} ART)...")
    pipeline = [
        paso_1_hidratar_registro,
        paso_2_obtener_mercado,
        paso_3_evaluar_verdes_y_perdedoras,
        paso_4_dictamen_ia,
        paso_5_actualizar_excel,
        paso_6_notificar_telegram,
    ]
    ejecutar_cadena(pipeline, dt_art)
    log.info("Cadena bot_pre_explosion finalizada correctamente.")


if __name__ == "__main__":
    main()
