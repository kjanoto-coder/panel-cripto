#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
GESTOR OPERATIVO + AUDITORÍA SEMANAL CON MEMORIA ACUMULATIVA Y ENGRANAJE HISTÓRICO
- Mantiene: catalogación Top 10 por carril (1..5 PRIORIDAD/VERDE, 6..10 SEGUIMIENTO),
  filtros Spot válidos, TP1/TP2/Runner/Stop con fees 0.20%, lectura en vivo Binance.
- Se sincroniza con 'reporte_auditoria_pre_explosion.json' e 'historial_auditoria_pre_explosion.json'.
- Conserva todo el historial en 'historial_aprendizaje_traders.json' y 'AUDITORIA_SEMANAL_PRUEBA.xlsx'.
- Entrega en 3 bloques (Bloque 1/3 Carriles, Bloque 2/3 Traders + gráfico, Bloque 3/3 Excel).
"""

import os
import json
import html
import requests
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone, timedelta

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

TZ_ART = timezone(timedelta(hours=-3))
TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
TELEGRAM_TOPIC_ID = (os.getenv("TOPIC_ID_SEMANAL") or "18574").strip()

TELEGRAM_API_BASE = "https://" + "api.telegram.org/bot"
BINANCE_API_BASES = [
    "https://" + "api.binance.com",
    "https://" + "data-api.binance.vision"
]

HISTORIAL_PERLAS_FILE = "historial_perlas.json"
HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
DATOS_PRE_EXPLOSION_FILE = "datos_pre_explosion_ia.json"
REPORTE_IA_TACTICO_FILE = "reporte_ia_tactico.json"
REPORTE_IA_PRE_EXPLOSION_FILE = "reporte_ia_pre_explosion.json"
REPORTE_IA_GANADORAS_FILE = "reporte_ia_ganadoras.json"
REPORTE_AUDITORIA_PRE_FILE = "reporte_auditoria_pre_explosion.json"
HISTORIAL_AUDITORIA_PRE_FILE = "historial_auditoria_pre_explosion.json"

PLAN_2_TRADERS_FILE = "plan_2_traders.json"
HISTORIAL_APRENDIZAJE_FILE = "historial_aprendizaje_traders.json"
EXCEL_AUDITORIA_SEMANAL_FILE = "AUDITORIA_SEMANAL_PRUEBA.xlsx"
GRAFICO_SEMANAL_FILE = "resumen_cuota_semanal.png"

TRADERS_OPERATIVOS = ["TRADER_VERDE", "TRADER_ROJO"]
CAPITAL_BASE_USD = 3500.0
META_SEMANAL_USD = 600.0
COMISION_SPOT_PCT = 0.20

TOP_CATALOGACION = 10
TOP_PRIORIDAD_CORTE = 5
SCORE_MINIMO_JEFE = 75.0

STOP_TRADER_VERDE_PCT = -4.20
STOP_TRADER_ROJO_PCT = -3.00
TP1_PCT = 6.5
TP2_PCT = 15.0
RUNNER_OBJETIVO_PCT = 20.0
MIN_LIQUIDEZ_ASK_USD = 2000.0
MAX_SPREAD_PCT = 0.35

TOKENS_EXCLUIDOS = {
    "USDC", "FDUSD", "TUSD", "BUSD", "USDP", "DAI",
    "EUR", "AEUR", "EURI", "PAXG", "XAUT", "WBTC", "WBETH"
}
SUFIJOS_APALANCADOS = ("UP", "DOWN", "BULL", "BEAR")


def ahora_art():
    return datetime.now(TZ_ART)


def id_semana_actual(dt=None):
    dt = dt or ahora_art()
    iso_y, iso_w, _ = dt.isocalendar()
    return f"{iso_y}-W{iso_w:02d}"


def safe_float(val, default=0.0):
    if val is None or isinstance(val, bool):
        return float(default)
    try:
        out = float(val)
        return out if out == out else float(default)
    except Exception:
        return float(default)


def safe_int(val, default=0):
    if val is None or isinstance(val, bool):
        return int(default)
    try:
        return int(float(val))
    except Exception:
        return int(default)


def normalizar_symbol(raw):
    s = str(raw or "").upper().strip().replace("/", "").replace("-", "").replace("_", "")
    if not s:
        return ""
    if not s.endswith("USDT"):
        s = f"{s}USDT"
    return s


def es_spot_valida(sym: str) -> bool:
    s = normalizar_symbol(sym)
    if not s.endswith("USDT"):
        return False
    base = s[:-4]
    if not base or base in TOKENS_EXCLUIDOS or base.endswith(SUFIJOS_APALANCADOS):
        return False
    return True


def formatear_precio(p: float) -> str:
    v = safe_float(p, 0.0)
    if v <= 0:
        return "$0.00"
    if v >= 100:
        return f"${v:,.2f}"
    if v >= 1.0:
        return f"${v:.4f}"
    if v >= 0.01:
        return f"${v:.5f}"
    if v >= 0.0001:
        return f"${v:.6f}"
    return f"${v:.8f}"


def cargar_json(ruta: str) -> dict:
    if not os.path.exists(ruta):
        return {}
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def guardar_json(ruta: str, data: dict):
    with open(ruta, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def crear_sesion_binance() -> requests.Session:
    s = requests.Session()
    adapter = requests.adapters.HTTPAdapter(pool_connections=24, pool_maxsize=24, max_retries=1)
    s.mount("https://", adapter)
    s.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json"})
    return s


def binance_get(session: requests.Session, endpoint: str, params=None, timeout=7):
    params = params or {}
    for base in BINANCE_API_BASES:
        try:
            r = session.get(f"{base}/api/v3/{endpoint}", params=params, timeout=timeout)
            if r.status_code == 200:
                return r.json()
        except Exception:
            continue
    return None


def obtener_mercado_binance(session: requests.Session) -> dict:
    raw = binance_get(session, "ticker/24hr", timeout=12)
    if not isinstance(raw, list):
        return {}
    out = {}
    for row in raw:
        sym = str(row.get("symbol", "")).upper().strip()
        if not es_spot_valida(sym):
            continue
        try:
            out[sym] = {
                "symbol": sym,
                "base": sym[:-4],
                "precio": float(row["lastPrice"]),
                "cambio_24h": float(row["priceChangePercent"]),
                "vol_24h": float(row["quoteVolume"]),
                "bid": float(row.get("bidPrice") or row["lastPrice"]),
                "ask": float(row.get("askPrice") or row["lastPrice"])
            }
        except Exception:
            continue
    return out


# ==============================================================================
# 1. CARGA DE ETAPAS + AUDITORÍA HISTÓRICA + MEMORIA DE APRENDIZAJE
# ==============================================================================

def _extraer_mapa_ia(ruta_json: str) -> dict:
    data = cargar_json(ruta_json)
    out = {}
    for k, v in data.items():
        sym = normalizar_symbol(k)
        if sym.endswith("USDT") and isinstance(v, dict) and es_spot_valida(sym):
            out[sym] = v
        elif isinstance(v, list):
            for item in v:
                if isinstance(item, dict):
                    s = normalizar_symbol(item.get("symbol") or item.get("par") or item.get("moneda") or "")
                    if es_spot_valida(s):
                        out[s] = item
    return out


def recolectar_etapas_sistema() -> dict:
    perlas = cargar_json(HISTORIAL_PERLAS_FILE)
    ganadoras = cargar_json(HISTORIAL_GANADORAS_FILE)
    pre_extra = cargar_json(DATOS_PRE_EXPLOSION_FILE)
    rep_aud = cargar_json(REPORTE_AUDITORIA_PRE_FILE)
    hist_aud = cargar_json(HISTORIAL_AUDITORIA_PRE_FILE)

    e1_posta = {
        normalizar_symbol(k): v
        for k, v in (perlas.get("posta") or {}).items()
        if es_spot_valida(k) and isinstance(v, dict)
    }

    e2_pre = {}
    for k, v in (perlas.get("graduadas_pre_explosion") or {}).items():
        if es_spot_valida(k) and isinstance(v, dict):
            e2_pre[normalizar_symbol(k)] = v
    for k, v in pre_extra.items():
        if es_spot_valida(k) and isinstance(v, dict):
            e2_pre.setdefault(normalizar_symbol(k), v)

    e3_gan = {
        normalizar_symbol(k): v
        for k, v in (ganadoras.get("registro_verdes") or {}).items()
        if es_spot_valida(k) and isinstance(v, dict)
    }

    aud_por_moneda = {}
    if isinstance(hist_aud.get("por_moneda"), dict):
        for k, v in hist_aud["por_moneda"].items():
            s = normalizar_symbol(k)
            if es_spot_valida(s) and isinstance(v, dict):
                aud_por_moneda[s] = v

    if isinstance(rep_aud.get("por_fase"), dict):
        for fase_data in rep_aud["por_fase"].values():
            if not isinstance(fase_data, dict):
                continue
            for it in fase_data.get("top_items") or []:
                if isinstance(it, dict):
                    s = normalizar_symbol(it.get("symbol") or it.get("ticker") or "")
                    if es_spot_valida(s):
                        aud_por_moneda.setdefault(s, it)

    return {
        "e1_posta": e1_posta,
        "e2_pre": e2_pre,
        "e3_gan": e3_gan,
        "ia_e1": _extraer_mapa_ia(REPORTE_IA_TACTICO_FILE),
        "ia_e2": _extraer_mapa_ia(REPORTE_IA_PRE_EXPLOSION_FILE),
        "ia_e3": _extraer_mapa_ia(REPORTE_IA_GANADORAS_FILE),
        "aud_pre_monedas": aud_por_moneda,
        "aud_pre_resumen": rep_aud.get("por_fase") if isinstance(rep_aud.get("por_fase"), dict) else {},
    }


def cargar_memoria_aprendizaje() -> dict:
    mem = cargar_json(HISTORIAL_APRENDIZAJE_FILE)
    if not isinstance(mem, dict):
        mem = {}
    mem.setdefault("operaciones_historicas", [])
    mem.setdefault("cierres_historicos", [])
    mem.setdefault("auditorias_historicas", [])
    return mem


def registrar_en_memoria(mem: dict, pos: dict, semana_id: str, es_cierre: bool = False):
    op_id = f"{pos.get('trader')}|{pos.get('symbol')}|{pos.get('fecha_entrada')}"
    existente = next((x for x in mem["operaciones_historicas"] if x.get("op_id") == op_id), None)
    registro = {
        "op_id": op_id,
        "semana": semana_id,
        "trader": pos.get("trader"),
        "fecha_entrada": pos.get("fecha_entrada"),
        "moneda": pos.get("base"),
        "patron_origen": pos.get("carril"),
        "dictamen": pos.get("motivo_entrada", ""),
        "capital_usd": safe_float(pos.get("capital_usd")),
        "precio_entrada": safe_float(pos.get("precio_entrada")),
        "precio_objetivo": safe_float(pos.get("precio_objetivo")),
        "precio_actual": safe_float(pos.get("precio_actual")),
        "max_precio": safe_float(pos.get("max_precio")),
        "max_drawdown_pct": safe_float(pos.get("max_drawdown_pct")),
        "rend_neto_pct": safe_float(pos.get("rend_neto_pct")),
        "pnl_neto_usd": safe_float(pos.get("pnl_neto_usd")),
        "fecha_cierre": pos.get("fecha_cierre", ""),
        "estado": pos.get("estado", "ABIERTA")
    }
    if existente:
        existente.update(registro)
    else:
        mem["operaciones_historicas"].append(registro)

    if es_cierre and pos.get("fecha_cierre"):
        cierre_id = f"{op_id}|{pos.get('fecha_cierre')}"
        if not any(x.get("cierre_id") == cierre_id for x in mem["cierres_historicos"]):
            p_cer = safe_float(pos.get("precio_actual"))
            p_max = safe_float(pos.get("max_cierre", pos.get("max_precio")), p_cer)
            p_min = safe_float(pos.get("min_cierre"), p_cer)
            var_m = round(((p_max - p_cer) / p_cer) * 100.0, 2) if p_cer > 0 else 0.0
            mem["cierres_historicos"].append({
                "cierre_id": cierre_id,
                "semana": semana_id,
                "trader": pos.get("trader"),
                "moneda": pos.get("base"),
                "fecha_cierre": pos.get("fecha_cierre"),
                "pnl_cierre_usd": safe_float(pos.get("pnl_neto_usd")),
                "precio_cierre": p_cer,
                "max_registrado": p_max,
                "min_registrado": p_min,
                "var_max_pct": var_m,
                "dictamen_autopsia": "⚠️ POSIBLE SALIDA TEMPRANA" if var_m >= 5.0 else "✅ CIERRE CONTENIDO"
            })


# ==============================================================================
# 2. ASISTENTE (CON CONTEXTO DE AUDITORÍA HISTÓRICA) + JEFE -> TOP 10
# ==============================================================================

def asistente_evaluar_candidata(session: requests.Session, sym: str, mkt: dict, etapas: dict) -> dict | None:
    post = etapas["e1_posta"].get(sym, {})
    pre = etapas["e2_pre"].get(sym, {})
    gan = etapas["e3_gan"].get(sym, {})
    ia1 = etapas["ia_e1"].get(sym, {})
    ia2 = etapas["ia_e2"].get(sym, {})
    ia3 = etapas["ia_e3"].get(sym, {})
    aud_m = etapas.get("aud_pre_monedas", {}).get(sym, {})

    en_e1 = bool(post) or bool(ia1)
    en_e2 = bool(pre) or bool(ia2)
    en_e3 = bool(gan) or bool(ia3)

    if not (en_e1 or en_e2):
        return None

    precio = safe_float(mkt.get("precio"))
    vol_24h = safe_float(mkt.get("vol_24h"))
    if precio <= 0 or vol_24h < 2_500_000:
        return None

    p_ref = safe_float(pre.get("precio_ref") or post.get("precio_ref") or precio, precio)
    var_radar_pct = round(((precio - p_ref) / p_ref) * 100.0, 2) if p_ref > 0 else 0.0

    semaforo = str(
        ia2.get("semaforo") or pre.get("semaforo") or ia1.get("semaforo") or post.get("semaforo") or "VERDE"
    ).upper().strip()
    estado_txt = str(
        ia2.get("estado") or pre.get("estado") or pre.get("diagnostico_ia") or post.get("estado") or ""
    ).upper()

    aud_invalidada = bool(aud_m.get("invalidada"))
    aud_ganadora = bool(aud_m.get("ganadora_8"))

    if ("FALSO" in estado_txt) or (var_radar_pct < -4.2 and not en_e3 and "ROJO" not in semaforo):
        return None

    blindaje = safe_int(
        ia2.get("blindaje_pct") or pre.get("blindaje_pct") or post.get("blindaje_etapa1")
        or pre.get("probabilidad_pct") or (85 if en_e3 else 74),
        74
    )
    dias_est = safe_int(ia2.get("dias_estimados") or pre.get("dias_estimados") or 5, 5)

    k1h = binance_get(session, "klines", {"symbol": sym, "interval": "1h", "limit": 20}, timeout=6)
    depth = binance_get(session, "depth", {"symbol": sym, "limit": 20}, timeout=5)
    trades = binance_get(session, "aggTrades", {"symbol": sym, "limit": 250}, timeout=5)

    if not isinstance(k1h, list) or len(k1h) < 10 or not isinstance(depth, dict):
        return None
    bids = depth.get("bids") or []
    asks = depth.get("asks") or []
    if not bids or not asks:
        return None

    b0, a0 = float(bids[0][0]), float(asks[0][0])
    spread_pct = round(((a0 - b0) / b0) * 100.0, 3) if b0 > 0 else 99.0
    liq_ask_015 = sum(float(x[0]) * float(x[1]) for x in asks if float(x[0]) <= a0 * 1.0015)
    if spread_pct > MAX_SPREAD_PCT or liq_ask_015 < MIN_LIQUIDEZ_ASK_USD:
        return None

    vols = [float(x[7]) for x in k1h]
    minimos = [float(x[3]) for x in k1h]
    maximos = [float(x[2]) for x in k1h]
    vol_ratio_1h = round((sum(vols[-2:]) / 2.0) / max(sum(vols[-10:-2]) / 8.0, 1e-9), 2)

    taker_buy_pct = 50.0
    if isinstance(trades, list) and len(trades) >= 30:
        buys = sum(float(t["p"]) * float(t["q"]) for t in trades if not t["m"])
        sells = sum(float(t["p"]) * float(t["q"]) for t in trades if t["m"])
        taker_buy_pct = round((buys / max(buys + sells, 1e-9)) * 100.0, 1)

    if "ROJO" in semaforo or "COMPRIM" in estado_txt or "EXPLOS" in estado_txt:
        trader_carril = "TRADER_ROJO"
        gatillo_ok = (vol_ratio_1h >= 1.35) and (taker_buy_pct >= 53.0) and not aud_invalidada
        base_motivo = f"ROJO comprimido | Vol1h {vol_ratio_1h:.2f}x | Cinta {taker_buy_pct:.1f}%"
    else:
        trader_carril = "TRADER_VERDE"
        gatillo_ok = (var_radar_pct >= -3.5) and (blindaje >= 72) and not aud_invalidada
        base_motivo = f"VERDE maduración (~{dias_est}d) | Radar {var_radar_pct:+.1f}% | Blindaje {blindaje}%"

    ajuste_aud = 4.0 if (aud_ganadora and not aud_invalidada) else (-8.0 if aud_invalidada else 0.0)
    nota_aud = " | Aud:+8%OK" if (aud_ganadora and not aud_invalidada) else (" | Aud:Inv" if aud_invalidada else "")

    score = round(
        blindaje
        + (10.0 if (en_e1 and en_e2) else 0.0)
        + (7.0 if en_e3 else 0.0)
        + min(vol_ratio_1h * 3.5, 10.0)
        + (5.0 if gatillo_ok else 0.0)
        + ajuste_aud,
        1
    )

    return {
        "symbol": sym,
        "base": sym[:-4],
        "trader": trader_carril,
        "precio": precio,
        "cambio_24h": safe_float(mkt.get("cambio_24h")),
        "score": score,
        "blindaje": blindaje,
        "dias_estimados": dias_est,
        "gatillo_ok": gatillo_ok,
        "en_e1": en_e1,
        "en_e2": en_e2,
        "en_e3": en_e3,
        "var_radar_pct": var_radar_pct,
        "soporte": round(min(minimos[-10:]), 8),
        "objetivo_base": round(max(maximos[-15:]) * 1.05, 8),
        "vol_ratio_1h": vol_ratio_1h,
        "taker_buy_pct": taker_buy_pct,
        "spread_pct": spread_pct,
        "respaldo_ganadoras": en_e3,
        "motivo": f"{base_motivo}{nota_aud}"
    }


def jefe_armar_top10_y_asignar_traders(plan: dict, mem: dict, candidatas_verde: list, candidatas_rojo: list) -> dict:
    def _etiquetar_top10(lista: list, es_verde: bool) -> list:
        top10 = lista[:TOP_CATALOGACION]
        out = []
        for idx, item in enumerate(top10, start=1):
            en_top5 = idx <= TOP_PRIORIDAD_CORTE
            if en_top5 and item["score"] >= SCORE_MINIMO_JEFE and (item["gatillo_ok"] or es_verde):
                etiqueta = "🟢 VERDE" if (es_verde and not item["gatillo_ok"]) else "✅ PRIORIDAD"
                aprobada = True
            else:
                etiqueta = "👁️ SEGUIMIENTO"
                aprobada = False

            item["rank"] = idx
            item["etiqueta"] = etiqueta
            item["aprobada_jefe"] = aprobada
            out.append(item)
        return out

    top10_verde = _etiquetar_top10(candidatas_verde, es_verde=True)
    top10_rojo = _etiquetar_top10(candidatas_rojo, es_verde=False)

    posiciones = plan.get("posiciones", [])
    traders_ocupados = {p["trader"] for p in posiciones if p.get("estado") == "ABIERTA"}
    simbolos_activos = {p["symbol"] for p in posiciones if p.get("estado") == "ABIERTA"}

    cap_por_trader = round(safe_float(plan.get("capital_total_usd", CAPITAL_BASE_USD)) / 2.0, 2)
    nuevas_entradas = []

    if "TRADER_VERDE" not in traders_ocupados:
        elegida_v = next(
            (c for c in top10_verde if c["aprobada_jefe"] and c["symbol"] not in simbolos_activos),
            None
        )
        if elegida_v:
            p_ent = elegida_v["precio"]
            pos_v = {
                "trader": "TRADER_VERDE",
                "carril": "VERDE",
                "symbol": elegida_v["symbol"],
                "base": elegida_v["base"],
                "capital_usd": cap_por_trader,
                "precio_entrada": p_ent,
                "precio_objetivo": round(p_ent * (1.0 + RUNNER_OBJETIVO_PCT / 100.0), 8),
                "precio_actual": p_ent,
                "max_precio": p_ent,
                "min_cierre": p_ent,
                "max_drawdown_pct": 0.0,
                "rend_neto_pct": round(-COMISION_SPOT_PCT, 2),
                "pnl_neto_usd": round(-cap_por_trader * (COMISION_SPOT_PCT / 100.0), 2),
                "stop_pct": STOP_TRADER_VERDE_PCT,
                "tp1_alcanzado": False,
                "tp2_alcanzado": False,
                "fecha_entrada": ahora_art().strftime("%Y-%m-%d %H:%M ART"),
                "dias_objetivo": elegida_v["dias_estimados"],
                "motivo_entrada": elegida_v["motivo"],
                "estado": "ABIERTA"
            }
            posiciones.append(pos_v)
            simbolos_activos.add(elegida_v["symbol"])
            nuevas_entradas.append(pos_v)
            registrar_en_memoria(mem, pos_v, plan["semana_id"], es_cierre=False)

    if "TRADER_ROJO" not in traders_ocupados:
        elegida_r = next(
            (c for c in top10_rojo if c["aprobada_jefe"] and c["symbol"] not in simbolos_activos),
            None
        )
        if elegida_r:
            p_ent = elegida_r["precio"]
            pos_r = {
                "trader": "TRADER_ROJO",
                "carril": "ROJO",
                "symbol": elegida_r["symbol"],
                "base": elegida_r["base"],
                "capital_usd": cap_por_trader,
                "precio_entrada": p_ent,
                "precio_objetivo": round(p_ent * (1.0 + RUNNER_OBJETIVO_PCT / 100.0), 8),
                "precio_actual": p_ent,
                "max_precio": p_ent,
                "min_cierre": p_ent,
                "max_drawdown_pct": 0.0,
                "rend_neto_pct": round(-COMISION_SPOT_PCT, 2),
                "pnl_neto_usd": round(-cap_por_trader * (COMISION_SPOT_PCT / 100.0), 2),
                "stop_pct": STOP_TRADER_ROJO_PCT,
                "tp1_alcanzado": False,
                "tp2_alcanzado": False,
                "fecha_entrada": ahora_art().strftime("%Y-%m-%d %H:%M ART"),
                "dias_objetivo": 1,
                "motivo_entrada": elegida_r["motivo"],
                "estado": "ABIERTA"
            }
            posiciones.append(pos_r)
            simbolos_activos.add(elegida_r["symbol"])
            nuevas_entradas.append(pos_r)
            registrar_en_memoria(mem, pos_r, plan["semana_id"], es_cierre=False)

    plan["posiciones"] = posiciones
    return {
        "top10_verde": top10_verde,
        "top10_rojo": top10_rojo,
        "nuevas_entradas": nuevas_entradas
    }


# ==============================================================================
# 3. GESTIÓN DE TRADERS EN VIVO + HISTORIAL AUDITORÍA 24H
# ==============================================================================

def gestionar_posiciones_2_traders(plan: dict, mem: dict, mapa_mkt: dict) -> list:
    eventos = []
    abiertas = []
    for p in plan.get("posiciones", []):
        if p.get("estado") != "ABIERTA":
            continue
        sym = p["symbol"]
        mkt = mapa_mkt.get(sym)
        if not mkt:
            abiertas.append(p)
            continue

        p_act = safe_float(mkt["precio"], p["precio_entrada"])
        p_ent = safe_float(p["precio_entrada"], p_act)
        p_max = max(safe_float(p.get("max_precio"), p_act), p_act)
        p_min = min(safe_float(p.get("min_cierre"), p_act), p_act)
        p["precio_actual"] = p_act
        p["max_precio"] = p_max
        p["min_cierre"] = p_min
        p.setdefault("precio_objetivo", round(p_ent * (1.0 + RUNNER_OBJETIVO_PCT / 100.0), 8))

        rend_bruto_pct = ((p_act - p_ent) / p_ent) * 100.0 if p_ent > 0 else 0.0
        rend_neto_pct = round(rend_bruto_pct - COMISION_SPOT_PCT, 2)
        pnl_neto_usd = round(safe_float(p["capital_usd"]) * (rend_neto_pct / 100.0), 2)
        p["rend_neto_pct"] = rend_neto_pct
        p["pnl_neto_usd"] = pnl_neto_usd
        p["max_drawdown_pct"] = round(min(safe_float(p.get("max_drawdown_pct"), 0.0), rend_neto_pct), 2)

        if rend_bruto_pct >= TP1_PCT and not p.get("tp1_alcanzado"):
            p["tp1_alcanzado"] = True
            p["stop_pct"] = 0.50
            eventos.append(f"{p['trader']} ({p['base']}): TP1 +{TP1_PCT:.1f}% alcanzado -> Stop movido a +0.50%.")

        if rend_bruto_pct >= TP2_PCT and not p.get("tp2_alcanzado"):
            p["tp2_alcanzado"] = True
            p["stop_pct"] = 8.00
            eventos.append(f"{p['trader']} ({p['base']}): TP2 +{TP2_PCT:.1f}% alcanzado -> Runner rumbo a +{RUNNER_OBJETIVO_PCT:.0f}%.")

        stop_actual = safe_float(
            p.get("stop_pct"),
            STOP_TRADER_VERDE_PCT if p["trader"] == "TRADER_VERDE" else STOP_TRADER_ROJO_PCT
        )
        if rend_bruto_pct <= stop_actual:
            p["estado"] = "CERRADA"
            p["fecha_cierre"] = ahora_art().strftime("%Y-%m-%d %H:%M ART")
            p["max_cierre"] = p_max
            plan.setdefault("cierres", []).append(p)
            registrar_en_memoria(mem, p, plan["semana_id"], es_cierre=True)
            eventos.append(f"{p['trader']} ({p['base']}): Cerrada en stop ({rend_neto_pct:+.2f}% | ${pnl_neto_usd:+.2f}).")
        else:
            abiertas.append(p)
            registrar_en_memoria(mem, p, plan["semana_id"], es_cierre=False)

    plan["posiciones"] = abiertas
    return eventos


def registrar_auditoria_24h(plan: dict, mem: dict, top10_verde: list, top10_rojo: list, eventos: list):
    abiertas = [p for p in plan.get("posiciones", []) if p.get("estado") == "ABIERTA"]
    pnl_cerrado = round(sum(safe_float(c.get("pnl_neto_usd")) for c in plan.get("cierres", [])), 2)
    pnl_flotante = round(sum(safe_float(p.get("pnl_neto_usd")) for p in abiertas), 2)
    pnl_total = round(pnl_cerrado + pnl_flotante, 2)
    avance_pct = round((pnl_total / META_SEMANAL_USD) * 100.0, 1) if META_SEMANAL_USD > 0 else 0.0
    factibilidad = max(5, min(99, int(round(75 + (avance_pct * 0.45) + len(abiertas) * 5))))

    if pnl_total >= META_SEMANAL_USD:
        semaforo = "🏆 META CUMPLIDA"
    elif pnl_total >= 0:
        semaforo = "🟢 EN CAMINO A META"
    else:
        semaforo = "🟡 AJUSTANDO RUTA"

    activos_txt = ", ".join([f"{p['trader']}({p['base']} {p.get('rend_neto_pct', 0.0):+.1f}%)" for p in abiertas]) or "Sin posiciones abiertas"
    diagnostico = (
        f"Carriles VERDE ({len(top10_verde)}) y ROJO ({len(top10_rojo)}) | "
        f"Activos: {activos_txt} | Neto: ${pnl_total:+.2f} ({avance_pct:+.1f}% cuota)"
    )
    autocritica = " | ".join(eventos[:3]) if eventos else "Sin alertas ni cierres en el ciclo actual."
    veredicto = "Meta semanal alcanzada." if pnl_total >= META_SEMANAL_USD else "En seguimiento activo..."

    registro_aud = {
        "fecha": ahora_art().strftime("%Y-%m-%d %H:%M ART"),
        "semana": plan["semana_id"],
        "semaforo": semaforo,
        "factibilidad": factibilidad,
        "diagnostico": diagnostico,
        "autocritica": autocritica,
        "veredicto": veredicto
    }

    log = plan.setdefault("auditoria_24h", [])
    log.insert(0, registro_aud)
    plan["auditoria_24h"] = log[:300]

    hist_aud = mem.setdefault("auditorias_historicas", [])
    if not any(x.get("fecha") == registro_aud["fecha"] and x.get("semana") == registro_aud["semana"] for x in hist_aud):
        hist_aud.insert(0, registro_aud)
    mem["auditorias_historicas"] = hist_aud[:1000]


# ==============================================================================
# 4. GENERACIÓN DE EXCEL (7 PESTAÑAS) PRESERVANDO HISTORIAL DE APRENDIZAJE
# ==============================================================================

def _cargar_filas_excel_previas(ruta_excel: str) -> dict:
    previas = {"cartera": [], "auditoria": [], "autopsia": []}
    if not ruta_excel or not os.path.exists(ruta_excel):
        return previas
    try:
        wb_old = openpyxl.load_workbook(ruta_excel, data_only=True)
        if "1_CARTERA_3_TRADERS" in wb_old.sheetnames:
            ws = wb_old["1_CARTERA_3_TRADERS"]
            for r in range(2, ws.max_row + 1):
                vals = [ws.cell(r, c).value for c in range(1, 20)]
                if any(v is not None for v in vals):
                    previas["cartera"].append(vals)
        if "3_AUDITORIA_IA_24H" in wb_old.sheetnames:
            ws = wb_old["3_AUDITORIA_IA_24H"]
            for r in range(2, ws.max_row + 1):
                vals = [ws.cell(r, c).value for c in range(1, 8)]
                if any(v is not None for v in vals):
                    previas["auditoria"].append(vals)
        if "5_AUTOPSIA_POST_CIERRE" in wb_old.sheetnames:
            ws = wb_old["5_AUTOPSIA_POST_CIERRE"]
            for r in range(2, ws.max_row + 1):
                vals = [ws.cell(r, c).value for c in range(1, 11)]
                if any(v is not None for v in vals):
                    previas["autopsia"].append(vals)
    except Exception:
        pass
    return previas


def generar_excel_auditoria_semanal(plan: dict, mem: dict, mapa_mkt: dict, etapas: dict, top10_verde: list, top10_rojo: list) -> str:
    previas = _cargar_filas_excel_previas(EXCEL_AUDITORIA_SEMANAL_FILE)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    fill_hdr = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    fill_ok = PatternFill(start_color="DCFCE7", end_color="DCFCE7", fill_type="solid")
    fill_warn = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    fill_stop = PatternFill(start_color="FEE2E2", end_color="FEE2E2", fill_type="solid")
    borde = Border(
        left=Side(style="thin", color="CBD5E1"),
        right=Side(style="thin", color="CBD5E1"),
        top=Side(style="thin", color="CBD5E1"),
        bottom=Side(style="thin", color="CBD5E1")
    )

    def _estilar_encabezado(ws, headers, row_idx=1):
        ws.row_dimensions[row_idx].height = 24
        for col_i, h in enumerate(headers, start=1):
            c = ws.cell(row_idx, col_i, h)
            c.font = Font(name="Arial", size=9.5, bold=True, color="FFFFFF")
            c.fill = fill_hdr
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = borde

    # 0_MATRIZ_CENTRAL_IA
    ws0 = wb.create_sheet("0_MATRIZ_CENTRAL_IA")
    h0 = [
        "Moneda", "Precio Vivo ($)", "Var 24h (%)", "Confluencia Motores",
        "Motor 1: Ganadoras 24h", "Motor 2: Cazador Táctico (E1)",
        "Motor 3: Pre-Explosión (E2)", "Mesa / Carril",
        "Estado en Cartera / Trader", "Dictamen Combinado IA"
    ]
    _estilar_encabezado(ws0, h0)

    abiertas_map = {p["symbol"]: p for p in plan.get("posiciones", []) if p.get("estado") == "ABIERTA"}
    verde_map = {x["symbol"]: x for x in top10_verde}
    rojo_map = {x["symbol"]: x for x in top10_rojo}

    todos_syms = sorted(
        set(etapas["e1_posta"].keys())
        | set(etapas["e2_pre"].keys())
        | set(etapas["e3_gan"].keys())
        | set(verde_map.keys())
        | set(rojo_map.keys())
    )
    r0 = 2
    for sym in todos_syms:
        if sym not in mapa_mkt or not es_spot_valida(sym):
            continue
        mkt = mapa_mkt[sym]
        m1 = "✅ ACTIVA" if sym in etapas["e3_gan"] else "—"
        m2 = "✅ E1" if sym in etapas["e1_posta"] else "—"
        m3 = "⚡ E2" if sym in etapas["e2_pre"] else "—"
        cnt = sum(1 for x in (m1, m2, m3) if x != "—")
        carril = "CARRIL VERDE" if sym in verde_map else ("CARRIL ROJO" if sym in rojo_map else "RADAR")
        estado_tr = f"ABIERTA ({abiertas_map[sym]['trader']})" if sym in abiertas_map else "OBSERVACIÓN"
        dictamen = (verde_map.get(sym) or rojo_map.get(sym) or {}).get("motivo", "Monitoreo Spot")

        vals = [
            mkt["base"], mkt["precio"], round(mkt["cambio_24h"], 2), f"{cnt}/3 Motores",
            m1, m2, m3, carril, estado_tr, dictamen
        ]
        for ci, v in enumerate(vals, start=1):
            cell = ws0.cell(r0, ci, v)
            cell.border = borde
            cell.font = Font(name="Arial", size=9, bold=(sym in abiertas_map))
            if sym in abiertas_map:
                cell.fill = fill_ok
        r0 += 1

    # 1_CARTERA_3_TRADERS
    ws1 = wb.create_sheet("1_CARTERA_3_TRADERS")
    h1 = [
        "Semana", "Trader Asignado", "Fecha Entrada", "Moneda", "Patrón Origen",
        "Dictamen Asistente", "Capital ($)", "Precio Entrada", "Precio Objetivo",
        "Subida Esperada (%)", "Precio Actual", "Máximo Alcanzado", "Max Drawdown (%)",
        "Rend. Neto (%)", "PnL Neto ($)", "Lectura Fibonacci 4H",
        "Operativa Trader Dedicado", "Veredicto Jefe Supervisor", "Estado"
    ]
    _estilar_encabezado(ws1, h1)

    filas_cartera_map = {}
    for row_prev in previas["cartera"]:
        clave = f"{row_prev[1]}|{row_prev[3]}|{row_prev[2]}"
        filas_cartera_map[clave] = row_prev

    fuente_ops = mem.get("operaciones_historicas") or [
        {
            "semana": plan["semana_id"],
            "trader": p.get("trader"),
            "fecha_entrada": p.get("fecha_entrada"),
            "moneda": p.get("base"),
            "patron_origen": p.get("carril"),
            "dictamen": p.get("motivo_entrada", ""),
            "capital_usd": safe_float(p.get("capital_usd")),
            "precio_entrada": safe_float(p.get("precio_entrada")),
            "precio_objetivo": safe_float(p.get("precio_objetivo")),
            "precio_actual": safe_float(p.get("precio_actual")),
            "max_precio": safe_float(p.get("max_precio")),
            "max_drawdown_pct": safe_float(p.get("max_drawdown_pct")),
            "rend_neto_pct": safe_float(p.get("rend_neto_pct")),
            "pnl_neto_usd": safe_float(p.get("pnl_neto_usd")),
            "estado": p.get("estado", "ABIERTA")
        }
        for p in list(plan.get("posiciones", [])) + list(plan.get("cierres", []))
    ]

    for op in fuente_ops:
        p_ent = safe_float(op.get("precio_entrada"))
        p_obj = safe_float(op.get("precio_objetivo"), p_ent * 1.20)
        sub_esp = round(((p_obj - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else RUNNER_OBJETIVO_PCT
        row_vals = [
            op.get("semana", plan["semana_id"]),
            op.get("trader"),
            op.get("fecha_entrada"),
            op.get("moneda"),
            op.get("patron_origen"),
            op.get("dictamen", ""),
            safe_float(op.get("capital_usd")),
            p_ent,
            p_obj,
            sub_esp,
            safe_float(op.get("precio_actual")),
            safe_float(op.get("max_precio")),
            safe_float(op.get("max_drawdown_pct")),
            safe_float(op.get("rend_neto_pct")),
            safe_float(op.get("pnl_neto_usd")),
            "Soporte / Fib 0.618 activo",
            f"Stop {STOP_TRADER_VERDE_PCT if op.get('trader') == 'TRADER_VERDE' else STOP_TRADER_ROJO_PCT}% | TP1 +{TP1_PCT}% / TP2 +{TP2_PCT}%",
            "APROBADA JEFE",
            op.get("estado", "ABIERTA")
        ]
        clave = f"{row_vals[1]}|{row_vals[3]}|{row_vals[2]}"
        filas_cartera_map[clave] = row_vals

    for r1, row_vals in enumerate(filas_cartera_map.values(), start=2):
        estado_op = str(row_vals[-1] or "")
        pnl_op = safe_float(row_vals[14])
        for ci, v in enumerate(row_vals, start=1):
            cell = ws1.cell(r1, ci, v)
            cell.border = borde
            cell.font = Font(name="Arial", size=9, bold=(estado_op == "ABIERTA"))
            if estado_op == "ABIERTA":
                cell.fill = fill_ok
            elif pnl_op < 0:
                cell.fill = fill_stop

    # 2_MESA_6_ASISTENTES
    ws2 = wb.create_sheet("2_MESA_6_ASISTENTES")
    h2 = [
        "Ranking", "Carril", "Moneda", "Etiqueta", "Score", "Blindaje (%)",
        "Vol 1h", "Cinta Taker (%)", "Spread (%)", "Gatillo OK",
        "Precio Actual", "Decisión Final", "Detalle Técnico Completo"
    ]
    _estilar_encabezado(ws2, h2)
    r2 = 2
    for carril_lbl, lista_c in [("VERDE", top10_verde), ("ROJO", top10_rojo)]:
        for item in lista_c:
            vals = [
                item["rank"], carril_lbl, item["base"], item["etiqueta"],
                item["score"], item["blindaje"], item["vol_ratio_1h"],
                item["taker_buy_pct"], item["spread_pct"], "SÍ" if item["gatillo_ok"] else "NO",
                item["precio"], "APROBADA" if item["aprobada_jefe"] else "SEGUIMIENTO",
                item["motivo"]
            ]
            for ci, v in enumerate(vals, start=1):
                cell = ws2.cell(r2, ci, v)
                cell.border = borde
                cell.font = Font(name="Arial", size=9, bold=item["aprobada_jefe"])
                if item["aprobada_jefe"]:
                    cell.fill = fill_ok
            r2 += 1

    # 3_AUDITORIA_IA_24H
    ws3 = wb.create_sheet("3_AUDITORIA_IA_24H")
    h3 = [
        "Fecha Auditoría", "Semana", "Semáforo Meta", "Factibilidad (%)",
        "Diagnóstico Mesa + Traders", "Autocrítica Embudo Ciclo", "Veredicto Final Semana"
    ]
    _estilar_encabezado(ws3, h3)

    aud_map = {}
    for a in mem.get("auditorias_historicas", []):
        clave_a = f"{a.get('fecha')}|{a.get('semana')}"
        aud_map[clave_a] = [
            a.get("fecha"), a.get("semana"), a.get("semaforo"),
            a.get("factibilidad"), a.get("diagnostico"), a.get("autocritica"), a.get("veredicto")
        ]
    for row_p in previas["auditoria"]:
        clave_a = f"{row_p[0]}|{row_p[1]}"
        aud_map.setdefault(clave_a, row_p)

    for idx_a, vals in enumerate(sorted(aud_map.values(), key=lambda x: str(x[0]), reverse=True)[:400], start=2):
        for ci, v in enumerate(vals, start=1):
            cell = ws3.cell(idx_a, ci, v)
            cell.border = borde
            cell.font = Font(name="Arial", size=9)

    # 4_RESUMEN_CUOTA
    ws4 = wb.create_sheet("4_RESUMEN_CUOTA")
    h4 = [
        "Semana", "Capital Base ($)", "Meta Semanal ($)",
        "Ganancia Cerrada Neta ($)", "Ganancia Flotante Neta ($)",
        "Neto Total ($)", "Cumplimiento (%)", "Estado Semana"
    ]
    _estilar_encabezado(ws4, h4)
    abiertas = [p for p in plan.get("posiciones", []) if p.get("estado") == "ABIERTA"]
    pnl_cer = round(sum(safe_float(c.get("pnl_neto_usd")) for c in plan.get("cierres", [])), 2)
    pnl_flo = round(sum(safe_float(p.get("pnl_neto_usd")) for p in abiertas), 2)
    pnl_tot = round(pnl_cer + pnl_flo, 2)
    cumpl = round((pnl_tot / META_SEMANAL_USD) * 100.0, 1) if META_SEMANAL_USD > 0 else 0.0
    vals4 = [
        plan["semana_id"], CAPITAL_BASE_USD, META_SEMANAL_USD,
        pnl_cer, pnl_flo, pnl_tot, cumpl, "ACTIVA"
    ]
    for ci, v in enumerate(vals4, start=1):
        cell = ws4.cell(2, ci, v)
        cell.border = borde
        cell.font = Font(name="Arial", size=9.5, bold=True)
        cell.fill = fill_ok if pnl_tot >= 0 else fill_warn

    # 5_AUTOPSIA_POST_CIERRE
    ws5 = wb.create_sheet("5_AUTOPSIA_POST_CIERRE")
    h5 = [
        "Semana", "Trader", "Moneda", "Fecha Cierre", "PnL Cierre ($)",
        "Precio Cierre", "Máx Registrado", "Mín Registrado", "Var Máx (%)", "Dictamen Autopsia"
    ]
    _estilar_encabezado(ws5, h5)

    aut_map = {}
    for c_item in mem.get("cierres_historicos", []):
        clave_c = f"{c_item.get('trader')}|{c_item.get('moneda')}|{c_item.get('fecha_cierre')}"
        aut_map[clave_c] = [
            c_item.get("semana"), c_item.get("trader"), c_item.get("moneda"),
            c_item.get("fecha_cierre"), c_item.get("pnl_cierre_usd"),
            c_item.get("precio_cierre"), c_item.get("max_registrado"),
            c_item.get("min_registrado"), c_item.get("var_max_pct"), c_item.get("dictamen_autopsia")
        ]
    for row_c in previas["autopsia"]:
        clave_c = f"{row_c[1]}|{row_c[2]}|{row_c[3]}"
        aut_map.setdefault(clave_c, row_c)

    for idx_c, vals5 in enumerate(sorted(aut_map.values(), key=lambda x: str(x[3]), reverse=True), start=2):
        for ci, v in enumerate(vals5, start=1):
            cell = ws5.cell(idx_c, ci, v)
            cell.border = borde
            cell.font = Font(name="Arial", size=9)

    # 6_EVOLUCION_CEREBRO_IA
    ws6 = wb.create_sheet("6_EVOLUCION_CEREBRO_IA")
    h6 = [
        "Bloque Evolutivo", "Parámetro / Patrón", "Valor Calibrado / Bonus",
        "Operaciones / Eventos", "Ganadas / Aciertos", "Runners +20%"
    ]
    _estilar_encabezado(ws6, h6)

    total_ops_hist = len(filas_cartera_map)
    total_cierres_hist = len(aut_map)
    cierres_ganados = sum(1 for r in aut_map.values() if safe_float(r[4]) > 0)
    salidas_tempranas = sum(1 for r in aut_map.values() if "TEMPRANA" in str(r[9] or ""))

    parametros = [
        ("PARAMETRO_OPERATIVO", "capital_base_usd", CAPITAL_BASE_USD, total_ops_hist, "-", "-"),
        ("PARAMETRO_OPERATIVO", "meta_semanal_usd", META_SEMANAL_USD, "-", "-", "-"),
        ("PARAMETRO_OPERATIVO", "comision_spot_pct", COMISION_SPOT_PCT, "-", "-", "-"),
        ("PARAMETRO_OPERATIVO", "stop_trader_verde_pct", STOP_TRADER_VERDE_PCT, "-", "-", "-"),
        ("PARAMETRO_OPERATIVO", "stop_trader_rojo_pct", STOP_TRADER_ROJO_PCT, "-", "-", "-"),
        ("PARAMETRO_OPERATIVO", "tp1_pct", TP1_PCT, "-", "-", "-"),
        ("PARAMETRO_OPERATIVO", "tp2_pct", TP2_PCT, "-", "-", "-"),
        ("PARAMETRO_OPERATIVO", "runner_objetivo_pct", RUNNER_OBJETIVO_PCT, "-", "-", "-"),
        ("PARAMETRO_OPERATIVO", "score_minimo_jefe", SCORE_MINIMO_JEFE, "-", "-", "-"),
        ("APRENDIZAJE_ACUMULADO", "cierres_auditados", total_cierres_hist, total_cierres_hist, cierres_ganados, 0),
        ("APRENDIZAJE_ACUMULADO", "salidas_tempranas_detectadas", salidas_tempranas, total_cierres_hist, "-", 0),
    ]

    for fase_lbl, f_data in (etapas.get("aud_pre_resumen") or {}).items():
        if isinstance(f_data, dict):
            parametros.append((
                "AUDITORIA_PRE_EXPLOSION",
                f"fase_{fase_lbl.lower()}_exito_8pct",
                safe_float(f_data.get("tasa_exito_8_pct")),
                safe_int(f_data.get("total")),
                safe_int(f_data.get("ganadoras_8")),
                safe_int(f_data.get("super_15"))
            ))

    for idx_p, row_p in enumerate(parametros, start=2):
        for ci, v in enumerate(row_p, start=1):
            cell = ws6.cell(idx_p, ci, v)
            cell.border = borde
            cell.font = Font(name="Arial", size=9)

    for ws in wb.worksheets:
        for col in ws.columns:
            col_letter = openpyxl.utils.get_column_letter(col[0].column)
            max_len = max((len(str(c.value or "")) for c in col[:60]), default=10)
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 12), 46)

    wb.save(EXCEL_AUDITORIA_SEMANAL_FILE)
    return EXCEL_AUDITORIA_SEMANAL_FILE


def generar_grafico_semanal(plan: dict, filename: str = GRAFICO_SEMANAL_FILE) -> str | None:
    abiertas = [p for p in plan.get("posiciones", []) if p.get("estado") == "ABIERTA"]
    pnl_cer = round(sum(safe_float(c.get("pnl_neto_usd")) for c in plan.get("cierres", [])), 2)
    pnl_flo = round(sum(safe_float(p.get("pnl_neto_usd")) for p in abiertas), 2)
    pnl_tot = round(pnl_cer + pnl_flo, 2)

    fig, (ax1, ax2) = plt.subplots(1, 2, figsize=(9.5, 3.8), facecolor="#0F172A")
    for ax in (ax1, ax2):
        ax.set_facecolor("#0F172A")
        ax.tick_params(colors="#E2E8F0", labelsize=8.5)
        for sp in ("top", "right"):
            ax.spines[sp].set_visible(False)
        for sp in ("bottom", "left"):
            ax.spines[sp].set_color("#334155")

    cats = ["Cerrado", "Flotante", "Neto Total"]
    vals = [pnl_cer, pnl_flo, pnl_tot]
    cols = ["#22C55E" if v >= 0 else "#EF4444" for v in vals]
    bars = ax1.bar(cats, vals, color=cols, width=0.52)
    ax1.axhline(META_SEMANAL_USD, color="#FACC15", linestyle="--", linewidth=1.1, label=f"Meta ${META_SEMANAL_USD:.0f}")
    ax1.set_title(f"CUOTA SEMANAL ({plan['semana_id']})", color="#F8FAFC", fontsize=9.5, fontweight="bold")
    ax1.legend(loc="upper left", fontsize=7.5, facecolor="#1E293B", edgecolor="none", labelcolor="#F8FAFC")
    for b, v in zip(bars, vals):
        ax1.text(b.get_x() + b.get_width() / 2.0, v, f"${v:+.2f}", ha="center", va="bottom", color="#F8FAFC", fontsize=8, fontweight="bold")

    labels_t = [f"{p['trader'].replace('TRADER_', 'T_')}\n{p['base']}" for p in abiertas] or ["Sin abiertas"]
    rends_t = [safe_float(p.get("rend_neto_pct")) for p in abiertas] or [0.0]
    cols_t = ["#38BDF8" if r >= 0 else "#F97316" for r in rends_t]
    bars2 = ax2.bar(labels_t, rends_t, color=cols_t, width=0.45)
    ax2.axhline(0, color="#64748B", linewidth=0.8)
    ax2.set_title("RENDIMIENTO NETO TRADERS (%)", color="#F8FAFC", fontsize=9.5, fontweight="bold")
    for b, r in zip(bars2, rends_t):
        ax2.text(b.get_x() + b.get_width() / 2.0, r, f"{r:+.2f}%", ha="center", va="bottom", color="#F8FAFC", fontsize=8, fontweight="bold")

    plt.tight_layout()
    plt.savefig(filename, dpi=220, facecolor=fig.get_facecolor())
    plt.close()
    return filename


# ==============================================================================
# 5. ENTREGA EN TELEGRAM (BLOQUE 1/3 + BLOQUE 2/3 + BLOQUE 3/3 EXCEL)
# ==============================================================================

def _dividir_texto(texto: str, max_len: int = 3800) -> list[str]:
    texto = (texto or "").strip()
    if len(texto) <= max_len:
        return [texto] if texto else []
    partes, actual = [], ""
    for linea in texto.splitlines():
        cand = f"{actual}\n{linea}".strip() if actual else linea
        if len(cand) <= max_len:
            actual = cand
        else:
            if actual:
                partes.append(actual)
            actual = linea[:max_len]
    if actual:
        partes.append(actual)
    return partes


def _enviar_mensaje_telegram(texto: str):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not texto:
        return
    url = f"{TELEGRAM_API_BASE}{TELEGRAM_BOT_TOKEN}/sendMessage"
    for parte in _dividir_texto(texto, max_len=3800):
        payload = {
            "chat_id": TELEGRAM_CHAT_ID,
            "text": parte,
            "parse_mode": "HTML",
            "disable_web_page_preview": True
        }
        if TELEGRAM_TOPIC_ID.isdigit():
            payload["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
        try:
            r = requests.post(url, json=payload, timeout=15).json()
            if not r.get("ok") and "thread not found" in str(r.get("description", "")).lower():
                payload.pop("message_thread_id", None)
                requests.post(url, json=payload, timeout=15)
        except Exception:
            pass


def _enviar_foto_telegram(ruta_img: str, caption: str):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not ruta_img or not os.path.exists(ruta_img):
        return
    url = f"{TELEGRAM_API_BASE}{TELEGRAM_BOT_TOKEN}/sendPhoto"
    data = {"chat_id": TELEGRAM_CHAT_ID, "caption": caption[:1020], "parse_mode": "HTML"}
    if TELEGRAM_TOPIC_ID.isdigit():
        data["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
    try:
        with open(ruta_img, "rb") as f:
            r = requests.post(url, data=data, files={"photo": f}, timeout=30).json()
            if not r.get("ok") and "thread not found" in str(r.get("description", "")).lower():
                data.pop("message_thread_id", None)
                f.seek(0)
                requests.post(url, data=data, files={"photo": f}, timeout=30)
    except Exception:
        pass


def _enviar_documento_telegram(ruta_doc: str, caption: str):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not ruta_doc or not os.path.exists(ruta_doc):
        return
    url = f"{TELEGRAM_API_BASE}{TELEGRAM_BOT_TOKEN}/sendDocument"
    data = {"chat_id": TELEGRAM_CHAT_ID, "caption": caption[:1020], "parse_mode": "HTML"}
    if TELEGRAM_TOPIC_ID.isdigit():
        data["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
    try:
        with open(ruta_doc, "rb") as f:
            r = requests.post(url, data=data, files={"document": f}, timeout=40).json()
            if not r.get("ok") and "thread not found" in str(r.get("description", "")).lower():
                data.pop("message_thread_id", None)
                f.seek(0)
                requests.post(url, data=data, files={"document": f}, timeout=40)
    except Exception:
        pass


def construir_bloque_1_mesa(plan: dict, top10_verde: list, top10_rojo: list) -> str:
    ts = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    lineas = [
        "<b>MESA ASISTENTES + CARRILES VERDE/ROJO • BLOQUE 1/3</b>",
        f"<code>{ts}</code> | Semana <code>{html.escape(plan['semana_id'])}</code> | Fees: <b>{COMISION_SPOT_PCT:.2f}%</b>",
        "",
        "<b>TOP 10 CARRIL VERDE (Maduración días)</b>"
    ]
    if top10_verde:
        for item in top10_verde:
            lineas.append(
                f"{item['rank']}. <b>{html.escape(item['base'])}</b> [{item['etiqueta']}] — "
                f"{formatear_precio(item['precio'])} | {html.escape(item['motivo'])}"
            )
    else:
        lineas.append("• Sin candidatas verdes activas en este ciclo.")

    lineas.append("\n<b>TOP 10 CARRIL ROJO (Explosión del día)</b>")
    if top10_rojo:
        for item in top10_rojo:
            lineas.append(
                f"{item['rank']}. <b>{html.escape(item['base'])}</b> [{item['etiqueta']}] — "
                f"{formatear_precio(item['precio'])} | {html.escape(item['motivo'])}"
            )
    else:
        lineas.append("• Sin candidatas rojas comprimidas en este ciclo.")

    return "\n".join(lineas)


def construir_bloque_2_traders(plan: dict, eventos: list) -> str:
    abiertas = [p for p in plan.get("posiciones", []) if p.get("estado") == "ABIERTA"]
    pnl_cerrado = round(sum(safe_float(c.get("pnl_neto_usd")) for c in plan.get("cierres", [])), 2)
    pnl_flotante = round(sum(safe_float(p.get("pnl_neto_usd")) for p in abiertas), 2)
    pnl_total = round(pnl_cerrado + pnl_flotante, 2)
    avance_pct = round((pnl_total / META_SEMANAL_USD) * 100.0, 1) if META_SEMANAL_USD > 0 else 0.0

    lineas = [
        "<b>2 TRADERS DEDICADOS • BLOQUE 2/3</b>",
        f"Semana <code>{html.escape(plan['semana_id'])}</code> | Neto: <b>${pnl_total:+.2f}</b> ({avance_pct:+.1f}% de ${META_SEMANAL_USD:.0f}) [Cerrado ${pnl_cerrado:+.2f} | Flotante ${pnl_flotante:+.2f}]",
        ""
    ]
    for tr_nombre in TRADERS_OPERATIVOS:
        pos = next((p for p in abiertas if p["trader"] == tr_nombre), None)
        if pos:
            lineas.append(
                f"• <b>{tr_nombre}</b> → <b>{html.escape(pos['base'])}</b> | "
                f"Ent {formatear_precio(pos['precio_entrada'])} → Act {formatear_precio(pos['precio_actual'])} "
                f"(<b>{pos.get('rend_neto_pct', 0.0):+.2f}%</b> | ${pos.get('pnl_neto_usd', 0.0):+.2f})"
            )
        else:
            lineas.append(f"• <b>{tr_nombre}</b> → <i>Libre esperando señal aprobada por Jefe</i>")

    if eventos:
        lineas.append("\n<b>EVENTOS DEL CICLO</b>")
        for ev in eventos[:6]:
            lineas.append(f"• {html.escape(ev)}")

    return "\n".join(lineas)


def entregar_reporte_completo_3_bloques(plan: dict, top10_verde: list, top10_rojo: list, eventos: list, ruta_excel: str):
    bloque_1 = construir_bloque_1_mesa(plan, top10_verde, top10_rojo)
    bloque_2 = construir_bloque_2_traders(plan, eventos)
    img_path = generar_grafico_semanal(plan)

    _enviar_mensaje_telegram(bloque_1)
    if img_path:
        _enviar_foto_telegram(
            img_path,
            f"<b>CUOTA Y TRADERS • {html.escape(plan['semana_id'])}</b> | <code>{ahora_art().strftime('%Y-%m-%d %H:%M ART')}</code>"
        )
    _enviar_mensaje_telegram(bloque_2)
    _enviar_documento_telegram(
        ruta_excel,
        f"<b>AUDITORÍA SEMANAL • BLOQUE 3/3 (7 PESTAÑAS)</b>\n"
        f"Cartera 2 Traders, Carriles Verde/Rojo y Auditoría 24h (<code>{os.path.basename(ruta_excel)}</code>)."
    )


def ejecutar_ciclo_2_traders(enviar_a_telegram: bool = True) -> dict:
    sem_id = id_semana_actual()
    mem = cargar_memoria_aprendizaje()
    plan = cargar_json(PLAN_2_TRADERS_FILE)

    if not plan:
        plan = {
            "semana_id": sem_id,
            "capital_total_usd": CAPITAL_BASE_USD,
            "posiciones": [],
            "cierres": list(mem.get("cierres_historicos", [])),
            "auditoria_24h": list(mem.get("auditorias_historicas", []))[:300]
        }
    elif plan.get("semana_id") != sem_id:
        for c_prev in plan.get("cierres", []):
            registrar_en_memoria(mem, c_prev, plan.get("semana_id", sem_id), es_cierre=True)
        plan["semana_id"] = sem_id
        plan["capital_total_usd"] = CAPITAL_BASE_USD
        plan["cierres"] = []

    session = crear_sesion_binance()
    mapa_mkt = obtener_mercado_binance(session)
    etapas = recolectar_etapas_sistema()

    universo = [
        sym for sym in dict.fromkeys(list(etapas["e2_pre"].keys()) + list(etapas["e1_posta"].keys()))
        if sym in mapa_mkt and es_spot_valida(sym)
    ]

    verdes_raw = []
    rojos_raw = []

    def _eval(sym):
        return asistente_evaluar_candidata(session, sym, mapa_mkt[sym], etapas)

    if universo:
        with ThreadPoolExecutor(max_workers=8) as ex:
            for res in ex.map(_eval, universo):
                if not res:
                    continue
                if res["trader"] == "TRADER_VERDE":
                    verdes_raw.append(res)
                else:
                    rojos_raw.append(res)

    verdes_raw.sort(key=lambda x: (x["gatillo_ok"], x["score"]), reverse=True)
    rojos_raw.sort(key=lambda x: (x["gatillo_ok"], x["score"]), reverse=True)

    eventos_pos = gestionar_posiciones_2_traders(plan, mem, mapa_mkt)
    asignacion = jefe_armar_top10_y_asignar_traders(plan, mem, verdes_raw, rojos_raw)
    eventos_totales = [
        f"Nueva entrada {n['trader']}: {n['base']} @ {formatear_precio(n['precio_entrada'])}"
        for n in asignacion["nuevas_entradas"]
    ] + eventos_pos

    registrar_auditoria_24h(plan, mem, asignacion["top10_verde"], asignacion["top10_rojo"], eventos_totales)
    guardar_json(PLAN_2_TRADERS_FILE, plan)
    guardar_json(HISTORIAL_APRENDIZAJE_FILE, mem)

    ruta_excel = generar_excel_auditoria_semanal(
        plan, mem, mapa_mkt, etapas, asignacion["top10_verde"], asignacion["top10_rojo"]
    )

    if enviar_a_telegram:
        entregar_reporte_completo_3_bloques(
            plan, asignacion["top10_verde"], asignacion["top10_rojo"], eventos_totales, ruta_excel
        )

    return {
        "plan": plan,
        "memoria": mem,
        "top10_verde": asignacion["top10_verde"],
        "top10_rojo": asignacion["top10_rojo"],
        "excel": ruta_excel
    }


if __name__ == "__main__":
    resultado = ejecutar_ciclo_2_traders(enviar_a_telegram=True)
    print(f"Excel generado: {resultado['excel']}")
