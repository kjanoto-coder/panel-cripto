#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
GESTOR OPERATIVO + AUDITORÍA SEMANAL (SINCRONIZADO + COMPRESIÓN + GATILLO)
- Una sola fuente de estado por trader y un solo cálculo de totales.
- Distingue `LISTA_PARA_EXPLOTAR` vs `GATILLO_COMPRA_ACTIVO` con métricas claras.
- Guarda `seguimiento_compresion` en `plan_2_traders.json` y actualiza
  `cuaderno_aprendizaje_operativo.json` (radar adelantado, autopsia y notas).
"""

import os
import re
import time
import json
import glob
import html
import requests
from datetime import datetime, timezone, timedelta

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side

TZ_ART = timezone(timedelta(hours=-3))
TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
TELEGRAM_TOPIC_ID = (
    os.getenv("TOPIC_ID_SEMANAL")
    or os.getenv("TELEGRAM_TOPIC_ID")
    or os.getenv("TOPIC_ID_CENTRAL")
    or "18574"
).strip()

TELEGRAM_API_BASE = "https://api.telegram.org/bot"
BINANCE_API_BASES = [
    "https://api.binance.com",
    "https://data-api.binance.vision",
]

REPORTE_IA_PRE_EXPLOSION_FILE = "reporte_ia_pre_explosion.json"
REPORTE_IA_TACTICO_FILE = "reporte_ia_tactico.json"
REPORTE_IA_GANADORAS_FILE = "reporte_ia_ganadoras.json"

PLAN_2_TRADERS_FILE = "plan_2_traders.json"
HISTORIAL_APRENDIZAJE_FILE = "historial_aprendizaje_traders.json"
CUADERNO_APRENDIZAJE_FILE = "cuaderno_aprendizaje_operativo.json"
EXCEL_AUDITORIA_SEMANAL_FILE = "AUDITORIA_SEMANAL_PRUEBA.xlsx"
GRAFICO_SEMANAL_FILE = "resumen_cuota_semanal.png"

TRADERS_OPERATIVOS = ["TRADER_1", "TRADER_2", "TRADER_3"]
PERFIL_TRADERS = {
    "TRADER_1": "Explosión 15m / Táctico E1",
    "TRADER_2": "Urgencia E2 / 2ª Ola Ganadoras",
    "TRADER_3": "Fuera de Radar en Base E2",
}

CAPITAL_BASE_USD = 3500.0
META_SEMANAL_USD = 600.0
COMISION_SPOT_PCT = 0.20

CICLOS_OBSERVACION_1M = int(os.getenv("CICLOS_OBSERVACION_1M", "3"))
PAUSA_OBSERVACION_SEG = int(os.getenv("PAUSA_OBSERVACION_SEG", "15"))

STOP_TRADER_1_PCT = -3.50
STOP_TRADER_2_PCT = -3.50
STOP_TRADER_3_PCT = -4.20
TP1_PCT = 8.0
TP2_PCT = 15.0
RUNNER_OBJETIVO_PCT = 20.0

MIN_VOL_24H_USD = 500_000.0
MAX_DESVIO_ENTRADA_PCT = 2.8
MAX_SUBIDA_24H_VERDE_PCT = 7.5
MAX_SUBIDA_24H_OPERABLE_PCT = 12.0
MAX_COMPRESION_24H_PCT = 6.5
MIN_VAR_24H_OPERABLE_PCT = -4.5
MIN_PULSO_1M_GATILLO_PCT = 0.0

TOKENS_EXCLUIDOS = {
    "USDT", "USDC", "FDUSD", "TUSD", "BUSD", "USDP", "DAI",
    "EUR", "AEUR", "EURI", "PAXG", "XAUT", "WBTC", "WBETH",
    "USD1", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "MVLLB", "USARB", "QNTB", "LITEB", "CRDOB", "CBRSB", "SOXLB", "SOXSB",
    "SHAZB", "DJTB", "UVXYB", "ALABB", "SKDDB", "AAOIB", "AAPLB", "SNXXB", "MSTRB",
    "IRENB", "BMNRB", "MINIMAXB", "CRWDB",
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
    if isinstance(val, (int, float)):
        out = float(val)
        return out if out == out else float(default)
    s = str(val).replace("%", "").replace("+", "").replace("$", "").replace(",", ".").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if m:
        try:
            return float(m.group(0))
        except Exception:
            return float(default)
    return float(default)


def safe_int(val, default=0):
    return int(round(safe_float(val, default)))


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
    if not base or base in TOKENS_EXCLUIDOS:
        return False
    if not re.match(r"^[A-Z0-9]+$", base):
        return False
    if len(base) > 4 and base.endswith(SUFIJOS_APALANCADOS):
        return False
    if len(base) == 5 and base.endswith("B") and base not in ("BELTB", "BCHAB"):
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


def buscar_archivo(ruta: str) -> str:
    if os.path.exists(ruta):
        return ruta
    encontrados = glob.glob(f"**/{os.path.basename(ruta)}", recursive=True)
    if encontrados:
        encontrados.sort(key=lambda p: -os.path.getmtime(p))
        return encontrados[0]
    return ""


def cargar_json(ruta: str) -> dict:
    path = buscar_archivo(ruta)
    if not path:
        return {}
    try:
        with open(path, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def guardar_json(ruta: str, data: dict):
    with open(ruta, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


def crear_sesion_binance() -> requests.Session:
    s = requests.Session()
    adapter = requests.adapters.HTTPAdapter(pool_connections=16, pool_maxsize=16, max_retries=1)
    s.mount("https://", adapter)
    s.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json"})
    return s


def binance_get(session: requests.Session, endpoint: str, params=None, timeout=10):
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
    raw = binance_get(session, "ticker/24hr", timeout=14)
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
            }
        except Exception:
            continue
    return out


# ==============================================================================
# 1. MÉTRICAS DE MADURACIÓN ("LISTA PARA EXPLOTAR") Y GATILLO DE COMPRA
# ==============================================================================

def evaluar_metricas_entrada(
    item: dict,
    vol_24h: float,
    cambio_24h: float,
    pulso_1m_pct: float,
    min_vol_usd: float = MIN_VOL_24H_USD,
    min_var_24h: float = MIN_VAR_24H_OPERABLE_PCT,
    max_var_24h: float = MAX_SUBIDA_24H_OPERABLE_PCT,
    max_compresion_24h: float = MAX_COMPRESION_24H_PCT,
    min_pulso_1m: float = MIN_PULSO_1M_GATILLO_PCT,
) -> dict:
    if vol_24h < min_vol_usd:
        return {
            "estado_senal": "NO_APTA",
            "puede_comprar": False,
            "motivo": f"Volumen 24h bajo ({vol_24h:,.0f} < {min_vol_usd:,.0f})",
        }
    if cambio_24h > max_var_24h:
        return {
            "estado_senal": "NO_APTA",
            "puede_comprar": False,
            "motivo": f"Suba 24h ya estirada ({cambio_24h:+.2f}% > {max_var_24h:+.2f}%)",
        }
    if cambio_24h < min_var_24h:
        return {
            "estado_senal": "NO_APTA",
            "puede_comprar": False,
            "motivo": f"Caída 24h fuera de rango ({cambio_24h:+.2f}% < {min_var_24h:+.2f}%)",
        }

    en_compresion = min_var_24h <= cambio_24h <= max_compresion_24h
    gatillo_ok = bool(item.get("operable", False)) and (pulso_1m_pct >= min_pulso_1m)

    if gatillo_ok:
        return {
            "estado_senal": "GATILLO_COMPRA_ACTIVO",
            "puede_comprar": True,
            "motivo": f"Gatillo OK | 24h {cambio_24h:+.2f}% | Pulso 1m {pulso_1m_pct:+.2f}%",
        }
    if en_compresion:
        return {
            "estado_senal": "LISTA_PARA_EXPLOTAR",
            "puede_comprar": False,
            "motivo": f"En compresión/maduración (24h {cambio_24h:+.2f}% | Pulso 1m {pulso_1m_pct:+.2f}%)",
        }
    return {
        "estado_senal": "NO_APTA",
        "puede_comprar": False,
        "motivo": f"Sin gatillo activo (24h {cambio_24h:+.2f}% | Pulso 1m {pulso_1m_pct:+.2f}%)",
    }


# ==============================================================================
# 2. BANDEJAS Y ESTADO ÚNICO POR TRADER
# ==============================================================================

def _extraer_dias_ventana(ventana_txt: str) -> int:
    m = re.search(r"(\d+)", str(ventana_txt or ""))
    return max(1, min(14, int(m.group(1)))) if m else 2


def construir_bandejas_3_traders(mapa_mkt: dict) -> dict:
    rep_e2 = cargar_json(REPORTE_IA_PRE_EXPLOSION_FILE)
    rep_e1 = cargar_json(REPORTE_IA_TACTICO_FILE)
    rep_gan = cargar_json(REPORTE_IA_GANADORAS_FILE)

    caida_libre = {
        normalizar_symbol(x) for x in (rep_e2.get("perdedoras_caida_libre") or [])
        if es_spot_valida(x)
    }

    pool_t1, pool_t2, pool_t3 = [], [], []
    mesa_roja_info, mesa_tactico_info, mesa_ganadoras_info, mesa_verde_info = [], [], [], []

    for it in (rep_e2.get("top_2_compra_real") or []):
        if not isinstance(it, dict):
            continue
        sym = normalizar_symbol(it.get("symbol") or it.get("ticker"))
        mkt = mapa_mkt.get(sym, {})
        if not es_spot_valida(sym) or sym in caida_libre or not mkt:
            continue
        var24 = safe_float(mkt.get("cambio_24h"))
        p_act = safe_float(mkt.get("precio"))
        p_sug = safe_float(it.get("precio_entrada_sug"), p_act)
        desv = round(((p_act - p_sug) / p_sug) * 100.0, 2) if p_sug > 0 else 0.0
        operable = (
            MIN_VAR_24H_OPERABLE_PCT <= var24 <= MAX_SUBIDA_24H_OPERABLE_PCT
            and -2.5 <= desv <= MAX_DESVIO_ENTRADA_PCT
            and mkt.get("vol_24h", 0) >= MIN_VOL_24H_USD
        )
        item = {
            "symbol": sym,
            "base": sym[:-4],
            "precio": p_act,
            "cambio_24h": var24,
            "vol_24h": safe_float(mkt.get("vol_24h")),
            "score": safe_float(it.get("score_potencial_99"), 92.0),
            "origen": "ETAPA 2 • COMPRA REAL 100%",
            "ruta_colores": str(it.get("ruta_colores_txt") or "🟢->🟡->🔴"),
            "dias_est": 1,
            "operable": operable,
            "motivo": str(it.get("motivo_15m") or "Alineación 100% en 15m"),
        }
        mesa_roja_info.append(item)
        if operable:
            pool_t1.append(item)

    listas_e1 = (
        rep_e1.get("top_oportunidades")
        or rep_e1.get("candidatas")
        or rep_e1.get("seleccionadas")
        or []
    )
    for it in listas_e1:
        if not isinstance(it, dict):
            continue
        sym = normalizar_symbol(it.get("symbol") or it.get("moneda") or it.get("ticker"))
        mkt = mapa_mkt.get(sym, {})
        if not es_spot_valida(sym) or sym in caida_libre or not mkt:
            continue
        var24 = safe_float(mkt.get("cambio_24h"))
        p_act = safe_float(mkt.get("precio"))
        score_e1 = safe_float(it.get("score") or it.get("probabilidad") or it.get("confianza"), 0.0)
        gatillo_e1 = str(it.get("decision") or it.get("estado") or "COMPRAR").upper()
        operable_e1 = (
            score_e1 >= 75.0
            and "DESCART" not in gatillo_e1
            and "ESPERA" not in gatillo_e1
            and 0.5 <= var24 <= MAX_SUBIDA_24H_OPERABLE_PCT
            and mkt.get("vol_24h", 0) >= MIN_VOL_24H_USD
        )
        item_e1 = {
            "symbol": sym,
            "base": sym[:-4],
            "precio": p_act,
            "cambio_24h": var24,
            "vol_24h": safe_float(mkt.get("vol_24h")),
            "score": score_e1,
            "origen": "ETAPA 1 • CAZADOR TÁCTICO",
            "ruta_colores": "⚡ TÁCTICO E1",
            "dias_est": 1,
            "operable": operable_e1,
            "motivo": f"Táctico E1 ({score_e1:.0f}% | 24h {var24:+.1f}% | {gatillo_e1})",
        }
        if not any(x["symbol"] == sym for x in mesa_tactico_info):
            mesa_tactico_info.append(item_e1)
        if operable_e1:
            pool_t1.append(item_e1)

    for it in (rep_e2.get("top_5_urgencia") or []) + (rep_e2.get("top_10_rojas") or []):
        if not isinstance(it, dict):
            continue
        sym = normalizar_symbol(it.get("symbol") or it.get("ticker"))
        mkt = mapa_mkt.get(sym, {})
        if not es_spot_valida(sym) or sym in caida_libre or not mkt:
            continue
        var24 = safe_float(mkt.get("cambio_24h"))
        p_act = safe_float(mkt.get("precio"))
        tiene_gatillo_15m = bool(it.get("compra_real_100"))
        operable = (
            tiene_gatillo_15m
            and MIN_VAR_24H_OPERABLE_PCT <= var24 <= MAX_SUBIDA_24H_OPERABLE_PCT
            and mkt.get("vol_24h", 0) >= MIN_VOL_24H_USD
        )
        item = {
            "symbol": sym,
            "base": sym[:-4],
            "precio": p_act,
            "cambio_24h": var24,
            "vol_24h": safe_float(mkt.get("vol_24h")),
            "score": safe_float(it.get("score_potencial_99"), 84.0),
            "origen": "ETAPA 2 • URGENCIA ROJA",
            "ruta_colores": str(it.get("ruta_colores_txt") or "🟢->🟡->🔴"),
            "dias_est": 1,
            "operable": operable,
            "motivo": str(it.get("motivo_15m") or "Roja comprimida en vigilancia"),
        }
        if not any(x["symbol"] == sym for x in mesa_roja_info):
            mesa_roja_info.append(item)
        if operable:
            pool_t2.append(item)

    listas_gan = (
        rep_gan.get("segunda_ola")
        or rep_gan.get("top_ganadoras")
        or rep_gan.get("oportunidades")
        or []
    )
    for it in listas_gan:
        if not isinstance(it, dict):
            continue
        sym = normalizar_symbol(it.get("symbol") or it.get("moneda") or it.get("ticker"))
        mkt = mapa_mkt.get(sym, {})
        if not es_spot_valida(sym) or sym in caida_libre or not mkt:
            continue
        var24 = safe_float(mkt.get("cambio_24h"))
        p_act = safe_float(mkt.get("precio"))
        score_g = safe_float(it.get("score") or it.get("probabilidad") or it.get("confianza"), 0.0)
        estado_g = str(it.get("decision") or it.get("estado") or "COMPRAR").upper()
        operable_g = (
            score_g >= 75.0
            and "DESCART" not in estado_g
            and "ESPERA" not in estado_g
            and 1.5 <= var24 <= MAX_SUBIDA_24H_OPERABLE_PCT
            and mkt.get("vol_24h", 0) >= MIN_VOL_24H_USD
        )
        item_g = {
            "symbol": sym,
            "base": sym[:-4],
            "precio": p_act,
            "cambio_24h": var24,
            "vol_24h": safe_float(mkt.get("vol_24h")),
            "score": score_g,
            "origen": "MOTOR GANADORAS • 2ª OLA",
            "ruta_colores": "🚀 GANADORA 2ª OLA",
            "dias_est": 1,
            "operable": operable_g,
            "motivo": f"Ganadora 2ª Ola ({score_g:.0f}% | 24h {var24:+.1f}% | {estado_g})",
        }
        if not any(x["symbol"] == sym for x in mesa_ganadoras_info):
            mesa_ganadoras_info.append(item_g)
        if operable_g:
            pool_t2.append(item_g)

    for it in (rep_e2.get("top_verde") or []) + (rep_e2.get("top_amarillo") or []):
        if not isinstance(it, dict):
            continue
        sym = normalizar_symbol(it.get("symbol") or it.get("ticker"))
        mkt = mapa_mkt.get(sym, {})
        if not es_spot_valida(sym) or sym in caida_libre or not mkt:
            continue
        cat_hist = str(it.get("catalogo_historico") or "")
        descartada = "DESCARTAR" in cat_hist.upper()
        es_prioridad_alta_e2 = ("PRIORIDAD ALTA" in cat_hist.upper()) or ("(4/4)" in cat_hist)
        var24 = safe_float(mkt.get("cambio_24h"))
        p_act = safe_float(mkt.get("precio"))
        p_verde = safe_float(it.get("precio_verde"), p_act)
        ret_v = round(((p_act - p_verde) / p_verde) * 100.0, 2) if p_verde > 0 else 0.0
        prio_v = safe_int(it.get("prioridad_verde_pct"), 75)
        ventana_txt = str(it.get("ventana_tiempo_est") or "2-4 días")

        operable = (
            not descartada
            and (prio_v >= 72 or (es_prioridad_alta_e2 and prio_v >= 55))
            and MIN_VAR_24H_OPERABLE_PCT <= var24 <= MAX_SUBIDA_24H_VERDE_PCT
            and -3.5 <= ret_v <= 5.5
            and mkt.get("vol_24h", 0) >= MIN_VOL_24H_USD
        )
        item = {
            "symbol": sym,
            "base": sym[:-4],
            "precio": p_act,
            "cambio_24h": var24,
            "vol_24h": safe_float(mkt.get("vol_24h")),
            "score": float(prio_v),
            "origen": f"ETAPA 2 • FUERA RADAR ({ventana_txt})",
            "ruta_colores": str(it.get("ruta_colores_txt") or "🟢"),
            "dias_est": _extraer_dias_ventana(ventana_txt),
            "operable": operable,
            "motivo": f"Base fuera de radar ({ventana_txt}) | 24h {var24:+.1f}% | {cat_hist}",
        }
        if not any(x["symbol"] == sym for x in mesa_verde_info):
            mesa_verde_info.append(item)
        if operable:
            pool_t3.append(item)

    pool_t3.sort(key=lambda x: (-x["score"], -x["cambio_24h"]))
    usados_global = set()

    def _tomar_hasta_2_oro(pool_confirmado: list) -> list:
        elegidas = []
        for c in pool_confirmado:
            sym = c["symbol"]
            if sym in usados_global or not c.get("operable", False):
                continue
            usados_global.add(sym)
            elegidas.append(c)
            if len(elegidas) == 2:
                break
        return elegidas

    bandejas = {
        "TRADER_1": _tomar_hasta_2_oro(pool_t1),
        "TRADER_2": _tomar_hasta_2_oro(pool_t2),
        "TRADER_3": _tomar_hasta_2_oro(pool_t3),
    }

    return {
        "bandejas": bandejas,
        "mesa_roja": mesa_roja_info[:10],
        "mesa_tactico": mesa_tactico_info[:10],
        "mesa_ganadoras": mesa_ganadoras_info[:10],
        "mesa_verde": mesa_verde_info[:10],
    }


def obtener_estado_traders(plan: dict, bandejas: dict) -> dict:
    abiertas = [p for p in plan.get("posiciones", []) if p.get("estado") == "ABIERTA"]
    pos_por_trader = {p.get("trader"): p for p in abiertas if p.get("trader")}
    estado = {}
    for tr in TRADERS_OPERATIVOS:
        pos = pos_por_trader.get(tr)
        ops_oro = bandejas.get(tr, [])
        estado[tr] = {
            "trader": tr,
            "perfil": PERFIL_TRADERS.get(tr, tr),
            "ocupado": pos is not None,
            "posicion": pos,
            "candidatos_oro": ops_oro,
        }
    return estado


def calcular_metricas_plan(plan: dict) -> dict:
    abiertas = [p for p in plan.get("posiciones", []) if p.get("estado") == "ABIERTA"]
    pnl_cerrado = round(sum(safe_float(c.get("pnl_neto_usd")) for c in plan.get("cierres", [])), 2)
    pnl_flotante = round(sum(safe_float(p.get("pnl_neto_usd")) for p in abiertas), 2)
    pnl_total = round(pnl_cerrado + pnl_flotante, 2)
    avance_pct = round((pnl_total / META_SEMANAL_USD) * 100.0, 1) if META_SEMANAL_USD > 0 else 0.0
    falta_usd = round(max(0.0, META_SEMANAL_USD - pnl_total), 2)
    return {
        "abiertas": abiertas,
        "num_abiertas": len(abiertas),
        "pnl_cerrado": pnl_cerrado,
        "pnl_flotante": pnl_flotante,
        "pnl_total": pnl_total,
        "avance_pct": avance_pct,
        "falta_usd": falta_usd,
    }


# ==============================================================================
# 3. MEMORIA Y CUADERNO DE APRENDIZAJE
# ==============================================================================

def cargar_memoria_aprendizaje() -> dict:
    mem = cargar_json(HISTORIAL_APRENDIZAJE_FILE)
    if not isinstance(mem, dict):
        mem = {}
    mem.setdefault("operaciones_historicas", [])
    mem.setdefault("cierres_historicos", [])
    mem.setdefault("auditorias_historicas", [])
    return mem


def sanitizar_y_reconstruir_plan(plan: dict, mem: dict, sem_id: str) -> dict:
    if not plan:
        plan = {
            "semana_id": sem_id,
            "capital_total_usd": CAPITAL_BASE_USD,
            "posiciones": [],
            "cierres": [],
            "bandejas_oro": {},
            "seguimiento_compresion": [],
            "auditoria_24h": list(mem.get("auditorias_historicas", []))[:300],
        }

    mapa_migracion = {"TRADER_ROJO": "TRADER_1", "TRADER_VERDE": "TRADER_3"}
    for p in plan.get("posiciones", []):
        if p.get("trader") in mapa_migracion:
            p["trader"] = mapa_migracion[p["trader"]]

    ops_hist = mem.get("operaciones_historicas", [])
    ops_limpias = []
    abiertas_por_trader = {}
    for op in ops_hist:
        if op.get("trader") in mapa_migracion:
            op["trader"] = mapa_migracion[op["trader"]]
        sym = normalizar_symbol(op.get("moneda"))
        if not es_spot_valida(sym):
            continue
        op["moneda"] = sym[:-4]
        est = str(op.get("estado") or "ABIERTA").upper()
        tr = str(op.get("trader") or "")
        if est == "ABIERTA" and tr in TRADERS_OPERATIVOS:
            if tr not in abiertas_por_trader:
                abiertas_por_trader[tr] = op
                ops_limpias.append(op)
        else:
            ops_limpias.append(op)
    mem["operaciones_historicas"] = ops_limpias

    if not plan.get("posiciones") and abiertas_por_trader:
        cap_desk = round(CAPITAL_BASE_USD / len(TRADERS_OPERATIVOS), 2)
        reconstruidas = []
        for tr, op in abiertas_por_trader.items():
            sym = normalizar_symbol(op.get("moneda"))
            p_ent = safe_float(op.get("precio_entrada"))
            if p_ent <= 0:
                continue
            reconstruidas.append({
                "op_id": op.get("op_id") or f"{tr}|{sym}|{op.get('fecha_entrada')}",
                "trader": tr,
                "carril": PERFIL_TRADERS.get(tr, tr),
                "symbol": sym,
                "base": sym[:-4],
                "capital_usd": safe_float(op.get("capital_usd"), cap_desk),
                "precio_entrada": p_ent,
                "precio_objetivo": safe_float(op.get("precio_objetivo"), round(p_ent * 1.20, 8)),
                "precio_actual": safe_float(op.get("precio_actual"), p_ent),
                "max_precio": safe_float(op.get("max_precio"), p_ent),
                "min_cierre": safe_float(op.get("min_cierre"), p_ent),
                "max_drawdown_pct": safe_float(op.get("max_drawdown_pct"), 0.0),
                "rend_neto_pct": safe_float(op.get("rend_neto_pct"), -COMISION_SPOT_PCT),
                "pnl_neto_usd": safe_float(op.get("pnl_neto_usd"), 0.0),
                "stop_pct": STOP_TRADER_3_PCT if tr == "TRADER_3" else STOP_TRADER_1_PCT,
                "tp1_alcanzado": False,
                "tp2_alcanzado": False,
                "fecha_entrada": str(op.get("fecha_entrada") or ahora_art().strftime("%Y-%m-%d %H:%M ART")),
                "dias_objetivo": 1,
                "motivo_entrada": str(op.get("dictamen") or ""),
                "estado": "ABIERTA",
            })
        plan["posiciones"] = reconstruidas

    return plan


def registrar_en_memoria(mem: dict, pos: dict, semana_id: str, es_cierre: bool = False):
    op_id = pos.get("op_id") or f"{pos.get('trader')}|{pos.get('symbol')}|{pos.get('fecha_entrada')}"
    pos["op_id"] = op_id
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
        "estado": pos.get("estado", "ABIERTA"),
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
                "dictamen_autopsia": "⚠️ POSIBLE SALIDA TEMPRANA" if var_m >= 5.0 else "✅ CIERRE CONTENIDO",
            })


def actualizar_cuaderno_aprendizaje(plan: dict, mem: dict, info_mesa: dict, mapa_mkt: dict):
    cuaderno = cargar_json(CUADERNO_APRENDIZAJE_FILE)
    cuaderno.setdefault("radar_adelantado", [])
    cuaderno.setdefault("autopsia_movimientos", [])
    cuaderno.setdefault("notas_aprendizaje", [])

    ts = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    abiertas_syms = {normalizar_symbol(p.get("symbol")) for p in (plan.get("posiciones") or []) if p.get("estado") == "ABIERTA"}
    hist_syms = {normalizar_symbol(o.get("moneda")) for o in (mem.get("operaciones_historicas") or [])}

    radar = []
    for item in (plan.get("seguimiento_compresion") or []):
        radar.append({
            "fecha_art": ts,
            "trader": item.get("trader"),
            "symbol": item.get("symbol"),
            "base": item.get("base"),
            "precio": item.get("precio"),
            "cambio_24h": item.get("cambio_24h"),
            "pulso_1m_pct": item.get("pulso_1m_pct"),
            "estado_senal": item.get("estado_senal"),
            "motivo": item.get("motivo"),
        })
    cuaderno["radar_adelantado"] = radar[:25]

    top_movers = sorted(mapa_mkt.values(), key=lambda x: safe_float(x.get("cambio_24h")), reverse=True)[:10]
    en_mesa = set()
    for grupo in ("mesa_roja", "mesa_tactico", "mesa_ganadoras", "mesa_verde"):
        for x in (info_mesa.get(grupo) or []):
            en_mesa.add(x.get("symbol"))

    autopsias = []
    notas = cuaderno["notas_aprendizaje"]
    for row in top_movers:
        sym = row["symbol"]
        var24 = round(safe_float(row.get("cambio_24h")), 2)
        if sym in abiertas_syms:
            diag = "CAPTURADA_EN_CARTERA"
        elif sym in en_mesa:
            diag = "VISTA_EN_MESA_NO_EJECUTADA"
        elif sym in hist_syms:
            diag = "CON_HISTORIAL_PREVIO_SIN_SENAL_HOY"
        else:
            diag = "EXPLOSION_SIN_SENAL_EN_JSON_HOY"

        autopsias.append({
            "fecha_art": ts,
            "symbol": sym,
            "base": row["base"],
            "precio": safe_float(row.get("precio")),
            "cambio_24h": var24,
            "diagnostico": diag,
        })

        if var24 >= 20.0 and sym not in abiertas_syms:
            hallazgo_txt = f"Subida {var24:+.1f}% en 24h sin entrar ({diag})."
            clave = f"{row['base']}|{hallazgo_txt}"
            if not any(f"{n.get('moneda','')}|{n.get('hallazgo','')}" == clave for n in notas):
                notas.insert(0, {
                    "fecha_art": ts,
                    "moneda": row["base"],
                    "hallazgo": hallazgo_txt,
                    "accion_futura": "Revisar si el filtro de compresión/exclusión bloqueó la etapa previa o si el movimiento arrancó sin señal previa.",
                })

    cuaderno["autopsia_movimientos"] = (autopsias + cuaderno["autopsia_movimientos"])[:100]
    cuaderno["notas_aprendizaje"] = notas[:200]
    cuaderno["ultima_actualizacion_art"] = ts
    guardar_json(CUADERNO_APRENDIZAJE_FILE, cuaderno)


# ==============================================================================
# 4. EJECUCIÓN Y GESTIÓN DE POSICIONES
# ==============================================================================

def elegir_y_ejecutar_3_traders(plan: dict, mem: dict, bandejas: dict, precios_previos: dict, mapa_mkt: dict) -> list:
    posiciones = plan.get("posiciones", [])
    abiertas = [p for p in posiciones if p.get("estado") == "ABIERTA"]
    traders_ocupados = {p["trader"] for p in abiertas}
    simbolos_activos = {p["symbol"] for p in abiertas}

    cap_desk = round(safe_float(plan.get("capital_total_usd", CAPITAL_BASE_USD)) / len(TRADERS_OPERATIVOS), 2)
    nuevas_entradas = []
    compresion_ciclo = []

    for tr in TRADERS_OPERATIVOS:
        opciones_oro = [c for c in bandejas.get(tr, []) if c["symbol"] not in simbolos_activos]
        if not opciones_oro:
            continue

        mejor = None
        mejor_puntaje = -9999.0
        for op in opciones_oro:
            sym = op["symbol"]
            mkt_row = mapa_mkt.get(sym, {})
            p_act = safe_float(mkt_row.get("precio"), op["precio"])
            p_ant = safe_float(precios_previos.get(sym), p_act)
            pulso_1m = ((p_act - p_ant) / p_ant) * 100.0 if p_ant > 0 else 0.0
            var24 = safe_float(mkt_row.get("cambio_24h"), op.get("cambio_24h", 0.0))
            vol24 = safe_float(mkt_row.get("vol_24h"), op.get("vol_24h", MIN_VOL_24H_USD))

            eval_m = evaluar_metricas_entrada(op, vol24, var24, pulso_1m)
            op_eval = dict(op)
            op_eval["precio"] = p_act
            op_eval["pulso_1m_pct"] = round(pulso_1m, 2)
            op_eval["estado_senal"] = eval_m["estado_senal"]
            op_eval["motivo_senal"] = eval_m["motivo"]

            if eval_m["estado_senal"] == "LISTA_PARA_EXPLOTAR":
                compresion_ciclo.append({
                    "trader": tr,
                    "symbol": sym,
                    "base": op["base"],
                    "precio": p_act,
                    "cambio_24h": round(var24, 2),
                    "pulso_1m_pct": round(pulso_1m, 2),
                    "estado_senal": eval_m["estado_senal"],
                    "motivo": eval_m["motivo"],
                })

            if not eval_m["puede_comprar"]:
                continue

            puntaje = safe_float(op.get("score"), 80.0) + (pulso_1m * 15.0)
            if puntaje > mejor_puntaje:
                mejor_puntaje = puntaje
                mejor = op_eval

        if tr in traders_ocupados or not mejor:
            continue

        p_ent = mejor["precio"]
        ts_ent = ahora_art().strftime("%Y-%m-%d %H:%M ART")
        stop_ini = STOP_TRADER_3_PCT if tr == "TRADER_3" else STOP_TRADER_1_PCT
        pos_nueva = {
            "op_id": f"{tr}|{mejor['symbol']}|{ts_ent}",
            "trader": tr,
            "carril": mejor["origen"],
            "symbol": mejor["symbol"],
            "base": mejor["base"],
            "capital_usd": cap_desk,
            "precio_entrada": p_ent,
            "precio_objetivo": round(p_ent * (1.0 + RUNNER_OBJETIVO_PCT / 100.0), 8),
            "precio_actual": p_ent,
            "max_precio": p_ent,
            "min_cierre": p_ent,
            "max_drawdown_pct": 0.0,
            "rend_neto_pct": round(-COMISION_SPOT_PCT, 2),
            "pnl_neto_usd": round(-cap_desk * (COMISION_SPOT_PCT / 100.0), 2),
            "stop_pct": stop_ini,
            "tp1_alcanzado": False,
            "tp2_alcanzado": False,
            "fecha_entrada": ts_ent,
            "dias_objetivo": mejor.get("dias_est", 1),
            "motivo_entrada": f"{mejor['motivo_senal']} ({mejor['origen']}) | {mejor['motivo']}",
            "estado": "ABIERTA",
        }
        posiciones.append(pos_nueva)
        simbolos_activos.add(mejor["symbol"])
        traders_ocupados.add(tr)
        nuevas_entradas.append(pos_nueva)
        registrar_en_memoria(mem, pos_nueva, plan["semana_id"], es_cierre=False)

    plan["posiciones"] = posiciones
    plan["seguimiento_compresion"] = compresion_ciclo[:15]
    return nuevas_entradas


def gestionar_posiciones_3_traders(plan: dict, mem: dict, mapa_mkt: dict) -> list:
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
            eventos.append(f"🎯 {p['trader']} ({p['base']}): TP1 +{TP1_PCT:.1f}% -> Stop blindado en +0.50%.")

        if rend_bruto_pct >= TP2_PCT and not p.get("tp2_alcanzado"):
            p["tp2_alcanzado"] = True
            p["stop_pct"] = 8.00
            eventos.append(f"🚀 {p['trader']} ({p['base']}): TP2 +{TP2_PCT:.1f}% -> Runner rumbo a +{RUNNER_OBJETIVO_PCT:.0f}%.")

        stop_actual = safe_float(
            p.get("stop_pct"),
            STOP_TRADER_3_PCT if p["trader"] == "TRADER_3" else STOP_TRADER_1_PCT,
        )
        if rend_bruto_pct <= stop_actual:
            p["estado"] = "CERRADA"
            p["fecha_cierre"] = ahora_art().strftime("%Y-%m-%d %H:%M ART")
            p["max_cierre"] = p_max
            plan.setdefault("cierres", []).append(p)
            registrar_en_memoria(mem, p, plan["semana_id"], es_cierre=True)
            eventos.append(f"🔔 {p['trader']} ({p['base']}): Cerrada ({rend_neto_pct:+.2f}% | ${pnl_neto_usd:+.2f}).")
        else:
            abiertas.append(p)
            registrar_en_memoria(mem, p, plan["semana_id"], es_cierre=False)

    plan["posiciones"] = abiertas
    return eventos


def registrar_auditoria_24h(plan: dict, mem: dict, eventos: list, m: dict):
    abiertas = m["abiertas"]
    pnl_total = m["pnl_total"]
    avance_pct = m["avance_pct"]
    factibilidad = max(10, min(99, int(round(75 + (avance_pct * 0.45) + len(abiertas) * 4))))

    if pnl_total >= META_SEMANAL_USD:
        semaforo = "🏆 META CUMPLIDA"
    elif pnl_total >= 0:
        semaforo = "🟢 EN CAMINO A META"
    else:
        semaforo = "🟡 AJUSTANDO RUTA"

    activos_txt = ", ".join([f"{p['trader']}({p['base']} {p.get('rend_neto_pct', 0.0):+.1f}%)" for p in abiertas]) or "Sin posiciones abiertas"
    diagnostico = (
        f"3 Traders ({len(abiertas)}/3 activos) | {activos_txt} | "
        f"Neto: ${pnl_total:+.2f} ({avance_pct:+.1f}% de ${META_SEMANAL_USD:.0f})"
    )
    autocritica = " | ".join(eventos[:3]) if eventos else "Observación activa (cero compras al azar)."
    veredicto = "Meta semanal alcanzada." if pnl_total >= META_SEMANAL_USD else "En seguimiento activo..."

    registro_aud = {
        "fecha": ahora_art().strftime("%Y-%m-%d %H:%M ART"),
        "semana": plan["semana_id"],
        "semaforo": semaforo,
        "factibilidad": factibilidad,
        "diagnostico": diagnostico,
        "autocritica": autocritica,
        "veredicto": veredicto,
    }

    log = plan.setdefault("auditoria_24h", [])
    log.insert(0, registro_aud)
    plan["auditoria_24h"] = log[:300]

    hist_aud = mem.setdefault("auditorias_historicas", [])
    if not any(x.get("fecha") == registro_aud["fecha"] and x.get("semana") == registro_aud["semana"] for x in hist_aud):
        hist_aud.insert(0, registro_aud)
    mem["auditorias_historicas"] = hist_aud[:1000]


# ==============================================================================
# 5. EXCEL EJECUTIVO (7 PESTAÑAS) + GRÁFICO
# ==============================================================================

def generar_excel_auditoria_semanal(plan: dict, mem: dict, info_mesa: dict, estado_traders: dict, m: dict) -> str:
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
        bottom=Side(style="thin", color="CBD5E1"),
    )

    def _estilar_encabezado(ws, headers, row_idx=1):
        ws.row_dimensions[row_idx].height = 24
        for col_i, h in enumerate(headers, start=1):
            c = ws.cell(row_idx, col_i, h)
            c.font = Font(name="Arial", size=9.5, bold=True, color="FFFFFF")
            c.fill = fill_hdr
            c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            c.border = borde

    abiertas_map = {p["symbol"]: p for p in m["abiertas"]}

    ws0 = wb.create_sheet("0_MATRIZ_CENTRAL_IA")
    h0 = [
        "Escritorio", "Opción Oro", "Moneda", "Respaldo Técnico", "Precio Vivo ($)",
        "Var 24h (%)", "Score", "Estado en Cartera", "Motivo Confirmado",
    ]
    _estilar_encabezado(ws0, h0)
    r0 = 2
    for tr in TRADERS_OPERATIVOS:
        st = estado_traders[tr]
        pos_tr = st["posicion"]
        ops_tr = st["candidatos_oro"]
        if not ops_tr:
            est_txt = f"ACTIVO EN {pos_tr['base']}" if pos_tr else "ESPERANDO RESPALDO"
            vals = [tr, "—", pos_tr["base"] if pos_tr else "EN GUARDIA", "Sin señal 100% confirmada", 0.0, 0.0, 0.0, est_txt, "Cero azar: aguardando confirmación de motores"]
            for ci, v in enumerate(vals, start=1):
                cell = ws0.cell(r0, ci, v)
                cell.border = borde
                cell.font = Font(name="Arial", size=9, italic=True)
            r0 += 1
            continue
        for idx_o, item in enumerate(ops_tr, start=1):
            sym = item["symbol"]
            est_c = f"OPERANDO ({abiertas_map[sym]['trader']})" if sym in abiertas_map else "SUPLENTE CONFIRMADA"
            vals = [
                tr, f"ORO #{idx_o}", item["base"], item["origen"], item["precio"],
                round(item["cambio_24h"], 2), item["score"], est_c, item["motivo"],
            ]
            for ci, v in enumerate(vals, start=1):
                cell = ws0.cell(r0, ci, v)
                cell.border = borde
                cell.font = Font(name="Arial", size=9, bold=(sym in abiertas_map))
                if sym in abiertas_map:
                    cell.fill = fill_ok
            r0 += 1

    ws1 = wb.create_sheet("1_CARTERA_3_TRADERS")
    h1 = [
        "Semana", "Trader Asignado", "Fecha Entrada", "Moneda", "Respaldo Origen",
        "Dictamen", "Capital ($)", "Precio Entrada", "Precio Objetivo",
        "Subida Esperada (%)", "Precio Actual", "Máximo Alcanzado", "Max Drawdown (%)",
        "Rend. Neto (%)", "PnL Neto ($)", "Gestión Stop / TP",
        "Veredicto Jefe", "Estado",
    ]
    _estilar_encabezado(ws1, h1)
    for idx_o, op in enumerate(mem.get("operaciones_historicas") or [], start=2):
        p_ent = safe_float(op.get("precio_entrada"))
        p_obj = safe_float(op.get("precio_objetivo"), p_ent * 1.20)
        sub_esp = round(((p_obj - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else RUNNER_OBJETIVO_PCT
        est_op = str(op.get("estado") or "ABIERTA")
        pnl_op = safe_float(op.get("pnl_neto_usd"))
        sl_v = STOP_TRADER_3_PCT if op.get("trader") == "TRADER_3" else STOP_TRADER_1_PCT
        row_vals = [
            op.get("semana", plan["semana_id"]), op.get("trader"), op.get("fecha_entrada"),
            op.get("moneda"), op.get("patron_origen"), op.get("dictamen", ""),
            safe_float(op.get("capital_usd")), p_ent, p_obj, sub_esp,
            safe_float(op.get("precio_actual")), safe_float(op.get("max_precio")),
            safe_float(op.get("max_drawdown_pct")), safe_float(op.get("rend_neto_pct")),
            pnl_op, f"SL {sl_v}% | TP1 +{TP1_PCT}%", "RESPALDO 100%", est_op,
        ]
        for ci, v in enumerate(row_vals, start=1):
            cell = ws1.cell(idx_o, ci, v)
            cell.border = borde
            cell.font = Font(name="Arial", size=9, bold=(est_op == "ABIERTA"))
            if est_op == "ABIERTA":
                cell.fill = fill_ok
            elif pnl_op < 0:
                cell.fill = fill_stop

    ws2 = wb.create_sheet("2_MESA_6_ASISTENTES")
    h2 = ["Ranking", "Motor / Carril", "Moneda", "Ruta", "Score", "Var 24h (%)", "Confirmada", "Precio Actual", "Detalle"]
    _estilar_encabezado(ws2, h2)
    r2 = 2
    grupos_mesa = [
        ("ROJO E2", info_mesa.get("mesa_roja", [])),
        ("TÁCTICO E1", info_mesa.get("mesa_tactico", [])),
        ("GANADORAS 2ª OLA", info_mesa.get("mesa_ganadoras", [])),
        ("VERDE E2", info_mesa.get("mesa_verde", [])),
    ]
    for carril_lbl, lista_c in grupos_mesa:
        for idx_m, item in enumerate(lista_c, start=1):
            vals = [
                idx_m, carril_lbl, item["base"], item["ruta_colores"], item["score"],
                round(item["cambio_24h"], 2), "SÍ" if item["operable"] else "NO",
                item["precio"], item["motivo"],
            ]
            for ci, v in enumerate(vals, start=1):
                cell = ws2.cell(r2, ci, v)
                cell.border = borde
                cell.font = Font(name="Arial", size=9)
                if item["operable"]:
                    cell.fill = fill_ok
            r2 += 1

    ws3 = wb.create_sheet("3_AUDITORIA_IA_24H")
    h3 = ["Fecha Auditoría", "Semana", "Semáforo Meta", "Factibilidad (%)", "Diagnóstico 3 Traders", "Eventos Ciclo", "Veredicto"]
    _estilar_encabezado(ws3, h3)
    for idx_a, a in enumerate(mem.get("auditorias_historicas", [])[:300], start=2):
        vals = [a.get("fecha"), a.get("semana"), a.get("semaforo"), a.get("factibilidad"), a.get("diagnostico"), a.get("autocritica"), a.get("veredicto")]
        for ci, v in enumerate(vals, start=1):
            cell = ws3.cell(idx_a, ci, v)
            cell.border = borde
            cell.font = Font(name="Arial", size=9)

    ws4 = wb.create_sheet("4_RESUMEN_CUOTA")
    h4 = ["Semana", "Capital Base ($)", "Meta Semanal ($)", "Ganancia Cerrada Neta ($)", "Ganancia Flotante Neta ($)", "Neto Total ($)", "Cumplimiento (%)", "Estado Semana"]
    _estilar_encabezado(ws4, h4)
    vals4 = [plan["semana_id"], CAPITAL_BASE_USD, META_SEMANAL_USD, m["pnl_cerrado"], m["pnl_flotante"], m["pnl_total"], m["avance_pct"], "ACTIVA"]
    for ci, v in enumerate(vals4, start=1):
        cell = ws4.cell(2, ci, v)
        cell.border = borde
        cell.font = Font(name="Arial", size=9.5, bold=True)
        cell.fill = fill_ok if m["pnl_total"] >= 0 else fill_warn

    ws5 = wb.create_sheet("5_AUTOPSIA_POST_CIERRE")
    h5 = ["Semana", "Trader", "Moneda", "Fecha Cierre", "PnL Cierre ($)", "Precio Cierre", "Máx Registrado", "Mín Registrado", "Var Máx (%)", "Dictamen Autopsia"]
    _estilar_encabezado(ws5, h5)
    for idx_c, c_item in enumerate(mem.get("cierres_historicos", []), start=2):
        vals5 = [c_item.get("semana"), c_item.get("trader"), c_item.get("moneda"), c_item.get("fecha_cierre"), c_item.get("pnl_cierre_usd"), c_item.get("precio_cierre"), c_item.get("max_registrado"), c_item.get("min_registrado"), c_item.get("var_max_pct"), c_item.get("dictamen_autopsia")]
        for ci, v in enumerate(vals5, start=1):
            cell = ws5.cell(idx_c, ci, v)
            cell.border = borde
            cell.font = Font(name="Arial", size=9)

    ws6 = wb.create_sheet("6_EVOLUCION_CEREBRO_IA")
    h6 = ["Bloque Evolutivo", "Parámetro / Regla", "Valor Calibrado", "Detalle"]
    _estilar_encabezado(ws6, h6)
    parametros = [
        ("PARAMETRO_OPERATIVO", "capital_base_usd", CAPITAL_BASE_USD, "3 Traders x $1,166.67 en equipo"),
        ("PARAMETRO_OPERATIVO", "meta_semanal_usd", META_SEMANAL_USD, "Objetivo semanal neto conjunto"),
        ("RELOJ_OBSERVACION", "frecuencia_interna_seg", PAUSA_OBSERVACION_SEG, "Pausa entre observaciones"),
        ("GATILLO_COMPRA", "max_compresion_24h_pct", MAX_COMPRESION_24H_PCT, "Ventana de compresión/maduración previa"),
        ("GATILLO_COMPRA", "min_pulso_1m_pct", MIN_PULSO_1M_GATILLO_PCT, "Pulso mínimo de corto plazo para gatillo"),
    ]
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


def generar_grafico_semanal(plan: dict, m: dict, filename: str = GRAFICO_SEMANAL_FILE) -> str | None:
    abiertas = m["abiertas"]
    pnl_cer = m["pnl_cerrado"]
    pnl_flo = m["pnl_flotante"]
    pnl_tot = m["pnl_total"]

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

    labels_t = [f"{p['trader']}\n{p['base']}" for p in abiertas] or ["En guardia"]
    rends_t = [safe_float(p.get("rend_neto_pct")) for p in abiertas] or [0.0]
    cols_t = ["#38BDF8" if r >= 0 else "#F97316" for r in rends_t]
    bars2 = ax2.bar(labels_t, rends_t, color=cols_t, width=0.45)
    ax2.axhline(0, color="#64748B", linewidth=0.8)
    ax2.set_title("RENDIMIENTO NETO 3 TRADERS (%)", color="#F8FAFC", fontsize=9.5, fontweight="bold")
    for b, r in zip(bars2, rends_t):
        ax2.text(b.get_x() + b.get_width() / 2.0, r, f"{r:+.2f}%", ha="center", va="bottom", color="#F8FAFC", fontsize=8, fontweight="bold")

    plt.tight_layout()
    plt.savefig(filename, dpi=220, facecolor=fig.get_facecolor())
    plt.close()
    return filename


# ==============================================================================
# 6. ENTREGA EN TELEGRAM + ORQUESTADOR PRINCIPAL
# ==============================================================================

def _credenciales_telegram() -> tuple[str, str, int | None]:
    token = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or TELEGRAM_BOT_TOKEN or "").strip()
    chat_id = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or TELEGRAM_CHAT_ID or "").strip()
    raw_tid = (
        os.getenv("TOPIC_ID_SEMANAL")
        or os.getenv("TELEGRAM_TOPIC_ID")
        or os.getenv("TOPIC_ID_CENTRAL")
        or TELEGRAM_TOPIC_ID
        or ""
    ).strip()
    tid = int(raw_tid) if raw_tid.isdigit() else None
    return token, chat_id, tid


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
    token, chat_id, thread_id = _credenciales_telegram()
    if not token or not chat_id or not texto:
        print(f"[TG WARN] sendMessage omitido (token={bool(token)}, chat_id={bool(chat_id)}, texto={bool(texto)})")
        return
    url = f"{TELEGRAM_API_BASE}{token}/sendMessage"
    for parte in _dividir_texto(texto, max_len=3800):
        payload = {"chat_id": chat_id, "text": parte, "parse_mode": "HTML", "disable_web_page_preview": True}
        if thread_id is not None:
            payload["message_thread_id"] = thread_id
        try:
            resp = requests.post(url, json=payload, timeout=15)
            r = resp.json() if resp.content else {}
            if r.get("ok"):
                print(f"[TG OK] sendMessage thread={thread_id}")
            else:
                desc = str(r.get("description", ""))
                print(f"[TG ERR] sendMessage thread={thread_id}: {desc}")
                if thread_id is not None and ("thread not found" in desc.lower() or "topic" in desc.lower()):
                    payload.pop("message_thread_id", None)
                    resp2 = requests.post(url, json=payload, timeout=15)
                    print(f"[TG RETRY] sendMessage sin thread -> {resp2.status_code}")
        except Exception as e:
            print(f"[TG EXC] sendMessage: {e}")


def _enviar_foto_telegram(ruta_img: str, caption: str):
    token, chat_id, thread_id = _credenciales_telegram()
    if not token or not chat_id or not ruta_img or not os.path.exists(ruta_img):
        print(f"[TG WARN] sendPhoto omitido (img_exists={os.path.exists(ruta_img) if ruta_img else False})")
        return
    url = f"{TELEGRAM_API_BASE}{token}/sendPhoto"
    data = {"chat_id": chat_id, "caption": caption[:1020], "parse_mode": "HTML"}
    if thread_id is not None:
        data["message_thread_id"] = thread_id
    try:
        with open(ruta_img, "rb") as f:
            resp = requests.post(url, data=data, files={"photo": f}, timeout=30)
            r = resp.json() if resp.content else {}
            if r.get("ok"):
                print(f"[TG OK] sendPhoto thread={thread_id}")
            else:
                desc = str(r.get("description", ""))
                print(f"[TG ERR] sendPhoto thread={thread_id}: {desc}")
                if thread_id is not None and ("thread not found" in desc.lower() or "topic" in desc.lower()):
                    data.pop("message_thread_id", None)
                    f.seek(0)
                    resp2 = requests.post(url, data=data, files={"photo": f}, timeout=30)
                    print(f"[TG RETRY] sendPhoto sin thread -> {resp2.status_code}")
    except Exception as e:
        print(f"[TG EXC] sendPhoto: {e}")


def _enviar_documento_telegram(ruta_doc: str, caption: str):
    token, chat_id, thread_id = _credenciales_telegram()
    if not token or not chat_id or not ruta_doc or not os.path.exists(ruta_doc):
        print(f"[TG WARN] sendDocument omitido (doc_exists={os.path.exists(ruta_doc) if ruta_doc else False})")
        return
    url = f"{TELEGRAM_API_BASE}{token}/sendDocument"
    data = {"chat_id": chat_id, "caption": caption[:1020], "parse_mode": "HTML"}
    if thread_id is not None:
        data["message_thread_id"] = thread_id
    try:
        with open(ruta_doc, "rb") as f:
            resp = requests.post(url, data=data, files={"document": f}, timeout=40)
            r = resp.json() if resp.content else {}
            if r.get("ok"):
                print(f"[TG OK] sendDocument thread={thread_id}")
            else:
                desc = str(r.get("description", ""))
                print(f"[TG ERR] sendDocument thread={thread_id}: {desc}")
                if thread_id is not None and ("thread not found" in desc.lower() or "topic" in desc.lower()):
                    data.pop("message_thread_id", None)
                    f.seek(0)
                    resp2 = requests.post(url, data=data, files={"document": f}, timeout=40)
                    print(f"[TG RETRY] sendDocument sin thread -> {resp2.status_code}")
    except Exception as e:
        print(f"[TG EXC] sendDocument: {e}")


def construir_bloque_1_bandejas(plan: dict, estado_traders: dict, m: dict) -> str:
    ts = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    lineas = [
        "<b>MESA DE 3 TRADERS • ESTADO Y RADAR (BLOQUE 1/3)</b>",
        f"<code>{ts}</code> | Semana <code>{html.escape(plan['semana_id'])}</code> | Activos: <b>{m['num_abiertas']}/3</b>",
        "",
    ]
    for tr in TRADERS_OPERATIVOS:
        st = estado_traders[tr]
        pos = st["posicion"]
        ops = st["candidatos_oro"]
        lineas.append(f"<b>⚡ {tr} ({st['perfil']})</b>")
        if pos:
            lineas.append(
                f"   • <b>ACTIVO en {html.escape(pos['base'])}</b> ({safe_float(pos.get('rend_neto_pct')):+.2f}% | "
                f"${safe_float(pos.get('pnl_neto_usd')):+.2f})"
            )
            if ops:
                extras = ", ".join(html.escape(x["base"]) for x in ops)
                lineas.append(f"   • Radar (sin abrir): <code>{extras}</code>")
        else:
            if ops:
                for idx, op in enumerate(ops, start=1):
                    lineas.append(
                        f"   {idx}. <b>{html.escape(op['base'])}</b> — {formatear_precio(op['precio'])} "
                        f"(<b>{op['cambio_24h']:+.1f}%</b>) | {html.escape(op['origen'])}"
                    )
            else:
                lineas.append("   • En guardia (sin moneda con respaldo 100% confirmado).")
        lineas.append("")

    comp = plan.get("seguimiento_compresion") or []
    if comp:
        resumen_comp = ", ".join(f"{html.escape(c['base'])} ({c['cambio_24h']:+.1f}%)" for c in comp[:6])
        lineas.append(f"🔎 <b>Lista para explotar (compresión):</b> <code>{resumen_comp}</code>")

    return "\n".join(lineas).strip()


def construir_bloque_2_traders(plan: dict, eventos: list, m: dict) -> str:
    abiertas = m["abiertas"]
    pnl_total = m["pnl_total"]
    avance_pct = m["avance_pct"]

    lineas = [
        "<b>EJECUCIÓN 3 TRADERS EN EQUIPO • BLOQUE 2/3</b>",
        f"Semana <code>{html.escape(plan['semana_id'])}</code> | Neto: <b>${pnl_total:+.2f}</b> ({avance_pct:+.1f}% de ${META_SEMANAL_USD:.0f})",
        "",
    ]
    for tr in TRADERS_OPERATIVOS:
        pos = next((p for p in abiertas if p["trader"] == tr), None)
        if pos:
            lineas.append(
                f"• <b>{tr}</b> → <b>{html.escape(pos['base'])}</b> | "
                f"Ent {formatear_precio(pos['precio_entrada'])} → Act {formatear_precio(pos['precio_actual'])} "
                f"(<b>{pos.get('rend_neto_pct', 0.0):+.2f}%</b> | ${pos.get('pnl_neto_usd', 0.0):+.2f})"
            )
        else:
            lineas.append(f"• <b>{tr}</b> → <i>En guardia (esperando respaldo 100% confirmado)</i>")

    if eventos:
        lineas.append("\n<b>MOVIMIENTOS DEL BLOQUE</b>")
        for ev in eventos[:8]:
            lineas.append(f"• {html.escape(ev)}")

    return "\n".join(lineas)


def entregar_reporte_completo_3_bloques(plan: dict, estado_traders: dict, eventos: list, ruta_excel: str, m: dict):
    bloque_1 = construir_bloque_1_bandejas(plan, estado_traders, m)
    bloque_2 = construir_bloque_2_traders(plan, eventos, m)
    img_path = generar_grafico_semanal(plan, m)

    _enviar_mensaje_telegram(bloque_1)
    if img_path:
        _enviar_foto_telegram(
            img_path,
            f"<b>CUOTA Y 3 TRADERS • {html.escape(plan['semana_id'])}</b> | <code>{ahora_art().strftime('%Y-%m-%d %H:%M ART')}</code>",
        )
    _enviar_mensaje_telegram(bloque_2)
    _enviar_documento_telegram(
        ruta_excel,
        f"<b>AUDITORÍA SEMANAL • BLOQUE 3/3</b>\n"
        f"Neto: <b>${m['pnl_total']:+.2f}</b> | Cerrado: ${m['pnl_cerrado']:+.2f} | Flotante: ${m['pnl_flotante']:+.2f} "
        f"(<code>{os.path.basename(ruta_excel)}</code>).",
    )


def ejecutar_ciclo_2_traders(enviar_a_telegram: bool = True) -> dict:
    sem_id = id_semana_actual()
    mem = cargar_memoria_aprendizaje()
    plan_raw = cargar_json(PLAN_2_TRADERS_FILE)
    plan = sanitizar_y_reconstruir_plan(plan_raw, mem, sem_id)

    if plan.get("semana_id") != sem_id:
        for c_prev in plan.get("cierres", []):
            registrar_en_memoria(mem, c_prev, plan.get("semana_id", sem_id), es_cierre=True)
        plan["semana_id"] = sem_id
        plan["capital_total_usd"] = CAPITAL_BASE_USD
        plan["cierres"] = []

    session = crear_sesion_binance()
    precios_previos = {}
    eventos_acumulados = []
    info_mesa = {"bandejas": {}, "mesa_roja": [], "mesa_tactico": [], "mesa_ganadoras": [], "mesa_verde": []}
    ultimo_mkt = {}

    total_ciclos = max(1, CICLOS_OBSERVACION_1M)
    for minuto_idx in range(1, total_ciclos + 1):
        mapa_mkt = obtener_mercado_binance(session)
        if not mapa_mkt:
            if minuto_idx < total_ciclos:
                time.sleep(PAUSA_OBSERVACION_SEG)
            continue

        ultimo_mkt = mapa_mkt
        info_mesa = construir_bandejas_3_traders(mapa_mkt)
        plan["bandejas_oro"] = {
            tr: [x["base"] for x in info_mesa["bandejas"].get(tr, [])]
            for tr in TRADERS_OPERATIVOS
        }

        eventos_minuto = gestionar_posiciones_3_traders(plan, mem, mapa_mkt)
        nuevas_minuto = elegir_y_ejecutar_3_traders(plan, mem, info_mesa["bandejas"], precios_previos, mapa_mkt)

        avisos_instante = [
            f"⚡ {n['trader']} ejecutó {n['base']} @ {formatear_precio(n['precio_entrada'])} ({n['carril']})"
            for n in nuevas_minuto
        ] + eventos_minuto

        if avisos_instante:
            eventos_acumulados.extend(avisos_instante)
            if enviar_a_telegram and minuto_idx < total_ciclos:
                _enviar_mensaje_telegram(
                    f"<b>EJECUCIÓN EN VIVO (CICLO {minuto_idx}/{total_ciclos})</b>\n"
                    + "\n".join(f"• {html.escape(a)}" for a in avisos_instante)
                )

        precios_previos = {sym: d["precio"] for sym, d in mapa_mkt.items()}
        if minuto_idx < total_ciclos:
            time.sleep(PAUSA_OBSERVACION_SEG)

    estado_traders = obtener_estado_traders(plan, info_mesa["bandejas"])
    m = calcular_metricas_plan(plan)

    registrar_auditoria_24h(plan, mem, eventos_acumulados, m)
    guardar_json(PLAN_2_TRADERS_FILE, plan)
    guardar_json(HISTORIAL_APRENDIZAJE_FILE, mem)
    actualizar_cuaderno_aprendizaje(plan, mem, info_mesa, ultimo_mkt)

    ruta_excel = generar_excel_auditoria_semanal(plan, mem, info_mesa, estado_traders, m)

    if enviar_a_telegram:
        entregar_reporte_completo_3_bloques(plan, estado_traders, eventos_acumulados, ruta_excel, m)

    return {
        "plan": plan,
        "memoria": mem,
        "bandejas": info_mesa["bandejas"],
        "excel": ruta_excel,
    }


if __name__ == "__main__":
    resultado = ejecutar_ciclo_2_traders(enviar_a_telegram=True)
    print(f"Ciclo completado | Excel generado: {resultado['excel']}")
