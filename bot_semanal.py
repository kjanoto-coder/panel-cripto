#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
GESTOR OPERATIVO + AUDITORÍA SEMANAL V6.1 (CERO RE-INVESTIGACIÓN + ANTI-DUPLICADOS)
- Consume directamente las decisiones cerradas de 'reporte_ia_pre_explosion.json' (V7.3):
  * TRADER_ROJO (Explosión Diaria, hasta 2 balas): opera SOLO 'top_2_compra_real' (100% alineadas en 15m).
    Si no hay gatillo 100% real, espera sin abrir al azar y vigila 'top_5_urgencia'.
  * TRADER_VERDE (Compra Fuera del Radar): opera SOLO 'top_verde' en base (-4.5% <= var 24h <= +7.5%)
    que no estén marcadas como DESCARTAR en Etapa 2, con su pauta estimada de días ('ventana_tiempo_est').
- Etiquetas diferenciadas para monedas en espera:
  * 🟢 BASE FUERA RADAR (lista para compra temprana)
  * ⛔ DESCARTADA E2 (descartada por el filtro histórico de Etapa 2)
  * 📉 CAYENDO / ESPERA (retroceso diario < -4.5%)
  * ⛔ EXTENDIDA / ESPERA (ya subió > +7.5% en 24h, anti-FOMO)
- Blindaje anti-duplicados: reconstruye posiciones abiertas reales desde 'historial_aprendizaje_traders.json'
  si falta 'plan_2_traders.json' y limpia filas repetidas congeladas.
- Excluye acciones tokenizadas (bStocks terminadas en B) y valida precio vivo en Binance Spot.
"""

import os
import re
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
TELEGRAM_TOPIC_ID = (os.getenv("TOPIC_ID_SEMANAL") or "18574").strip()

TELEGRAM_API_BASE = "https://api.telegram.org/bot"
BINANCE_API_BASES = [
    "https://api.binance.com",
    "https://data-api.binance.vision"
]

# Fuentes conectadas del ecosistema
REPORTE_IA_PRE_EXPLOSION_FILE = "reporte_ia_pre_explosion.json"
CEREBRO_MATRIZ_FILE = "cerebro_matriz_central.json"
HISTORIAL_PERLAS_FILE = "historial_perlas.json"
HISTORIAL_GANADORAS_FILE = "historial_ganadoras.json"
REPORTE_IA_TACTICO_FILE = "reporte_ia_tactico.json"
REPORTE_IA_GANADORAS_FILE = "reporte_ia_ganadoras.json"
EXCEL_PRE_EXPLOSION_FILE = "AUDITORIA_PRE_EXPLOSION.xlsx"

# Archivos propios del Gestor Semanal
PLAN_2_TRADERS_FILE = "plan_2_traders.json"
HISTORIAL_APRENDIZAJE_FILE = "historial_aprendizaje_traders.json"
EXCEL_AUDITORIA_SEMANAL_FILE = "AUDITORIA_SEMANAL_PRUEBA.xlsx"
GRAFICO_SEMANAL_FILE = "resumen_cuota_semanal.png"

TRADERS_OPERATIVOS = ["TRADER_VERDE", "TRADER_ROJO"]
CAPITAL_BASE_USD = 3500.0
META_SEMANAL_USD = 600.0
COMISION_SPOT_PCT = 0.20

# Cupos máximos simultáneos (evita sobreoperar o abrir repetidas)
MAX_POSICIONES_TRADER_ROJO = 2    # Hasta 2 balas 100% alineadas (50% / 50% del capital Rojo)
MAX_POSICIONES_TRADER_VERDE = 1   # 1 acumulación temprana fuera de radar en base

STOP_TRADER_VERDE_PCT = -4.20
STOP_TRADER_ROJO_PCT = -3.50
TP1_PCT = 8.0
TP2_PCT = 15.0
RUNNER_OBJETIVO_PCT = 20.0

MIN_VOL_24H_USD = 400_000.0
MAX_DESVIO_ENTRADA_ROJO_PCT = 2.8
MAX_SUBIDA_24H_VERDE_PCT = 7.5
MAX_SUBIDA_24H_ROJO_PCT = 11.5
MIN_VAR_24H_OPERABLE_PCT = -4.5

TOKENS_EXCLUIDOS = {
    "USDT", "USDC", "FDUSD", "TUSD", "BUSD", "USDP", "DAI",
    "EUR", "AEUR", "EURI", "PAXG", "XAUT", "WBTC", "WBETH",
    "USD1", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "MVLLB", "USARB", "QNTB", "LITEB", "CRDOB", "CBRSB", "SOXLB", "SOXSB",
    "SHAZB", "DJTB", "UVXYB", "ALABB", "SKDDB", "AAOIB", "AAPLB", "SNXXB", "MSTRB",
    "IRENB", "BMNRB", "MINIMAXB", "CRWDB"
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
    # Bloqueo de acciones tokenizadas (bStocks terminadas en B)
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
# 1. CONSUMO DIRECTO DE ETAPA 2 (SIN RE-INVESTIGAR NI RE-FILTRAR)
# ==============================================================================

def _extraer_dias_ventana(ventana_txt: str) -> int:
    m = re.search(r"(\d+)", str(ventana_txt or ""))
    if m:
        return max(1, min(14, int(m.group(1))))
    return 4


def cargar_decisiones_pre_explosion(mapa_mkt: dict) -> dict:
    """
    Lee directamente el resultado ya mastificado por 'bot_pre_explosion.py' (V7.3):
    - top_2_compra_real: 1 o 2 monedas Rojas 100% alineadas en 15m -> TRADER_ROJO
    - top_5_urgencia: 5 Rojas por urgencia hoy/mañana -> Mesa de seguimiento Rojo
    - top_10_rojas: 10 Rojas comprimidas -> Catálogo Rojo
    - top_verde: Monedas Verdes recién nacidas/graduadas en suelo -> TRADER_VERDE
    """
    rep_e2 = cargar_json(REPORTE_IA_PRE_EXPLOSION_FILE)
    caida_libre = {
        normalizar_symbol(x) for x in (rep_e2.get("perdedoras_caida_libre") or [])
        if es_spot_valida(x)
    }

    def _preparar_rojo(lista_raw: list, es_compra_real: bool) -> list:
        out = []
        vistos = set()
        for idx, it in enumerate(lista_raw or [], start=1):
            if not isinstance(it, dict):
                continue
            sym = normalizar_symbol(it.get("symbol") or it.get("ticker"))
            if not es_spot_valida(sym) or sym in vistos or sym in caida_libre:
                continue
            vistos.add(sym)
            mkt = mapa_mkt.get(sym, {})
            precio_vivo = safe_float(mkt.get("precio") or it.get("precio_actual") or it.get("precio_entrada_sug"))
            p_sug = safe_float(it.get("precio_entrada_sug") or it.get("precio_actual") or precio_vivo, precio_vivo)
            var_24h = safe_float(mkt.get("cambio_24h") if mkt else it.get("subida_24h_dia_pct"))
            vol_24h = safe_float(mkt.get("vol_24h") if mkt else safe_float(it.get("vol_24h_m")) * 1e6)
            if precio_vivo <= 0 or vol_24h < MIN_VOL_24H_USD:
                continue

            desvio_pct = round(((precio_vivo - p_sug) / p_sug) * 100.0, 2) if p_sug > 0 else 0.0
            en_rango_entrada = (
                MIN_VAR_24H_OPERABLE_PCT <= var_24h <= MAX_SUBIDA_24H_ROJO_PCT
                and -2.5 <= desvio_pct <= MAX_DESVIO_ENTRADA_ROJO_PCT
            )
            compra_100 = bool(es_compra_real or it.get("compra_real_100")) and en_rango_entrada

            if compra_100:
                etiqueta_r = "🎯 COMPRA REAL 100%"
            elif var_24h < MIN_VAR_24H_OPERABLE_PCT:
                etiqueta_r = "📉 CAYENDO / VIGILAR"
            elif idx <= 5:
                etiqueta_r = "🔥 URGENCIA TOP 5"
            else:
                etiqueta_r = "👁️ COMPRIMIDA"

            out.append({
                "rank": idx,
                "symbol": sym,
                "base": sym[:-4],
                "trader": "TRADER_ROJO",
                "precio": precio_vivo,
                "precio_sug": p_sug,
                "stop_loss_sug": safe_float(it.get("stop_loss_sug"), round(precio_vivo * 0.965, 8)),
                "tp1_sug": safe_float(it.get("tp1_sug"), round(precio_vivo * 1.08, 8)),
                "cambio_24h": var_24h,
                "desvio_pct": desvio_pct,
                "score": safe_float(it.get("score_potencial_99") or it.get("prob_rojo_pct"), 80.0),
                "blindaje": safe_int(it.get("prob_rojo_pct") or it.get("prob_ia_e1"), 80),
                "ruta_colores": str(it.get("ruta_colores_txt") or "🟢->🟡->🔴"),
                "gatillo_ok": compra_100,
                "aprobada_jefe": compra_100,
                "etiqueta": etiqueta_r,
                "dias_estimados": 1,
                "motivo": str(it.get("motivo_15m") or it.get("estado_embudo") or "Roja comprimida"),
            })
        return out

    def _preparar_verde(lista_raw: list, es_amarillo: bool = False) -> list:
        out = []
        vistos = set()
        for idx, it in enumerate(lista_raw or [], start=1):
            if not isinstance(it, dict):
                continue
            sym = normalizar_symbol(it.get("symbol") or it.get("ticker"))
            if not es_spot_valida(sym) or sym in vistos or sym in caida_libre:
                continue
            vistos.add(sym)
            mkt = mapa_mkt.get(sym, {})
            precio_vivo = safe_float(mkt.get("precio") or it.get("precio_actual") or it.get("precio_verde"))
            p_verde = safe_float(it.get("precio_verde") or precio_vivo, precio_vivo)
            var_24h = safe_float(mkt.get("cambio_24h") if mkt else it.get("subida_24h_dia_pct"))
            vol_24h = safe_float(mkt.get("vol_24h") if mkt else safe_float(it.get("vol_24h_m")) * 1e6)
            if precio_vivo <= 0 or vol_24h < MIN_VOL_24H_USD:
                continue

            ret_verde = round(((precio_vivo - p_verde) / p_verde) * 100.0, 2) if p_verde > 0 else 0.0
            cat_hist = str(it.get("catalogo_historico") or "Base 1D")
            descartada_e2 = "DESCARTAR" in cat_hist.upper()

            prio_v = safe_int(it.get("prioridad_verde_pct") or it.get("prob_ia_e1"), 75)
            ventana_txt = str(it.get("ventana_tiempo_est") or "2-4 días")
            dias_est = _extraer_dias_ventana(ventana_txt)

            # Prohibido comprar Verde si Etapa 2 la descartó, si cae < -4.5% o si subió > +7.5% (anti-FOMO)
            en_base_sana = (
                not descartada_e2
                and MIN_VAR_24H_OPERABLE_PCT <= var_24h <= MAX_SUBIDA_24H_VERDE_PCT
                and -3.5 <= ret_verde <= 5.5
            )
            aprobada = en_base_sana and prio_v >= 72

            if aprobada:
                etiqueta_v = "🟡 RESORTE PISO" if es_amarillo else "🟢 BASE FUERA RADAR"
            elif descartada_e2:
                etiqueta_v = "⛔ DESCARTADA E2"
            elif var_24h < MIN_VAR_24H_OPERABLE_PCT:
                etiqueta_v = "📉 CAYENDO / ESPERA"
            else:
                etiqueta_v = "⛔ EXTENDIDA / ESPERA"

            out.append({
                "rank": idx,
                "symbol": sym,
                "base": sym[:-4],
                "trader": "TRADER_VERDE",
                "precio": precio_vivo,
                "precio_sug": p_verde,
                "cambio_24h": var_24h,
                "desvio_pct": ret_verde,
                "score": float(prio_v),
                "blindaje": prio_v,
                "ruta_colores": str(it.get("ruta_colores_txt") or ("🟢->🟡" if es_amarillo else "🟢")),
                "gatillo_ok": aprobada,
                "aprobada_jefe": aprobada,
                "etiqueta": etiqueta_v,
                "dias_estimados": dias_est,
                "ventana_txt": ventana_txt,
                "motivo": f"Fuera de Radar ({ventana_txt}) | 24h {var_24h:+.1f}% | {cat_hist}",
            })
        return out

    compra_real_2 = _preparar_rojo(rep_e2.get("top_2_compra_real") or [], es_compra_real=True)
    urgencia_5 = _preparar_rojo(rep_e2.get("top_5_urgencia") or rep_e2.get("top_5_operar") or [], es_compra_real=False)
    rojas_10 = _preparar_rojo(rep_e2.get("top_10_rojas") or rep_e2.get("top_10_potencial") or [], es_compra_real=False)

    # Fusionar manteniendo prioridad: Compra Real (1-2) -> Urgencia (Top 5) -> Comprimidas (Top 10)
    mesa_roja = []
    seen_r = set()
    for grupo in (compra_real_2, urgencia_5, rojas_10):
        for item in grupo:
            if item["symbol"] not in seen_r:
                seen_r.add(item["symbol"])
                item["rank"] = len(mesa_roja) + 1
                mesa_roja.append(item)

    mesa_verde = _preparar_verde(rep_e2.get("top_verde") or [], es_amarillo=False)
    if len(mesa_verde) < 5:
        extra_ama = _preparar_verde(rep_e2.get("top_amarillo") or [], es_amarillo=True)
        seen_v = {x["symbol"] for x in mesa_verde}
        for item in extra_ama:
            if item["symbol"] not in seen_v:
                seen_v.add(item["symbol"])
                item["rank"] = len(mesa_verde) + 1
                mesa_verde.append(item)
            if len(mesa_verde) >= 10:
                break

    return {
        "compra_real_2": [x for x in mesa_roja if x["aprobada_jefe"]][:MAX_POSICIONES_TRADER_ROJO],
        "top10_rojo": mesa_roja[:10],
        "top10_verde": mesa_verde[:10],
        "diagnostico_e2": str(rep_e2.get("diagnostico_ia") or ""),
    }


# ==============================================================================
# 2. MEMORIA BLINDADA ANTI-DUPLICADOS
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
    """
    Si 'plan_2_traders.json' no persistió en GitHub Actions, reconstruye las posiciones
    abiertas desde 'historial_aprendizaje_traders.json' y deduplica operaciones repetidas
    para que nunca haya más de 2 posiciones abiertas en TRADER_ROJO y 1 en TRADER_VERDE.
    """
    if not plan:
        plan = {
            "semana_id": sem_id,
            "capital_total_usd": CAPITAL_BASE_USD,
            "posiciones": [],
            "cierres": [],
            "auditoria_24h": list(mem.get("auditorias_historicas", []))[:300],
        }

    # Limpiar duplicados históricos congelados en memoria (dejar 1 abierta por moneda/trader)
    ops_hist = mem.get("operaciones_historicas", [])
    ops_limpias = []
    abiertas_por_clave = {}
    for op in ops_hist:
        sym = normalizar_symbol(op.get("moneda"))
        if not es_spot_valida(sym):
            continue
        op["moneda"] = sym[:-4]
        est = str(op.get("estado") or "ABIERTA").upper()
        if est == "ABIERTA":
            clave = f"{op.get('trader')}|{sym}"
            if clave not in abiertas_por_clave:
                abiertas_por_clave[clave] = op
                ops_limpias.append(op)
        else:
            ops_limpias.append(op)
    mem["operaciones_historicas"] = ops_limpias

    if not plan.get("posiciones") and abiertas_por_clave:
        reconstruidas = []
        for op in list(abiertas_por_clave.values()):
            tr = str(op.get("trader") or "TRADER_VERDE")
            sym = normalizar_symbol(op.get("moneda"))
            p_ent = safe_float(op.get("precio_entrada"))
            if p_ent <= 0:
                continue
            reconstruidas.append({
                "op_id": op.get("op_id") or f"{tr}|{sym}|{op.get('fecha_entrada')}",
                "trader": tr,
                "carril": "ROJO" if tr == "TRADER_ROJO" else "VERDE",
                "symbol": sym,
                "base": sym[:-4],
                "capital_usd": safe_float(op.get("capital_usd"), CAPITAL_BASE_USD / 2.0),
                "precio_entrada": p_ent,
                "precio_objetivo": safe_float(op.get("precio_objetivo"), round(p_ent * 1.20, 8)),
                "precio_actual": safe_float(op.get("precio_actual"), p_ent),
                "max_precio": safe_float(op.get("max_precio"), p_ent),
                "min_cierre": safe_float(op.get("min_cierre"), p_ent),
                "max_drawdown_pct": safe_float(op.get("max_drawdown_pct"), 0.0),
                "rend_neto_pct": safe_float(op.get("rend_neto_pct"), -COMISION_SPOT_PCT),
                "pnl_neto_usd": safe_float(op.get("pnl_neto_usd"), 0.0),
                "stop_pct": STOP_TRADER_ROJO_PCT if tr == "TRADER_ROJO" else STOP_TRADER_VERDE_PCT,
                "tp1_alcanzado": False,
                "tp2_alcanzado": False,
                "fecha_entrada": str(op.get("fecha_entrada") or ahora_art().strftime("%Y-%m-%d %H:%M ART")),
                "dias_objetivo": 1 if tr == "TRADER_ROJO" else 4,
                "motivo_entrada": str(op.get("dictamen") or ""),
                "estado": "ABIERTA",
            })
        ab_rojo = [x for x in reconstruidas if x["trader"] == "TRADER_ROJO"][-MAX_POSICIONES_TRADER_ROJO:]
        ab_verde = [x for x in reconstruidas if x["trader"] == "TRADER_VERDE"][-MAX_POSICIONES_TRADER_VERDE:]
        plan["posiciones"] = ab_rojo + ab_verde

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
# 3. ASIGNACIÓN DE TRADERS (SIN RE-FILTRAR) + GESTIÓN EN VIVO
# ==============================================================================

def jefe_asignar_traders(plan: dict, mem: dict, decisiones: dict) -> list:
    posiciones = plan.get("posiciones", [])
    abiertas = [p for p in posiciones if p.get("estado") == "ABIERTA"]
    simbolos_activos = {p["symbol"] for p in abiertas}

    abiertas_rojo = [p for p in abiertas if p["trader"] == "TRADER_ROJO"]
    abiertas_verde = [p for p in abiertas if p["trader"] == "TRADER_VERDE"]

    cap_mitad = round(safe_float(plan.get("capital_total_usd", CAPITAL_BASE_USD)) / 2.0, 2)
    cap_bala_roja = round(cap_mitad / MAX_POSICIONES_TRADER_ROJO, 2)
    nuevas_entradas = []

    # 1. TRADER_ROJO (Explosión Diaria): hasta 2 balas SOLO de 'top_2_compra_real' (100% alineadas)
    cupos_rojo = max(0, MAX_POSICIONES_TRADER_ROJO - len(abiertas_rojo))
    if cupos_rojo > 0:
        for cand_r in decisiones.get("compra_real_2", []):
            if cupos_rojo <= 0:
                break
            if cand_r["symbol"] in simbolos_activos or not cand_r["aprobada_jefe"]:
                continue
            p_ent = cand_r["precio"]
            ts_ent = ahora_art().strftime("%Y-%m-%d %H:%M ART")
            pos_r = {
                "op_id": f"TRADER_ROJO|{cand_r['symbol']}|{ts_ent}",
                "trader": "TRADER_ROJO",
                "carril": "ROJO",
                "symbol": cand_r["symbol"],
                "base": cand_r["base"],
                "capital_usd": cap_bala_roja,
                "precio_entrada": p_ent,
                "precio_objetivo": round(p_ent * (1.0 + RUNNER_OBJETIVO_PCT / 100.0), 8),
                "precio_actual": p_ent,
                "max_precio": p_ent,
                "min_cierre": p_ent,
                "max_drawdown_pct": 0.0,
                "rend_neto_pct": round(-COMISION_SPOT_PCT, 2),
                "pnl_neto_usd": round(-cap_bala_roja * (COMISION_SPOT_PCT / 100.0), 2),
                "stop_pct": STOP_TRADER_ROJO_PCT,
                "tp1_alcanzado": False,
                "tp2_alcanzado": False,
                "fecha_entrada": ts_ent,
                "dias_objetivo": 1,
                "motivo_entrada": cand_r["motivo"],
                "estado": "ABIERTA"
            }
            posiciones.append(pos_r)
            simbolos_activos.add(cand_r["symbol"])
            nuevas_entradas.append(pos_r)
            registrar_en_memoria(mem, pos_r, plan["semana_id"], es_cierre=False)
            cupos_rojo -= 1

    # 2. TRADER_VERDE (Compra Fuera del Radar): 1 posición en base sana (-4.5% <= var 24h <= +7.5%)
    if len(abiertas_verde) < MAX_POSICIONES_TRADER_VERDE:
        elegida_v = next(
            (c for c in decisiones.get("top10_verde", []) if c["aprobada_jefe"] and c["symbol"] not in simbolos_activos),
            None
        )
        if elegida_v:
            p_ent = elegida_v["precio"]
            ts_ent = ahora_art().strftime("%Y-%m-%d %H:%M ART")
            pos_v = {
                "op_id": f"TRADER_VERDE|{elegida_v['symbol']}|{ts_ent}",
                "trader": "TRADER_VERDE",
                "carril": "VERDE",
                "symbol": elegida_v["symbol"],
                "base": elegida_v["base"],
                "capital_usd": cap_mitad,
                "precio_entrada": p_ent,
                "precio_objetivo": round(p_ent * (1.0 + RUNNER_OBJETIVO_PCT / 100.0), 8),
                "precio_actual": p_ent,
                "max_precio": p_ent,
                "min_cierre": p_ent,
                "max_drawdown_pct": 0.0,
                "rend_neto_pct": round(-COMISION_SPOT_PCT, 2),
                "pnl_neto_usd": round(-cap_mitad * (COMISION_SPOT_PCT / 100.0), 2),
                "stop_pct": STOP_TRADER_VERDE_PCT,
                "tp1_alcanzado": False,
                "tp2_alcanzado": False,
                "fecha_entrada": ts_ent,
                "dias_objetivo": elegida_v["dias_estimados"],
                "motivo_entrada": elegida_v["motivo"],
                "estado": "ABIERTA"
            }
            posiciones.append(pos_v)
            simbolos_activos.add(elegida_v["symbol"])
            nuevas_entradas.append(pos_v)
            registrar_en_memoria(mem, pos_v, plan["semana_id"], es_cierre=False)

    plan["posiciones"] = posiciones
    return nuevas_entradas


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
            eventos.append(f"{p['trader']} ({p['base']}): TP1 +{TP1_PCT:.1f}% alcanzado -> Stop protegido en +0.50%.")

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
            eventos.append(f"{p['trader']} ({p['base']}): Cerrada ({rend_neto_pct:+.2f}% | ${pnl_neto_usd:+.2f}).")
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
    autocritica = " | ".join(eventos[:3]) if eventos else "Sin nuevas entradas ni cierres en el ciclo."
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
# 4. EXCEL EJECUTIVO (7 PESTAÑAS LIMPIAS SIN FILAS DUPLICADAS)
# ==============================================================================

def generar_excel_auditoria_semanal(plan: dict, mem: dict, mapa_mkt: dict, decisiones: dict) -> str:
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

    top10_rojo = decisiones.get("top10_rojo", [])
    top10_verde = decisiones.get("top10_verde", [])
    abiertas_map = {p["symbol"]: p for p in plan.get("posiciones", []) if p.get("estado") == "ABIERTA"}

    # 0_MATRIZ_CENTRAL_IA
    ws0 = wb.create_sheet("0_MATRIZ_CENTRAL_IA")
    h0 = [
        "Moneda", "Ruta Colores", "Precio Vivo ($)", "Var 24h (%)", "Carril Asignado",
        "Estado Operativo", "Ventana Estimada", "Estado en Cartera", "Dictamen Directo Etapa 2"
    ]
    _estilar_encabezado(ws0, h0)

    r0 = 2
    for item in top10_rojo + top10_verde:
        sym = item["symbol"]
        est_c = f"ABIERTA ({abiertas_map[sym]['trader']})" if sym in abiertas_map else ("LISTA COMPRA" if item["aprobada_jefe"] else "VIGILAR")
        vals = [
            item["base"], item["ruta_colores"], item["precio"], round(item["cambio_24h"], 2),
            f"CARRIL {item['trader'].replace('TRADER_', '')}", item["etiqueta"],
            f"~{item['dias_estimados']}d", est_c, item["motivo"]
        ]
        for ci, v in enumerate(vals, start=1):
            cell = ws0.cell(r0, ci, v)
            cell.border = borde
            cell.font = Font(name="Arial", size=9, bold=(sym in abiertas_map or item["aprobada_jefe"]))
            if sym in abiertas_map or item["aprobada_jefe"]:
                cell.fill = fill_ok
        r0 += 1

    # 1_CARTERA_3_TRADERS
    ws1 = wb.create_sheet("1_CARTERA_3_TRADERS")
    h1 = [
        "Semana", "Trader Asignado", "Fecha Entrada", "Moneda", "Patrón Origen",
        "Dictamen Etapa 2", "Capital ($)", "Precio Entrada", "Precio Objetivo",
        "Subida Esperada (%)", "Precio Actual", "Máximo Alcanzado", "Max Drawdown (%)",
        "Rend. Neto (%)", "PnL Neto ($)", "Gestión Stop / TP",
        "Veredicto Jefe", "Estado"
    ]
    _estilar_encabezado(ws1, h1)

    fuente_ops = mem.get("operaciones_historicas") or []
    for idx_o, op in enumerate(fuente_ops, start=2):
        p_ent = safe_float(op.get("precio_entrada"))
        p_obj = safe_float(op.get("precio_objetivo"), p_ent * 1.20)
        sub_esp = round(((p_obj - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else RUNNER_OBJETIVO_PCT
        est_op = str(op.get("estado") or "ABIERTA")
        pnl_op = safe_float(op.get("pnl_neto_usd"))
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
            pnl_op,
            f"SL {STOP_TRADER_VERDE_PCT if op.get('trader') == 'TRADER_VERDE' else STOP_TRADER_ROJO_PCT}% | TP1 +{TP1_PCT}%",
            "APROBADA JEFE",
            est_op
        ]
        for ci, v in enumerate(row_vals, start=1):
            cell = ws1.cell(idx_o, ci, v)
            cell.border = borde
            cell.font = Font(name="Arial", size=9, bold=(est_op == "ABIERTA"))
            if est_op == "ABIERTA":
                cell.fill = fill_ok
            elif pnl_op < 0:
                cell.fill = fill_stop

    # 2_MESA_6_ASISTENTES
    ws2 = wb.create_sheet("2_MESA_6_ASISTENTES")
    h2 = [
        "Ranking", "Carril", "Moneda", "Ruta Colores", "Etiqueta", "Score",
        "Var 24h (%)", "Gatillo OK", "Precio Actual", "Decisión Final", "Detalle Directo"
    ]
    _estilar_encabezado(ws2, h2)
    r2 = 2
    for carril_lbl, lista_c in [("ROJO", top10_rojo), ("VERDE", top10_verde)]:
        for item in lista_c:
            vals = [
                item["rank"], carril_lbl, item["base"], item["ruta_colores"],
                item["etiqueta"], item["score"], round(item["cambio_24h"], 2),
                "SÍ" if item["gatillo_ok"] else "NO", item["precio"],
                "APROBADA" if item["aprobada_jefe"] else "ESPERA", item["motivo"]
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
        "Diagnóstico Mesa + Traders", "Eventos Ciclo", "Veredicto Final Semana"
    ]
    _estilar_encabezado(ws3, h3)
    for idx_a, a in enumerate(mem.get("auditorias_historicas", [])[:300], start=2):
        vals = [
            a.get("fecha"), a.get("semana"), a.get("semaforo"),
            a.get("factibilidad"), a.get("diagnostico"), a.get("autocritica"), a.get("veredicto")
        ]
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
    for idx_c, c_item in enumerate(mem.get("cierres_historicos", []), start=2):
        vals5 = [
            c_item.get("semana"), c_item.get("trader"), c_item.get("moneda"),
            c_item.get("fecha_cierre"), c_item.get("pnl_cierre_usd"),
            c_item.get("precio_cierre"), c_item.get("max_registrado"),
            c_item.get("min_registrado"), c_item.get("var_max_pct"), c_item.get("dictamen_autopsia")
        ]
        for ci, v in enumerate(vals5, start=1):
            cell = ws5.cell(idx_c, ci, v)
            cell.border = borde
            cell.font = Font(name="Arial", size=9)

    # 6_EVOLUCION_CEREBRO_IA
    ws6 = wb.create_sheet("6_EVOLUCION_CEREBRO_IA")
    h6 = ["Bloque Evolutivo", "Parámetro / Regla", "Valor Calibrado", "Detalle"]
    _estilar_encabezado(ws6, h6)
    parametros = [
        ("PARAMETRO_OPERATIVO", "capital_base_usd", CAPITAL_BASE_USD, "50% Carril Rojo (2 balas) / 50% Carril Verde"),
        ("PARAMETRO_OPERATIVO", "meta_semanal_usd", META_SEMANAL_USD, "Objetivo semanal neto"),
        ("PARAMETRO_OPERATIVO", "stop_trader_rojo_pct", STOP_TRADER_ROJO_PCT, "Alineado con Etapa 2 V7.3"),
        ("PARAMETRO_OPERATIVO", "stop_trader_verde_pct", STOP_TRADER_VERDE_PCT, "Acumulación fuera de radar"),
        ("PARAMETRO_OPERATIVO", "tp1_pct", TP1_PCT, "Asegura breakeven +0.5% al tocar +8%"),
        ("REGLA_ANTI_FOMO", "max_subida_24h_verde_pct", MAX_SUBIDA_24H_VERDE_PCT, "Bloquea entradas tardías tras +7.5%"),
        ("REGLA_CERO_REINVESTIGACION", "fuente_unica", "reporte_ia_pre_explosion.json", "Consume top_2_compra_real y top_verde directo"),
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

    labels_t = [f"{p['trader'].replace('TRADER_', 'T_')}\n{p['base']}" for p in abiertas] or ["En espera"]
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
# 5. ENTREGA EN TELEGRAM (3 BLOQUES ORDENADOS)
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


def construir_bloque_1_mesa(plan: dict, decisiones: dict) -> str:
    ts = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    top10_rojo = decisiones.get("top10_rojo", [])
    top10_verde = decisiones.get("top10_verde", [])
    lineas = [
        "<b>MESA ASISTENTE + JEFE (DIRECTO DE ETAPA 2) • BLOQUE 1/3</b>",
        f"<code>{ts}</code> | Semana <code>{html.escape(plan['semana_id'])}</code>",
        "",
        "<b>🔴 CARRIL ROJO (1-2 Compra Real 100% + Top 5 Urgencia)</b>"
    ]
    if top10_rojo:
        for item in top10_rojo[:5]:
            lineas.append(
                f"{item['rank']}. <b>{html.escape(item['base'])}</b> [{item['etiqueta']}] — "
                f"{formatear_precio(item['precio'])} ({item['cambio_24h']:+.1f}% 24h) | {html.escape(item['motivo'])}"
            )
    else:
        lineas.append("• Sin Rojas con gatillo 100% real en este ciclo (esperando alineación).")

    lineas.append("\n<b>🟢 CARRIL VERDE (Compra Fuera del Radar + Tiempo Estimado)</b>")
    if top10_verde:
        for item in top10_verde[:5]:
            lineas.append(
                f"{item['rank']}. <b>{html.escape(item['base'])}</b> [{item['etiqueta']}] — "
                f"{formatear_precio(item['precio'])} | {html.escape(item['motivo'])}"
            )
    else:
        lineas.append("• Sin Verdes en base sana en este ciclo.")

    return "\n".join(lineas)


def construir_bloque_2_traders(plan: dict, eventos: list) -> str:
    abiertas = [p for p in plan.get("posiciones", []) if p.get("estado") == "ABIERTA"]
    pnl_cerrado = round(sum(safe_float(c.get("pnl_neto_usd")) for c in plan.get("cierres", [])), 2)
    pnl_flotante = round(sum(safe_float(p.get("pnl_neto_usd")) for p in abiertas), 2)
    pnl_total = round(pnl_cerrado + pnl_flotante, 2)
    avance_pct = round((pnl_total / META_SEMANAL_USD) * 100.0, 1) if META_SEMANAL_USD > 0 else 0.0

    lineas = [
        "<b>EJECUCIÓN 2 TRADERS DEDICADOS • BLOQUE 2/3</b>",
        f"Semana <code>{html.escape(plan['semana_id'])}</code> | Neto: <b>${pnl_total:+.2f}</b> ({avance_pct:+.1f}% de ${META_SEMANAL_USD:.0f})",
        ""
    ]
    for tr_nombre in TRADERS_OPERATIVOS:
        pos_list = [p for p in abiertas if p["trader"] == tr_nombre]
        if pos_list:
            for pos in pos_list:
                lineas.append(
                    f"• <b>{tr_nombre}</b> → <b>{html.escape(pos['base'])}</b> | "
                    f"Ent {formatear_precio(pos['precio_entrada'])} → Act {formatear_precio(pos['precio_actual'])} "
                    f"(<b>{pos.get('rend_neto_pct', 0.0):+.2f}%</b> | ${pos.get('pnl_neto_usd', 0.0):+.2f})"
                )
        else:
            lineas.append(f"• <b>{tr_nombre}</b> → <i>En guardia (esperando alineación 100% real)</i>")

    if eventos:
        lineas.append("\n<b>EVENTOS DEL CICLO</b>")
        for ev in eventos[:6]:
            lineas.append(f"• {html.escape(ev)}")

    return "\n".join(lineas)


def entregar_reporte_completo_3_bloques(plan: dict, decisiones: dict, eventos: list, ruta_excel: str):
    bloque_1 = construir_bloque_1_mesa(plan, decisiones)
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
        f"<b>AUDITORÍA SEMANAL V6.1 • BLOQUE 3/3</b>\n"
        f"Cartera deduplicada, Carriles Rojo/Verde directos de Etapa 2 (<code>{os.path.basename(ruta_excel)}</code>)."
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
    mapa_mkt = obtener_mercado_binance(session)
    decisiones = cargar_decisiones_pre_explosion(mapa_mkt)

    eventos_pos = gestionar_posiciones_2_traders(plan, mem, mapa_mkt)
    nuevas_entradas = jefe_asignar_traders(plan, mem, decisiones)
    eventos_totales = [
        f"Nueva entrada {n['trader']}: {n['base']} @ {formatear_precio(n['precio_entrada'])}"
        for n in nuevas_entradas
    ] + eventos_pos

    registrar_auditoria_24h(plan, mem, decisiones["top10_verde"], decisiones["top10_rojo"], eventos_totales)
    guardar_json(PLAN_2_TRADERS_FILE, plan)
    guardar_json(HISTORIAL_APRENDIZAJE_FILE, mem)

    ruta_excel = generar_excel_auditoria_semanal(plan, mem, mapa_mkt, decisiones)

    if enviar_a_telegram:
        entregar_reporte_completo_3_bloques(plan, decisiones, eventos_totales, ruta_excel)

    return {
        "plan": plan,
        "memoria": mem,
        "decisiones": decisiones,
        "excel": ruta_excel
    }


if __name__ == "__main__":
    resultado = ejecutar_ciclo_2_traders(enviar_a_telegram=True)
    print(f"Gestor Semanal V6.1 completado | Excel generado: {resultado['excel']}")
