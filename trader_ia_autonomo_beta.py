#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTÓNOMO BETA (SPOT - OPERACIÓN REAL PERSISTENTE + CIERRE + ROTACIÓN)
- Flujo de mando: Matriz Central -> Asistentes + Jefe -> Trader.
- Mantiene operaciones reales abiertas con precio de entrada fijo hasta cierre por
  Objetivo (+%), Trailing Profit o Stop Loss (-%), acumulando PnL real semanal
  y rotando inmediatamente a la 2da moneda en la mira hasta alcanzar la meta ($600 USD).
- Conserva intactas las 5 hojas de Excel, JSONs y el reporte diario IA.
"""

import os
import re
import sys
import json
import glob
import html
import subprocess
from datetime import datetime, timezone, timedelta

for mod, pkg in [
    ("requests", "requests"),
    ("openpyxl", "openpyxl"),
]:
    try:
        __import__(mod)
    except ImportError:
        subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", pkg])

import requests
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TZ_ART = timezone(timedelta(hours=-3))

TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or "-1003937091631").strip()
TELEGRAM_TOPIC_ID = (os.getenv("TELEGRAM_TOPIC_ID") or "18574").strip()
INTERVALO_REPORTE_MIN = int(os.getenv("INTERVALO_REPORTE_MIN", "10"))
ENVIAR_EXCEL_CADA_CORRIDA = os.getenv("ENVIAR_EXCEL_CADA_CORRIDA", "false").strip().lower() in ("1", "true", "si", "yes")
ENVIAR_EXCEL_AHORA = os.getenv("ENVIAR_EXCEL_AHORA", "false").strip().lower() in ("1", "true", "si", "yes")
ENVIAR_REPORTE_DIARIO = os.getenv("ENVIAR_REPORTE_DIARIO", "false").strip().lower() in ("1", "true", "si", "yes")

JSON_CEREBRO_CENTRAL = "cerebro_matriz_central.json"
JSON_ESTADO_CENTRAL = "estado_matriz_central.json"
JSON_POOL_VERDE = "historial_pool_verde.json"
EXCEL_MATRIZ_MAESTRA = "MATRIZ_CENTRAL_MAESTRA.xlsx"
EXCEL_HISTORIAL_PREVIO = "AUDITORIA_SEMANAL_PRUEBA.xlsx"

JSON_ESTADO_BETA = "estado_trader_ia_autonomo_beta.json"
JSON_APRENDIZAJE_BETA = "aprendizaje_trader_ia_beta.json"
JSON_DIARIO_BETA = "reporte_diario_trader_ia_beta.json"
EXCEL_SALIDA_BETA = "TRADER_IA_AUTONOMO_BETA.xlsx"

CAPITAL_BASE_USD = float(os.getenv("CAPITAL_BASE_USD", "3500.0"))
META_SEMANAL_USD = float(os.getenv("META_SEMANAL_USD", "600.0"))
OPERACIONES_SEMANALES_META = int(os.getenv("OPERACIONES_SEMANALES_META", "5"))
DIAS_SPRINT_META = int(os.getenv("DIAS_SPRINT_META", "5"))
MAX_DIAS_MADURACION_VERDE = 7
CERO_PERDIDAS_ESTRICTO = True
REINVERTIR_GANANCIA_SEMANAL = os.getenv("REINVERTIR_GANANCIA_SEMANAL", "true").strip().lower() in ("1", "true", "si", "yes")

# Parámetros de ejecución y rotación real
MAX_DIST_PRE_GATILLO_PCT = float(os.getenv("MAX_DIST_PRE_GATILLO_PCT", "0.8"))
SL_ROJAS_PCT = float(os.getenv("SL_ROJAS_PCT", "3.0"))            # Corte de pérdida real (-3.0%)
TP1_ROJAS_PCT = float(os.getenv("TP1_ROJAS_PCT", "5.0"))          # Objetivo de cobro y rotación (+5.0%)
TP2_ROJAS_PCT = float(os.getenv("TP2_ROJAS_PCT", "10.0"))         # Objetivo extendido (+10.0%)
TRAILING_ACTIVACION_PCT = float(os.getenv("TRAILING_ACTIVACION_PCT", "2.5"))
TRAILING_RETROCESO_PCT = float(os.getenv("TRAILING_RETROCESO_PCT", "1.2"))

SL_VERDES_PCT = float(os.getenv("SL_VERDES_PCT", "4.5"))
TP1_VERDES_PCT = float(os.getenv("TP1_VERDES_PCT", "11.0"))
TP2_VERDES_PCT = float(os.getenv("TP2_VERDES_PCT", "18.0"))

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "BUSD",
    "USD1", "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "PAXG", "XAUT", "GUSD", "SUSD", "FRAX"
}


def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def es_ticker_valido(base: str) -> bool:
    if not base or base in EXCL_BASE:
        return False
    if base.isdigit():
        return False
    if not re.match(r"^[A-Z0-9]+$", base):
        return False
    if re.search(r"(UP|DOWN|BULL|BEAR)$", base) and len(base) > 4:
        return False
    return True


def normalizar_ticker(raw) -> str:
    if raw is None:
        return ""
    s = str(raw).strip().upper().replace("/USDT", "").replace("-USDT", "")
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    return s if es_ticker_valido(s) else ""


def a_float(val, default=0.0) -> float:
    if val is None or isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).replace("%", "").replace("+", "").replace("$", "").replace(",", ".").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if m:
        try:
            return float(m.group(0))
        except Exception:
            return default
    return default


def formatear_precio(p: float) -> str:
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


def buscar_archivo(nombre: str) -> str:
    if os.path.exists(nombre):
        return nombre
    encontrados = glob.glob(f"**/{nombre}", recursive=True)
    if encontrados:
        encontrados.sort(key=lambda p: -os.path.getmtime(p))
        return encontrados[0]
    base_sin_ext = os.path.splitext(nombre)[0]
    alt = glob.glob(f"**/{base_sin_ext}*.xlsx", recursive=True)
    if alt:
        alt.sort(key=lambda p: -os.path.getmtime(p))
        return alt[0]
    return ""


def cargar_json(nombre: str) -> dict:
    ruta = buscar_archivo(nombre)
    if not ruta:
        return {}
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def extraer_dias_ventana(ventana_txt: str) -> float:
    if not ventana_txt:
        return 3.0
    nums = [float(x) for x in re.findall(r"\d+(?:\.\d+)?", str(ventana_txt))]
    if not nums:
        return 3.0
    return max(nums)


def obtener_precios_spot() -> dict:
    session = requests.Session()
    session.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json"})
    tickers = []
    for url in [
        "https://api.binance.com/api/v3/ticker/24hr",
        "https://data-api.binance.vision/api/v3/ticker/24hr",
    ]:
        try:
            r = session.get(url, timeout=12)
            if r.status_code == 200 and isinstance(r.json(), list):
                tickers = r.json()
                break
        except Exception:
            continue

    mapa = {}
    for t in tickers:
        sym = str(t.get("symbol") or "")
        if not sym.endswith("USDT"):
            continue
        tk = normalizar_ticker(sym)
        if not tk:
            continue
        try:
            precio = float(t.get("lastPrice", 0))
            if precio <= 0:
                continue
            mapa[tk] = {
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "precio": precio,
                "cambio_24h": round(float(t.get("priceChangePercent", 0)), 2),
                "vol_usdt": round(float(t.get("quoteVolume", 0)), 2),
            }
        except Exception:
            continue
    return mapa


def obtener_ganadoras_mercado(precios_vivo: dict, top_n: int = 8) -> list:
    candidatas = [
        m for m in precios_vivo.values()
        if float(m.get("vol_usdt", 0.0)) >= 300_000.0 and float(m.get("cambio_24h", 0.0)) > 1.0
    ]
    candidatas.sort(key=lambda x: (-float(x.get("cambio_24h", 0.0)), -float(x.get("vol_usdt", 0.0))))
    return candidatas[:top_n]


def cargar_historial_y_aprendizaje(aprendizaje_previo: dict, precios_vivo: dict) -> dict:
    ahora_dt = ahora_art()
    semana_iso = ahora_dt.strftime("%Y-W%V")
    prev_dict = dict(aprendizaje_previo or {})

    # Si es una nueva semana ISO, arranca el sprint semanal desde cero; si es la misma semana, conserva todo
    misma_semana = (str(prev_dict.get("semana_activa") or semana_iso) == semana_iso)

    posiciones_activas_sprint = dict(prev_dict.get("posiciones_activas_sprint") or {}) if misma_semana else {}
    cierres_sprint = list(prev_dict.get("cierres_sprint") or []) if misma_semana else []
    pnl_cerrado_sprint_usd = round(float(prev_dict.get("pnl_cerrado_sprint_usd", 0.0)), 2) if misma_semana else 0.0
    registro_perdidas_sprint = list(prev_dict.get("registro_perdidas_sprint") or []) if misma_semana else []

    ruta_xl = buscar_archivo(EXCEL_HISTORIAL_PREVIO)
    trades_previos = []
    if ruta_xl:
        try:
            wb = openpyxl.load_workbook(ruta_xl, data_only=True)
            if "1_CARTERA_3_TRADERS" in wb.sheetnames:
                ws = wb["1_CARTERA_3_TRADERS"]
                headers = [str(ws.cell(1, c).value or "").strip() for c in range(1, ws.max_column + 1)]
                for r in range(2, ws.max_row + 1):
                    row = {headers[c - 1]: ws.cell(r, c).value for c in range(1, len(headers) + 1) if headers[c - 1]}
                    tk = normalizar_ticker(row.get("Moneda"))
                    if not tk:
                        continue
                    estado = str(row.get("Estado") or "").strip().upper()
                    pnl_usd = a_float(row.get("PnL Neto ($)"), 0.0)
                    trades_previos.append({"estado": estado, "pnl_usd": pnl_usd})
        except Exception:
            pass

    cerradas_hist = [t for t in trades_previos if "CERRADA" in t["estado"]]
    pnl_cerrado_hist = round(sum(t["pnl_usd"] for t in cerradas_hist), 2)

    ganadoras_sprint = [c for c in cierres_sprint if float(c.get("pnl_usd", 0.0)) > 0]
    perdedoras_sprint = [c for c in cierres_sprint if float(c.get("pnl_usd", 0.0)) < 0]

    lecciones = [
        "Operación persistente real: cada trader fija su precio de entrada al abrir y mide ganancia/pérdida real contra Binance en vivo.",
        "Cierre y rotación inmediata: al alcanzar +5.0% TP, Trailing Profit o -3.0% SL, cierra, suma al PnL semanal y salta a la 2da en mira.",
        "Solo frena al alcanzar la meta semanal ($600 USD) para ordenar el capital.",
    ]

    return {
        "semana_activa": semana_iso,
        "arrancar_desde_cero": True,
        "cero_perdidas_estricto": CERO_PERDIDAS_ESTRICTO,
        "trades_cerrados": len(cierres_sprint),
        "ganadoras": len(ganadoras_sprint),
        "perdedoras": len(perdedoras_sprint),
        "win_rate_pct": round((len(ganadoras_sprint) / len(cierres_sprint)) * 100.0, 1) if cierres_sprint else 0.0,
        "pnl_cerrado_hist_usd": pnl_cerrado_hist,
        "pnl_cerrado_sprint_usd": pnl_cerrado_sprint_usd,
        "pnl_sprint_actual_usd": pnl_cerrado_sprint_usd,
        "posiciones_activas_sprint": posiciones_activas_sprint,
        "cierres_sprint": cierres_sprint,
        "registro_perdidas_sprint": registro_perdidas_sprint,
        "lecciones_activas": lecciones,
        "operaciones_aprendizaje": prev_dict.get("operaciones_aprendizaje", {}),
        "observaciones_ciclo": prev_dict.get("observaciones_ciclo", []),
        "stats_por_moneda": prev_dict.get("stats_por_moneda", {}),
        "stats_pre_gatillo": prev_dict.get("stats_pre_gatillo", {
            "en_pre_gatillo": {"muestras": 0, "positivos": 0, "desvios": 0, "pnl_acum": 0.0},
            "fuera_pre_gatillo": {"muestras": 0, "positivos": 0, "desvios": 0, "pnl_acum": 0.0},
        }),
        "sugerencias_mejora": prev_dict.get("sugerencias_mejora", []),
    }


def calcular_meta_semanal(
    aprendizaje: dict,
    pnl_cerrado_usd: float,
    pnl_flotante_usd: float,
) -> dict:
    capital_efectivo = CAPITAL_BASE_USD + max(0.0, pnl_cerrado_usd) if REINVERTIR_GANANCIA_SEMANAL else CAPITAL_BASE_USD
    slot_usd = capital_efectivo / 3.0
    ops_plan = max(1, OPERACIONES_SEMANALES_META)
    dias_plan = max(1, DIAS_SPRINT_META)

    pnl_total_sprint = round(pnl_cerrado_usd + pnl_flotante_usd, 2)
    objetivo_bruto_usd = round(META_SEMANAL_USD, 2)
    faltante_usd = round(max(0.0, objetivo_bruto_usd - pnl_total_sprint), 2)

    ops_ganadoras = int(aprendizaje.get("ganadoras", 0))
    ops_restantes = max(1, ops_plan - max(0, ops_ganadoras))
    por_op_plan_usd = round(objetivo_bruto_usd / ops_plan, 2)
    por_op_restante_usd = round(faltante_usd / ops_restantes, 2)
    por_dia_plan_usd = round(faltante_usd / dias_plan, 2)

    pct_sobre_slot_plan = round((por_op_plan_usd / slot_usd) * 100.0, 2) if slot_usd > 0 else 0.0
    pct_sobre_slot_restante = round((por_op_restante_usd / slot_usd) * 100.0, 2) if slot_usd > 0 else 0.0

    return {
        "capital_base_usd": round(capital_efectivo, 2),
        "capital_por_trader_usd": round(slot_usd, 2),
        "meta_semanal_usd": round(META_SEMANAL_USD, 2),
        "dias_sprint": dias_plan,
        "ritmo_diario_usd": por_dia_plan_usd,
        "objetivo_bruto_usd": objetivo_bruto_usd,
        "pnl_cerrado_sprint_usd": round(pnl_cerrado_usd, 2),
        "pnl_vivo_simulado_usd": round(pnl_flotante_usd, 2),
        "pnl_sprint_actual_usd": pnl_total_sprint,
        "faltante_para_meta_usd": faltante_usd,
        "meta_cumplida": pnl_total_sprint >= objetivo_bruto_usd,
        "operaciones_meta_semana": ops_plan,
        "operaciones_restantes": ops_restantes,
        "usd_por_op_plan": por_op_plan_usd,
        "usd_por_op_restante": por_op_restante_usd,
        "pct_necesario_por_op_plan": pct_sobre_slot_plan,
        "pct_necesario_por_op_restante": pct_sobre_slot_restante,
    }


def _plan_salida_profesional(p_ent: float, p_act: float, sl_p: float, tp1_p: float, tp2_p: float) -> str:
    if p_ent <= 0:
        return "Sin orden"
    if p_act >= tp1_p and tp1_p > 0:
        return f"COBRAR TP ({formatear_precio(tp1_p)}) y rotar a 2da en mira"
    if p_act > p_ent:
        trail_stop = round(p_act * (1.0 - TRAILING_RETROCESO_PCT / 100.0), 8)
        return f"En ganancia: Trailing en {formatear_precio(trail_stop)} -> TP {formatear_precio(tp1_p)}"
    return f"Stop Loss {formatear_precio(sl_p)} (-{SL_ROJAS_PCT:.1f}%) | Objetivo TP {formatear_precio(tp1_p)} (+{TP1_ROJAS_PCT:.1f}%)"


def _puntaje_impulso_alza(var_24h: float, vol_usdt: float, base_score: float = 70.0) -> float:
    bonus_momentum = max(-8.0, min(15.0, var_24h * 0.6))
    bonus_liquidez = 4.0 if vol_usdt >= 2_000_000 else (2.0 if vol_usdt >= 500_000 else 0.0)
    return round(base_score + bonus_momentum + bonus_liquidez, 2)


def construir_trader_ia_beta(cerebro: dict, estado_mc: dict, pool_verde_json: dict, precios_vivo: dict, aprendizaje: dict) -> dict:
    ahora_dt = ahora_art()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    semana_iso = ahora_dt.strftime("%Y-W%V")

    pnl_cerrado_sprint = round(float(aprendizaje.get("pnl_cerrado_sprint_usd", 0.0)), 2)
    posiciones_activas = dict(aprendizaje.get("posiciones_activas_sprint") or {})
    cierres_sprint = list(aprendizaje.get("cierres_sprint") or [])
    registro_perdidas = list(aprendizaje.get("registro_perdidas_sprint") or [])
    eventos_ciclo = []

    capital_activo = CAPITAL_BASE_USD + max(0.0, pnl_cerrado_sprint) if REINVERTIR_GANANCIA_SEMANAL else CAPITAL_BASE_USD
    slot_usd = round(capital_activo / 3.0, 2)

    e1_top10 = cerebro.get("etapa_1_cazador_top10") or []
    e2_bloque = cerebro.get("etapa_2_preexplosion") or {}
    pool_verde_mc = e2_bloque.get("pool_verde_continuo") or []
    if not pool_verde_mc and isinstance(pool_verde_json.get("monedas"), dict):
        pool_verde_mc = list(pool_verde_json["monedas"].values())

    e3_verdes_mc = cerebro.get("etapa_3_mesa_trader_verdes") or []
    e4_bloque = cerebro.get("etapa_4_mesa_trader_rojas") or {}
    e4_top10_mc = e4_bloque.get("top_10_priorizadas") or []

    ganadoras_mercado = obtener_ganadoras_mercado(precios_vivo, top_n=8)

    # --- RAMA VERDE (RADAR DE SEGUIMIENTO) ---
    meta_por_tk = {}
    for p in pool_verde_mc:
        tk = normalizar_ticker(p.get("ticker"))
        if tk:
            meta_por_tk[tk] = p
    for v in e3_verdes_mc:
        tk = normalizar_ticker(v.get("ticker"))
        if tk:
            meta_por_tk[tk] = {**meta_por_tk.get(tk, {}), **v}

    radar_10_verdes = []
    vistos_10 = set()
    for idx, item_e1 in enumerate(e1_top10, 1):
        tk = normalizar_ticker(item_e1.get("ticker"))
        if not tk or tk in vistos_10:
            continue
        vistos_10.add(tk)
        vivo = precios_vivo.get(tk, {})
        aux = meta_por_tk.get(tk, {})
        horiz = str(aux.get("horizonte") or aux.get("ventana_dias") or "2-5 días")
        dias_est = extraer_dias_ventana(horiz)
        p_ref = float(vivo.get("precio") or aux.get("precio_actual") or item_e1.get("precio_actual") or 0.0)
        var_24h = float(vivo.get("cambio_24h", aux.get("var_24h", item_e1.get("var_24h", 0.0))))
        vol_usdt = float(vivo.get("vol_usdt", aux.get("vol_usdt", item_e1.get("vol_usdt", 0.0))))
        blindaje = float(item_e1.get("blindaje_pct", aux.get("blindaje_e1", 75.0)))
        sl_p = round(p_ref * (1.0 - SL_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0
        tp1_p = round(p_ref * (1.0 + TP1_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0
        tp2_p = round(p_ref * (1.0 + TP2_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0
        dentro_7d = dias_est <= MAX_DIAS_MADURACION_VERDE

        radar_10_verdes.append({
            "rank_cazador": idx,
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "estado_seguimiento": "OPERANDO_ALZA_VERDE" if p_ref > 0 else "SIN_PRECIO",
            "aprobada_jefe": dentro_7d and (p_ref > 0),
            "horizonte": horiz,
            "dias_maduracion_est": dias_est,
            "dentro_7_dias": dentro_7d,
            "precio_actual": p_ref,
            "stop_loss": sl_p,
            "tp1": tp1_p,
            "tp2": tp2_p,
            "var_24h": var_24h,
            "vol_usdt": vol_usdt,
            "blindaje": blindaje,
            "impulso_score": _puntaje_impulso_alza(var_24h, vol_usdt, blindaje),
        })

    for g in ganadoras_mercado:
        if len(radar_10_verdes) >= 10:
            break
        tk = normalizar_ticker(g.get("ticker"))
        if not tk or tk in vistos_10:
            continue
        vistos_10.add(tk)
        p_ref = float(g.get("precio", 0.0))
        var_24h = float(g.get("cambio_24h", 0.0))
        vol_usdt = float(g.get("vol_usdt", 0.0))
        radar_10_verdes.append({
            "rank_cazador": len(radar_10_verdes) + 1,
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "estado_seguimiento": "OPERANDO_ALZA_VERDE" if p_ref > 0 else "SIN_PRECIO",
            "aprobada_jefe": p_ref > 0,
            "horizonte": "1-3 días",
            "dias_maduracion_est": 2.0,
            "dentro_7_dias": True,
            "precio_actual": p_ref,
            "stop_loss": round(p_ref * (1.0 - SL_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0,
            "tp1": round(p_ref * (1.0 + TP1_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0,
            "tp2": round(p_ref * (1.0 + TP2_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0,
            "var_24h": var_24h,
            "vol_usdt": vol_usdt,
            "blindaje": 76.0,
            "impulso_score": _puntaje_impulso_alza(var_24h, vol_usdt, 76.0),
        })

    candidatas_verdes_unicas = [m for m in radar_10_verdes if m["precio_actual"] > 0]
    candidatas_verdes_unicas.sort(key=lambda x: (0 if x["dentro_7_dias"] else 1, -float(x["impulso_score"]), -float(x["vol_usdt"])))
    traders_verdes_nombres = ["TRADER_VERDE_1", "TRADER_VERDE_2", "TRADER_VERDE_3"]
    asignaciones_verdes = candidatas_verdes_unicas[:3]
    relevos_verdes = candidatas_verdes_unicas[3:6]
    tickers_asignados_verdes = {m["ticker"] for m in asignaciones_verdes}

    grupo_trader_verde = []
    for idx_t, t_nombre in enumerate(traders_verdes_nombres):
        rel_v = relevos_verdes[idx_t] if idx_t < len(relevos_verdes) else None
        relevo_v_txt = f"{rel_v['ticker']} @ {formatear_precio(rel_v['precio_actual'])}" if rel_v else "Radar Verde continuo"
        if idx_t < len(asignaciones_verdes):
            mon = asignaciones_verdes[idx_t]
            p_e = mon["precio_actual"]
            p_a = float(precios_vivo.get(mon["ticker"], {}).get("precio") or p_e)
            sl_p = round(p_e * (1.0 - SL_VERDES_PCT / 100.0), 8)
            tp1_p = round(p_e * (1.0 + TP1_VERDES_PCT / 100.0), 8)
            tp2_p = round(p_e * (1.0 + TP2_VERDES_PCT / 100.0), 8)
            grupo_trader_verde.append({
                "trader": t_nombre,
                "estado": "OPERANDO_ALZA_EN_VIVO",
                "ticker": mon["ticker"],
                "symbol": mon["symbol"],
                "horizonte": mon["horizonte"],
                "dias_maduracion_est": mon["dias_maduracion_est"],
                "precio_entrada": p_e,
                "precio_actual": p_a,
                "stop_loss": sl_p,
                "tp1": tp1_p,
                "tp2": tp2_p,
                "var_24h": mon["var_24h"],
                "var_vs_entrada_pct": 0.0,
                "pnl_op_actual_usd": 0.0,
                "ganancia_op_tp1_usd": round(slot_usd * (TP1_VERDES_PCT / 100.0), 2),
                "siguiente_relevo": relevo_v_txt,
                "plan_salida": _plan_salida_profesional(p_e, p_a, sl_p, tp1_p, tp2_p),
                "asignacion_usd": slot_usd,
            })

    # --- POOL DE CANDIDATAS ROJAS (Asistentes + Jefe + Ganadoras en Vivo) ---
    candidatas_rojas = []
    vistos_r = set()

    def _agregar_candidata_roja(tk_raw, p_ref_raw, score_raw, fase_raw, alin_raw, bb_raw, var_24h_raw, vol_raw, origen_txt):
        tk = normalizar_ticker(tk_raw)
        if not tk or tk in vistos_r or tk in tickers_asignados_verdes:
            return
        vivo = precios_vivo.get(tk, {})
        p_vivo = float(vivo.get("precio") or p_ref_raw or 0.0)
        if p_vivo <= 0:
            return

        vistos_r.add(tk)
        p_gatillo = float(p_ref_raw or p_vivo)
        score = float(score_raw if score_raw is not None else 75.0)
        fase = str(fase_raw or "ROJO").upper()
        alin = str(alin_raw or "3/4")
        var_24h = float(vivo.get("cambio_24h", var_24h_raw if var_24h_raw is not None else 0.0))
        vol_usdt = float(vivo.get("vol_usdt", vol_raw if vol_raw is not None else 0.0))

        dist_pct = round(((p_vivo - p_gatillo) / p_gatillo) * 100.0, 2) if p_gatillo > 0 else 0.0
        en_pre_gatillo = abs(dist_pct) <= MAX_DIST_PRE_GATILLO_PCT
        rank_score = round(
            _puntaje_impulso_alza(var_24h, vol_usdt, score) + (8.0 if en_pre_gatillo else 0.0) + (4.0 if "3/4" in alin or "4/4" in alin else 0.0),
            2,
        )
        estado_pg = "LISTA_PRE_GATILLO" if en_pre_gatillo else "EN_RADAR_IMPULSO"
        candidatas_rojas.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "fase": fase,
            "score_base": score,
            "rank_score": rank_score,
            "alineacion_5m": alin,
            "bb_1h": str(bb_raw or "Comprimida"),
            "precio_entrada": p_vivo,
            "precio_actual": p_vivo,
            "distancia_pre_gatillo_pct": dist_pct,
            "en_pre_gatillo": en_pre_gatillo,
            "estado_pre_gatillo": estado_pg,
            "var_24h": var_24h,
            "vol_usdt": vol_usdt,
            "criterio_decision": f"{origen_txt} (Score {score:.1f}, 5m {alin}) -> Entrada vivo {formatear_precio(p_vivo)}",
        })

    for r in e4_top10_mc:
        _agregar_candidata_roja(
            r.get("ticker"), r.get("precio_entrada"), r.get("score_final", 78.0),
            r.get("color", "ROJO"), r.get("alineacion_5m", "3/4"), r.get("bb_1h", "Comprimida"),
            r.get("var_24h", 0.0), r.get("vol_usdt", 0.0), "Pase Asistentes+Jefe"
        )
    for g in ganadoras_mercado:
        _agregar_candidata_roja(
            g.get("ticker"), g.get("precio"), 76.0, "ROJO", "3/4", "Impulso",
            g.get("cambio_24h", 0.0), g.get("vol_usdt", 0.0), "Flujo Mercado+Jefe"
        )
    for m in e1_top10:
        _agregar_candidata_roja(
            m.get("ticker"), m.get("precio_actual"), m.get("blindaje_pct", 74.0), "ROJO", "2/4", "Radar",
            m.get("var_24h", 0.0), m.get("vol_usdt", 0.0), "Radar Cazador+Jefe"
        )

    candidatas_rojas.sort(key=lambda x: (-float(x["rank_score"]), -float(x["vol_usdt"])))

    # --- EJECUCIÓN PERSISTENTE DE LOS 3 TRADERS ROJOS ---
    traders_rojos_nombres = ["TRADER_ROJO_1", "TRADER_ROJO_2", "TRADER_ROJO_3"]
    tickers_en_uso = {
        pos["ticker"] for pos in posiciones_activas.values()
        if isinstance(pos, dict) and pos.get("ticker")
    }

    def _tomar_siguiente_candidata(excluir: set):
        for c in candidatas_rojas:
            if c["ticker"] not in excluir:
                return c
        return None

    # 1) Evaluar posiciones ya abiertas: calcular PnL real contra precio vivo y cerrar si toca TP / Trailing / SL
    for r_nombre in traders_rojos_nombres:
        pos = posiciones_activas.get(r_nombre)
        if not isinstance(pos, dict) or not pos.get("ticker"):
            continue

        tk = pos["ticker"]
        p_ent = float(pos["precio_entrada"])
        cap_op = float(pos.get("capital_usd") or slot_usd)
        vivo = precios_vivo.get(tk, {})
        p_act = float(vivo.get("precio") or pos.get("precio_actual") or p_ent)
        p_max = max(float(pos.get("precio_maximo", p_ent)), p_act)

        var_pct = round(((p_act - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
        max_var_pct = round(((p_max - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
        retroceso_pico_pct = round(((p_act - p_max) / p_max) * 100.0, 2) if p_max > 0 else 0.0
        pnl_usd = round(cap_op * (var_pct / 100.0), 2)

        pos["precio_actual"] = p_act
        pos["precio_maximo"] = p_max
        pos["var_vs_entrada_pct"] = var_pct
        pos["pnl_op_actual_usd"] = pnl_usd
        pos["ciclos"] = int(pos.get("ciclos", 1)) + 1

        motivo_cierre = ""
        if var_pct >= TP1_ROJAS_PCT:
            motivo_cierre = f"TAKE_PROFIT (+{var_pct:.2f}%)"
        elif max_var_pct >= TRAILING_ACTIVACION_PCT and retroceso_pico_pct <= -TRAILING_RETROCESO_PCT and pnl_usd > 0:
            motivo_cierre = f"TRAILING_PROFIT (+{var_pct:.2f}% desde pico +{max_var_pct:.2f}%)"
        elif var_pct <= -SL_ROJAS_PCT:
            motivo_cierre = f"STOP_LOSS ({var_pct:.2f}%)"

        if motivo_cierre:
            pnl_cerrado_sprint = round(pnl_cerrado_sprint + pnl_usd, 2)
            tickers_en_uso.discard(tk)
            posiciones_activas.pop(r_nombre, None)

            siguiente = _tomar_siguiente_candidata(tickers_en_uso)
            rotada_a = siguiente["ticker"] if siguiente else "EN_ESPERA"

            cierres_sprint.append({
                "semana": semana_iso,
                "cerrada_en": ts_art,
                "trader": r_nombre,
                "moneda": tk,
                "entrada": p_ent,
                "salida": p_act,
                "rend_pct": var_pct,
                "pnl_usd": pnl_usd,
                "motivo": motivo_cierre,
                "rotada_a": rotada_a,
            })
            if pnl_usd < 0:
                registro_perdidas.append({
                    "semana": semana_iso,
                    "trader": r_nombre,
                    "ticker": tk,
                    "rama": "ROJO",
                    "estado": "CERRADA_STOP_LOSS",
                    "perdida_usd": pnl_usd,
                    "rend_pct": var_pct,
                    "drawdown_pct": var_pct,
                    "motivo_registro": f"{r_nombre} cerró {tk} en {pnl_usd:+.2f} USD ({var_pct:+.2f}%) y rotó a {rotada_a}",
                })
            eventos_ciclo.append(
                f"🔄 <b>{r_nombre}</b> cerró <b>{tk}</b> ({pnl_usd:+.2f} USD | {motivo_cierre}) → rotó a <b>{rotada_a}</b>"
            )

    # 2) Verificar si ya cumplimos la meta semanal antes de abrir nuevas posiciones
    pnl_flotante_actual = round(
        sum(float(p.get("pnl_op_actual_usd", 0.0)) for p in posiciones_activas.values() if isinstance(p, dict)),
        2,
    )
    meta_cumplida = round(pnl_cerrado_sprint + pnl_flotante_actual, 2) >= META_SEMANAL_USD

    # 3) Abrir nuevas posiciones reales en los traders que quedaron libres
    if not meta_cumplida:
        cap_nuevo_slot = round((CAPITAL_BASE_USD + max(0.0, pnl_cerrado_sprint)) / 3.0, 2) if REINVERTIR_GANANCIA_SEMANAL else round(CAPITAL_BASE_USD / 3.0, 2)
        for r_nombre in traders_rojos_nombres:
            if r_nombre in posiciones_activas and posiciones_activas[r_nombre].get("ticker"):
                continue
            cand = _tomar_siguiente_candidata(tickers_en_uso)
            if not cand:
                continue
            tk_new = cand["ticker"]
            p_new = float(cand["precio_entrada"])
            tickers_en_uso.add(tk_new)
            posiciones_activas[r_nombre] = {
                "trader": r_nombre,
                "ticker": tk_new,
                "symbol": f"{tk_new}USDT",
                "fase": cand["fase"],
                "score": cand["score_base"],
                "alineacion_5m": cand["alineacion_5m"],
                "bb_1h": cand["bb_1h"],
                "criterio_decision": cand["criterio_decision"],
                "precio_entrada": p_new,
                "precio_actual": p_new,
                "precio_maximo": p_new,
                "capital_usd": cap_nuevo_slot,
                "var_vs_entrada_pct": 0.0,
                "pnl_op_actual_usd": 0.0,
                "ciclos": 1,
                "abierta_en": ts_art,
            }
            eventos_ciclo.append(
                f"🟢 <b>{r_nombre}</b> abrió <b>{tk_new}</b> @ {formatear_precio(p_new)}"
            )

    # 4) Construir tabla de salida para los 3 Traders Rojos + 2da en mira + Próxima vista
    reservados_mira = set(tickers_en_uso)
    grupo_trader_rojo = []
    top_3_rojas_out = []
    segunda_en_mira_out = []
    proximas_vistas_out = []

    for idx_r, r_nombre in enumerate(traders_rojos_nombres):
        mira_mon = _tomar_siguiente_candidata(reservados_mira)
        if mira_mon:
            reservados_mira.add(mira_mon["ticker"])
            segunda_en_mira_out.append(mira_mon)
            relevo_txt = f"{mira_mon['ticker']} @ {formatear_precio(mira_mon['precio_entrada'])} (PRE-GATILLO LISTO)"
        else:
            relevo_txt = "Evaluando próxima moneda en pre-gatillo"

        prox_mon = _tomar_siguiente_candidata(reservados_mira)
        if prox_mon:
            reservados_mira.add(prox_mon["ticker"])
            proximas_vistas_out.append(prox_mon)
            proxima_vista_txt = f"{prox_mon['ticker']} @ {formatear_precio(prox_mon['precio_entrada'])}"
        else:
            proxima_vista_txt = "Análisis continuo en pre-gatillo"

        pos = posiciones_activas.get(r_nombre)
        if isinstance(pos, dict) and pos.get("ticker"):
            tk = pos["ticker"]
            p_e = float(pos["precio_entrada"])
            p_a = float(pos["precio_actual"])
            cap_op = float(pos.get("capital_usd", slot_usd))
            sl_p = round(p_e * (1.0 - SL_ROJAS_PCT / 100.0), 8)
            tp1_p = round(p_e * (1.0 + TP1_ROJAS_PCT / 100.0), 8)
            tp2_p = round(p_e * (1.0 + TP2_ROJAS_PCT / 100.0), 8)
            var_vs_ent_pct = float(pos.get("var_vs_entrada_pct", 0.0))
            pnl_op_actual_usd = float(pos.get("pnl_op_actual_usd", 0.0))
            avance_tp1_pct = round(max(0.0, min(100.0, (var_vs_ent_pct / TP1_ROJAS_PCT) * 100.0)), 1) if TP1_ROJAS_PCT > 0 else 0.0

            if pnl_op_actual_usd > 0:
                estado_op = "OPERANDO_EN_GANANCIA"
            elif pnl_op_actual_usd < 0:
                estado_op = "OPERANDO_EN_PERDIDA"
            else:
                estado_op = "RECIEN_ABIERTA"

            item_rojo = {
                "trader": r_nombre,
                "ranking_opcion": idx_r + 1,
                "estado": estado_op,
                "ticker": tk,
                "symbol": f"{tk}USDT",
                "fase": pos.get("fase", "ROJO"),
                "score": float(pos.get("score", 75.0)),
                "alineacion_5m": pos.get("alineacion_5m", "3/4"),
                "bb_1h": pos.get("bb_1h", "Comprimida"),
                "criterio_decision": pos.get("criterio_decision", ""),
                "precio_entrada": p_e,
                "precio_actual": p_a,
                "distancia_pre_gatillo_pct": var_vs_ent_pct,
                "stop_loss": sl_p,
                "tp1": tp1_p,
                "tp2": tp2_p,
                "plan_salida": _plan_salida_profesional(p_e, p_a, sl_p, tp1_p, tp2_p),
                "siguiente_relevo": relevo_txt,
                "segunda_en_mira": mira_mon["ticker"] if mira_mon else "—",
                "proxima_vista": proxima_vista_txt,
                "var_vs_entrada_pct": var_vs_ent_pct,
                "avance_tp1_pct": avance_tp1_pct,
                "alcanzo_tp1": p_a >= tp1_p,
                "alcanzo_tp2": p_a >= tp2_p,
                "alcance_ganadora_txt": f"PnL vivo {pnl_op_actual_usd:+.2f} USD ({var_vs_ent_pct:+.2f}%) • 2da en mira: {relevo_txt}",
                "asignacion_usd": cap_op,
                "ganancia_op_tp1_usd": round(cap_op * (TP1_ROJAS_PCT / 100.0), 2),
                "ganancia_op_tp2_usd": round(cap_op * (TP2_ROJAS_PCT / 100.0), 2),
                "pnl_op_actual_usd": pnl_op_actual_usd,
                "var_24h": float(precios_vivo.get(tk, {}).get("cambio_24h", 0.0)),
                "ciclos_abierta": int(pos.get("ciclos", 1)),
            }
            grupo_trader_rojo.append(item_rojo)
            top_3_rojas_out.append(item_rojo)
        else:
            grupo_trader_rojo.append({
                "trader": r_nombre,
                "ranking_opcion": idx_r + 1,
                "estado": "META_CUMPLIDA" if meta_cumplida else "TOMANDO_PRE_GATILLO",
                "ticker": "—",
                "symbol": "—",
                "fase": "ROJO",
                "score": 0.0,
                "alineacion_5m": "0/4",
                "bb_1h": "—",
                "criterio_decision": "Meta semanal completada" if meta_cumplida else "Buscando entrada",
                "precio_entrada": 0.0,
                "precio_actual": 0.0,
                "distancia_pre_gatillo_pct": 0.0,
                "stop_loss": 0.0,
                "tp1": 0.0,
                "tp2": 0.0,
                "plan_salida": "Capital ordenado",
                "siguiente_relevo": relevo_txt,
                "segunda_en_mira": mira_mon["ticker"] if mira_mon else "—",
                "proxima_vista": proxima_vista_txt,
                "var_vs_entrada_pct": 0.0,
                "avance_tp1_pct": 0.0,
                "alcanzo_tp1": False,
                "alcanzo_tp2": False,
                "alcance_ganadora_txt": f"2da en mira: {relevo_txt}",
                "asignacion_usd": 0.0,
                "ganancia_op_tp1_usd": 0.0,
                "ganancia_op_tp2_usd": 0.0,
                "pnl_op_actual_usd": 0.0,
                "var_24h": 0.0,
                "ciclos_abierta": 0,
            })

    mesa_limpia_verdes = [
        {
            "rank": m["rank_cazador"],
            "ticker": m["ticker"],
            "horizonte": m["horizonte"],
            "dias_est": m["dias_maduracion_est"],
            "aprobada_jefe": m["aprobada_jefe"],
            "motivo_jefe": m["estado_seguimiento"],
            "precio_ref": m["precio_actual"],
            "sl": m["stop_loss"],
            "tp1": m["tp1"],
            "var_24h": m["var_24h"],
            "blindaje": m["blindaje"],
        }
        for m in radar_10_verdes[:10]
    ]

    mesa_limpia_rojas = [
        {
            "rank": i + 1,
            "ticker": c["ticker"],
            "fase": c["fase"],
            "score": c["score_base"],
            "alineacion_5m": c["alineacion_5m"],
            "aprobada_jefe": c["ticker"] in tickers_en_uso,
            "motivo_jefe": f"[{c['estado_pre_gatillo']}] {c['criterio_decision']}",
            "precio_ref": c["precio_entrada"],
            "var_24h": c["var_24h"],
        }
        for i, c in enumerate(candidatas_rojas[:9])
    ]

    pnl_vivo_rojas = round(sum(float(t.get("pnl_op_actual_usd", 0.0)) for t in grupo_trader_rojo), 2)
    aprendizaje["pnl_cerrado_sprint_usd"] = pnl_cerrado_sprint
    aprendizaje["posiciones_activas_sprint"] = posiciones_activas
    aprendizaje["cierres_sprint"] = cierres_sprint[-200:]
    aprendizaje["registro_perdidas_sprint"] = registro_perdidas[-200:]
    aprendizaje["trades_cerrados"] = len(cierres_sprint)
    aprendizaje["ganadoras"] = sum(1 for c in cierres_sprint if float(c.get("pnl_usd", 0.0)) > 0)
    aprendizaje["perdedoras"] = sum(1 for c in cierres_sprint if float(c.get("pnl_usd", 0.0)) < 0)

    calculadora = calcular_meta_semanal(
        aprendizaje=aprendizaje,
        pnl_cerrado_usd=pnl_cerrado_sprint,
        pnl_flotante_usd=pnl_vivo_rojas,
    )

    vineta_5_ejecucion_pre_gatillo = {
        "rol_trader": "Opera con entradas fijas reales, cobra/corta automático y rota sin pausas hasta cumplir la meta semanal",
        "objetivo_entrada": f"TP rotación +{TP1_ROJAS_PCT:.1f}% / Trailing +{TRAILING_ACTIVACION_PCT:.1f}% / SL -{SL_ROJAS_PCT:.1f}%",
        "operaciones_rojas": [
            {
                "trader": t["trader"],
                "moneda": t["ticker"],
                "pase_asistentes_jefe": t["criterio_decision"],
                "entrada_pre_gatillo": t["precio_entrada"],
                "precio_actual": t["precio_actual"],
                "distancia_pre_gatillo_pct": t["distancia_pre_gatillo_pct"],
                "plan_salida": t["plan_salida"],
                "siguiente_relevo": t["siguiente_relevo"],
                "segunda_en_mira": t.get("segunda_en_mira", "—"),
                "proxima_vista": t.get("proxima_vista", "—"),
                "estado_seguimiento": t["estado"],
                "alcance_ganadora": t["alcance_ganadora_txt"],
                "ganancia_trader_tp1_usd": t["ganancia_op_tp1_usd"],
                "ganancia_trader_tp2_usd": t["ganancia_op_tp2_usd"],
                "pnl_actual_trader_usd": t["pnl_op_actual_usd"],
            }
            for t in grupo_trader_rojo
        ],
        "operaciones_verdes": [
            {
                "trader": t["trader"],
                "moneda": t["ticker"],
                "entrada_ref": t["precio_entrada"],
                "precio_actual": t["precio_actual"],
                "plan_salida": t["plan_salida"],
                "siguiente_relevo": t["siguiente_relevo"],
                "estado_seguimiento": t["estado"],
                "ganancia_trader_tp1_usd": t["ganancia_op_tp1_usd"],
                "pnl_actual_trader_usd": t["pnl_op_actual_usd"],
            }
            for t in grupo_trader_verde
        ],
        "cierres_sprint": cierres_sprint,
        "total_perdidas_registradas": len(registro_perdidas),
        "registro_perdidas": registro_perdidas,
    }

    return {
        "bot": "TRADER IA AUTÓNOMO BETA",
        "mercado": "BINANCE_SPOT",
        "version": "BETA-3.0-OPERACION-REAL-PERSISTENTE",
        "actualizado_art": ts_art,
        "semana": semana_iso,
        "intervalo_reporte_min": INTERVALO_REPORTE_MIN,
        "arrancar_desde_cero": True,
        "regla_cero_perdidas": CERO_PERDIDAS_ESTRICTO,
        "eventos_ciclo": eventos_ciclo,
        "monedas_ganadoras_vivo": ganadoras_mercado,
        "vineta_1_grupo_trader_verde": {
            "traders_count": 3,
            "radar_10_cazador_tactico": radar_10_verdes,
            "traders": grupo_trader_verde,
        },
        "vineta_2_grupo_trader_rojo": {
            "traders_count": 3,
            "cero_perdidas_estricto": CERO_PERDIDAS_ESTRICTO,
            "top_3_rojas": top_3_rojas_out,
            "segunda_en_mira_rojas": segunda_en_mira_out,
            "proximas_vistas_rojas": proximas_vistas_out,
            "traders": grupo_trader_rojo,
            "registro_perdidas_rojas": registro_perdidas,
        },
        "vineta_3_mesa_limpia_jefe": {
            "verdes": mesa_limpia_verdes,
            "rojas": mesa_limpia_rojas,
        },
        "vineta_4_aprendizaje_y_calculadora": {
            "aprendizaje": aprendizaje,
            "calculadora_meta": calculadora,
        },
        "vineta_5_ejecucion_pre_gatillo_y_ganancias": vineta_5_ejecucion_pre_gatillo,
    }


def actualizar_aprendizaje_autonomo(aprendizaje_previo: dict, data: dict) -> dict:
    ahora_dt = ahora_art()
    ts_art = data.get("actualizado_art") or ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    fecha_hoy = ahora_dt.strftime("%Y-%m-%d")

    base = dict(aprendizaje_previo or {})
    operaciones_ai = dict(base.get("operaciones_aprendizaje") or {})
    observaciones = list(base.get("observaciones_ciclo") or [])
    stats_monedas = dict(base.get("stats_por_moneda") or {})

    rojas = data.get("vineta_2_grupo_trader_rojo", {}).get("traders", [])
    for t in rojas:
        trader_id = str(t.get("trader") or "TRADER_ROJO")
        tk = str(t.get("ticker") or "")
        if not tk or tk == "—":
            continue

        p_ent = float(t.get("precio_entrada", 0.0))
        p_act = float(t.get("precio_actual", 0.0))
        pnl_op = round(float(t.get("pnl_op_actual_usd", 0.0)), 2)
        var_ent = float(t.get("var_vs_entrada_pct", 0.0))
        estado = str(t.get("estado") or "")
        mira = str(t.get("siguiente_relevo") or "—")

        operaciones_ai[trader_id] = {
            "fecha": fecha_hoy,
            "trader": trader_id,
            "moneda": tk,
            "entrada": p_ent,
            "precio_actual": p_act,
            "pnl_actual_usd": pnl_op,
            "ciclos": int(t.get("ciclos_abierta", 1)),
            "estado_op": estado,
            "segunda_en_mira": mira,
            "actualizada_en": ts_art,
        }

        m_stat = stats_monedas.get(tk) or {
            "muestras": 0, "ciclos_positivos": 0, "ciclos_desvio": 0,
            "pnl_acum_usd": 0.0, "ultima_actualizacion": ts_art,
        }
        m_stat["muestras"] = int(m_stat.get("muestras", 0)) + 1
        if pnl_op > 0:
            m_stat["ciclos_positivos"] = int(m_stat.get("ciclos_positivos", 0)) + 1
        elif pnl_op < 0:
            m_stat["ciclos_desvio"] = int(m_stat.get("ciclos_desvio", 0)) + 1
        m_stat["pnl_acum_usd"] = round(float(m_stat.get("pnl_acum_usd", 0.0)) + pnl_op, 2)
        m_stat["ultima_actualizacion"] = ts_art
        stats_monedas[tk] = m_stat

        observaciones.append({
            "fecha": fecha_hoy,
            "ts_art": ts_art,
            "trader": trader_id,
            "moneda": tk,
            "estado": estado,
            "var_vs_entrada_pct": var_ent,
            "pnl_usd": pnl_op,
            "relevo": mira,
        })

    observaciones = observaciones[-500:]
    sugerencias = [
        f"Operación persistente activa: TP rotación +{TP1_ROJAS_PCT:.1f}%, Trailing +{TRAILING_ACTIVACION_PCT:.1f}% / -{TRAILING_RETROCESO_PCT:.1f}% y SL -{SL_ROJAS_PCT:.1f}%.",
        "Revisar cierres del día para ajustar el porcentaje de rotación según volatilidad real de las monedas.",
    ]

    base.update({
        "actualizado_art": ts_art,
        "fecha_ultimo_ciclo": fecha_hoy,
        "total_observaciones": len(observaciones),
        "operaciones_aprendizaje": operaciones_ai,
        "stats_por_moneda": stats_monedas,
        "sugerencias_mejora": sugerencias,
        "observaciones_ciclo": observaciones,
    })
    return base


def generar_y_enviar_reporte_diario(data: dict, aprendizaje_autonomo: dict, enviar_tg: bool = False) -> dict:
    ahora_dt = ahora_art()
    fecha_hoy = ahora_dt.strftime("%Y-%m-%d")
    ts_art = data.get("actualizado_art") or ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    calc = data.get("vineta_4_aprendizaje_y_calculadora", {}).get("calculadora_meta", {})

    obs_hoy = [o for o in (aprendizaje_autonomo.get("observaciones_ciclo") or []) if o.get("fecha") == fecha_hoy]
    cierres_hoy = [c for c in (aprendizaje_autonomo.get("cierres_sprint") or []) if str(c.get("cerrada_en", "")).startswith(fecha_hoy)]

    reporte_diario = {
        "fecha": fecha_hoy,
        "actualizado_art": ts_art,
        "meta_sprint_usd": float(calc.get("meta_semanal_usd", META_SEMANAL_USD)),
        "pnl_cerrado_usd": float(calc.get("pnl_cerrado_sprint_usd", 0.0)),
        "pnl_vivo_actual_usd": float(calc.get("pnl_sprint_actual_usd", 0.0)),
        "faltante_para_meta_usd": float(calc.get("faltante_para_meta_usd", META_SEMANAL_USD)),
        "cierres_hoy": len(cierres_hoy),
        "observaciones_hoy": len(obs_hoy),
        "sugerencias_mejora": aprendizaje_autonomo.get("sugerencias_mejora") or [],
    }

    try:
        with open(JSON_DIARIO_BETA, "w", encoding="utf-8") as f:
            json.dump(reporte_diario, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"⚠️ Error guardando reporte diario: {e}")

    if enviar_tg:
        msg = (
            f"📘 <b>REPORTE DIARIO IA • TRADER IA BETA</b> ({html.escape(fecha_hoy)})\n"
            f"🎯 Meta: <b>{reporte_diario['meta_sprint_usd']:.0f} USD</b> | "
            f"Neto semana: <b>{reporte_diario['pnl_vivo_actual_usd']:+.2f} USD</b> (Cerrado: {reporte_diario['pnl_cerrado_usd']:+.2f}) | "
            f"Falta: <b>{reporte_diario['faltante_para_meta_usd']:.2f} USD</b>\n"
            f"🔄 Cierres ejecutados hoy: <b>{len(cierres_hoy)}</b> | Evaluaciones hoy: <b>{len(obs_hoy)}</b>"
        )
        enviar_telegram(msg)

    return reporte_diario


def generar_excel_beta(data: dict) -> str:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    fill_dark = PatternFill("solid", fgColor="0F172A")
    fill_sub = PatternFill("solid", fgColor="1E293B")
    fill_green = PatternFill("solid", fgColor="DCFCE7")
    fill_red = PatternFill("solid", fgColor="FEE2E2")
    fill_gold = PatternFill("solid", fgColor="FEF3C7")

    font_title = Font(name="Arial", size=11, bold=True, color="FFFFFF")
    font_hdr = Font(name="Arial", size=9.5, bold=True, color="FFFFFF")
    font_body = Font(name="Arial", size=9.5, color="0F172A")
    font_bold = Font(name="Arial", size=9.5, bold=True, color="0F172A")

    thin = Side(style="thin", color="CBD5E1")
    border = Border(left=thin, right=thin, top=thin, bottom=thin)

    def _hdr(ws, title, cols):
        ws.views.sheetView[0].showGridLines = True
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(cols))
        ws["A1"] = title
        ws["A1"].fill, ws["A1"].font = fill_dark, font_title
        ws.row_dimensions[1].height = 24
        for idx, h in enumerate(cols, 1):
            c = ws.cell(3, idx, h)
            c.fill, c.font, c.border = fill_sub, font_hdr, border
            c.alignment = Alignment(horizontal="center", vertical="center")

    ws1 = wb.create_sheet("1_GRUPO_TRADER_VERDE")
    c1 = ["Trader", "Estado", "Moneda", "Entrada ($)", "Actual ($)", "PnL Vivo ($)", "SL ($)", "TP1 ($)", "Relevo", "Plan de Salida"]
    _hdr(ws1, f"VIÑETA 1A • 3 TRADERS VERDES EN ACCIÓN (SIN DUPLICAR) • {data['actualizado_art']}", c1)
    for r_i, t in enumerate(data["vineta_1_grupo_trader_verde"]["traders"], 4):
        vals = [t["trader"], t["estado"], t["ticker"], t["precio_entrada"], t["precio_actual"], t["pnl_op_actual_usd"], t["stop_loss"], t["tp1"], t["siguiente_relevo"], t["plan_salida"]]
        for c_i, v in enumerate(vals, 1):
            cell = ws1.cell(r_i, c_i, v)
            cell.fill, cell.border = fill_green, border
            cell.font = font_bold if c_i in (1, 3, 6) else font_body

    start_radar = 9
    ws1.merge_cells(start_row=start_radar, start_column=1, end_row=start_radar, end_column=10)
    ws1.cell(start_radar, 1, "SEGUIMIENTO CONTINUO • 10 MONEDAS CAZADOR TÁCTICO").fill = fill_dark
    ws1.cell(start_radar, 1).font = font_title
    r_cols = ["#", "Moneda", "Estado Seguimiento", "Aprobada", "Horizonte", "Precio Actual ($)", "SL ($)", "TP1 ($)", "Var 24h %", "Impulso"]
    for idx, h in enumerate(r_cols, 1):
        c = ws1.cell(start_radar + 1, idx, h)
        c.fill, c.font, c.border = fill_sub, font_hdr, border
    for idx_m, m in enumerate(data["vineta_1_grupo_trader_verde"]["radar_10_cazador_tactico"], start_radar + 2):
        vals = [m["rank_cazador"], m["ticker"], m["estado_seguimiento"], "SÍ" if m["aprobada_jefe"] else "NO", m["horizonte"], m["precio_actual"], m["stop_loss"], m["tp1"], round(float(m["var_24h"]) / 100.0, 4), m.get("impulso_score", m["blindaje"])]
        for c_i, v in enumerate(vals, 1):
            cell = ws1.cell(idx_m, c_i, v)
            cell.border, cell.font = border, font_bold if c_i == 2 else font_body
            if c_i == 9:
                cell.number_format = "+0.00%;-0.00%;0.00%"

    ws2 = wb.create_sheet("2_GRUPO_TRADER_ROJO")
    c2 = ["Trader", "Op #", "Estado", "Moneda", "Entrada Real ($)", "Actual ($)", "Var %", "SL ($)", "TP1 ($)", "TP2 ($)", "Ganancia TP1 ($)", "Ganancia TP2 ($)", "PnL Vivo ($)", "2da en Mira (Relevo)", "Próxima Vista", "Plan de Salida"]
    _hdr(ws2, f"VIÑETA 2 • GRUPO TRADER ROJO EN ACCIÓN (OPERACIÓN REAL + 2DA EN MIRA) • {data['actualizado_art']}", c2)
    for r_i, t in enumerate(data["vineta_2_grupo_trader_rojo"]["traders"], 4):
        vals = [t["trader"], t["ranking_opcion"], t["estado"], t["ticker"], t["precio_entrada"], t["precio_actual"], t["var_vs_entrada_pct"], t["stop_loss"], t["tp1"], t["tp2"], t["ganancia_op_tp1_usd"], t["ganancia_op_tp2_usd"], t["pnl_op_actual_usd"], t["siguiente_relevo"], t.get("proxima_vista", ""), t["plan_salida"]]
        row_fill = fill_green if float(t["pnl_op_actual_usd"]) > 0 else (fill_red if float(t["pnl_op_actual_usd"]) < 0 else fill_gold)
        for c_i, v in enumerate(vals, 1):
            cell = ws2.cell(r_i, c_i, v)
            cell.fill, cell.border = row_fill, border
            cell.font = font_bold if c_i in (1, 4, 13) else font_body

    ws3 = wb.create_sheet("3_MESA_LIMPIA_JEFE")
    c3 = ["Rama", "Moneda", "Aprobada Jefe", "Precio Ref ($)", "Var 24h %", "Dictamen / Seguimiento"]
    _hdr(ws3, "VIÑETA 3 • MESA LIMPIA VERDES (10), ROJAS Y GANADORAS EN VIVO", c3)
    fila_idx = 4
    for v in data["vineta_3_mesa_limpia_jefe"]["verdes"]:
        vals = ["VERDE", v["ticker"], "SÍ" if v["aprobada_jefe"] else "NO", v["precio_ref"], round(float(v["var_24h"]) / 100.0, 4), v["motivo_jefe"]]
        for c_i, val in enumerate(vals, 1):
            cell = ws3.cell(fila_idx, c_i, val)
            cell.fill, cell.border, cell.font = fill_green, border, font_body
            if c_i == 5:
                cell.number_format = "+0.00%;-0.00%;0.00%"
        fila_idx += 1
    for r in data["vineta_3_mesa_limpia_jefe"]["rojas"]:
        vals = ["ROJO", r["ticker"], "SÍ" if r["aprobada_jefe"] else "NO", r["precio_ref"], round(float(r["var_24h"]) / 100.0, 4), r["motivo_jefe"]]
        for c_i, val in enumerate(vals, 1):
            cell = ws3.cell(fila_idx, c_i, val)
            cell.fill, cell.border, cell.font = fill_red, border, font_body
            if c_i == 5:
                cell.number_format = "+0.00%;-0.00%;0.00%"
        fila_idx += 1
    for g in data.get("monedas_ganadoras_vivo", []):
        vals = ["GANADORA_VIVO", g["ticker"], "SÍ", g["precio"], round(float(g["cambio_24h"]) / 100.0, 4), f"Vol 24h: ${float(g['vol_usdt']):,.0f}"]
        for c_i, val in enumerate(vals, 1):
            cell = ws3.cell(fila_idx, c_i, val)
            cell.fill, cell.border, cell.font = fill_gold, border, font_bold if c_i == 2 else font_body
            if c_i == 5:
                cell.number_format = "+0.00%;-0.00%;0.00%"
        fila_idx += 1

    ws4 = wb.create_sheet("4_APRENDIZAJE_CALCULADORA")
    c4 = ["Métrica / Parámetro", "Valor"]
    calc = data["vineta_4_aprendizaje_y_calculadora"]["calculadora_meta"]
    apr = data["vineta_4_aprendizaje_y_calculadora"]["aprendizaje"]
    _hdr(ws4, f"VIÑETA 4 • CALCULADORA SPRINT ({calc['meta_semanal_usd']:.0f} USDT / {calc['dias_sprint']} DÍAS)", c4)
    filas_calc = [
        ("Capital Base ($)", calc["capital_base_usd"]),
        ("Capital por Trader ($)", calc["capital_por_trader_usd"]),
        ("Meta Sprint ($)", calc["meta_semanal_usd"]),
        ("PnL Cerrado Semana ($)", calc["pnl_cerrado_sprint_usd"]),
        ("PnL Flotante Vivo ($)", calc["pnl_vivo_simulado_usd"]),
        ("Ganancia Neta Semana ($)", calc["pnl_sprint_actual_usd"]),
        ("Faltante para Meta ($)", calc["faltante_para_meta_usd"]),
        ("Operaciones Cerradas Semana", apr.get("trades_cerrados", 0)),
        ("Ganadoras / Perdedoras", f"{apr.get('ganadoras', 0)} / {apr.get('perdedoras', 0)}"),
        ("Observaciones IA Acumuladas", apr.get("total_observaciones", 0)),
    ]
    for r_i, (k, v) in enumerate(filas_calc, 4):
        ck = ws4.cell(r_i, 1, k)
        cv = ws4.cell(r_i, 2, v)
        ck.fill, cv.fill = fill_gold, fill_gold
        ck.border, cv.border = border, border
        ck.font, cv.font = font_bold, font_body

    ws5 = wb.create_sheet("5_EJECUCION_PRE_GATILLO")
    c5 = ["Trader", "Moneda", "Entrada ($)", "Actual ($)", "Ganancia TP1 ($)", "Ganancia TP2 ($)", "PnL Actual ($)", "2da en Mira (Relevo)", "Próxima Vista", "Plan de Salida"]
    _hdr(ws5, "VIÑETA 5 • EJECUCIÓN EN VIVO, CIERRES Y BITÁCORA", c5)
    v5_ops = data["vineta_5_ejecucion_pre_gatillo_y_ganancias"]["operaciones_rojas"]
    for r_i, op in enumerate(v5_ops, 4):
        vals = [op["trader"], op["moneda"], op["entrada_pre_gatillo"], op["precio_actual"], op["ganancia_trader_tp1_usd"], op["ganancia_trader_tp2_usd"], op["pnl_actual_trader_usd"], op["siguiente_relevo"], op.get("proxima_vista", ""), op["plan_salida"]]
        for c_i, v in enumerate(vals, 1):
            cell = ws5.cell(r_i, c_i, v)
            cell.fill, cell.border = fill_red, border
            cell.font = font_bold if c_i in (1, 2, 7) else font_body

    start_c = 10
    ws5.merge_cells(start_row=start_c, start_column=1, end_row=start_c, end_column=10)
    ws5.cell(start_c, 1, "HISTORIAL DE CIERRES Y ROTACIONES DE LA SEMANA").fill = fill_dark
    ws5.cell(start_c, 1).font = font_title
    cierres = data["vineta_5_ejecucion_pre_gatillo_y_ganancias"].get("cierres_sprint") or []
    if cierres:
        for idx_c, c in enumerate(reversed(cierres), start_c + 1):
            vals_c = [c.get("cerrada_en", ""), c.get("trader", ""), c.get("moneda", ""), c.get("entrada", 0.0), c.get("salida", 0.0), c.get("rend_pct", 0.0), c.get("pnl_usd", 0.0), c.get("motivo", ""), f"Rotó a {c.get('rotada_a', '')}", ""]
            row_fill = fill_green if float(c.get("pnl_usd", 0.0)) >= 0 else fill_red
            for c_i, v in enumerate(vals_c, 1):
                cell = ws5.cell(idx_c, c_i, v)
                cell.fill, cell.border = row_fill, border
                cell.font = font_bold if c_i in (2, 3, 7) else font_body
    else:
        ws5.cell(start_c + 1, 1, "Posiciones abiertas corriendo; aún sin cierres en esta semana.")

    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=12)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(58, max(13, max_len + 3))

    wb.save(EXCEL_SALIDA_BETA)
    return EXCEL_SALIDA_BETA


def enviar_telegram(texto: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not texto:
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "message_thread_id": int(TELEGRAM_TOPIC_ID),
        "text": texto[:4000],
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    try:
        res = requests.post(url, json=payload, timeout=20).json()
        if not res.get("ok"):
            print(f"⚠️ Error Telegram: {res.get('description')}")
    except Exception as e:
        print(f"⚠️ Error enviando mensaje a Telegram: {e}")


def enviar_telegram_documento(ruta: str, caption: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not os.path.exists(ruta):
        return
    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendDocument"
    data = {
        "chat_id": TELEGRAM_CHAT_ID,
        "message_thread_id": int(TELEGRAM_TOPIC_ID),
        "caption": caption[:1020],
        "parse_mode": "HTML",
    }
    try:
        with open(ruta, "rb") as doc:
            res = requests.post(url, data=data, files={"document": doc}, timeout=30).json()
            if not res.get("ok"):
                print(f"⚠️ Error enviando Excel a Telegram: {res.get('description')}")
    except Exception as e:
        print(f"⚠️ Error adjuntando Excel a Telegram: {e}")


def construir_resumen_10m(data: dict) -> str:
    ts = data.get("actualizado_art", "")
    calc = data.get("vineta_4_aprendizaje_y_calculadora", {}).get("calculadora_meta", {})
    v2 = data.get("vineta_2_grupo_trader_rojo", {}).get("traders", [])
    eventos = data.get("eventos_ciclo") or []

    meta_usd = float(calc.get("meta_semanal_usd", META_SEMANAL_USD))
    cerrado_usd = round(float(calc.get("pnl_cerrado_sprint_usd", 0.0)), 2)
    flotante_usd = round(float(calc.get("pnl_vivo_simulado_usd", 0.0)), 2)
    ganancia_actual_usd = round(float(calc.get("pnl_sprint_actual_usd", 0.0)), 2)
    faltante_usd = round(max(0.0, meta_usd - ganancia_actual_usd), 2)
    meta_cumplida = bool(calc.get("meta_cumplida", False))

    lineas_traders = []
    traders_en_perdida = []

    for t in v2[:3]:
        nombre = html.escape(str(t.get("trader") or "TRADER_ROJO"))
        tk = str(t.get("ticker") or "—")
        mira = html.escape(str(t.get("siguiente_relevo") or "—"))
        if not tk or tk == "—":
            lineas_traders.append(f"• <b>{nombre}</b>: — | Entrada: — | Ganancia: <b>$0.00</b> | 2da en mira: <code>{mira}</code>")
            continue

        p_ent = formatear_precio(float(t.get("precio_entrada", 0.0)))
        p_act = formatear_precio(float(t.get("precio_actual", 0.0)))
        pnl_op = round(float(t.get("pnl_op_actual_usd", 0.0)), 2)
        var_pct = round(float(t.get("var_vs_entrada_pct", 0.0)), 2)
        lineas_traders.append(
            f"• <b>{nombre}</b> (<code>{html.escape(tk)}</code>): "
            f"Entrada <code>{html.escape(p_ent)}</code> → <code>{html.escape(p_act)}</code> | "
            f"Ganancia: <b>{pnl_op:+.2f} USD</b> ({var_pct:+.2f}%) | 2da en mira: <code>{mira}</code>"
        )
        if pnl_op < 0:
            traders_en_perdida.append(f"{nombre} ({html.escape(tk)}: {pnl_op:.2f} USD)")

    bloque_eventos = ("\n\n" + "\n".join(eventos[:6])) if eventos else ""

    if meta_cumplida:
        alerta_perdida = "🏁 <b>META SEMANAL CUMPLIDA:</b> Operaciones detenidas para ordenar el capital."
    elif traders_en_perdida:
        alerta_perdida = "⚠️ <b>Con pérdida:</b> " + ", ".join(traders_en_perdida)
    else:
        alerta_perdida = "✅ <b>Sin pérdidas:</b> Ningún trader rojo en negativo"

    cuerpo_traders = "\n".join(lineas_traders) if lineas_traders else "• Sin traders rojos activos"

    return (
        f"🎯 <b>META: {meta_usd:.0f} USD</b> • <code>{html.escape(ts)}</code>\n"
        f"💰 Ganancia neta: <b>{ganancia_actual_usd:+.2f} USD</b> (Cerrado: {cerrado_usd:+.2f} | Vivo: {flotante_usd:+.2f}) | "
        f"Falta para la meta: <b>{faltante_usd:.2f} USD</b>\n\n"
        f"🔴 <b>Traders en rojo (con 2da en mira):</b>\n"
        f"{cuerpo_traders}"
        f"{bloque_eventos}\n\n"
        f"{alerta_perdida}"
    )


def publicar_reporte_beta(data: dict, aprendizaje_autonomo: dict, ruta_excel: str = EXCEL_SALIDA_BETA) -> None:
    ts = data["actualizado_art"]
    resumen_10m = construir_resumen_10m(data)
    enviar_telegram(resumen_10m)

    es_hora_en_punto = ahora_art().minute < INTERVALO_REPORTE_MIN
    if ENVIAR_EXCEL_CADA_CORRIDA or ENVIAR_EXCEL_AHORA or es_hora_en_punto:
        enviar_telegram_documento(
            ruta_excel,
            f"📊 <b>{html.escape(EXCEL_SALIDA_BETA)}</b> • Operación real + cierres + IA ({ts})."
        )

    es_cierre_nocturno = ahora_art().hour >= 22 and ahora_art().minute < INTERVALO_REPORTE_MIN
    if ENVIAR_REPORTE_DIARIO or es_cierre_nocturno:
        generar_y_enviar_reporte_diario(data, aprendizaje_autonomo, enviar_tg=True)
    else:
        generar_y_enviar_reporte_diario(data, aprendizaje_autonomo, enviar_tg=False)


def main():
    inicio = ahora_art()
    print(f"🤖 EJECUTANDO TRADER IA AUTÓNOMO BETA V3 - {inicio.strftime('%Y-%m-%d %H:%M:%S')} ART")

    aprendizaje_previo = cargar_json(JSON_APRENDIZAJE_BETA)
    cerebro = cargar_json(JSON_CEREBRO_CENTRAL)
    estado_mc = cargar_json(JSON_ESTADO_CENTRAL)
    pool_verde_json = cargar_json(JSON_POOL_VERDE)

    precios_vivo = obtener_precios_spot()
    aprendizaje = cargar_historial_y_aprendizaje(aprendizaje_previo, precios_vivo)
    salida = construir_trader_ia_beta(cerebro, estado_mc, pool_verde_json, precios_vivo, aprendizaje)
    aprendizaje_actualizado = actualizar_aprendizaje_autonomo(aprendizaje, salida)
    salida["vineta_4_aprendizaje_y_calculadora"]["aprendizaje"] = aprendizaje_actualizado

    try:
        with open(JSON_ESTADO_BETA, "w", encoding="utf-8") as f:
            json.dump(salida, f, ensure_ascii=False, indent=2)
        with open(JSON_APRENDIZAJE_BETA, "w", encoding="utf-8") as f:
            json.dump(aprendizaje_actualizado, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"⚠️ Error guardando JSONs de Trader IA Autónomo Beta: {e}")

    ruta_excel = generar_excel_beta(salida)
    publicar_reporte_beta(salida, aprendizaje_actualizado, ruta_excel)
    print("✅ TRADER IA AUTÓNOMO BETA finalizado.")


if __name__ == "__main__":
    main()
