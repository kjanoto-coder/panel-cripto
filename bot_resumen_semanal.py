#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTÓNOMO BETA (SPOT - ACCIÓN CONTINUA AL ALZA)
- Flujo de mando: Matriz Central -> Asistentes + Jefe -> Trader.
- Siempre mantiene posiciones activas con una segunda moneda lista en etapa pre-gatillo
  en la mira para rotar capital sin detener la operación.
- Evalúa continuamente las candidatas en etapa pre-gatillo y registra aprendizaje por
  operación/ciclo para entregar un reporte diario accionable de mejoras.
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

ARRANCAR_DESDE_CERO = os.getenv("ARRANCAR_DESDE_CERO", "true").strip().lower() in ("1", "true", "si", "yes")

MAX_DIST_PRE_GATILLO_PCT = float(os.getenv("MAX_DIST_PRE_GATILLO_PCT", "0.8"))
SL_ROJAS_PCT = float(os.getenv("SL_ROJAS_PCT", "3.5"))
TP1_ROJAS_PCT = float(os.getenv("TP1_ROJAS_PCT", "8.0"))
TP2_ROJAS_PCT = float(os.getenv("TP2_ROJAS_PCT", "15.0"))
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


def obtener_ganadoras_mercado(precios_vivo: dict, top_n: int = 6) -> list:
    candidatas = [
        m for m in precios_vivo.values()
        if float(m.get("vol_usdt", 0.0)) >= 250_000.0 and float(m.get("cambio_24h", 0.0)) > 0
    ]
    candidatas.sort(key=lambda x: (-float(x.get("cambio_24h", 0.0)), -float(x.get("vol_usdt", 0.0))))
    return candidatas[:top_n]


def cargar_historial_y_aprendizaje(aprendizaje_previo: dict, precios_vivo: dict) -> dict:
    ruta_xl = buscar_archivo(EXCEL_HISTORIAL_PREVIO)
    trades_previos = []
    posiciones_abiertas_previas = []
    bitacora_perdidas_hist = []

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
                    rend_pct = a_float(row.get("Rend. Neto (%)"), 0.0)
                    dd_pct = a_float(row.get("Max Drawdown (%)"), 0.0)
                    cap = a_float(row.get("Capital ($)"), CAPITAL_BASE_USD / 3.0)
                    p_ent = a_float(row.get("Precio Entrada"), 0.0)
                    vivo = precios_vivo.get(tk, {})
                    p_act = float(vivo.get("precio") or a_float(row.get("Precio Actual"), 0.0) or 0.0)

                    if "ABIERTA" in estado and p_ent > 0 and p_act > 0 and cap > 0:
                        rend_pct = round(((p_act - p_ent) / p_ent) * 100.0, 2)
                        pnl_usd = round(cap * (rend_pct / 100.0), 2)

                    origen = str(row.get("Respaldo Origen") or row.get("Dictamen") or "").upper()
                    rama = "VERDE" if "VERDE" in origen or "BASE" in origen or "SOPORTE" in origen else "ROJO"

                    item = {
                        "semana": str(row.get("Semana") or ""),
                        "trader": str(row.get("Trader Asignado") or ""),
                        "ticker": tk,
                        "rama": rama,
                        "estado": estado,
                        "capital": cap,
                        "precio_entrada": p_ent,
                        "precio_actual": p_act,
                        "pnl_usd": pnl_usd,
                        "rend_pct": rend_pct,
                        "drawdown_pct": dd_pct,
                    }
                    trades_previos.append(item)
                    if "ABIERTA" in estado:
                        posiciones_abiertas_previas.append(item)
                    if pnl_usd < 0:
                        bitacora_perdidas_hist.append({
                            "semana": item["semana"],
                            "trader": item["trader"],
                            "ticker": tk,
                            "rama": rama,
                            "estado": estado,
                            "perdida_usd": pnl_usd,
                            "rend_pct": rend_pct,
                            "drawdown_pct": dd_pct,
                            "motivo_registro": "Pérdida registrada: incumple regla de 0 pérdidas; ajustar pase pre-gatillo de Asistentes + Jefe",
                        })
        except Exception:
            pass

    cerradas = [t for t in trades_previos if "CERRADA" in t["estado"]]
    pnl_cerrado_hist = round(sum(t["pnl_usd"] for t in cerradas), 2)
    pnl_abierto_hist_raw = round(sum(t["pnl_usd"] for t in posiciones_abiertas_previas), 2)
    pnl_sprint_actual_usd = 0.0 if ARRANCAR_DESDE_CERO else pnl_abierto_hist_raw

    ganadoras = [t for t in cerradas if t["pnl_usd"] > 0]
    perdedoras = [t for t in cerradas if t["pnl_usd"] < 0]

    win_rate_pct = round((len(ganadoras) / len(cerradas)) * 100.0, 1) if cerradas else 0.0
    prom_ganancia = round(sum(t["pnl_usd"] for t in ganadoras) / len(ganadoras), 2) if ganadoras else 0.0
    prom_perdida = round(sum(t["pnl_usd"] for t in perdedoras) / len(perdedoras), 2) if perdedoras else 0.0
    dd_promedio = round(sum(abs(t["drawdown_pct"]) for t in cerradas) / len(cerradas), 2) if cerradas else 3.5

    verdes_hist = [t for t in cerradas if t["rama"] == "VERDE"]
    rojas_hist = [t for t in cerradas if t["rama"] == "ROJO"]

    pnl_verdes = round(sum(t["pnl_usd"] for t in verdes_hist), 2)
    pnl_rojas = round(sum(t["pnl_usd"] for t in rojas_hist), 2)

    lecciones = [
        "Acción continua sin pausas: cada trader opera su moneda y mantiene lista una segunda en etapa pre-gatillo para rotar.",
        "Monitoreo permanente en pre-gatillo para anticipar entradas al alza y aplicar salida escalonada (TP1/TP2/protección/SL).",
        "IA de aprendizaje continuo: registra cada operación y rotación para proponer mejoras diarias concretas.",
    ]

    prev_dict = dict(aprendizaje_previo or {})

    return {
        "arrancar_desde_cero": ARRANCAR_DESDE_CERO,
        "cero_perdidas_estricto": CERO_PERDIDAS_ESTRICTO,
        "trades_cerrados": len(cerradas),
        "ganadoras": len(ganadoras),
        "perdedoras": len(perdedoras),
        "win_rate_pct": win_rate_pct,
        "prom_ganancia_usd": prom_ganancia,
        "prom_perdida_usd": prom_perdida,
        "dd_promedio_pct": dd_promedio,
        "pnl_cerrado_hist_usd": pnl_cerrado_hist,
        "pnl_abierto_hist_raw_usd": pnl_abierto_hist_raw,
        "pnl_sprint_actual_usd": pnl_sprint_actual_usd,
        "pnl_verdes_hist_usd": pnl_verdes,
        "pnl_rojas_hist_usd": pnl_rojas,
        "posiciones_abiertas_previas": posiciones_abiertas_previas,
        "bitacora_perdidas_hist": bitacora_perdidas_hist,
        "parametros_calibrados": {
            "max_dist_pre_gatillo_pct": MAX_DIST_PRE_GATILLO_PCT,
            "sl_rojas_pct": SL_ROJAS_PCT,
            "tp1_rojas_pct": TP1_ROJAS_PCT,
            "tp2_rojas_pct": TP2_ROJAS_PCT,
            "sl_verdes_pct": SL_VERDES_PCT,
            "tp1_verdes_pct": TP1_VERDES_PCT,
            "tp2_verdes_pct": TP2_VERDES_PCT,
            "max_dias_maduracion_verde": MAX_DIAS_MADURACION_VERDE,
        },
        "lecciones_activas": lecciones,
        "pnl_cerrado_ciclo_usd": round(float(prev_dict.get("pnl_cerrado_ciclo_usd", 0.0)), 2),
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
    ops_ganadoras_sprint: int = 0,
    incluir_arrastre_perdidas: bool = False,
    pnl_vivo_total_usd: float = 0.0,
) -> dict:
    slot_usd = CAPITAL_BASE_USD / 3.0
    ops_plan = max(1, OPERACIONES_SEMANALES_META)
    dias_plan = max(1, DIAS_SPRINT_META)

    arrastre_usd = abs(min(0.0, float(aprendizaje.get("pnl_cerrado_hist_usd", 0.0)))) if incluir_arrastre_perdidas else 0.0
    ganancia_cerrada_ciclo = float(aprendizaje.get("pnl_cerrado_ciclo_usd", 0.0))
    pnl_sprint_usd = float(aprendizaje.get("pnl_sprint_actual_usd", 0.0)) + ganancia_cerrada_ciclo + float(pnl_vivo_total_usd)

    objetivo_bruto_usd = round(META_SEMANAL_USD + arrastre_usd, 2)
    faltante_usd = round(max(0.0, objetivo_bruto_usd - pnl_sprint_usd), 2)

    ops_restantes = max(1, ops_plan - max(0, ops_ganadoras_sprint))
    meta_rojas_usd = round(objetivo_bruto_usd * 0.60, 2)
    meta_verdes_usd = round(objetivo_bruto_usd * 0.40, 2)

    por_op_plan_usd = round(objetivo_bruto_usd / ops_plan, 2)
    por_op_restante_usd = round(faltante_usd / ops_restantes, 2)
    por_dia_plan_usd = round(faltante_usd / dias_plan, 2)

    pct_sobre_slot_plan = round((por_op_plan_usd / slot_usd) * 100.0, 2) if slot_usd > 0 else 0.0
    pct_sobre_slot_restante = round((por_op_restante_usd / slot_usd) * 100.0, 2) if slot_usd > 0 else 0.0
    pct_sobre_base_total = round((objetivo_bruto_usd / CAPITAL_BASE_USD) * 100.0, 2) if CAPITAL_BASE_USD > 0 else 0.0

    return {
        "capital_base_usd": round(CAPITAL_BASE_USD, 2),
        "capital_por_trader_usd": round(slot_usd, 2),
        "meta_semanal_usd": round(META_SEMANAL_USD, 2),
        "dias_sprint": dias_plan,
        "ritmo_diario_usd": por_dia_plan_usd,
        "arrastre_perdidas_incluido_usd": round(arrastre_usd, 2),
        "objetivo_bruto_usd": objetivo_bruto_usd,
        "pnl_sprint_actual_usd": round(pnl_sprint_usd, 2),
        "pnl_vivo_simulado_usd": round(float(pnl_vivo_total_usd), 2),
        "faltante_para_meta_usd": faltante_usd,
        "operaciones_meta_semana": ops_plan,
        "operaciones_restantes": ops_restantes,
        "meta_rama_roja_usd": meta_rojas_usd,
        "meta_rama_verde_usd": meta_verdes_usd,
        "usd_por_op_plan": por_op_plan_usd,
        "usd_por_op_restante": por_op_restante_usd,
        "pct_necesario_por_op_plan": pct_sobre_slot_plan,
        "pct_necesario_por_op_restante": pct_sobre_slot_restante,
        "pct_total_sobre_capital_base": pct_sobre_base_total,
    }


def _plan_salida_profesional(p_ent: float, p_act: float, sl_p: float, tp1_p: float, tp2_p: float) -> str:
    if p_ent <= 0:
        return "Sin orden"
    if p_act >= tp2_p and tp2_p > 0:
        return f"COBRAR TP2 ({formatear_precio(tp2_p)}) y rotar a segunda en mira"
    if p_act >= tp1_p and tp1_p > 0:
        be_plus = round(p_ent * 1.015, 8)
        return f"ASEGURAR TP1 ({formatear_precio(tp1_p)}), proteger en {formatear_precio(be_plus)} y rotar"
    if p_act > p_ent:
        trail_stop = round(p_act * 0.985, 8)
        return f"En subida: proteger en {formatear_precio(trail_stop)} -> TP1 {formatear_precio(tp1_p)} / TP2 {formatear_precio(tp2_p)}"
    return f"Corte defensivo en {formatear_precio(sl_p)} | Objetivo subida TP1 {formatear_precio(tp1_p)} / TP2 {formatear_precio(tp2_p)}"


def _puntaje_impulso_alza(var_24h: float, vol_usdt: float, base_score: float = 70.0) -> float:
    bonus_momentum = max(-8.0, min(15.0, var_24h * 0.6))
    bonus_liquidez = 4.0 if vol_usdt >= 2_000_000 else (2.0 if vol_usdt >= 500_000 else 0.0)
    return round(base_score + bonus_momentum + bonus_liquidez, 2)


def construir_trader_ia_beta(cerebro: dict, estado_mc: dict, pool_verde_json: dict, precios_vivo: dict, aprendizaje: dict) -> dict:
    ahora_dt = ahora_art()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    semana_iso = ahora_dt.strftime("%Y-W%V")
    slot_usd = round(CAPITAL_BASE_USD / 3.0, 2)

    abiertas_prev = aprendizaje.get("posiciones_abiertas_previas") or []
    tickers_en_custodia = set() if ARRANCAR_DESDE_CERO else {x["ticker"] for x in abiertas_prev if x.get("ticker")}

    e1_top10 = cerebro.get("etapa_1_cazador_top10") or []
    e2_bloque = cerebro.get("etapa_2_preexplosion") or {}
    pool_verde_mc = e2_bloque.get("pool_verde_continuo") or []
    if not pool_verde_mc and isinstance(pool_verde_json.get("monedas"), dict):
        pool_verde_mc = list(pool_verde_json["monedas"].values())

    e3_verdes_mc = cerebro.get("etapa_3_mesa_trader_verdes") or []
    e4_bloque = cerebro.get("etapa_4_mesa_trader_rojas") or {}
    e4_top10_mc = e4_bloque.get("top_10_priorizadas") or []

    ganadoras_mercado = obtener_ganadoras_mercado(precios_vivo, top_n=6)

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
        p_ref = float(
            vivo.get("precio")
            or aux.get("precio_actual")
            or aux.get("precio_entrada")
            or item_e1.get("precio_actual")
            or 0.0
        )
        var_24h = float(vivo.get("cambio_24h", aux.get("var_24h", item_e1.get("var_24h", 0.0))))
        vol_usdt = float(vivo.get("vol_usdt", aux.get("vol_usdt", item_e1.get("vol_usdt", 0.0))))
        blindaje = float(item_e1.get("blindaje_pct", aux.get("blindaje_e1", 75.0)))
        sl_p = round(p_ref * (1.0 - SL_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0
        tp1_p = round(p_ref * (1.0 + TP1_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0
        tp2_p = round(p_ref * (1.0 + TP2_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0
        dentro_7d = dias_est <= MAX_DIAS_MADURACION_VERDE
        en_cust = tk in tickers_en_custodia
        aprobada = (not en_cust) and dentro_7d and (p_ref > 0)

        radar_10_verdes.append({
            "rank_cazador": idx,
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "estado_seguimiento": "EN_CUSTODIA_PREVIA" if en_cust else ("OPERANDO_ALZA_VERDE" if aprobada else "REVISAR_VENTANA_7D"),
            "aprobada_jefe": aprobada,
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

    for p in pool_verde_mc:
        if len(radar_10_verdes) >= 10:
            break
        tk = normalizar_ticker(p.get("ticker"))
        if not tk or tk in vistos_10:
            continue
        vistos_10.add(tk)
        vivo = precios_vivo.get(tk, {})
        horiz = str(p.get("ventana_dias") or "2-5 días")
        dias_est = extraer_dias_ventana(horiz)
        p_ref = float(vivo.get("precio") or p.get("precio_actual") or 0.0)
        var_24h = float(vivo.get("cambio_24h", p.get("var_24h", 0.0)))
        vol_usdt = float(vivo.get("vol_usdt", p.get("vol_usdt", 0.0)))
        blindaje = float(p.get("blindaje_e1", 72.0))
        sl_p = round(p_ref * (1.0 - SL_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0
        tp1_p = round(p_ref * (1.0 + TP1_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0
        tp2_p = round(p_ref * (1.0 + TP2_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0
        radar_10_verdes.append({
            "rank_cazador": len(radar_10_verdes) + 1,
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "estado_seguimiento": "OPERANDO_ALZA_VERDE" if p_ref > 0 else "SIN_PRECIO",
            "aprobada_jefe": p_ref > 0 and dias_est <= MAX_DIAS_MADURACION_VERDE,
            "horizonte": horiz,
            "dias_maduracion_est": dias_est,
            "dentro_7_dias": dias_est <= MAX_DIAS_MADURACION_VERDE,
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

    candidatas_verdes_unicas = [
        m for m in radar_10_verdes
        if m["precio_actual"] > 0 and m["ticker"] not in tickers_en_custodia
    ]
    candidatas_verdes_unicas.sort(
        key=lambda x: (0 if x["dentro_7_dias"] else 1, -float(x["impulso_score"]), -float(x["vol_usdt"]))
    )

    traders_verdes_nombres = ["TRADER_VERDE_1", "TRADER_VERDE_2", "TRADER_VERDE_3"]
    asignaciones_verdes = candidatas_verdes_unicas[:len(traders_verdes_nombres)]
    relevos_verdes = candidatas_verdes_unicas[len(traders_verdes_nombres):len(traders_verdes_nombres) * 2]
    tickers_asignados_verdes = {m["ticker"] for m in asignaciones_verdes}

    grupo_trader_verde = []
    registro_perdidas = [] if ARRANCAR_DESDE_CERO else list(aprendizaje.get("bitacora_perdidas_hist") or [])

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
            var_vs_ent = round(((p_a - p_e) / p_e) * 100.0, 2) if p_e > 0 else 0.0
            pnl_v_usd = round(slot_usd * (var_vs_ent / 100.0), 2)
            gan_tp1_v = round(slot_usd * (TP1_VERDES_PCT / 100.0), 2)
            plan_sal_v = _plan_salida_profesional(p_e, p_a, sl_p, tp1_p, tp2_p)

            if pnl_v_usd < 0:
                estado_v = "DESVIO_BAJO_CERO_REGISTRADO"
                registro_perdidas.append({
                    "semana": semana_iso,
                    "trader": t_nombre,
                    "ticker": mon["ticker"],
                    "rama": "VERDE",
                    "estado": estado_v,
                    "perdida_usd": pnl_v_usd,
                    "rend_pct": var_vs_ent,
                    "drawdown_pct": min(0.0, var_vs_ent),
                    "motivo_registro": f"Regla 0 pérdidas: {t_nombre} en {mon['ticker']} marca {pnl_v_usd:+.2f} USDT ({var_vs_ent:+.2f}%)",
                })
            else:
                estado_v = "OPERANDO_ALZA_EN_VIVO"

            grupo_trader_verde.append({
                "trader": t_nombre,
                "estado": estado_v,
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
                "var_vs_entrada_pct": var_vs_ent,
                "pnl_op_actual_usd": pnl_v_usd,
                "ganancia_op_tp1_usd": gan_tp1_v,
                "siguiente_relevo": relevo_v_txt,
                "plan_salida": plan_sal_v,
                "asignacion_usd": slot_usd,
                "flujo_compra": f"Pase Asistentes+Jefe • Impulso {mon['impulso_score']:.1f} sin repetir",
            })
        else:
            grupo_trader_verde.append({
                "trader": t_nombre,
                "estado": "ROTANDO_A_RELEVO",
                "ticker": "—",
                "symbol": "—",
                "horizonte": f"<= {MAX_DIAS_MADURACION_VERDE} días",
                "dias_maduracion_est": 0,
                "precio_entrada": 0.0,
                "precio_actual": 0.0,
                "stop_loss": 0.0,
                "tp1": 0.0,
                "tp2": 0.0,
                "var_24h": 0.0,
                "var_vs_entrada_pct": 0.0,
                "pnl_op_actual_usd": 0.0,
                "ganancia_op_tp1_usd": 0.0,
                "siguiente_relevo": relevo_v_txt,
                "plan_salida": "Sin posición abierta",
                "asignacion_usd": 0.0,
                "flujo_compra": "Asistentes+Jefe pasando próximo relevo alcista",
            })

    candidatas_rojas = []
    vistos_r = set()
    excluidos_rojas = tickers_en_custodia | tickers_asignados_verdes

    def _agregar_candidata_roja(tk_raw, p_ent_raw, p_act_raw, score_raw, fase_raw, alin_raw, bb_raw, var_24h_raw, vol_raw, origen_txt):
        tk = normalizar_ticker(tk_raw)
        if not tk or tk in vistos_r or tk in excluidos_rojas:
            return
        vivo = precios_vivo.get(tk, {})
        p_ent = float(p_ent_raw or vivo.get("precio") or 0.0)
        p_act = float(vivo.get("precio") or p_act_raw or p_ent)
        if p_ent <= 0 and p_act <= 0:
            return
        if p_ent <= 0:
            p_ent = p_act
        if p_act <= 0:
            p_act = p_ent

        vistos_r.add(tk)
        score = float(score_raw if score_raw is not None else 75.0)
        fase = str(fase_raw or "ROJO").upper()
        alin = str(alin_raw or "2/4")
        var_24h = float(vivo.get("cambio_24h", var_24h_raw if var_24h_raw is not None else 0.0))
        vol_usdt = float(vivo.get("vol_usdt", vol_raw if vol_raw is not None else 0.0))

        dist_pct = round(((p_act - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
        abs_dist = abs(dist_pct)
        en_pre_gatillo = abs_dist <= MAX_DIST_PRE_GATILLO_PCT

        bonus_pre_gatillo = 8.0 if en_pre_gatillo else (-2.0 if abs_dist > MAX_DIST_PRE_GATILLO_PCT * 2 else 0.0)
        bonus_gatillo = 4.0 if ("3/4" in alin or "4/4" in alin) else (2.0 if "2/4" in alin else 0.0)
        bonus_rojo = 3.0 if fase == "ROJO" else (1.0 if fase == "AMARILLO" else 0.0)
        rank_score = round(
            _puntaje_impulso_alza(var_24h, vol_usdt, score) + bonus_pre_gatillo + bonus_gatillo + bonus_rojo - (abs_dist * 0.5),
            2,
        )

        estado_pg = "LISTA_PRE_GATILLO" if en_pre_gatillo else ("CERCA_PRE_GATILLO" if abs_dist <= MAX_DIST_PRE_GATILLO_PCT * 2 else "EN_RADAR_AJUSTE")
        pase_jefe_txt = (
            f"{origen_txt} (Score {score:.1f}, 5m {alin}, dist {dist_pct:+.2f}%) -> Pre-gatillo {formatear_precio(p_ent)}"
        )

        candidatas_rojas.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "fase": fase,
            "score_base": score,
            "rank_score": rank_score,
            "alineacion_5m": alin,
            "bb_1h": str(bb_raw or "Comprimida"),
            "precio_entrada": p_ent,
            "precio_actual": p_act,
            "distancia_pre_gatillo_pct": dist_pct,
            "en_pre_gatillo": en_pre_gatillo,
            "estado_pre_gatillo": estado_pg,
            "var_24h": var_24h,
            "vol_usdt": vol_usdt,
            "criterio_decision": pase_jefe_txt,
        })

    for r in e4_top10_mc:
        _agregar_candidata_roja(
            r.get("ticker"),
            r.get("precio_entrada"),
            r.get("precio_actual"),
            r.get("score_final", 75.0),
            r.get("color", "ROJO"),
            r.get("alineacion_5m", "2/4"),
            r.get("bb_1h", "Comprimida"),
            r.get("var_24h", 0.0),
            r.get("vol_usdt", 0.0),
            "Pase Asistentes+Jefe",
        )

    for m in e1_top10:
        if len(candidatas_rojas) >= 12:
            break
        _agregar_candidata_roja(
            m.get("ticker"),
            m.get("precio_actual"),
            m.get("precio_actual"),
            m.get("blindaje_pct", 75.0),
            "ROJO",
            "2/4",
            "Observación",
            m.get("var_24h", 0.0),
            m.get("vol_usdt", 0.0),
            "Radar Cazador+Jefe",
        )

    for g in ganadoras_mercado:
        if len(candidatas_rojas) >= 12:
            break
        _agregar_candidata_roja(
            g.get("ticker"),
            g.get("precio"),
            g.get("precio"),
            75.0,
            "ROJO",
            "3/4",
            "Impulso Ganadora",
            g.get("cambio_24h", 0.0),
            g.get("vol_usdt", 0.0),
            "Flujo Mercado+Jefe",
        )

    candidatas_rojas.sort(
        key=lambda x: (
            0 if x["en_pre_gatillo"] else 1,
            -float(x["rank_score"]),
            abs(float(x["distancia_pre_gatillo_pct"])),
            -float(x["vol_usdt"]),
        )
    )

    en_pre_gatillo_pool = [c for c in candidatas_rojas if c["en_pre_gatillo"]]
    otras_candidatas_pool = [c for c in candidatas_rojas if not c["en_pre_gatillo"]]
    cola_continua_rojas = en_pre_gatillo_pool + otras_candidatas_pool

    top_3_rojas = cola_continua_rojas[:3]
    segunda_en_mira_pool = [c for c in cola_continua_rojas[3:] if c["en_pre_gatillo"]] + [c for c in cola_continua_rojas[3:] if not c["en_pre_gatillo"]]
    segunda_en_mira_rojas = segunda_en_mira_pool[:3]
    proximas_vistas_rojas = segunda_en_mira_pool[3:6]

    grupo_trader_rojo = []
    traders_rojos_nombres = ["TRADER_ROJO_1", "TRADER_ROJO_2", "TRADER_ROJO_3"]

    for idx_r, r_nombre in enumerate(traders_rojos_nombres):
        mira_mon = segunda_en_mira_rojas[idx_r] if idx_r < len(segunda_en_mira_rojas) else None
        proxima_mon = proximas_vistas_rojas[idx_r] if idx_r < len(proximas_vistas_rojas) else None

        if mira_mon:
            etiqueta_pg = "PRE-GATILLO LISTO" if mira_mon["en_pre_gatillo"] else f"DIST {mira_mon['distancia_pre_gatillo_pct']:+.2f}%"
            relevo_txt = f"{mira_mon['ticker']} @ {formatear_precio(mira_mon['precio_entrada'])} ({etiqueta_pg})"
        else:
            relevo_txt = "Evaluando próxima moneda en pre-gatillo"

        proxima_vista_txt = (
            f"{proxima_mon['ticker']} @ {formatear_precio(proxima_mon['precio_entrada'])}"
            if proxima_mon else "Análisis continuo en pre-gatillo"
        )

        if idx_r < len(top_3_rojas):
            mon = top_3_rojas[idx_r]
            p_e = mon["precio_entrada"]
            p_a = mon["precio_actual"] if mon["precio_actual"] > 0 else p_e
            sl_p = round(p_e * (1.0 - SL_ROJAS_PCT / 100.0), 8)
            tp1_p = round(p_e * (1.0 + TP1_ROJAS_PCT / 100.0), 8)
            tp2_p = round(p_e * (1.0 + TP2_ROJAS_PCT / 100.0), 8)

            distancia_pre_gatillo_pct = round(((p_a - p_e) / p_e) * 100.0, 2) if p_e > 0 else 0.0
            en_zona_pre_gatillo = abs(distancia_pre_gatillo_pct) <= MAX_DIST_PRE_GATILLO_PCT

            var_vs_ent_pct = round(((p_a - p_e) / p_e) * 100.0, 2) if p_e > 0 else 0.0
            avance_tp1_pct = round(max(0.0, min(100.0, (var_vs_ent_pct / TP1_ROJAS_PCT) * 100.0)), 1) if TP1_ROJAS_PCT > 0 else 0.0
            alcanzo_tp1 = p_a >= tp1_p if tp1_p > 0 else False
            alcanzo_tp2 = p_a >= tp2_p if tp2_p > 0 else False

            gan_tp1_usd = round(slot_usd * (TP1_ROJAS_PCT / 100.0), 2)
            gan_tp2_usd = round(slot_usd * (TP2_ROJAS_PCT / 100.0), 2)
            pnl_op_actual_usd = round(slot_usd * (var_vs_ent_pct / 100.0), 2)
            salida_plan = _plan_salida_profesional(p_e, p_a, sl_p, tp1_p, tp2_p)

            if alcanzo_tp2:
                estado_op = "GANADORA_TP2_ROTAR_MIRA"
                alcance_txt = f"TP2 alcanzado ({pnl_op_actual_usd:+.2f} USD) -> Rotar a segunda en mira: {relevo_txt}"
            elif alcanzo_tp1:
                estado_op = "GANADORA_TP1_ROTAR_MIRA"
                alcance_txt = f"TP1 alcanzado ({pnl_op_actual_usd:+.2f} USD) -> Segunda en mira: {relevo_txt}"
            elif pnl_op_actual_usd < 0:
                estado_op = "DESVIO_BAJO_CERO_REGISTRADO"
                alcance_txt = f"Con pérdida ({pnl_op_actual_usd:+.2f} USD) • Segunda en mira lista: {relevo_txt}"
                registro_perdidas.append({
                    "semana": semana_iso,
                    "trader": r_nombre,
                    "ticker": mon["ticker"],
                    "rama": "ROJO",
                    "estado": estado_op,
                    "perdida_usd": pnl_op_actual_usd,
                    "rend_pct": var_vs_ent_pct,
                    "drawdown_pct": min(0.0, var_vs_ent_pct),
                    "motivo_registro": (
                        f"Regla 0 pérdidas: {r_nombre} en {mon['ticker']} marca {pnl_op_actual_usd:+.2f} USD "
                        f"({var_vs_ent_pct:+.2f}%) vs entrada {formatear_precio(p_e)}"
                    ),
                })
            else:
                estado_op = "PRE_GATILLO_ACTIVO" if en_zona_pre_gatillo else "EN_SUBIDA_ACTIVA"
                alcance_txt = (
                    f"{'En pre-gatillo' if en_zona_pre_gatillo else 'En subida'} • Avance TP1 {avance_tp1_pct:.1f}% "
                    f"({pnl_op_actual_usd:+.2f} USD) • 2da en mira: {relevo_txt}"
                )

            grupo_trader_rojo.append({
                "trader": r_nombre,
                "ranking_opcion": idx_r + 1,
                "estado": estado_op,
                "ticker": mon["ticker"],
                "symbol": mon["symbol"],
                "fase": mon["fase"],
                "score": mon["score_base"],
                "alineacion_5m": mon["alineacion_5m"],
                "bb_1h": mon["bb_1h"],
                "criterio_decision": mon["criterio_decision"],
                "precio_entrada": p_e,
                "precio_actual": p_a,
                "distancia_pre_gatillo_pct": distancia_pre_gatillo_pct,
                "stop_loss": sl_p,
                "tp1": tp1_p,
                "tp2": tp2_p,
                "plan_salida": salida_plan,
                "siguiente_relevo": relevo_txt,
                "segunda_en_mira": mira_mon["ticker"] if mira_mon else "—",
                "proxima_vista": proxima_vista_txt,
                "var_vs_entrada_pct": var_vs_ent_pct,
                "avance_tp1_pct": avance_tp1_pct,
                "alcanzo_tp1": alcanzo_tp1,
                "alcanzo_tp2": alcanzo_tp2,
                "alcance_ganadora_txt": alcance_txt,
                "asignacion_usd": slot_usd,
                "ganancia_op_tp1_usd": gan_tp1_usd,
                "ganancia_op_tp2_usd": gan_tp2_usd,
                "pnl_op_actual_usd": pnl_op_actual_usd,
                "var_24h": mon["var_24h"],
            })
        else:
            grupo_trader_rojo.append({
                "trader": r_nombre,
                "ranking_opcion": idx_r + 1,
                "estado": "TOMANDO_PRE_GATILLO",
                "ticker": "—",
                "symbol": "—",
                "fase": "ROJO",
                "score": 0.0,
                "alineacion_5m": "0/4",
                "bb_1h": "—",
                "criterio_decision": "Tomando siguiente moneda lista en pre-gatillo",
                "precio_entrada": 0.0,
                "precio_actual": 0.0,
                "distancia_pre_gatillo_pct": 0.0,
                "stop_loss": 0.0,
                "tp1": 0.0,
                "tp2": 0.0,
                "plan_salida": "Preparando entrada pre-gatillo",
                "siguiente_relevo": relevo_txt,
                "segunda_en_mira": mira_mon["ticker"] if mira_mon else "—",
                "proxima_vista": proxima_vista_txt,
                "var_vs_entrada_pct": 0.0,
                "avance_tp1_pct": 0.0,
                "alcanzo_tp1": False,
                "alcanzo_tp2": False,
                "alcance_ganadora_txt": f"Rotación inmediata • 2da en mira: {relevo_txt}",
                "asignacion_usd": 0.0,
                "ganancia_op_tp1_usd": 0.0,
                "ganancia_op_tp2_usd": 0.0,
                "pnl_op_actual_usd": 0.0,
                "var_24h": 0.0,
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
            "aprobada_jefe": i < 3 and c["precio_entrada"] > 0,
            "motivo_jefe": f"[{c['estado_pre_gatillo']}] {c['criterio_decision']}",
            "precio_ref": c["precio_entrada"],
            "var_24h": c["var_24h"],
        }
        for i, c in enumerate(cola_continua_rojas[:9])
    ]

    pnl_vivo_rojas = round(sum(float(t.get("pnl_op_actual_usd", 0.0)) for t in grupo_trader_rojo), 2)
    pnl_vivo_verdes = round(sum(float(t.get("pnl_op_actual_usd", 0.0)) for t in grupo_trader_verde), 2)
    pnl_vivo_total = round(pnl_vivo_rojas + pnl_vivo_verdes, 2)

    incluir_arrastre = os.getenv("INCLUIR_ARRASTRE_PERDIDAS", "false").strip().lower() in ("1", "true", "si", "yes")
    ops_ganadoras_sprint = 0 if ARRANCAR_DESDE_CERO else int(aprendizaje.get("ganadoras", 0))
    calculadora = calcular_meta_semanal(
        aprendizaje=aprendizaje,
        ops_ganadoras_sprint=ops_ganadoras_sprint,
        incluir_arrastre_perdidas=incluir_arrastre,
        pnl_vivo_total_usd=pnl_vivo_total,
    )

    vineta_5_ejecucion_pre_gatillo = {
        "rol_trader": "Opera sin pausas en pre-gatillo, mantiene segunda moneda lista en la mira para rotar y aprende de cada operación",
        "objetivo_entrada": "Entrar en zona pre-gatillo analizada, rotar con continuidad y cumplir regla de 0 pérdidas",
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
        "total_perdidas_registradas": len(registro_perdidas),
        "registro_perdidas": registro_perdidas,
    }

    return {
        "bot": "TRADER IA AUTÓNOMO BETA",
        "mercado": "BINANCE_SPOT",
        "version": "BETA-2.1-PREGATILLO-AI",
        "actualizado_art": ts_art,
        "semana": semana_iso,
        "intervalo_reporte_min": INTERVALO_REPORTE_MIN,
        "arrancar_desde_cero": ARRANCAR_DESDE_CERO,
        "regla_cero_perdidas": CERO_PERDIDAS_ESTRICTO,
        "mando": "Matriz Central -> Asistentes + Jefe -> Trader (Pre-gatillo continuo + 2da en mira + IA diaria)",
        "monedas_ganadoras_vivo": ganadoras_mercado,
        "pool_pre_gatillo_evaluado": [
            {
                "ticker": c["ticker"],
                "precio_ref": c["precio_entrada"],
                "precio_actual": c["precio_actual"],
                "dist_pre_gatillo_pct": c["distancia_pre_gatillo_pct"],
                "en_pre_gatillo": c["en_pre_gatillo"],
                "estado_pre_gatillo": c["estado_pre_gatillo"],
                "rank_score": c["rank_score"],
            }
            for c in cola_continua_rojas[:8]
        ],
        "vineta_1_grupo_trader_verde": {
            "traders_count": 3,
            "radar_10_cazador_tactico": radar_10_verdes,
            "traders": grupo_trader_verde,
        },
        "vineta_2_grupo_trader_rojo": {
            "traders_count": 3,
            "cero_perdidas_estricto": CERO_PERDIDAS_ESTRICTO,
            "top_3_rojas": top_3_rojas,
            "segunda_en_mira_rojas": segunda_en_mira_rojas,
            "proximas_vistas_rojas": proximas_vistas_rojas,
            "traders": grupo_trader_rojo,
            "registro_perdidas_rojas": [p for p in registro_perdidas if p.get("rama") == "ROJO"],
        },
        "vineta_3_mesa_limpia_jefe": {
            "verdes": mesa_limpia_verdes,
            "rojas": mesa_limpia_rojas,
            "en_custodia_previa": sorted(list(tickers_en_custodia)),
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
    stats_pre_gatillo = dict(base.get("stats_pre_gatillo") or {
        "en_pre_gatillo": {"muestras": 0, "positivos": 0, "desvios": 0, "pnl_acum": 0.0},
        "fuera_pre_gatillo": {"muestras": 0, "positivos": 0, "desvios": 0, "pnl_acum": 0.0},
    })
    pnl_cerrado_ciclo = round(float(base.get("pnl_cerrado_ciclo_usd", 0.0)), 2)

    rojas = data.get("vineta_2_grupo_trader_rojo", {}).get("traders", [])
    for t in rojas:
        trader_id = str(t.get("trader") or "TRADER_ROJO")
        tk = str(t.get("ticker") or "")
        if not tk or tk == "—":
            continue

        p_ent = float(t.get("precio_entrada", 0.0))
        p_act = float(t.get("precio_actual", 0.0))
        pnl_op = round(float(t.get("pnl_op_actual_usd", 0.0)), 2)
        dist_pct = float(t.get("distancia_pre_gatillo_pct", 0.0))
        var_ent = float(t.get("var_vs_entrada_pct", 0.0))
        estado = str(t.get("estado") or "")
        mira = str(t.get("siguiente_relevo") or "—")

        op_actual = operaciones_ai.get(trader_id)
        if not op_actual or op_actual.get("moneda") != tk or round(float(op_actual.get("entrada", 0.0)), 8) != round(p_ent, 8):
            if op_actual and op_actual.get("moneda"):
                pnl_prev = round(float(op_actual.get("pnl_actual_usd", 0.0)), 2)
                if not op_actual.get("consolidada_en_ciclo"):
                    pnl_cerrado_ciclo = round(pnl_cerrado_ciclo + pnl_prev, 2)
                    op_actual["consolidada_en_ciclo"] = True
                op_actual["estado_op"] = "ROTADA_O_CERRADA"
                op_actual["cerrada_en"] = ts_art
            op_actual = {
                "id_op": f"{trader_id}_{tk}_{ahora_dt.strftime('%Y%m%d%H%M')}",
                "fecha": fecha_hoy,
                "trader": trader_id,
                "moneda": tk,
                "entrada": p_ent,
                "precio_actual": p_act,
                "pnl_actual_usd": pnl_op,
                "max_pnl_usd": max(0.0, pnl_op),
                "min_pnl_usd": min(0.0, pnl_op),
                "dist_entrada_pct": dist_pct,
                "ciclos": 1,
                "estado_op": estado,
                "segunda_en_mira": mira,
                "consolidada_en_ciclo": False,
                "abierta_en": ts_art,
                "actualizada_en": ts_art,
            }
        else:
            op_actual["precio_actual"] = p_act
            op_actual["pnl_actual_usd"] = pnl_op
            op_actual["max_pnl_usd"] = round(max(float(op_actual.get("max_pnl_usd", 0.0)), pnl_op), 2)
            op_actual["min_pnl_usd"] = round(min(float(op_actual.get("min_pnl_usd", 0.0)), pnl_op), 2)
            op_actual["ciclos"] = int(op_actual.get("ciclos", 1)) + 1
            op_actual["estado_op"] = estado
            op_actual["segunda_en_mira"] = mira
            op_actual["actualizada_en"] = ts_art

        operaciones_ai[trader_id] = op_actual

        m_stat = stats_monedas.get(tk) or {
            "muestras": 0,
            "ciclos_positivos": 0,
            "ciclos_desvio": 0,
            "pnl_acum_usd": 0.0,
            "mejor_pnl_usd": 0.0,
            "peor_pnl_usd": 0.0,
            "ultima_actualizacion": ts_art,
        }
        m_stat["muestras"] = int(m_stat.get("muestras", 0)) + 1
        if pnl_op > 0:
            m_stat["ciclos_positivos"] = int(m_stat.get("ciclos_positivos", 0)) + 1
        elif pnl_op < 0:
            m_stat["ciclos_desvio"] = int(m_stat.get("ciclos_desvio", 0)) + 1

        m_stat["pnl_acum_usd"] = round(float(m_stat.get("pnl_acum_usd", 0.0)) + pnl_op, 2)
        m_stat["mejor_pnl_usd"] = round(max(float(m_stat.get("mejor_pnl_usd", 0.0)), pnl_op), 2)
        m_stat["peor_pnl_usd"] = round(min(float(m_stat.get("peor_pnl_usd", 0.0)), pnl_op), 2)
        m_stat["ultima_actualizacion"] = ts_art
        stats_monedas[tk] = m_stat

        clave_banda = "en_pre_gatillo" if abs(dist_pct) <= MAX_DIST_PRE_GATILLO_PCT else "fuera_pre_gatillo"
        b_stat = stats_pre_gatillo.get(clave_banda) or {
            "muestras": 0, "positivos": 0, "desvios": 0, "pnl_acum": 0.0
        }
        b_stat["muestras"] = int(b_stat.get("muestras", 0)) + 1
        if pnl_op > 0:
            b_stat["positivos"] = int(b_stat.get("positivos", 0)) + 1
        elif pnl_op < 0:
            b_stat["desvios"] = int(b_stat.get("desvios", 0)) + 1
        b_stat["pnl_acum"] = round(float(b_stat.get("pnl_acum", 0.0)) + pnl_op, 2)
        stats_pre_gatillo[clave_banda] = b_stat

        observaciones.append({
            "fecha": fecha_hoy,
            "ts_art": ts_art,
            "trader": trader_id,
            "moneda": tk,
            "estado": estado,
            "dist_pre_gatillo_pct": dist_pct,
            "var_vs_entrada_pct": var_ent,
            "pnl_usd": pnl_op,
            "relevo": mira,
            "proxima_vista": t.get("proxima_vista"),
        })

    observaciones = observaciones[-500:]

    sugerencias = []
    monedas_desvio = [
        (tk, s) for tk, s in stats_monedas.items()
        if int(s.get("ciclos_desvio", 0)) >= 2 and float(s.get("pnl_acum_usd", 0.0)) < 0
    ]
    if monedas_desvio:
        nombres_d = ", ".join(f"{tk} ({s['pnl_acum_usd']:+.2f} USD)" for tk, s in monedas_desvio[:3])
        sugerencias.append(f"Filtrar o exigir mayor confirmación pre-gatillo en monedas con desvíos repetidos: {nombres_d}.")

    dentro_b = stats_pre_gatillo.get("en_pre_gatillo", {})
    fuera_b = stats_pre_gatillo.get("fuera_pre_gatillo", {})
    if int(fuera_b.get("muestras", 0)) >= 3 and float(fuera_b.get("pnl_acum", 0.0)) < float(dentro_b.get("pnl_acum", 0.0)):
        sugerencias.append(
            f"Ajustar MAX_DIST_PRE_GATILLO_PCT (actual {MAX_DIST_PRE_GATILLO_PCT}%): las entradas dentro de banda pre-gatillo rinden mejor."
        )
    elif int(dentro_b.get("muestras", 0)) >= 5 and int(dentro_b.get("desvios", 0)) == 0:
        sugerencias.append(
            f"Banda pre-gatillo ±{MAX_DIST_PRE_GATILLO_PCT}% sin desvíos; mantener rotación continua con 2da moneda lista en la mira."
        )

    ops_estancadas = [
        op for op in operaciones_ai.values()
        if int(op.get("ciclos", 0)) >= 6 and abs(float(op.get("pnl_actual_usd", 0.0))) < 5.0
    ]
    if ops_estancadas:
        tks_est = ", ".join(op["moneda"] for op in ops_estancadas[:3])
        sugerencias.append(
            f"Evaluar rotación más ágil cuando una operación lleva varios ciclos sin avance claro ({tks_est}) y hay 2da moneda en pre-gatillo."
        )

    if not sugerencias:
        sugerencias.append("Seguir evaluando cada operación en pre-gatillo y comparar rendimiento por moneda para ajustar parámetros mañana.")

    base.update({
        "actualizado_art": ts_art,
        "fecha_ultimo_ciclo": fecha_hoy,
        "pnl_cerrado_ciclo_usd": pnl_cerrado_ciclo,
        "total_observaciones": len(observaciones),
        "operaciones_aprendizaje": operaciones_ai,
        "stats_por_moneda": stats_monedas,
        "stats_pre_gatillo": stats_pre_gatillo,
        "sugerencias_mejora": sugerencias,
        "observaciones_ciclo": observaciones,
    })
    return base


def generar_y_enviar_reporte_diario(data: dict, aprendizaje_autonomo: dict, enviar_tg: bool = False) -> dict:
    ahora_dt = ahora_art()
    fecha_hoy = ahora_dt.strftime("%Y-%m-%d")
    ts_art = data.get("actualizado_art") or ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    calc = data.get("vineta_4_aprendizaje_y_calculadora", {}).get("calculadora_meta", {})

    obs_hoy = [
        o for o in (aprendizaje_autonomo.get("observaciones_ciclo") or [])
        if o.get("fecha") == fecha_hoy
    ]
    total_obs_hoy = len(obs_hoy)
    positivos_hoy = sum(1 for o in obs_hoy if float(o.get("pnl_usd", 0.0)) > 0)
    desvios_hoy = sum(1 for o in obs_hoy if float(o.get("pnl_usd", 0.0)) < 0)

    stats_m = aprendizaje_autonomo.get("stats_por_moneda") or {}
    ranking_m = sorted(stats_m.items(), key=lambda kv: float(kv[1].get("pnl_acum_usd", 0.0)), reverse=True)
    mejores_txt = ", ".join(f"{tk}({s['pnl_acum_usd']:+.2f})" for tk, s in ranking_m[:3] if float(s.get("pnl_acum_usd", 0.0)) >= 0) or "Sin positivos aún"
    peores_txt = ", ".join(f"{tk}({s['pnl_acum_usd']:+.2f})" for tk, s in reversed(ranking_m) if float(s.get("pnl_acum_usd", 0.0)) < 0)[:60] or "Ninguna"

    sugerencias = aprendizaje_autonomo.get("sugerencias_mejora") or []
    sugerencias_txt = "\n".join(f"• {html.escape(s)}" for s in sugerencias)

    reporte_diario = {
        "fecha": fecha_hoy,
        "actualizado_art": ts_art,
        "meta_sprint_usd": float(calc.get("meta_semanal_usd", META_SEMANAL_USD)),
        "pnl_vivo_actual_usd": float(calc.get("pnl_sprint_actual_usd", 0.0)),
        "faltante_para_meta_usd": float(calc.get("faltante_para_meta_usd", META_SEMANAL_USD)),
        "observaciones_hoy": total_obs_hoy,
        "ciclos_positivos_hoy": positivos_hoy,
        "ciclos_desvio_hoy": desvios_hoy,
        "mejores_monedas": mejores_txt,
        "monedas_con_desvio": peores_txt,
        "sugerencias_mejora": sugerencias,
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
            f"Actual: <b>{reporte_diario['pnl_vivo_actual_usd']:+.2f} USD</b> | "
            f"Falta: <b>{reporte_diario['faltante_para_meta_usd']:.2f} USD</b>\n"
            f"📊 Evaluaciones hoy: <b>{total_obs_hoy}</b> (✅ {positivos_hoy} pos / ⚠️ {desvios_hoy} desvío)\n"
            f"🏆 Destacadas: <code>{html.escape(mejores_txt)}</code>\n"
            f"🔻 Con desvío: <code>{html.escape(peores_txt)}</code>\n\n"
            f"🛠️ <b>Cómo mejorar para mañana:</b>\n{sugerencias_txt}"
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
    c1 = [
        "Trader", "Estado", "Moneda", "Entrada ($)", "Actual ($)", "PnL Vivo ($)",
        "SL ($)", "TP1 ($)", "Relevo", "Plan de Salida"
    ]
    _hdr(ws1, f"VIÑETA 1A • 3 TRADERS VERDES EN ACCIÓN (SIN DUPLICAR) • {data['actualizado_art']}", c1)
    for r_i, t in enumerate(data["vineta_1_grupo_trader_verde"]["traders"], 4):
        vals = [
            t["trader"], t["estado"], t["ticker"], t["precio_entrada"], t["precio_actual"],
            t["pnl_op_actual_usd"], t["stop_loss"], t["tp1"], t["siguiente_relevo"], t["plan_salida"]
        ]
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
        c.alignment = Alignment(horizontal="center", vertical="center")
    for idx_m, m in enumerate(data["vineta_1_grupo_trader_verde"]["radar_10_cazador_tactico"], start_radar + 2):
        vals = [
            m["rank_cazador"], m["ticker"], m["estado_seguimiento"], "SÍ" if m["aprobada_jefe"] else "NO",
            m["horizonte"], m["precio_actual"], m["stop_loss"], m["tp1"], round(float(m["var_24h"]) / 100.0, 4), m.get("impulso_score", m["blindaje"])
        ]
        for c_i, v in enumerate(vals, 1):
            cell = ws1.cell(idx_m, c_i, v)
            cell.border, cell.font = border, font_bold if c_i == 2 else font_body
            if c_i == 9:
                cell.number_format = "+0.00%;-0.00%;0.00%"

    ws2 = wb.create_sheet("2_GRUPO_TRADER_ROJO")
    c2 = [
        "Trader", "Op #", "Estado", "Moneda", "Pre-Gatillo ($)", "Actual ($)",
        "Dist %", "SL ($)", "TP1 ($)", "TP2 ($)", "Ganancia TP1 ($)",
        "Ganancia TP2 ($)", "PnL Vivo ($)", "2da en Mira (Relevo)", "Próxima Vista", "Plan de Salida"
    ]
    _hdr(ws2, f"VIÑETA 2 • GRUPO TRADER ROJO EN ACCIÓN (PRE-GATILLO + 2DA EN MIRA) • {data['actualizado_art']}", c2)
    for r_i, t in enumerate(data["vineta_2_grupo_trader_rojo"]["traders"], 4):
        vals = [
            t["trader"], t["ranking_opcion"], t["estado"], t["ticker"], t["precio_entrada"], t["precio_actual"],
            t["distancia_pre_gatillo_pct"], t["stop_loss"], t["tp1"], t["tp2"], t["ganancia_op_tp1_usd"],
            t["ganancia_op_tp2_usd"], t["pnl_op_actual_usd"], t["siguiente_relevo"], t.get("proxima_vista", ""), t["plan_salida"]
        ]
        for c_i, v in enumerate(vals, 1):
            cell = ws2.cell(r_i, c_i, v)
            cell.fill, cell.border = fill_red, border
            cell.font = font_bold if c_i in (1, 4, 11, 13) else font_body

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
        ("Sprint Desde Cero", "SÍ" if data.get("arrancar_desde_cero") else "NO"),
        ("Regla 0 Pérdidas Estricta", "ACTIVA (SI)"),
        ("Capital Base ($)", calc["capital_base_usd"]),
        ("Capital por Trader ($)", calc["capital_por_trader_usd"]),
        ("Meta Sprint ($)", calc["meta_semanal_usd"]),
        ("Días de Sprint", calc["dias_sprint"]),
        ("Ritmo Diario Exigido ($/día)", calc["ritmo_diario_usd"]),
        ("Ganancia / PnL Actual ($)", calc.get("pnl_sprint_actual_usd", 0.0)),
        ("Faltante para Meta ($)", calc["faltante_para_meta_usd"]),
        ("Operaciones Meta Semana", calc["operaciones_meta_semana"]),
        ("Operaciones Restantes", calc["operaciones_restantes"]),
        ("USD por Op (Plan)", calc["usd_por_op_plan"]),
        ("USD por Op (Restante)", calc["usd_por_op_restante"]),
        ("% Necesario por Op (Plan)", f"{calc['pct_necesario_por_op_plan']}%"),
        ("% Necesario por Op (Restante)", f"{calc['pct_necesario_por_op_restante']}%"),
        ("Observaciones IA Acumuladas", apr.get("total_observaciones", 0)),
        ("PnL Cerrado Histórico ($)", apr["pnl_cerrado_hist_usd"]),
    ]
    for r_i, (k, v) in enumerate(filas_calc, 4):
        ck = ws4.cell(r_i, 1, k)
        cv = ws4.cell(r_i, 2, v)
        ck.fill, cv.fill = fill_gold, fill_gold
        ck.border, cv.border = border, border
        ck.font, cv.font = font_bold, font_body

    ws5 = wb.create_sheet("5_EJECUCION_PRE_GATILLO")
    c5 = [
        "Trader", "Moneda", "Entrada ($)", "Actual ($)", "Ganancia TP1 ($)",
        "Ganancia TP2 ($)", "PnL Actual ($)", "2da en Mira (Relevo)", "Próxima Vista", "Plan de Salida"
    ]
    _hdr(ws5, "VIÑETA 5 • EJECUCIÓN EN VIVO, SALIDA, 2DA EN MIRA, GANANCIAS Y PÉRDIDAS", c5)
    v5_ops = data["vineta_5_ejecucion_pre_gatillo_y_ganancias"]["operaciones_rojas"]
    for r_i, op in enumerate(v5_ops, 4):
        vals = [
            op["trader"], op["moneda"], op["entrada_pre_gatillo"], op["precio_actual"],
            op["ganancia_trader_tp1_usd"], op["ganancia_trader_tp2_usd"], op["pnl_actual_trader_usd"],
            op["siguiente_relevo"], op.get("proxima_vista", ""), op["plan_salida"]
        ]
        for c_i, v in enumerate(vals, 1):
            cell = ws5.cell(r_i, c_i, v)
            cell.fill, cell.border = fill_red, border
            cell.font = font_bold if c_i in (1, 2, 5, 7) else font_body

    start_p = 10
    ws5.merge_cells(start_row=start_p, start_column=1, end_row=start_p, end_column=10)
    ws5.cell(start_p, 1, "BITÁCORA DE PÉRDIDAS / DESVÍOS (REGLA 0 PÉRDIDAS: NO SE ADMITEN PÉRDIDAS)").fill = fill_dark
    ws5.cell(start_p, 1).font = font_title
    perdidas = data["vineta_5_ejecucion_pre_gatillo_y_ganancias"]["registro_perdidas"]
    if perdidas:
        for idx_p, p in enumerate(perdidas, start_p + 1):
            vals_p = [
                p.get("trader", ""), p.get("ticker", ""), p.get("semana", ""), p.get("rama", "ROJO"),
                p.get("perdida_usd", 0.0), p.get("rend_pct", 0.0), p.get("drawdown_pct", 0.0),
                p.get("estado", ""), p.get("motivo_registro", ""), ""
            ]
            for c_i, v in enumerate(vals_p, 1):
                cell = ws5.cell(idx_p, c_i, v)
                cell.fill, cell.border = fill_red, border
                cell.font = font_bold if c_i in (2, 5) else font_body
    else:
        ws5.cell(start_p + 1, 1, "Sin pérdidas registradas en el sprint actual (0 USDT en contra).")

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
    calc = data.get("vineta_4_aprendizaje_y_calculadora", {}).get("calculadora_meta", {})
    apr = data.get("vineta_4_aprendizaje_y_calculadora", {}).get("aprendizaje", {})
    v2 = data.get("vineta_2_grupo_trader_rojo", {}).get("traders", [])

    meta_usd = float(calc.get("meta_semanal_usd", META_SEMANAL_USD))

    pnl_vivo_actual = round(float(calc.get("pnl_vivo_simulado_usd", 0.0)), 2)
    ganancia_acum_ciclo = round(float(apr.get("pnl_cerrado_ciclo_usd", 0.0)), 2)
    ganancia_actual_usd = round(ganancia_acum_ciclo + pnl_vivo_actual, 2)
    faltante_usd = round(max(0.0, meta_usd - ganancia_actual_usd), 2)

    lineas_traders = []
    traders_en_perdida = []

    for idx, nombre_defecto in enumerate(["TRADER_ROJO_1", "TRADER_ROJO_2", "TRADER_ROJO_3"]):
        t = v2[idx] if idx < len(v2) else {}
        nombre = html.escape(str(t.get("trader") or nombre_defecto))
        tk = str(t.get("ticker") or "—")

        if not tk or tk == "—":
            lineas_traders.append(f"{nombre}: — | Entrada: — | +0.00 USD")
            continue

        p_ent = formatear_precio(float(t.get("precio_entrada", 0.0)))
        res_usd = round(float(t.get("pnl_op_actual_usd", 0.0)), 2)
        res_txt = f"{res_usd:+.2f} USD" if res_usd != 0 else "+0.00 USD"

        lineas_traders.append(
            f"{nombre}: {html.escape(tk)} | Entrada: {html.escape(p_ent)} | {res_txt}"
        )

        if res_usd < 0:
            traders_en_perdida.append(f"{nombre} ({html.escape(tk)}: {res_usd:.2f} USD)")

    if traders_en_perdida:
        alerta_perdidas = "⚠️ En pérdida: " + ", ".join(traders_en_perdida)
    else:
        alerta_perdidas = "✅ Sin traders en pérdida"

    return (
        f"Meta: {meta_usd:.2f} USD | Ganancia actual: {ganancia_actual_usd:+.2f} USD | Falta: {faltante_usd:.2f} USD\n"
        + "\n".join(lineas_traders)
        + f"\n{alerta_perdidas}"
    )


def publicar_reporte_beta(data: dict, aprendizaje_autonomo: dict, ruta_excel: str = EXCEL_SALIDA_BETA) -> None:
    ts = data["actualizado_art"]
    resumen_10m = construir_resumen_10m(data)
    enviar_telegram(resumen_10m)

    es_hora_en_punto = ahora_art().minute < INTERVALO_REPORTE_MIN
    if ENVIAR_EXCEL_CADA_CORRIDA or ENVIAR_EXCEL_AHORA or es_hora_en_punto:
        enviar_telegram_documento(
            ruta_excel,
            f"📊 <b>{html.escape(EXCEL_SALIDA_BETA)}</b> • Pre-gatillo + 2da en mira + IA ({ts})."
        )

    es_cierre_nocturno = ahora_art().hour >= 22 and ahora_art().minute < INTERVALO_REPORTE_MIN
    if ENVIAR_REPORTE_DIARIO or es_cierre_nocturno:
        generar_y_enviar_reporte_diario(data, aprendizaje_autonomo, enviar_tg=True)
    else:
        generar_y_enviar_reporte_diario(data, aprendizaje_autonomo, enviar_tg=False)


def main():
    inicio = ahora_art()
    print(f"🤖 EJECUTANDO TRADER IA AUTÓNOMO BETA - {inicio.strftime('%Y-%m-%d %H:%M:%S')} ART")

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
