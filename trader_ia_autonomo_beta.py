#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTÓNOMO BETA (SPOT)
- Flujo de mando: Matriz Central -> Asistentes + Jefe -> Trader (ejecución en entrada pre-gatillo).
- El trader NO investiga: ejecuta exclusivamente la señal aprobada por Asistentes + Jefe en zona pre-gatillo.
- Sprint desde 0 (5 días / 600 USDT) con calculadora dinámica, alcance de ganadora, ganancia/op y registro estricto de pérdidas.
- Envía reporte de viñetas + archivo Excel adjunto al tópico configurado en Telegram.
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

JSON_CEREBRO_CENTRAL = "cerebro_matriz_central.json"
JSON_ESTADO_CENTRAL = "estado_matriz_central.json"
JSON_POOL_VERDE = "historial_pool_verde.json"
EXCEL_MATRIZ_MAESTRA = "MATRIZ_CENTRAL_MAESTRA.xlsx"
EXCEL_HISTORIAL_PREVIO = "AUDITORIA_SEMANAL_PRUEBA.xlsx"

JSON_ESTADO_BETA = "estado_trader_ia_autonomo_beta.json"
JSON_APRENDIZAJE_BETA = "aprendizaje_trader_ia_beta.json"
EXCEL_SALIDA_BETA = "TRADER_IA_AUTONOMO_BETA.xlsx"

# Parámetros del sprint y precisión de ejecución
CAPITAL_BASE_USD = float(os.getenv("CAPITAL_BASE_USD", "3500.0"))
META_SEMANAL_USD = float(os.getenv("META_SEMANAL_USD", "600.0"))
OPERACIONES_SEMANALES_META = int(os.getenv("OPERACIONES_SEMANALES_META", "5"))
DIAS_SPRINT_META = int(os.getenv("DIAS_SPRINT_META", "5"))
MAX_DIAS_MADURACION_VERDE = 7
CERO_PERDIDAS_ESTRICTO = True

# Arrancar desde 0 en el sprint actual (si se pone "false", toma el PnL abierto del historial previo)
ARRANCAR_DESDE_CERO = os.getenv("ARRANCAR_DESDE_CERO", "true").strip().lower() in ("1", "true", "si", "yes")

# Precisión de entrada pre-gatillo y objetivos por operación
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


# ==============================================================================
# 1. MERCADO EN VIVO BINANCE (SPOT)
# ==============================================================================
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


# ==============================================================================
# 2. HISTORIAL PREVIO, BITÁCORA DE PÉRDIDAS Y APRENDIZAJE
# ==============================================================================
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
                            "motivo_registro": "Pérdida registrada: incumple regla de 0 pérdidas; ajustar filtro pre-gatillo de Asistentes + Jefe",
                        })
        except Exception:
            pass

    cerradas = [t for t in trades_previos if "CERRADA" in t["estado"]]
    pnl_cerrado_hist = round(sum(t["pnl_usd"] for t in cerradas), 2)
    pnl_abierto_hist_raw = round(sum(t["pnl_usd"] for t in posiciones_abiertas_previas), 2)
    # Si el sprint arranca desde 0, el PnL acumulado de este sprint inicia en 0.00 USDT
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
        "El trader no investiga: ejecuta solo la señal aprobada por Asistentes + Jefe en zona pre-gatillo.",
        f"Precisión pre-gatillo: banda <= ±{MAX_DIST_PRE_GATILLO_PCT:.1f}% de entrada, TP1 +{TP1_ROJAS_PCT:.1f}% / TP2 +{TP2_ROJAS_PCT:.1f}% y SL -{SL_ROJAS_PCT:.1f}%.",
        "Regla de 0 pérdidas activa: no se admiten pérdidas; toda pérdida o desvío queda asentado en bitácora.",
    ]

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
    }


# ==============================================================================
# 3. CALCULADORA INSTANTÁNEA DE META (600 USDT EN 5 DÍAS / 5 OPERACIONES)
# ==============================================================================
def calcular_meta_semanal(
    aprendizaje: dict,
    ops_ganadoras_sprint: int = 0,
    incluir_arrastre_perdidas: bool = False
) -> dict:
    slot_usd = CAPITAL_BASE_USD / 3.0
    ops_plan = max(1, OPERACIONES_SEMANALES_META)
    dias_plan = max(1, DIAS_SPRINT_META)

    arrastre_usd = abs(min(0.0, float(aprendizaje.get("pnl_cerrado_hist_usd", 0.0)))) if incluir_arrastre_perdidas else 0.0
    pnl_sprint_usd = float(aprendizaje.get("pnl_sprint_actual_usd", 0.0))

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


# ==============================================================================
# 4. CONSTRUCCIÓN DE VIÑETAS + VIÑETA DEDICADA DE EJECUCIÓN PRE-GATILLO
# ==============================================================================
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

    # VIÑETA 1: 10 MONEDAS DE CAZADOR TÁCTICO + 3 TRADERS VERDES SIN DUPLICAR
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
            "estado_seguimiento": "EN_CUSTODIA_PREVIA" if en_cust else ("SEGUIMIENTO_ACTIVO_VERDE" if aprobada else "REVISAR_VENTANA_7D"),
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
        sl_p = round(p_ref * (1.0 - SL_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0
        tp1_p = round(p_ref * (1.0 + TP1_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0
        tp2_p = round(p_ref * (1.0 + TP2_VERDES_PCT / 100.0), 8) if p_ref > 0 else 0.0
        radar_10_verdes.append({
            "rank_cazador": len(radar_10_verdes) + 1,
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "estado_seguimiento": "SEGUIMIENTO_ACTIVO_VERDE" if p_ref > 0 else "SIN_PRECIO",
            "aprobada_jefe": p_ref > 0 and dias_est <= MAX_DIAS_MADURACION_VERDE,
            "horizonte": horiz,
            "dias_maduracion_est": dias_est,
            "dentro_7_dias": dias_est <= MAX_DIAS_MADURACION_VERDE,
            "precio_actual": p_ref,
            "stop_loss": sl_p,
            "tp1": tp1_p,
            "tp2": tp2_p,
            "var_24h": float(vivo.get("cambio_24h", p.get("var_24h", 0.0))),
            "vol_usdt": float(vivo.get("vol_usdt", p.get("vol_usdt", 0.0))),
            "blindaje": float(p.get("blindaje_e1", 72.0)),
        })

    candidatas_verdes_unicas = [
        m for m in radar_10_verdes
        if m["precio_actual"] > 0 and m["ticker"] not in tickers_en_custodia
    ]
    candidatas_verdes_unicas.sort(
        key=lambda x: (0 if x["dentro_7_dias"] else 1, -float(x["blindaje"]), -float(x["vol_usdt"]))
    )

    traders_verdes_nombres = ["TRADER_VERDE_1", "TRADER_VERDE_2", "TRADER_VERDE_3"]
    asignaciones_verdes = candidatas_verdes_unicas[:len(traders_verdes_nombres)]
    tickers_asignados_verdes = {m["ticker"] for m in asignaciones_verdes}

    grupo_trader_verde = []
    for idx_t, t_nombre in enumerate(traders_verdes_nombres):
        if idx_t < len(asignaciones_verdes):
            mon = asignaciones_verdes[idx_t]
            grupo_trader_verde.append({
                "trader": t_nombre,
                "estado": "APROBADA_SIN_DUPLICAR",
                "ticker": mon["ticker"],
                "symbol": mon["symbol"],
                "horizonte": mon["horizonte"],
                "dias_maduracion_est": mon["dias_maduracion_est"],
                "precio_entrada": mon["precio_actual"],
                "stop_loss": mon["stop_loss"],
                "tp1": mon["tp1"],
                "tp2": mon["tp2"],
                "var_24h": mon["var_24h"],
                "asignacion_usd": slot_usd,
                "flujo_compra": f"Pase Asistentes+Jefe • Entrada pre-gatillo #{idx_t + 1} sin repetir",
            })
        else:
            grupo_trader_verde.append({
                "trader": t_nombre,
                "estado": "EN_ESPERA_PASE",
                "ticker": "—",
                "symbol": "—",
                "horizonte": f"<= {MAX_DIAS_MADURACION_VERDE} días",
                "dias_maduracion_est": 0,
                "precio_entrada": 0.0,
                "stop_loss": 0.0,
                "tp1": 0.0,
                "tp2": 0.0,
                "var_24h": 0.0,
                "asignacion_usd": 0.0,
                "flujo_compra": "Esperando pase de Asistentes + Jefe",
            })

    # VIÑETA 2: GRUPO TRADER ROJO (PASE ASISTENTES+JEFE • PRE-GATILLO DE ALTA PRECISIÓN)
    candidatas_rojas = []
    vistos_r = set()
    excluidos_rojas = tickers_en_custodia | tickers_asignados_verdes

    for r in e4_top10_mc:
        tk = normalizar_ticker(r.get("ticker"))
        if not tk or tk in vistos_r or tk in excluidos_rojas:
            continue
        vistos_r.add(tk)
        vivo = precios_vivo.get(tk, {})
        p_ent = float(r.get("precio_entrada") or vivo.get("precio") or 0.0)
        p_act = float(vivo.get("precio") or p_ent)
        score = float(r.get("score_final", 75.0))
        fase = str(r.get("color") or "ROJO").upper()
        alin = str(r.get("alineacion_5m") or "1/4")
        bonus_gatillo = 4.0 if ("3/4" in alin or "4/4" in alin) else (2.0 if "2/4" in alin else 0.0)
        bonus_rojo = 3.0 if fase == "ROJO" else (1.0 if fase == "AMARILLO" else 0.0)
        rank_score = round(score + bonus_gatillo + bonus_rojo, 2)

        pase_jefe_txt = (
            f"Pase Asistentes+Jefe (Score {score:.1f}, 5m {alin}, {fase}) -> Ejecutar en entrada pre-gatillo {formatear_precio(p_ent)}"
        )

        candidatas_rojas.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "fase": fase,
            "score_base": score,
            "rank_score": rank_score,
            "alineacion_5m": alin,
            "bb_1h": str(r.get("bb_1h") or "Comprimida"),
            "precio_entrada": p_ent,
            "precio_actual": p_act,
            "var_24h": float(vivo.get("cambio_24h", r.get("var_24h", 0.0))),
            "vol_usdt": float(vivo.get("vol_usdt", 0.0)),
            "criterio_decision": pase_jefe_txt,
        })

    for m in e1_top10:
        if len(candidatas_rojas) >= 6:
            break
        tk = normalizar_ticker(m.get("ticker"))
        if not tk or tk in vistos_r or tk in excluidos_rojas:
            continue
        vistos_r.add(tk)
        vivo = precios_vivo.get(tk, {})
        p_ent = float(m.get("precio_actual") or vivo.get("precio") or 0.0)
        p_act = float(vivo.get("precio") or p_ent)
        sc = float(m.get("blindaje_pct", 75.0))
        candidatas_rojas.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "fase": "ROJO",
            "score_base": sc,
            "rank_score": sc,
            "alineacion_5m": "2/4",
            "bb_1h": "Observación",
            "precio_entrada": p_ent,
            "precio_actual": p_act,
            "var_24h": float(vivo.get("cambio_24h", m.get("var_24h", 0.0))),
            "vol_usdt": float(vivo.get("vol_usdt", m.get("vol_usdt", 0.0))),
            "criterio_decision": f"Pase Asistentes+Jefe (Blindaje {sc:.1f}%) -> Entrada pre-gatillo {formatear_precio(p_ent)}",
        })

    for tk, info_v in sorted(precios_vivo.items(), key=lambda kv: -float(kv[1].get("vol_usdt", 0.0))):
        if len(candidatas_rojas) >= 6:
            break
        if tk in vistos_r or tk in excluidos_rojas:
            continue
        vistos_r.add(tk)
        p_ent = float(info_v.get("precio", 0.0))
        candidatas_rojas.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "fase": "ROJO",
            "score_base": 70.0,
            "rank_score": 70.0,
            "alineacion_5m": "1/4",
            "bb_1h": "Flujo Spot",
            "precio_entrada": p_ent,
            "precio_actual": p_ent,
            "var_24h": float(info_v.get("cambio_24h", 0.0)),
            "vol_usdt": float(info_v.get("vol_usdt", 0.0)),
            "criterio_decision": f"Pase Asistentes+Jefe (Liquidez {float(info_v.get('vol_usdt', 0.0)):,.0f}) -> Entrada pre-gatillo {formatear_precio(p_ent)}",
        })

    candidatas_rojas.sort(key=lambda x: (-float(x["rank_score"]), -float(x["vol_usdt"])))
    top_3_rojas = [c for c in candidatas_rojas if c["precio_entrada"] > 0][:3]

    grupo_trader_rojo = []
    registro_perdidas_rojas = [] if ARRANCAR_DESDE_CERO else list(aprendizaje.get("bitacora_perdidas_hist") or [])
    traders_rojos_nombres = ["TRADER_ROJO_1", "TRADER_ROJO_2", "TRADER_ROJO_3"]

    for idx_r, r_nombre in enumerate(traders_rojos_nombres):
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

            if alcanzo_tp2:
                estado_op = "GANADORA_TP2_ALCANZADO"
                alcance_txt = f"GANADORA TP2 (+{var_vs_ent_pct:+.2f}% • +{gan_tp2_usd:.2f} USDT)"
            elif alcanzo_tp1:
                estado_op = "GANADORA_TP1_ALCANZADO"
                alcance_txt = f"GANADORA TP1 (+{var_vs_ent_pct:+.2f}% • +{gan_tp1_usd:.2f} USDT)"
            elif pnl_op_actual_usd < 0:
                estado_op = "DESVIO_BAJO_CERO_REGISTRADO"
                alcance_txt = f"Fuera de ganancia ({pnl_op_actual_usd:+.2f} USDT) • Registrado en bitácora"
                registro_perdidas_rojas.append({
                    "semana": semana_iso,
                    "trader": r_nombre,
                    "ticker": mon["ticker"],
                    "rama": "ROJO",
                    "estado": estado_op,
                    "perdida_usd": pnl_op_actual_usd,
                    "rend_pct": var_vs_ent_pct,
                    "drawdown_pct": min(0.0, var_vs_ent_pct),
                    "motivo_registro": (
                        f"Regla 0 pérdidas: {r_nombre} en {mon['ticker']} marca {pnl_op_actual_usd:+.2f} USDT "
                        f"({var_vs_ent_pct:+.2f}%) vs entrada pre-gatillo {formatear_precio(p_e)}"
                    ),
                })
            else:
                estado_op = "PRE_GATILLO_PRECISION" if en_zona_pre_gatillo else "EN_GANANCIA_SEGUIMIENTO"
                alcance_txt = (
                    f"{'En banda pre-gatillo (±' + str(MAX_DIST_PRE_GATILLO_PCT) + '%)' if en_zona_pre_gatillo else 'En ganancia'} • "
                    f"Avance TP1 {avance_tp1_pct:.1f}% ({pnl_op_actual_usd:+.2f} USDT)"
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
                "estado": "ESPERANDO_PASE",
                "ticker": "—",
                "symbol": "—",
                "fase": "ROJO",
                "score": 0.0,
                "alineacion_5m": "0/4",
                "bb_1h": "—",
                "criterio_decision": "Esperando pase de Asistentes + Jefe con entrada pre-gatillo",
                "precio_entrada": 0.0,
                "precio_actual": 0.0,
                "distancia_pre_gatillo_pct": 0.0,
                "stop_loss": 0.0,
                "tp1": 0.0,
                "tp2": 0.0,
                "var_vs_entrada_pct": 0.0,
                "avance_tp1_pct": 0.0,
                "alcanzo_tp1": False,
                "alcanzo_tp2": False,
                "alcance_ganadora_txt": "Sin operación activa",
                "asignacion_usd": 0.0,
                "ganancia_op_tp1_usd": 0.0,
                "ganancia_op_tp2_usd": 0.0,
                "pnl_op_actual_usd": 0.0,
                "var_24h": 0.0,
            })

    # VIÑETA 3: MESA LIMPIA VERDES Y ROJAS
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
            "motivo_jefe": c["criterio_decision"] if i < 3 else "Reserva / seguimiento de flujo",
            "precio_ref": c["precio_entrada"],
            "var_24h": c["var_24h"],
        }
        for i, c in enumerate(candidatas_rojas[:6])
    ]

    # VIÑETA 4: APRENDIZAJE + CALCULADORA (600 USDT EN 5 DÍAS / 5 OPS)
    incluir_arrastre = os.getenv("INCLUIR_ARRASTRE_PERDIDAS", "false").strip().lower() in ("1", "true", "si", "yes")
    ops_ganadoras_sprint = 0 if ARRANCAR_DESDE_CERO else int(aprendizaje.get("ganadoras", 0))
    calculadora = calcular_meta_semanal(
        aprendizaje=aprendizaje,
        ops_ganadoras_sprint=ops_ganadoras_sprint,
        incluir_arrastre_perdidas=incluir_arrastre,
    )

    # VIÑETA 5 (DEDICADA): EJECUCIÓN PRE-GATILLO, GANADORA, GANANCIA/OP Y PÉRDIDAS
    vineta_5_ejecucion_pre_gatillo = {
        "rol_trader": "Solo ejecuta en entrada pre-gatillo lo pasado por Asistentes + Jefe (sin investigar)",
        "objetivo_entrada": "Entrar en ganancia y evitar pérdidas (regla estricta de 0 pérdidas)",
        "operaciones_rojas": [
            {
                "trader": t["trader"],
                "moneda": t["ticker"],
                "pase_asistentes_jefe": t["criterio_decision"],
                "entrada_pre_gatillo": t["precio_entrada"],
                "precio_actual": t["precio_actual"],
                "distancia_pre_gatillo_pct": t["distancia_pre_gatillo_pct"],
                "estado_seguimiento": t["estado"],
                "alcance_ganadora": t["alcance_ganadora_txt"],
                "ganancia_trader_tp1_usd": t["ganancia_op_tp1_usd"],
                "ganancia_trader_tp2_usd": t["ganancia_op_tp2_usd"],
                "pnl_actual_trader_usd": t["pnl_op_actual_usd"],
            }
            for t in grupo_trader_rojo
        ],
        "total_perdidas_registradas": len(registro_perdidas_rojas),
        "registro_perdidas": registro_perdidas_rojas,
    }

    return {
        "bot": "TRADER IA AUTÓNOMO BETA",
        "mercado": "BINANCE_SPOT",
        "version": "BETA-1.4",
        "actualizado_art": ts_art,
        "semana": semana_iso,
        "arrancar_desde_cero": ARRANCAR_DESDE_CERO,
        "regla_cero_perdidas": CERO_PERDIDAS_ESTRICTO,
        "mando": "Matriz Central -> Asistentes + Jefe -> Trader (Ejecución Pre-Gatillo sin investigar)",
        "vineta_1_grupo_trader_verde": {
            "traders_count": 3,
            "radar_10_cazador_tactico": radar_10_verdes,
            "traders": grupo_trader_verde,
        },
        "vineta_2_grupo_trader_rojo": {
            "traders_count": 3,
            "cero_perdidas_estricto": CERO_PERDIDAS_ESTRICTO,
            "top_3_rojas": top_3_rojas,
            "traders": grupo_trader_rojo,
            "registro_perdidas_rojas": registro_perdidas_rojas,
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


# ==============================================================================
# 5. EXCEL DE SALIDA DE TRADER IA AUTÓNOMO BETA
# ==============================================================================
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

    # Hoja 1: Traders Verdes + Radar 10 Cazador Táctico
    ws1 = wb.create_sheet("1_GRUPO_TRADER_VERDE")
    c1 = ["Trader", "Estado", "Moneda", "Horizonte", "Días Est.", "Entrada ($)", "SL ($)", "TP1 ($)", "Var 24h %", "Asignación ($)"]
    _hdr(ws1, f"VIÑETA 1A • 3 TRADERS VERDES (SIN DUPLICAR) • {data['actualizado_art']}", c1)
    for r_i, t in enumerate(data["vineta_1_grupo_trader_verde"]["traders"], 4):
        vals = [
            t["trader"], t["estado"], t["ticker"], t["horizonte"], t["dias_maduracion_est"],
            t["precio_entrada"], t["stop_loss"], t["tp1"], round(float(t.get("var_24h", 0.0)) / 100.0, 4), t["asignacion_usd"]
        ]
        for c_i, v in enumerate(vals, 1):
            cell = ws1.cell(r_i, c_i, v)
            cell.fill, cell.border = fill_green, border
            cell.font = font_bold if c_i in (1, 3) else font_body
            if c_i == 9:
                cell.number_format = "+0.00%;-0.00%;0.00%"

    start_radar = 9
    ws1.merge_cells(start_row=start_radar, start_column=1, end_row=start_radar, end_column=10)
    ws1.cell(start_radar, 1, "SEGUIMIENTO CONTINUO • 10 MONEDAS CAZADOR TÁCTICO").fill = fill_dark
    ws1.cell(start_radar, 1).font = font_title
    r_cols = ["#", "Moneda", "Estado Seguimiento", "Aprobada", "Horizonte", "Precio Actual ($)", "SL ($)", "TP1 ($)", "Var 24h %", "Blindaje"]
    for idx, h in enumerate(r_cols, 1):
        c = ws1.cell(start_radar + 1, idx, h)
        c.fill, c.font, c.border = fill_sub, font_hdr, border
        c.alignment = Alignment(horizontal="center", vertical="center")
    for idx_m, m in enumerate(data["vineta_1_grupo_trader_verde"]["radar_10_cazador_tactico"], start_radar + 2):
        vals = [
            m["rank_cazador"], m["ticker"], m["estado_seguimiento"], "SÍ" if m["aprobada_jefe"] else "NO",
            m["horizonte"], m["precio_actual"], m["stop_loss"], m["tp1"], round(float(m["var_24h"]) / 100.0, 4), m["blindaje"]
        ]
        for c_i, v in enumerate(vals, 1):
            cell = ws1.cell(idx_m, c_i, v)
            cell.border, cell.font = border, font_bold if c_i == 2 else font_body
            if c_i == 9:
                cell.number_format = "+0.00%;-0.00%;0.00%"

    # Hoja 2: Grupo Trader Rojo
    ws2 = wb.create_sheet("2_GRUPO_TRADER_ROJO")
    c2 = [
        "Trader", "Op #", "Estado", "Moneda", "Score", "5m", "Entrada ($)", "Actual ($)",
        "Dist Pre-Gatillo %", "SL ($)", "TP1 ($)", "TP2 ($)", "Alcance Ganadora",
        "Ganancia TP1 ($)", "Ganancia TP2 ($)", "PnL Actual ($)", "Asignación ($)", "Pase Asistentes+Jefe"
    ]
    _hdr(ws2, f"VIÑETA 2 • GRUPO TRADER ROJO (PRE-GATILLO, GANADORA Y GANANCIA) • {data['actualizado_art']}", c2)
    for r_i, t in enumerate(data["vineta_2_grupo_trader_rojo"]["traders"], 4):
        vals = [
            t["trader"], t["ranking_opcion"], t["estado"], t["ticker"], t["score"], t["alineacion_5m"],
            t["precio_entrada"], t["precio_actual"], t["distancia_pre_gatillo_pct"], t["stop_loss"],
            t["tp1"], t["tp2"], t["alcance_ganadora_txt"], t["ganancia_op_tp1_usd"], t["ganancia_op_tp2_usd"],
            t["pnl_op_actual_usd"], t["asignacion_usd"], t["criterio_decision"]
        ]
        for c_i, v in enumerate(vals, 1):
            cell = ws2.cell(r_i, c_i, v)
            cell.fill, cell.border = fill_red, border
            cell.font = font_bold if c_i in (1, 4, 14, 16) else font_body

    # Hoja 3: Mesa Limpia Verdes y Rojas
    ws3 = wb.create_sheet("3_MESA_LIMPIA_JEFE")
    c3 = ["Rama", "Moneda", "Aprobada Jefe", "Precio Ref ($)", "Var 24h %", "Dictamen / Seguimiento"]
    _hdr(ws3, "VIÑETA 3 • MESA LIMPIA VERDES (10) Y ROJAS PARA VALIDACIÓN DEL JEFE", c3)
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

    # Hoja 4: Aprendizaje y Calculadora
    ws4 = wb.create_sheet("4_APRENDIZAJE_CALCULADORA")
    c4 = ["Métrica / Parámetro", "Valor"]
    _hdr(ws4, f"VIÑETA 4 • CALCULADORA SPRINT ({data['vineta_4_aprendizaje_y_calculadora']['calculadora_meta']['meta_semanal_usd']:.0f} USDT / {data['vineta_4_aprendizaje_y_calculadora']['calculadora_meta']['dias_sprint']} DÍAS)", c4)
    calc = data["vineta_4_aprendizaje_y_calculadora"]["calculadora_meta"]
    apr = data["vineta_4_aprendizaje_y_calculadora"]["aprendizaje"]
    filas_calc = [
        ("Sprint Desde Cero", "SÍ" if calc["faltante_para_meta_usd"] == calc["objetivo_bruto_usd"] and data.get("arrancar_desde_cero") else "NO"),
        ("Regla 0 Pérdidas Estricta", "ACTIVA (SI)"),
        ("Capital Base ($)", calc["capital_base_usd"]),
        ("Capital por Trader ($)", calc["capital_por_trader_usd"]),
        ("Meta Sprint ($)", calc["meta_semanal_usd"]),
        ("Días de Sprint", calc["dias_sprint"]),
        ("Ritmo Diario Exigido ($/día)", calc["ritmo_diario_usd"]),
        ("Faltante para Meta ($)", calc["faltante_para_meta_usd"]),
        ("Operaciones Meta Semana", calc["operaciones_meta_semana"]),
        ("Operaciones Restantes", calc["operaciones_restantes"]),
        ("USD por Op (Plan)", calc["usd_por_op_plan"]),
        ("USD por Op (Restante)", calc["usd_por_op_restante"]),
        ("% Necesario por Op (Plan)", f"{calc['pct_necesario_por_op_plan']}%"),
        ("% Necesario por Op (Restante)", f"{calc['pct_necesario_por_op_restante']}%"),
        ("Win Rate Histórico (%)", f"{apr['win_rate_pct']}%"),
        ("PnL Cerrado Histórico ($)", apr["pnl_cerrado_hist_usd"]),
    ]
    for r_i, (k, v) in enumerate(filas_calc, 4):
        ck = ws4.cell(r_i, 1, k)
        cv = ws4.cell(r_i, 2, v)
        ck.fill, cv.fill = fill_gold, fill_gold
        ck.border, cv.border = border, border
        ck.font, cv.font = font_bold, font_body

    # Hoja 5: Viñeta Dedicada Ejecución Pre-Gatillo, Ganancias y Registro de Pérdidas
    ws5 = wb.create_sheet("5_EJECUCION_PRE_GATILLO")
    c5 = [
        "Trader", "Moneda", "Entrada Pre-Gatillo ($)", "Actual ($)", "Dist Pre-Gatillo %",
        "Alcance Ganadora", "Ganancia TP1 ($)", "Ganancia TP2 ($)", "PnL Actual ($)", "Pase Asistentes+Jefe"
    ]
    _hdr(ws5, "VIÑETA 5 • EJECUCIÓN EN ENTRADA PRE-GATILLO (SIN INVESTIGAR) • GANANCIAS Y PÉRDIDAS", c5)
    v5_ops = data["vineta_5_ejecucion_pre_gatillo_y_ganancias"]["operaciones_rojas"]
    for r_i, op in enumerate(v5_ops, 4):
        vals = [
            op["trader"], op["moneda"], op["entrada_pre_gatillo"], op["precio_actual"], op["distancia_pre_gatillo_pct"],
            op["alcance_ganadora"], op["ganancia_trader_tp1_usd"], op["ganancia_trader_tp2_usd"],
            op["pnl_actual_trader_usd"], op["pase_asistentes_jefe"]
        ]
        for c_i, v in enumerate(vals, 1):
            cell = ws5.cell(r_i, c_i, v)
            cell.fill, cell.border = fill_red, border
            cell.font = font_bold if c_i in (1, 2, 7, 9) else font_body

    start_p = 10
    ws5.merge_cells(start_row=start_p, start_column=1, end_row=start_p, end_column=10)
    ws5.cell(start_p, 1, "BITÁCORA DE PÉRDIDAS / DESVÍOS (REGLA 0 PÉRDIDAS: NO SE ADMITEN PÉRDIDAS)").fill = fill_dark
    ws5.cell(start_p, 1).font = font_title
    perdidas = data["vineta_5_ejecucion_pre_gatillo_y_ganancias"]["registro_perdidas"]
    if perdidas:
        for idx_p, p in enumerate(perdidas, start_p + 1):
            vals_p = [
                p.get("trader", ""), p.get("ticker", ""), p.get("semana", ""), p.get("rama", "ROJO"),
                p.get("estado", ""), p.get("perdida_usd", 0.0), p.get("rend_pct", 0.0),
                p.get("drawdown_pct", 0.0), 0.0, p.get("motivo_registro", "")
            ]
            for c_i, v in enumerate(vals_p, 1):
                cell = ws5.cell(idx_p, c_i, v)
                cell.fill, cell.border = fill_red, border
                cell.font = font_bold if c_i in (2, 6) else font_body
    else:
        ws5.cell(start_p + 1, 1, "Sin pérdidas registradas en el sprint actual (0 USDT en contra).")

    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=12)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(56, max(13, max_len + 3))

    wb.save(EXCEL_SALIDA_BETA)
    return EXCEL_SALIDA_BETA


# ==============================================================================
# 6. REPORTE TELEGRAM (VIÑETA DEDICADA PRE-GATILLO + 10 VERDES + EXCEL)
# ==============================================================================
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


def publicar_reporte_beta(data: dict, ruta_excel: str = EXCEL_SALIDA_BETA) -> None:
    ts = data["actualizado_art"]
    radar_10 = data["vineta_1_grupo_trader_verde"]["radar_10_cazador_tactico"]
    v1_traders = data["vineta_1_grupo_trader_verde"]["traders"]
    v2_traders = data["vineta_2_grupo_trader_rojo"]["traders"]
    v5 = data["vineta_5_ejecucion_pre_gatillo_y_ganancias"]
    perdidas_r = v5["registro_perdidas"]
    apr = data["vineta_4_aprendizaje_y_calculadora"]["aprendizaje"]
    calc = data["vineta_4_aprendizaje_y_calculadora"]["calculadora_meta"]

    lineas_v1_asig = "\n".join(
        f"   • <b>{t['trader']}</b>: <b>{html.escape(t['ticker'])}</b> | "
        f"Ent: <code>{formatear_precio(t['precio_entrada'])}</code> | "
        f"SL: <code>{formatear_precio(t['stop_loss'])}</code> | TP1: <code>{formatear_precio(t['tp1'])}</code>"
        for t in v1_traders
    )

    lineas_radar_10 = "\n".join(
        f"   {m['rank_cazador']}. <b>{html.escape(m['ticker'])}</b> <code>{formatear_precio(m['precio_actual'])}</code> "
        f"(<code>{m['var_24h']:+.2f}%</code>) • SL <code>{formatear_precio(m['stop_loss'])}</code> / TP1 <code>{formatear_precio(m['tp1'])}</code>"
        for m in radar_10[:10]
    )

    lineas_v2 = "\n".join(
        f"   • <b>{t['trader']}</b> (#{t['ranking_opcion']}): <b>{html.escape(t['ticker'])}</b> | "
        f"Pre-Gatillo: <code>{formatear_precio(t['precio_entrada'])}</code> → Act: <code>{formatear_precio(t['precio_actual'])}</code> | "
        f"Gan TP1: <b>+{t['ganancia_op_tp1_usd']:.2f}</b> | PnL: <b>{t['pnl_op_actual_usd']:+.2f} USDT</b>"
        for t in v2_traders
    )

    lineas_v5 = "\n".join(
        f"   • <b>{op['moneda']}</b> ({op['trader']}): Pre-Gatillo <code>{formatear_precio(op['entrada_pre_gatillo'])}</code> "
        f"→ Act <code>{formatear_precio(op['precio_actual'])}</code> (<code>{op['distancia_pre_gatillo_pct']:+.2f}%</code>) | {html.escape(op['alcance_ganadora'])}\n"
        f"     Gan/Op TP1: <b>+{op['ganancia_trader_tp1_usd']:.2f} USDT</b> / TP2: <b>+{op['ganancia_trader_tp2_usd']:.2f} USDT</b>"
        for op in v5["operaciones_rojas"]
    )

    ult_perdidas = ", ".join(
        f"{p['ticker']}({p['perdida_usd']:+.2f})" for p in perdidas_r[-4:]
    ) or "Ninguna"

    msg = (
        f"🤖 <b>TRADER IA AUTÓNOMO BETA (SPOT)</b>\n"
        f"📅 <code>{ts}</code> | 🗓️ <code>{data['semana']}</code> | 🚫 <b>0 PÉRDIDAS ESTRICTO</b>\n\n"
        f"1️⃣ <b>GRUPO TRADER VERDE (3 sin repetir + 10 Cazador Táctico):</b>\n"
        f"{lineas_v1_asig}\n"
        f"   📡 <i>Seguimiento 10 Verdes:</i>\n"
        f"{lineas_radar_10}\n\n"
        f"2️⃣ <b>GRUPO TRADER ROJO (Pase Asistentes+Jefe • Pre-Gatillo):</b>\n"
        f"{lineas_v2}\n\n"
        f"3️⃣ <b>MESA LIMPIA VERDES (10) Y ROJAS (Jefe + Asistentes):</b>\n"
        f"   🟢 Verdes radar: <b>{len(radar_10)}/10</b> | 🔴 Rojas activas: <b>{sum(1 for x in v2_traders if x['ticker'] != '—')}/3</b>\n\n"
        f"4️⃣ <b>ANÁLISIS / APRENDIZAJE + CALCULADORA ({calc['meta_semanal_usd']:.0f} USDT / {calc['dias_sprint']}d / {calc['operaciones_meta_semana']} ops):</b>\n"
        f"   🧮 Faltante: <b>{calc['faltante_para_meta_usd']:.2f} USDT</b> (<b>{calc['ritmo_diario_usd']:.2f} USDT/día</b>) | "
        f"<b>{calc['operaciones_restantes']}</b> ops → <b>{calc['usd_por_op_restante']:.2f} USDT/op</b> (<b>+{calc['pct_necesario_por_op_restante']:.2f}%</b>/slot)\n"
        f"   🧠 Historial: WR {apr['win_rate_pct']}% | Cerrado {apr['pnl_cerrado_hist_usd']:+.2f} USDT\n\n"
        f"5️⃣ <b>EJECUCIÓN PRE-GATILLO, GANADORA Y PÉRDIDAS (Sin investigar):</b>\n"
        f"{lineas_v5}\n"
        f"   📝 <i>Bitácora Pérdidas ({len(perdidas_r)} reg.):</i> <code>{html.escape(ult_perdidas)}</code>"
    )
    enviar_telegram(msg)
    enviar_telegram_documento(
        ruta_excel,
        f"📊 <b>{html.escape(EXCEL_SALIDA_BETA)}</b> • Sprint 5d 600 USDT + Pre-Gatillo + 10 Verdes ({ts})."
    )


# ==============================================================================
# 7. EJECUCIÓN PRINCIPAL
# ==============================================================================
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

    try:
        with open(JSON_ESTADO_BETA, "w", encoding="utf-8") as f:
            json.dump(salida, f, ensure_ascii=False, indent=2)
        with open(JSON_APRENDIZAJE_BETA, "w", encoding="utf-8") as f:
            json.dump(aprendizaje, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"⚠️ Error guardando JSONs de Trader IA Autónomo Beta: {e}")

    ruta_excel = generar_excel_beta(salida)
    publicar_reporte_beta(salida, ruta_excel)
    print("✅ TRADER IA AUTÓNOMO BETA finalizado.")


if __name__ == "__main__":
    main()
