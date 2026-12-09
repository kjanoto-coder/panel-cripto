#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER IA AUTÓNOMO BETA (SPOT)
Reemplaza al Gestor anterior con una arquitectura limpia enlazada a MATRIZ CENTRAL:
- Flujo de mando: Matriz Central (fuente limpia) -> Asistentes + Jefe (validación conjunta) -> Traders Spot.
- Viñeta 1: Grupo Trader Verde (3 traders • maduración <= 7 días • 1 a 2 monedas por semana en soporte).
- Viñeta 2: Grupo Trader Rojo (3 traders • gráficos y flujo continuo • siempre las 3 opciones más rentables).
- Viñeta 3: Mesa Limpia Verdes y Rojas (vista transparente para el Jefe: estado, aprobación, SL/TP y cupo).
- Viñeta 4: Análisis y Aprendizaje del Trader + Calculadora Instantánea (600 USDT/sem en 5 ops, faltante y % exigido).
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
TELEGRAM_TOPIC_ID = (os.getenv("TELEGRAM_TOPIC_ID") or "33812").strip()

# Entradas desde Matriz Central y archivos previos aprovechables (custodia, historial, auditoría)
JSON_CEREBRO_CENTRAL = "cerebro_matriz_central.json"
JSON_ESTADO_CENTRAL = "estado_matriz_central.json"
JSON_POOL_VERDE = "historial_pool_verde.json"
EXCEL_MATRIZ_MAESTRA = "MATRIZ_CENTRAL_MAESTRA.xlsx"
EXCEL_HISTORIAL_PREVIO = "AUDITORIA_SEMANAL_PRUEBA.xlsx"

# Salidas propias de Trader IA Autónomo Beta
JSON_ESTADO_BETA = "estado_trader_ia_autonomo_beta.json"
JSON_APRENDIZAJE_BETA = "aprendizaje_trader_ia_beta.json"
EXCEL_SALIDA_BETA = "TRADER_IA_AUTONOMO_BETA.xlsx"

# Parámetros operativos y meta semanal
CAPITAL_BASE_USD = float(os.getenv("CAPITAL_BASE_USD", "3500.0"))
META_SEMANAL_USD = float(os.getenv("META_SEMANAL_USD", "600.0"))
OPERACIONES_SEMANALES_META = int(os.getenv("OPERACIONES_SEMANALES_META", "5"))
MAX_DIAS_MADURACION_VERDE = 7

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
    """Extrae el límite superior de días en textos como '2-5 días', '0-2d', '7 días'."""
    if not ventana_txt:
        return 4.0
    nums = [float(x) for x in re.findall(r"\d+(?:\.\d+)?", str(ventana_txt))]
    if not nums:
        return 4.0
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
# 2. APROVECHAMIENTO DEL HISTORIAL PREVIO + APRENDIZAJE ENLAZADO A VERDES/ROJAS
# ==============================================================================
def cargar_historial_y_aprendizaje(aprendizaje_previo: dict) -> dict:
    """
    Rescata el historial útil del Gestor previo (cartera, PnL, autopsia post-cierre)
    y construye el motor de aprendizaje enlazado a operaciones Verdes y Rojas.
    """
    ruta_xl = buscar_archivo(EXCEL_HISTORIAL_PREVIO)
    trades_previos = []
    posiciones_abiertas_previas = []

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
                    p_act = a_float(row.get("Precio Actual"), 0.0)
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
        except Exception:
            pass

    cerradas = [t for t in trades_previos if "CERRADA" in t["estado"]]
    pnl_cerrado_hist = round(sum(t["pnl_usd"] for t in cerradas), 2)
    pnl_abierto_hist = round(sum(t["pnl_usd"] for t in posiciones_abiertas_previas), 2)
    pnl_total_hist = round(sum(t["pnl_usd"] for t in trades_previos), 2)

    ganadoras = [t for t in cerradas if t["pnl_usd"] > 0]
    perdedoras = [t for t in cerradas if t["pnl_usd"] < 0]

    win_rate_pct = round((len(ganadoras) / len(cerradas)) * 100.0, 1) if cerradas else 0.0
    prom_ganancia = round(sum(t["pnl_usd"] for t in ganadoras) / len(ganadoras), 2) if ganadoras else 0.0
    prom_perdida = round(sum(t["pnl_usd"] for t in perdedoras) / len(perdedoras), 2) if perdedoras else 0.0
    dd_promedio = round(sum(abs(t["drawdown_pct"]) for t in cerradas) / len(cerradas), 2) if cerradas else 3.5

    # Aprendizaje específico enlazado a Verdes y Rojas
    verdes_hist = [t for t in cerradas if t["rama"] == "VERDE"]
    rojas_hist = [t for t in cerradas if t["rama"] == "ROJO"]

    pnl_verdes = round(sum(t["pnl_usd"] for t in verdes_hist), 2)
    pnl_rojas = round(sum(t["pnl_usd"] for t in rojas_hist), 2)

    # Calibración dinámica de reglas a partir de errores pasados
    # Si hubo pérdidas profundas (ej. > 8%), se ajusta el margen de protección/filtro
    filtro_sobreextension_pct = float(aprendizaje_previo.get("filtro_sobreextension_24h_pct", 6.0))
    sl_sugerido_rojas_pct = float(aprendizaje_previo.get("sl_rojas_pct", 3.5))
    sl_sugerido_verdes_pct = float(aprendizaje_previo.get("sl_verdes_pct", 4.5))

    lecciones = []
    if len(perdedoras) > len(ganadoras) and cerradas:
        lecciones.append(
            f"Historial previo con {len(perdedoras)}/{len(cerradas)} cierres negativos ({pnl_cerrado_hist:+.2f} USDT): "
            f"exigir confirmación previa de Asistentes + Jefe y evitar entradas tras velas extendidas."
        )
    if dd_promedio > 6.0:
        lecciones.append(
            f"Drawdown medio histórico {dd_promedio:.1f}%: reforzar disciplina de stop y tamaño por slot para proteger capital."
        )
    if pnl_rojas < 0:
        lecciones.append(
            f"Rama Roja histórica en {pnl_rojas:+.2f} USDT: filtrar falsos gatillos y priorizar compresión real + flujo."
        )
    if pnl_verdes <= 0:
        lecciones.append(
            f"Rama Verde histórica en {pnl_verdes:+.2f} USDT: exigir maduración <= {MAX_DIAS_MADURACION_VERDE} días y compra en soporte."
        )
    if not lecciones:
        lecciones.append("Ciclo operativo calibrado: mantener disciplina de entrada, SL/TP y revisión continua.")

    return {
        "trades_cerrados": len(cerradas),
        "ganadoras": len(ganadoras),
        "perdedoras": len(perdedoras),
        "win_rate_pct": win_rate_pct,
        "prom_ganancia_usd": prom_ganancia,
        "prom_perdida_usd": prom_perdida,
        "pnl_cerrado_hist_usd": pnl_cerrado_hist,
        "pnl_abierto_hist_usd": pnl_abierto_hist,
        "pnl_total_hist_usd": pnl_total_hist,
        "pnl_verdes_hist_usd": pnl_verdes,
        "pnl_rojas_hist_usd": pnl_rojas,
        "posiciones_abiertas_previas": posiciones_abiertas_previas,
        "parametros_calibrados": {
            "filtro_sobreextension_24h_pct": filtro_sobreextension_pct,
            "sl_rojas_pct": sl_sugerido_rojas_pct,
            "sl_verdes_pct": sl_sugerido_verdes_pct,
            "max_dias_maduracion_verde": MAX_DIAS_MADURACION_VERDE,
        },
        "lecciones_activas": lecciones,
    }


# ==============================================================================
# 3. CALCULADORA INSTANTÁNEA DE META (600 USDT EN 5 OPERACIONES SEMANALES)
# ==============================================================================
def calcular_meta_semanal(
    aprendizaje: dict,
    ops_rojas_activas: int,
    ops_verdes_activas: int,
    incluir_arrastre_perdidas: bool = False
) -> dict:
    """
    Calcula cuánto debe generar el equipo para cumplir la meta semanal (ej. 600 USDT)
    en un plan de 5 operaciones semanales (3 Rojas + 1 o 2 Verdes <= 7 días).
    """
    slot_usd = CAPITAL_BASE_USD / 3.0
    ops_plan = max(1, OPERACIONES_SEMANALES_META)

    # Por defecto, la meta semanal es limpia (600 USDT en la semana);
    # si se activa incluir_arrastre_perdidas, suma las pérdidas cerradas históricas.
    arrastre_usd = abs(min(0.0, float(aprendizaje.get("pnl_cerrado_hist_usd", 0.0)))) if incluir_arrastre_perdidas else 0.0
    pnl_semana_actual_usd = float(aprendizaje.get("pnl_abierto_hist_usd", 0.0))

    objetivo_bruto_usd = round(META_SEMANAL_USD + arrastre_usd, 2)
    faltante_usd = round(max(0.0, objetivo_bruto_usd - pnl_semana_actual_usd), 2)

    ops_ejecutadas_semana = min(ops_plan, ops_rojas_activas + ops_verdes_activas)
    ops_restantes = max(1, ops_plan - ops_ejecutadas_semana)

    # Distribución de referencia de 600 USDT en 5 ops:
    # Rama Roja (3 ops): 360 USDT (120 USDT c/u) | Rama Verde (2 ops): 240 USDT (120 USDT c/u)
    meta_rojas_usd = round(objetivo_bruto_usd * 0.60, 2)
    meta_verdes_usd = round(objetivo_bruto_usd * 0.40, 2)

    por_op_plan_usd = round(objetivo_bruto_usd / ops_plan, 2)
    por_op_restante_usd = round(faltante_usd / ops_restantes, 2)

    pct_sobre_slot_plan = round((por_op_plan_usd / slot_usd) * 100.0, 2) if slot_usd > 0 else 0.0
    pct_sobre_slot_restante = round((por_op_restante_usd / slot_usd) * 100.0, 2) if slot_usd > 0 else 0.0
    pct_sobre_base_total = round((objetivo_bruto_usd / CAPITAL_BASE_USD) * 100.0, 2) if CAPITAL_BASE_USD > 0 else 0.0

    # Viabilidad histórica según promedio de ganancia por trade ganador
    prom_gan = float(aprendizaje.get("prom_ganancia_usd", 0.0))
    trades_necesarios_ritmo_hist = (
        int((faltante_usd / prom_gan) + 0.999) if prom_gan > 0 and faltante_usd > 0 else ops_restantes
    )

    return {
        "capital_base_usd": round(CAPITAL_BASE_USD, 2),
        "capital_por_trader_usd": round(slot_usd, 2),
        "meta_semanal_usd": round(META_SEMANAL_USD, 2),
        "arrastre_perdidas_incluido_usd": round(arrastre_usd, 2),
        "objetivo_bruto_usd": objetivo_bruto_usd,
        "pnl_actual_ciclo_usd": round(pnl_semana_actual_usd, 2),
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
        "trades_estimados_ritmo_hist": trades_necesarios_ritmo_hist,
    }


# ==============================================================================
# 4. CONSTRUCCIÓN DE LAS 4 VIÑETAS (ASISTENTES + JEFE -> TRADERS SPOT)
# ==============================================================================
def construir_trader_ia_beta(cerebro: dict, estado_mc: dict, pool_verde_json: dict, precios_vivo: dict, aprendizaje: dict) -> dict:
    ahora_dt = ahora_art()
    ts_art = ahora_dt.strftime("%Y-%m-%d %H:%M:%S ART")
    semana_iso = ahora_dt.strftime("%Y-W%V")
    slot_usd = round(CAPITAL_BASE_USD / 3.0, 2)

    # Posiciones abiertas rescatadas del historial previo (ej. JST)
    abiertas_prev = aprendizaje.get("posiciones_abiertas_previas") or []
    tickers_en_custodia = {x["ticker"] for x in abiertas_prev if x.get("ticker")}

    # Fuentes limpias entregadas por Matriz Central
    e1_top10 = cerebro.get("etapa_1_cazador_top10") or []
    e2_bloque = cerebro.get("etapa_2_preexplosion") or {}
    pool_verde_mc = e2_bloque.get("pool_verde_continuo") or []
    if not pool_verde_mc and isinstance(pool_verde_json.get("monedas"), dict):
        pool_verde_mc = list(pool_verde_json["monedas"].values())

    e3_verdes_mc = cerebro.get("etapa_3_mesa_trader_verdes") or []
    e4_bloque = cerebro.get("etapa_4_mesa_trader_rojas") or {}
    e4_top10_mc = e4_bloque.get("top_10_priorizadas") or []

    # --------------------------------------------------------------------------
    # VIÑETA 1: GRUPO TRADER VERDE (3 TRADERS • MADURACIÓN <= 7 DÍAS • 1-2 MONEDAS/SEM)
    # Asistentes + Jefe filtran desde Matriz Central monedas Verdes con maduración <= 7 días
    # --------------------------------------------------------------------------
    candidatas_verdes = []
    vistos_v = set()

    # Primero incorporar propuestas Verdes de Etapa 3 de Matriz Central
    for v in e3_verdes_mc:
        tk = normalizar_ticker(v.get("ticker"))
        if not tk or tk in vistos_v or tk in tickers_en_custodia:
            continue
        vistos_v.add(tk)
        horiz = str(v.get("horizonte") or "2-5 días")
        dias_est = extraer_dias_ventana(horiz)
        vivo = precios_vivo.get(tk, {})
        p_ent = float(vivo.get("precio") or v.get("precio_entrada") or 0.0)
        var_24h = float(vivo.get("cambio_24h", 0.0))
        candidatas_verdes.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "fase": "VERDE",
            "dias_maduracion_est": dias_est,
            "horizonte": horiz,
            "dentro_7_dias": dias_est <= MAX_DIAS_MADURACION_VERDE,
            "precio_entrada": p_ent,
            "var_24h": var_24h,
            "vol_usdt": float(vivo.get("vol_usdt", 0.0)),
            "blindaje": float(v.get("blindaje_e1", 75.0)),
            "estructura": str(v.get("estructura_1d") or "Soporte / Base 1D"),
        })

    # Completar con el Pool Verde continuo de Matriz Central
    for p in pool_verde_mc:
        tk = normalizar_ticker(p.get("ticker"))
        if not tk or tk in vistos_v or tk in tickers_en_custodia:
            continue
        vistos_v.add(tk)
        horiz = str(p.get("ventana_dias") or "2-5 días")
        dias_est = extraer_dias_ventana(horiz)
        vivo = precios_vivo.get(tk, {})
        p_ent = float(vivo.get("precio") or p.get("precio_actual") or p.get("precio_ingreso") or 0.0)
        var_24h = float(vivo.get("cambio_24h", p.get("var_24h", 0.0)))
        candidatas_verdes.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "fase": str(p.get("fase_actual") or "VERDE").upper(),
            "dias_maduracion_est": dias_est,
            "horizonte": horiz,
            "dentro_7_dias": dias_est <= MAX_DIAS_MADURACION_VERDE,
            "precio_entrada": p_ent,
            "var_24h": var_24h,
            "vol_usdt": float(vivo.get("vol_usdt", p.get("vol_usdt", 0.0))),
            "blindaje": float(p.get("blindaje_e1", 75.0)),
            "estructura": str(p.get("estructura_1d") or "Soporte / Base 1D"),
        })

    # Validación conjunta Asistentes + Jefe: maduración <= 7 días y sin sobreextensión
    verdes_aprobadas = [
        c for c in candidatas_verdes
        if c["dentro_7_dias"] and c["precio_entrada"] > 0 and c["var_24h"] <= aprendizaje["parametros_calibrados"]["filtro_sobreextension_24h_pct"]
    ]
    verdes_aprobadas.sort(
        key=lambda x: (-float(x["blindaje"]), float(x["dias_maduracion_est"]), -float(x["vol_usdt"]))
    )

    # En la semana se toman 1 o 2 monedas Verdes (asignadas a los 3 Traders Verdes)
    max_verdes_semana = 2 if len(verdes_aprobadas) >= 2 else len(verdes_aprobadas)
    seleccion_verdes = verdes_aprobadas[:max_verdes_semana]

    grupo_trader_verde = []
    traders_verdes_nombres = ["TRADER_VERDE_1", "TRADER_VERDE_2", "TRADER_VERDE_3"]
    for idx_t, t_nombre in enumerate(traders_verdes_nombres):
        if seleccion_verdes:
            mon = seleccion_verdes[idx_t % len(seleccion_verdes)]
            p_e = mon["precio_entrada"]
            sl_p = round(p_e * (1.0 - aprendizaje["parametros_calibrados"]["sl_verdes_pct"] / 100.0), 8)
            tp1_p = round(p_e * 1.11, 8)
            tp2_p = round(p_e * 1.18, 8)
            grupo_trader_verde.append({
                "trader": t_nombre,
                "estado": "APROBADA_ASISTENTES_JEFE",
                "ticker": mon["ticker"],
                "symbol": mon["symbol"],
                "horizonte": mon["horizonte"],
                "dias_maduracion_est": mon["dias_maduracion_est"],
                "precio_entrada": p_e,
                "stop_loss": sl_p,
                "tp1": tp1_p,
                "tp2": tp2_p,
                "asignacion_usd": round(slot_usd / max(1, len(seleccion_verdes)), 2),
                "flujo_compra": "Compra escalonada en soporte / base 1D validada por Asistentes + Jefe",
            })
        else:
            grupo_trader_verde.append({
                "trader": t_nombre,
                "estado": "EN_OBSERVACION_SOPORTE",
                "ticker": "—",
                "symbol": "—",
                "horizonte": f"<= {MAX_DIAS_MADURACION_VERDE} días",
                "dias_maduracion_est": 0,
                "precio_entrada": 0.0,
                "stop_loss": 0.0,
                "tp1": 0.0,
                "tp2": 0.0,
                "asignacion_usd": 0.0,
                "flujo_compra": "Asistentes + Jefe esperan moneda Verde <= 7 días en soporte limpio",
            })

    # --------------------------------------------------------------------------
    # VIÑETA 2: GRUPO TRADER ROJO (3 TRADERS • GRÁFICOS Y FLUJO CONTINUO • TOP 3)
    # Siempre busca las 3 opciones Rojas más rentables/listas en pre-gatillo
    # --------------------------------------------------------------------------
    candidatas_rojas = []
    vistos_r = set()

    for r in e4_top10_mc:
        tk = normalizar_ticker(r.get("ticker"))
        if not tk or tk in vistos_r or tk in tickers_en_custodia:
            continue
        vistos_r.add(tk)
        vivo = precios_vivo.get(tk, {})
        p_e = float(vivo.get("precio") or r.get("precio_entrada") or 0.0)
        score = float(r.get("score_final", 75.0))
        fase = str(r.get("color") or "ROJO").upper()
        # Bonificar monedas en fase ROJO o con buena alineación 5m para el ranking continuo
        alin = str(r.get("alineacion_5m") or "1/4")
        bonus_gatillo = 4.0 if ("3/4" in alin or "4/4" in alin) else (2.0 if "2/4" in alin else 0.0)
        bonus_rojo = 3.0 if fase == "ROJO" else (1.0 if fase == "AMARILLO" else 0.0)
        rank_score = round(score + bonus_gatillo + bonus_rojo, 2)

        candidatas_rojas.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "fase": fase,
            "score_base": score,
            "rank_score": rank_score,
            "alineacion_5m": alin,
            "bb_1h": str(r.get("bb_1h") or "Comprimida"),
            "prioridad_mc": str(r.get("prioridad") or "PRE-GATILLO"),
            "precio_entrada": p_e,
            "var_24h": float(vivo.get("cambio_24h", r.get("var_24h", 0.0))),
            "vol_usdt": float(vivo.get("vol_usdt", 0.0)),
        })

    # Si faltaran candidatas Rojas, tomar de Etapa 1 Top 10
    for m in e1_top10:
        if len(candidatas_rojas) >= 6:
            break
        tk = normalizar_ticker(m.get("ticker"))
        if not tk or tk in vistos_r or tk in tickers_en_custodia:
            continue
        vistos_r.add(tk)
        vivo = precios_vivo.get(tk, {})
        p_e = float(vivo.get("precio") or m.get("precio_actual") or 0.0)
        sc = float(m.get("blindaje_pct", 75.0))
        candidatas_rojas.append({
            "ticker": tk,
            "symbol": f"{tk}USDT",
            "fase": "ROJO",
            "score_base": sc,
            "rank_score": sc,
            "alineacion_5m": "2/4",
            "bb_1h": "Observación",
            "prioridad_mc": "PRE-GATILLO E1",
            "precio_entrada": p_e,
            "var_24h": float(vivo.get("cambio_24h", m.get("var_24h", 0.0))),
            "vol_usdt": float(vivo.get("vol_usdt", m.get("vol_usdt", 0.0))),
        })

    candidatas_rojas.sort(key=lambda x: (-float(x["rank_score"]), -float(x["vol_usdt"])))
    top_3_rojas = [c for c in candidatas_rojas if c["precio_entrada"] > 0][:3]

    grupo_trader_rojo = []
    traders_rojos_nombres = ["TRADER_ROJO_1", "TRADER_ROJO_2", "TRADER_ROJO_3"]
    for idx_r, r_nombre in enumerate(traders_rojos_nombres):
        if idx_r < len(top_3_rojas):
            mon = top_3_rojas[idx_r]
            p_e = mon["precio_entrada"]
            sl_p = round(p_e * (1.0 - aprendizaje["parametros_calibrados"]["sl_rojas_pct"] / 100.0), 8)
            tp1_p = round(p_e * 1.12, 8)
            tp2_p = round(p_e * 1.20, 8)
            grupo_trader_rojo.append({
                "trader": r_nombre,
                "ranking_opcion": idx_r + 1,
                "estado": "LISTA_EJECUCION_SPOT",
                "ticker": mon["ticker"],
                "symbol": mon["symbol"],
                "fase": mon["fase"],
                "score": mon["score_base"],
                "alineacion_5m": mon["alineacion_5m"],
                "bb_1h": mon["bb_1h"],
                "precio_entrada": p_e,
                "stop_loss": sl_p,
                "tp1": tp1_p,
                "tp2": tp2_p,
                "asignacion_usd": slot_usd,
                "flujo_compra": f"Flujo 5m {mon['alineacion_5m']} • BB1H {mon['bb_1h']} • Aprobada Asistentes + Jefe",
            })
        else:
            grupo_trader_rojo.append({
                "trader": r_nombre,
                "ranking_opcion": idx_r + 1,
                "estado": "ESCANEANDO_FLUJO",
                "ticker": "—",
                "symbol": "—",
                "fase": "ROJO",
                "score": 0.0,
                "alineacion_5m": "0/4",
                "bb_1h": "—",
                "precio_entrada": 0.0,
                "stop_loss": 0.0,
                "tp1": 0.0,
                "tp2": 0.0,
                "asignacion_usd": 0.0,
                "flujo_compra": "Monitoreo continuo de gráficos y volumen en busca de mejor setup Rojo",
            })

    # --------------------------------------------------------------------------
    # VIÑETA 3: MESA LIMPIA VERDES Y ROJAS (TRANSPARENCIA CON EL JEFE)
    # --------------------------------------------------------------------------
    mesa_limpia_verdes = [
        {
            "ticker": c["ticker"],
            "horizonte": c["horizonte"],
            "dias_est": c["dias_maduracion_est"],
            "aprobada_jefe": c["dentro_7_dias"] and c["precio_entrada"] > 0,
            "motivo_jefe": (
                "Aprobada: maduración <= 7d y soporte limpio"
                if (c["dentro_7_dias"] and c["precio_entrada"] > 0)
                else f"Fuera de ventana <= 7d ({c['dias_maduracion_est']}d) o sin precio"
            ),
            "precio_ref": c["precio_entrada"],
            "var_24h": c["var_24h"],
            "blindaje": c["blindaje"],
        }
        for c in candidatas_verdes[:6]
    ]

    mesa_limpia_rojas = [
        {
            "rank": i + 1,
            "ticker": c["ticker"],
            "fase": c["fase"],
            "score": c["score_base"],
            "alineacion_5m": c["alineacion_5m"],
            "aprobada_jefe": i < 3 and c["precio_entrada"] > 0,
            "motivo_jefe": "Top 3 pre-gatillo aprobada para ejecución" if (i < 3 and c["precio_entrada"] > 0) else "Reserva / seguimiento de flujo",
            "precio_ref": c["precio_entrada"],
            "var_24h": c["var_24h"],
        }
        for i, c in enumerate(candidatas_rojas[:6])
    ]

    # --------------------------------------------------------------------------
    # VIÑETA 4: ANÁLISIS Y APRENDIZAJE DEL TRADER + CALCULADORA DE 600 USDT
    # --------------------------------------------------------------------------
    ops_rojas_activas = sum(1 for x in grupo_trader_rojo if x["ticker"] != "—")
    ops_verdes_activas = len(seleccion_verdes)
    incluir_arrastre = os.getenv("INCLUIR_ARRASTRE_PERDIDAS", "false").strip().lower() in ("1", "true", "si", "yes")

    calculadora = calcular_meta_semanal(
        aprendizaje=aprendizaje,
        ops_rojas_activas=ops_rojas_activas,
        ops_verdes_activas=ops_verdes_activas,
        incluir_arrastre_perdidas=incluir_arrastre,
    )

    return {
        "bot": "TRADER IA AUTÓNOMO BETA",
        "mercado": "BINANCE_SPOT",
        "version": "BETA-1.0",
        "actualizado_art": ts_art,
        "semana": semana_iso,
        "mando": "Matriz Central -> Asistentes + Jefe -> Traders Spot (Verdes <=7d / Rojas Top 3)",
        "vineta_1_grupo_trader_verde": {
            "traders_count": 3,
            "regla_tiempo": f"Maduración estimada <= {MAX_DIAS_MADURACION_VERDE} días (1 a 2 monedas/semana)",
            "monedas_seleccionadas_semana": seleccion_verdes,
            "traders": grupo_trader_verde,
        },
        "vineta_2_grupo_trader_rojo": {
            "traders_count": 3,
            "regla_operativa": "Monitoreo continuo de gráficos y flujo • Top 3 opciones más rentables",
            "top_3_rojas": top_3_rojas,
            "traders": grupo_trader_rojo,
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

    # Hoja 1: Grupo Trader Verde
    ws1 = wb.create_sheet("1_GRUPO_TRADER_VERDE")
    c1 = ["Trader", "Estado", "Moneda", "Horizonte", "Días Est.", "Entrada ($)", "SL ($)", "TP1 ($)", "Asignación ($)", "Flujo de Compra"]
    _hdr(ws1, f"VIÑETA 1 • GRUPO TRADER VERDE (<= {MAX_DIAS_MADURACION_VERDE} DÍAS) • {data['actualizado_art']}", c1)
    for r_i, t in enumerate(data["vineta_1_grupo_trader_verde"]["traders"], 4):
        vals = [t["trader"], t["estado"], t["ticker"], t["horizonte"], t["dias_maduracion_est"], t["precio_entrada"], t["stop_loss"], t["tp1"], t["asignacion_usd"], t["flujo_compra"]]
        for c_i, v in enumerate(vals, 1):
            cell = ws1.cell(r_i, c_i, v)
            cell.fill, cell.border = fill_green, border
            cell.font = font_bold if c_i in (1, 3) else font_body

    # Hoja 2: Grupo Trader Rojo
    ws2 = wb.create_sheet("2_GRUPO_TRADER_ROJO")
    c2 = ["Trader", "Op #", "Estado", "Moneda", "Score", "5m", "BB 1H", "Entrada ($)", "SL ($)", "TP1 ($)", "Asignación ($)"]
    _hdr(ws2, f"VIÑETA 2 • GRUPO TRADER ROJO (TOP 3 FLUJO CONTINUO) • {data['actualizado_art']}", c2)
    for r_i, t in enumerate(data["vineta_2_grupo_trader_rojo"]["traders"], 4):
        vals = [t["trader"], t["ranking_opcion"], t["estado"], t["ticker"], t["score"], t["alineacion_5m"], t["bb_1h"], t["precio_entrada"], t["stop_loss"], t["tp1"], t["asignacion_usd"]]
        for c_i, v in enumerate(vals, 1):
            cell = ws2.cell(r_i, c_i, v)
            cell.fill, cell.border = fill_red, border
            cell.font = font_bold if c_i in (1, 4) else font_body

    # Hoja 3: Mesa Limpia Verdes y Rojas
    ws3 = wb.create_sheet("3_MESA_LIMPIA_JEFE")
    c3 = ["Rama", "Moneda", "Aprobada Jefe", "Precio Ref ($)", "Var 24h %", "Dictamen / Motivo"]
    _hdr(ws3, "VIÑETA 3 • MESA LIMPIA VERDES Y ROJAS PARA VALIDACIÓN DEL JEFE", c3)
    fila_idx = 4
    for v in data["vineta_3_mesa_limpia_jefe"]["verdes"]:
        vals = ["VERDE", v["ticker"], "SÍ" if v["aprobada_jefe"] else "NO", v["precio_ref"], round(v["var_24h"] / 100.0, 4), v["motivo_jefe"]]
        for c_i, val in enumerate(vals, 1):
            cell = ws3.cell(fila_idx, c_i, val)
            cell.fill, cell.border, cell.font = fill_green, border, font_body
            if c_i == 5:
                cell.number_format = "+0.00%;-0.00%;0.00%"
        fila_idx += 1
    for r in data["vineta_3_mesa_limpia_jefe"]["rojas"]:
        vals = ["ROJO", r["ticker"], "SÍ" if r["aprobada_jefe"] else "NO", r["precio_ref"], round(r["var_24h"] / 100.0, 4), r["motivo_jefe"]]
        for c_i, val in enumerate(vals, 1):
            cell = ws3.cell(fila_idx, c_i, val)
            cell.fill, cell.border, cell.font = fill_red, border, font_body
            if c_i == 5:
                cell.number_format = "+0.00%;-0.00%;0.00%"
        fila_idx += 1

    # Hoja 4: Aprendizaje y Calculadora
    ws4 = wb.create_sheet("4_APRENDIZAJE_CALCULADORA")
    c4 = ["Métrica / Parámetro", "Valor"]
    _hdr(ws4, "VIÑETA 4 • ANÁLISIS, APRENDIZAJE Y CALCULADORA SEMANAL (600 USDT / 5 OPS)", c4)
    calc = data["vineta_4_aprendizaje_y_calculadora"]["calculadora_meta"]
    apr = data["vineta_4_aprendizaje_y_calculadora"]["aprendizaje"]
    filas_calc = [
        ("Capital Base ($)", calc["capital_base_usd"]),
        ("Capital por Trader ($)", calc["capital_por_trader_usd"]),
        ("Meta Semanal ($)", calc["meta_semanal_usd"]),
        ("Objetivo Bruto ($)", calc["objetivo_bruto_usd"]),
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

    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = max((len(str(cell.value or "")) for cell in col), default=12)
            ws.column_dimensions[get_column_letter(col[0].column)].width = min(48, max(13, max_len + 3))

    wb.save(EXCEL_SALIDA_BETA)
    return EXCEL_SALIDA_BETA


# ==============================================================================
# 6. REPORTE TELEGRAM (4 VIÑETAS)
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


def publicar_reporte_beta(data: dict) -> None:
    ts = data["actualizado_art"]
    v1_traders = data["vineta_1_grupo_trader_verde"]["traders"]
    v2_traders = data["vineta_2_grupo_trader_rojo"]["traders"]
    mesa_v = data["vineta_3_mesa_limpia_jefe"]["verdes"]
    mesa_r = data["vineta_3_mesa_limpia_jefe"]["rojas"]
    apr = data["vineta_4_aprendizaje_y_calculadora"]["aprendizaje"]
    calc = data["vineta_4_aprendizaje_y_calculadora"]["calculadora_meta"]

    lineas_v1 = "\n".join(
        f"   • <b>{t['trader']}</b>: <b>{html.escape(t['ticker'])}</b> | "
        f"Ent: <code>{formatear_precio(t['precio_entrada'])}</code> | "
        f"SL: <code>{formatear_precio(t['stop_loss'])}</code> | TP1: <code>{formatear_precio(t['tp1'])}</code> ({html.escape(t['horizonte'])})"
        for t in v1_traders
    )

    lineas_v2 = "\n".join(
        f"   • <b>{t['trader']}</b> (#{t['ranking_opcion']}): <b>{html.escape(t['ticker'])}</b> | "
        f"Ent: <code>{formatear_precio(t['precio_entrada'])}</code> | "
        f"SL: <code>{formatear_precio(t['stop_loss'])}</code> | 5m: <code>{html.escape(t['alineacion_5m'])}</code>"
        for t in v2_traders
    )

    verdes_limpias_txt = ", ".join(
        f"{x['ticker']}({'OK' if x['aprobada_jefe'] else 'NO'})" for x in mesa_v[:4]
    ) or "—"
    rojas_limpias_txt = ", ".join(
        f"{x['ticker']}({'OK' if x['aprobada_jefe'] else 'OBS'})" for x in mesa_r[:4]
    ) or "—"

    msg = (
        f"🤖 <b>TRADER IA AUTÓNOMO BETA (SPOT)</b>\n"
        f"📅 <code>{ts}</code> | 🗓️ <code>{data['semana']}</code>\n\n"
        f"1️⃣ <b>GRUPO TRADER VERDE (3 Traders • Maduración &lt;= 7d):</b>\n"
        f"{lineas_v1}\n\n"
        f"2️⃣ <b>GRUPO TRADER ROJO (3 Traders • Top 3 Gráficos y Flujo):</b>\n"
        f"{lineas_v2}\n\n"
        f"3️⃣ <b>MESA LIMPIA VERDES Y ROJAS (Jefe + Asistentes):</b>\n"
        f"   🟢 Verdes: <code>{html.escape(verdes_limpias_txt)}</code>\n"
        f"   🔴 Rojas: <code>{html.escape(rojas_limpias_txt)}</code>\n\n"
        f"4️⃣ <b>ANÁLISIS / APRENDIZAJE + CALCULADORA ({calc['meta_semanal_usd']:.0f} USDT / {calc['operaciones_meta_semana']} ops):</b>\n"
        f"   🧮 Faltante: <b>{calc['faltante_para_meta_usd']:.2f} USDT</b> | "
        f"Restan <b>{calc['operaciones_restantes']}</b> ops → "
        f"<b>{calc['usd_por_op_restante']:.2f} USDT/op</b> (<b>+{calc['pct_necesario_por_op_restante']:.2f}%</b>/slot)\n"
        f"   🧠 Historial: WR {apr['win_rate_pct']}% | Cerrado {apr['pnl_cerrado_hist_usd']:+.2f} USDT | "
        f"Verdes {apr['pnl_verdes_hist_usd']:+.2f} / Rojas {apr['pnl_rojas_hist_usd']:+.2f}"
    )
    enviar_telegram(msg)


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
    aprendizaje = cargar_historial_y_aprendizaje(aprendizaje_previo)
    salida = construir_trader_ia_beta(cerebro, estado_mc, pool_verde_json, precios_vivo, aprendizaje)

    try:
        with open(JSON_ESTADO_BETA, "w", encoding="utf-8") as f:
            json.dump(salida, f, ensure_ascii=False, indent=2)
        with open(JSON_APRENDIZAJE_BETA, "w", encoding="utf-8") as f:
            json.dump(aprendizaje, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"⚠️ Error guardando JSONs de Trader IA Autónomo Beta: {e}")

    generar_excel_beta(salida)
    publicar_reporte_beta(salida)
    print("✅ TRADER IA AUTÓNOMO BETA finalizado.")


if __name__ == "__main__":
    main()
