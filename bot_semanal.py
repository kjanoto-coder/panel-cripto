#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
GESTOR OPERATIVO CON 2 TRADERS DEDICADOS (TRADER_VERDE + TRADER_ROJO)
- Fuentes exclusivas del sistema: Cazador Táctico (E1), Pre-Explosión (E2) y Ganadoras (E3).
- Respaldo en vivo: Binance Spot (precio, volumen 1h, libro de órdenes, cinta y spread).
- Catalogación Top 10 por carril: Top 5 ('✅ PRIORIDAD' / '🟢 VERDE') y puestos 6..10 ('👁️ SEGUIMIENTO').
- 2 Traders independientes (1 moneda exclusiva por Trader).
"""

import os
import json
import html
import requests
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime, timezone, timedelta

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
PLAN_2_TRADERS_FILE = "plan_2_traders.json"

# 2 Traders: 1 moneda exclusiva por Trader
TRADERS_OPERATIVOS = ["TRADER_VERDE", "TRADER_ROJO"]
CAPITAL_BASE_USD = 3500.0
META_SEMANAL_USD = 600.0
COMISION_SPOT_PCT = 0.20

TOP_CATALOGACION = 10
TOP_PRIORIDAD_CORTE = 5
SCORE_MINIMO_JEFE = 75.0

# Parámetros diferenciados por Trader
STOP_TRADER_VERDE_PCT = -4.20   # Holgura para maduración de varios días (3-10d)
STOP_TRADER_ROJO_PCT = -3.00    # Corte más rápido si falla la explosión del día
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
# 1. CARGA DE ETAPAS DEL SISTEMA (E1 CAZADOR, E2 PRE-EXPLOSIÓN, E3 GANADORAS)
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

    return {
        "e1_posta": e1_posta,
        "e2_pre": e2_pre,
        "e3_gan": e3_gan,
        "ia_e1": _extraer_mapa_ia(REPORTE_IA_TACTICO_FILE),
        "ia_e2": _extraer_mapa_ia(REPORTE_IA_PRE_EXPLOSION_FILE),
        "ia_e3": _extraer_mapa_ia(REPORTE_IA_GANADORAS_FILE),
    }


# ==============================================================================
# 2. ASISTENTE + RESPALDO BINANCE VIVO + JEFE -> TOP 10 POR CARRIL
# ==============================================================================

def asistente_evaluar_candidata(session: requests.Session, sym: str, mkt: dict, etapas: dict) -> dict | None:
    post = etapas["e1_posta"].get(sym, {})
    pre = etapas["e2_pre"].get(sym, {})
    gan = etapas["e3_gan"].get(sym, {})
    ia1 = etapas["ia_e1"].get(sym, {})
    ia2 = etapas["ia_e2"].get(sym, {})
    ia3 = etapas["ia_e3"].get(sym, {})

    en_e1 = bool(post) or bool(ia1)
    en_e2 = bool(pre) or bool(ia2)
    en_e3 = bool(gan) or bool(ia3)

    # Solo entran monedas provenientes de Cazador Táctico (E1) o Pre-Explosión (E2)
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

    # Descartar falsos verdes sin respaldo
    if ("FALSO" in estado_txt) or (var_radar_pct < -4.2 and not en_e3 and "ROJO" not in semaforo):
        return None

    blindaje = safe_int(
        ia2.get("blindaje_pct") or pre.get("blindaje_pct") or post.get("blindaje_etapa1")
        or pre.get("probabilidad_pct") or (85 if en_e3 else 74),
        74
    )
    dias_est = safe_int(ia2.get("dias_estimados") or pre.get("dias_estimados") or 5, 5)

    # Respaldo en vivo de Binance: velas 1h + libro + cinta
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

    # Clasificación por carril:
    # - TRADER_ROJO: evolucionó a ROJO comprimido para explosión del día
    # - TRADER_VERDE: en VERDE para maduración en días
    if "ROJO" in semaforo or "COMPRIM" in estado_txt or "EXPLOS" in estado_txt:
        trader_carril = "TRADER_ROJO"
        gatillo_ok = (vol_ratio_1h >= 1.35) and (taker_buy_pct >= 53.0)
        motivo_corto = f"ROJO comprimido | Vol1h {vol_ratio_1h:.2f}x | Cinta {taker_buy_pct:.1f}%"
    else:
        trader_carril = "TRADER_VERDE"
        gatillo_ok = (var_radar_pct >= -3.5) and (blindaje >= 72)
        motivo_corto = f"VERDE maduración (~{dias_est}d) | Radar {var_radar_pct:+.1f}% | Blindaje {blindaje}%"

    score = round(
        blindaje
        + (10.0 if (en_e1 and en_e2) else 0.0)
        + (7.0 if en_e3 else 0.0)
        + min(vol_ratio_1h * 3.5, 10.0)
        + (5.0 if gatillo_ok else 0.0),
        1
    )

    return {
        "symbol": sym,
        "base": sym[:-4],
        "trader": trader_carril,
        "precio": precio,
        "score": score,
        "blindaje": blindaje,
        "dias_estimados": dias_est,
        "gatillo_ok": gatillo_ok,
        "soporte": round(min(minimos[-10:]), 8),
        "objetivo_base": round(max(maximos[-15:]) * 1.05, 8),
        "vol_ratio_1h": vol_ratio_1h,
        "taker_buy_pct": taker_buy_pct,
        "spread_pct": spread_pct,
        "respaldo_ganadoras": en_e3,
        "motivo": motivo_corto
    }


def jefe_armar_top10_y_asignar_traders(plan: dict, candidatas_verde: list, candidatas_rojo: list) -> dict:
    """
    Cataloga Top 10 por carril:
      - Puestos 1..5: '✅ PRIORIDAD' o '🟢 VERDE'
      - Puestos 6..10: '👁️ SEGUIMIENTO'
    Y asigna 1 moneda exclusiva a cada Trader libre (TRADER_VERDE y TRADER_ROJO).
    """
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

    # Liberar cupo si el Trader ya alcanzó TP2 / Runner y cerrar o mantener según regla
    posiciones = plan.get("posiciones", [])
    traders_ocupados = {p["trader"] for p in posiciones if p.get("estado") == "ABIERTA"}
    simbolos_activos = {p["symbol"] for p in posiciones if p.get("estado") == "ABIERTA"}

    cap_por_trader = round(safe_float(plan.get("capital_total_usd", CAPITAL_BASE_USD)) / 2.0, 2)
    nuevas_entradas = []

    # Asignación TRADER_VERDE
    if "TRADER_VERDE" not in traders_ocupados:
        elegida_v = next(
            (c for c in top10_verde if c["aprobada_jefe"] and c["symbol"] not in simbolos_activos),
            None
        )
        if elegida_v:
            pos_v = {
                "trader": "TRADER_VERDE",
                "carril": "VERDE",
                "symbol": elegida_v["symbol"],
                "base": elegida_v["base"],
                "capital_usd": cap_por_trader,
                "precio_entrada": elegida_v["precio"],
                "precio_actual": elegida_v["precio"],
                "max_precio": elegida_v["precio"],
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

    # Asignación TRADER_ROJO
    if "TRADER_ROJO" not in traders_ocupados:
        elegida_r = next(
            (c for c in top10_rojo if c["aprobada_jefe"] and c["symbol"] not in simbolos_activos),
            None
        )
        if elegida_r:
            pos_r = {
                "trader": "TRADER_ROJO",
                "carril": "ROJO",
                "symbol": elegida_r["symbol"],
                "base": elegida_r["base"],
                "capital_usd": cap_por_trader,
                "precio_entrada": elegida_r["precio"],
                "precio_actual": elegida_r["precio"],
                "max_precio": elegida_r["precio"],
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

    plan["posiciones"] = posiciones
    return {
        "top10_verde": top10_verde,
        "top10_rojo": top10_rojo,
        "nuevas_entradas": nuevas_entradas
    }


# ==============================================================================
# 3. GESTIÓN DE LOS 2 TRADERS EN VIVO + REPORTE LIMPIO SIN DUPLICADOS
# ==============================================================================

def gestionar_posiciones_2_traders(plan: dict, mapa_mkt: dict) -> list:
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
        p["precio_actual"] = p_act
        p["max_precio"] = p_max

        rend_bruto_pct = ((p_act - p_ent) / p_ent) * 100.0 if p_ent > 0 else 0.0
        rend_neto_pct = round(rend_bruto_pct - COMISION_SPOT_PCT, 2)
        pnl_neto_usd = round(safe_float(p["capital_usd"]) * (rend_neto_pct / 100.0), 2)
        p["rend_neto_pct"] = rend_neto_pct
        p["pnl_neto_usd"] = pnl_neto_usd

        if rend_bruto_pct >= TP1_PCT and not p.get("tp1_alcanzado"):
            p["tp1_alcanzado"] = True
            p["stop_pct"] = 0.50  # Protege break-even +0.5% al tocar TP1
            eventos.append(f"{p['trader']} ({p['base']}): TP1 +{TP1_PCT:.1f}% alcanzado -> Stop movido a +0.50%.")

        if rend_bruto_pct >= TP2_PCT and not p.get("tp2_alcanzado"):
            p["tp2_alcanzado"] = True
            p["stop_pct"] = 8.00
            eventos.append(f"{p['trader']} ({p['base']}): TP2 +{TP2_PCT:.1f}% alcanzado -> Runner rumbo a +{RUNNER_OBJETIVO_PCT:.0f}%.")

        stop_actual = safe_float(p.get("stop_pct"), STOP_TRADER_VERDE_PCT if p["trader"] == "TRADER_VERDE" else STOP_TRADER_ROJO_PCT)
        if rend_bruto_pct <= stop_actual:
            p["estado"] = "CERRADA"
            p["fecha_cierre"] = ahora_art().strftime("%Y-%m-%d %H:%M ART")
            plan.setdefault("cierres", []).append(p)
            eventos.append(f"{p['trader']} ({p['base']}): Cerrada en stop ({rend_neto_pct:+.2f}% | ${pnl_neto_usd:+.2f}).")
        else:
            abiertas.append(p)

    plan["posiciones"] = abiertas
    return eventos


def construir_boletin_2_traders(plan: dict, top10_verde: list, top10_rojo: list, eventos: list) -> str:
    abiertas = [p for p in plan.get("posiciones", []) if p.get("estado") == "ABIERTA"]
    pnl_cerrado = round(sum(safe_float(c.get("pnl_neto_usd")) for c in plan.get("cierres", [])), 2)
    pnl_flotante = round(sum(safe_float(p.get("pnl_neto_usd")) for p in abiertas), 2)
    pnl_total = round(pnl_cerrado + pnl_flotante, 2)
    avance_pct = round((pnl_total / META_SEMANAL_USD) * 100.0, 1) if META_SEMANAL_USD > 0 else 0.0

    lineas = [
        f"<b>REPORTE 2 TRADERS (VERDE + ROJO)</b> | {ahora_art().strftime('%Y-%m-%d %H:%M ART')}",
        f"Semana <code>{html.escape(plan['semana_id'])}</code> | Neto: <b>${pnl_total:+.2f}</b> ({avance_pct:+.1f}% de ${META_SEMANAL_USD:.0f}) [Cerrado ${pnl_cerrado:+.2f} | Flotante ${pnl_flotante:+.2f}]",
        ""
    ]

    # Estado de los 2 Traders
    lineas.append("<b>2 TRADERS DEDICADOS (1 MONEDA C/U)</b>")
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

    # Top 10 Carril Verde
    lineas.append("\n<b>TOP 10 CARRIL VERDE (Maduración días)</b>")
    if top10_verde:
        for item in top10_verde:
            lineas.append(
                f"{item['rank']}. <b>{html.escape(item['base'])}</b> [{item['etiqueta']}] — "
                f"{formatear_precio(item['precio'])} | {html.escape(item['motivo'])}"
            )
    else:
        lineas.append("• Sin candidatas verdes activas en este ciclo.")

    # Top 10 Carril Rojo
    lineas.append("\n<b>TOP 10 CARRIL ROJO (Explosión del día)</b>")
    if top10_rojo:
        for item in top10_rojo:
            lineas.append(
                f"{item['rank']}. <b>{html.escape(item['base'])}</b> [{item['etiqueta']}] — "
                f"{formatear_precio(item['precio'])} | {html.escape(item['motivo'])}"
            )
    else:
        lineas.append("• Sin candidatas rojas comprimidas en este ciclo.")

    if eventos:
        lineas.append("\n<b>EVENTOS DEL CICLO</b>")
        for ev in eventos[:6]:
            lineas.append(f"• {html.escape(ev)}")

    return "\n".join(lineas)


def enviar_telegram(texto: str):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return
    try:
        payload = {
            "chat_id": TELEGRAM_CHAT_ID,
            "text": texto[:4000],
            "parse_mode": "HTML",
            "disable_web_page_preview": True
        }
        if TELEGRAM_TOPIC_ID.isdigit():
            payload["message_thread_id"] = int(TELEGRAM_TOPIC_ID)
        requests.post(f"{TELEGRAM_API_BASE}{TELEGRAM_BOT_TOKEN}/sendMessage", json=payload, timeout=10)
    except Exception:
        pass


def ejecutar_ciclo_2_traders(enviar_a_telegram: bool = True) -> dict:
    sem_id = id_semana_actual()
    plan = cargar_json(PLAN_2_TRADERS_FILE)
    if not plan or plan.get("semana_id") != sem_id:
        plan = {
            "semana_id": sem_id,
            "capital_total_usd": CAPITAL_BASE_USD,
            "posiciones": [],
            "cierres": []
        }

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

    eventos_pos = gestionar_posiciones_2_traders(plan, mapa_mkt)
    asignacion = jefe_armar_top10_y_asignar_traders(plan, verdes_raw, rojos_raw)
    eventos_totales = [f"Nueva entrada {n['trader']}: {n['base']} @ {formatear_precio(n['precio_entrada'])}" for n in asignacion["nuevas_entradas"]] + eventos_pos

    guardar_json(PLAN_2_TRADERS_FILE, plan)
    boletin = construir_boletin_2_traders(plan, asignacion["top10_verde"], asignacion["top10_rojo"], eventos_totales)

    if enviar_a_telegram:
        enviar_telegram(boletin)

    return {
        "plan": plan,
        "top10_verde": asignacion["top10_verde"],
        "top10_rojo": asignacion["top10_rojo"],
        "boletin": boletin
    }


if __name__ == "__main__":
    resultado = ejecutar_ciclo_2_traders(enviar_a_telegram=True)
    print(resultado["boletin"])
