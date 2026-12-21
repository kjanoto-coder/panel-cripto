#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOT RESUMEN SEMANAL V5.0 (ALINEADO CON V7.5.1-META600-BINANCE-FIX)
- Lee `estado_trader_ia_autonomo.json` (Rápido Rojo $1,800 • 3x$600) y
  `estado_trader_lento.json` (Lento Verde $1,700 • 5x$340).
- Meta semanal alineada a $600.00 USDT ($85.71/día) y salida quirúrgica:
  Corte -0.50% | Tol.0 +0.45% | Trail -0.45% / -1.10% / -1.80%.
- Soporta tanto `historial_cierres` (V7.5.1) como `cierres_sprint` (legacy).
- Muestra correctamente traders `EN_GUARDIA_3X3` (sin mostrar Ent $0.00).
- Truncado HTML seguro + respaldo automático en texto plano.
"""

import os
import re
import glob
import json
import html
import requests
from datetime import datetime, timezone, timedelta

TZ_ART = timezone(timedelta(hours=-3))
TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "-1003937091631").strip()
TOPIC_ID_RESUMEN_ENV = (os.getenv("TOPIC_ID_RESUMEN") or "").strip()
GUARDAR_DIARIO_JSON = (os.getenv("GUARDAR_DIARIO_JSON") or "true").strip().lower() in ("1", "true", "si", "yes")

TELEGRAM_API_BASE = "https://api.telegram.org/bot"

JSON_ESTADO_RAPIDO = os.getenv("ARCHIVO_SALIDA_TRADER", "estado_trader_ia_autonomo.json")
JSON_ESTADO_RAPIDO_LEGACY = "estado_trader_ia_autonomo_beta.json"
JSON_ESTADO_LENTO = os.getenv("ARCHIVO_ESTADO_LENTO", "estado_trader_lento.json")
JSON_APRENDIZAJE_BETA = "aprendizaje_trader_ia_beta.json"
CONFIG_TOPIC_FILE = "resumen_topic_config.json"
REPORTE_DIARIO_EVOLUCION_FILE = "resumen_diario_evolucion.json"

CAPITAL_RAPIDO_USD = float(os.getenv("CAPITAL_RAPIDO_USD", "1800.0"))
CAPITAL_LENTO_USD = float(os.getenv("CAPITAL_LENTO_USD", "1700.0"))
META_SEMANAL_USD = float(os.getenv("META_SEMANAL_USD", "600.0"))

STOP_PERDIDA_MAX_PCT = float(os.getenv("STOP_PERDIDA_MAX_PCT", "0.50"))
ACTIVACION_TOL_CERO_PCT = float(os.getenv("ACTIVACION_TOLERANCIA_CERO_PCT", "0.45"))
BLINDAJE_PISO_NETO_PCT = float(os.getenv("BLINDAJE_PISO_REAL_NETO_PCT", "0.05"))
TRAIL_T2_PCT = float(os.getenv("RETROCESO_PICO_TRAMO2_PCT", "0.45"))
TRAIL_T3_PCT = float(os.getenv("RETROCESO_PICO_TRAMO3_PCT", "1.10"))
TRAIL_T4_PCT = float(os.getenv("RETROCESO_PICO_TRAMO4_PCT", "1.80"))


def a_negrita_grande(texto: str) -> str:
    res = []
    for ch in str(texto):
        code = ord(ch)
        if 65 <= code <= 90:
            res.append(chr(0x1D400 + (code - 65)))
        elif 97 <= code <= 122:
            res.append(chr(0x1D41A + (code - 97)))
        elif 48 <= code <= 57:
            res.append(chr(0x1D7CE + (code - 48)))
        else:
            res.append(ch)
    return f"<b>{html.escape(''.join(res))}</b>"


def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def id_semana_actual(dt=None) -> str:
    dt = dt or ahora_art()
    y, w, _ = dt.isocalendar()
    return f"{y}-W{w:02d}"


def safe_float(val, default=0.0) -> float:
    if val is None or isinstance(val, bool):
        return float(default)
    if isinstance(val, (int, float)):
        return float(val) if val == val else float(default)
    s = str(val).replace("%", "").replace("+", "").replace("$", "").replace(",", ".").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group(0)) if m else float(default)


def normalizar_base(raw: str) -> str:
    s = str(raw or "").upper().strip().replace("/", "").replace("-", "")
    return s[:-4] if s.endswith("USDT") else s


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


def buscar_archivo(ruta: str) -> str:
    if ruta and os.path.exists(ruta):
        return ruta
    if not ruta:
        return ""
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
            d = json.load(f)
            return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def obtener_precios_spot_vivo() -> dict:
    precios = {}
    for url in (
        "https://api.binance.com/api/v3/ticker/price",
        "https://data-api.binance.vision/api/v3/ticker/price",
    ):
        try:
            r = requests.get(url, timeout=8)
            if r.status_code == 200 and isinstance(r.json(), list):
                for item in r.json():
                    sym = str(item.get("symbol") or "")
                    if sym.endswith("USDT"):
                        b = normalizar_base(sym)
                        px = safe_float(item.get("price"), 0.0)
                        if b and px > 0:
                            precios[b] = px
                if precios:
                    return precios
        except Exception:
            continue
    return precios


def obtener_o_crear_topic_resumen():
    if TOPIC_ID_RESUMEN_ENV.isdigit():
        return int(TOPIC_ID_RESUMEN_ENV)

    cfg_path = buscar_archivo(CONFIG_TOPIC_FILE)
    if cfg_path:
        try:
            with open(cfg_path, "r", encoding="utf-8") as f:
                cfg = json.load(f)
            tid = str(cfg.get("topic_id", "")).strip()
            if tid.isdigit():
                return int(tid)
        except Exception:
            pass

    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return None

    url = f"{TELEGRAM_API_BASE}{TELEGRAM_BOT_TOKEN}/createForumTopic"
    payload = {"chat_id": TELEGRAM_CHAT_ID, "name": "Resumen", "icon_color": 7322096}
    try:
        r = requests.post(url, json=payload, timeout=15).json()
        if r.get("ok") and r.get("result", {}).get("message_thread_id"):
            tid = int(r["result"]["message_thread_id"])
            with open(CONFIG_TOPIC_FILE, "w", encoding="utf-8") as f:
                json.dump({"topic_id": tid, "nombre": "Resumen"}, f, indent=2)
            return tid
        print("⚠️ createForumTopic respuesta:", r)
    except Exception as e:
        print("⚠️ Error creando topic Resumen:", e)
    return None


def extraer_relevo_texto(t: dict) -> str:
    for campo in ("siguiente_relevo", "relevo_texto", "paso_1_relevo", "segunda_en_mira"):
        val = str(t.get(campo) or "").strip()
        if val and val not in ("—", "-", "None", "null"):
            return val
    return "—"


def truncar_html_seguro(texto: str, limite: int = 3900) -> str:
    if len(texto) <= limite:
        parte = texto
    else:
        corte = texto.rfind("\n", 0, limite)
        parte = texto[:corte] if corte > 0 else texto[:limite]
        ultimo_lt = parte.rfind("<")
        ultimo_gt = parte.rfind(">")
        if ultimo_lt > ultimo_gt:
            parte = parte[:ultimo_lt]

    pila = []
    for m in re.finditer(r"<(/?)(b|i|code|blockquote)(?:\s[^>]*)?>", parte, flags=re.IGNORECASE):
        es_cierre = m.group(1) == "/"
        tag = m.group(2).lower()
        if not es_cierre:
            pila.append(tag)
        elif pila and pila[-1] == tag:
            pila.pop()

    while pila:
        parte += f"</{pila.pop()}>"

    return parte


def generar_texto_resumen() -> str:
    dt = ahora_art()
    sem_id = id_semana_actual(dt)

    estado_rap = cargar_json(JSON_ESTADO_RAPIDO)
    if not estado_rap:
        estado_rap = cargar_json(JSON_ESTADO_RAPIDO_LEGACY)
    estado_lento = cargar_json(JSON_ESTADO_LENTO)
    aprendizaje_legacy = cargar_json(JSON_APRENDIZAJE_BETA)
    precios_vivo = obtener_precios_spot_vivo()

    version_rap = str(estado_rap.get("version") or "V7.5.1-META600-BINANCE-FIX")

    v1_verdes = (estado_lento.get("cupos_acumulacion") or []) or (
        (estado_rap.get("vineta_1_grupo_trader_verde") or {}).get("traders") or []
    )
    v2_rojos = (estado_rap.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
    v4 = estado_rap.get("vineta_4_aprendizaje_y_calculadora") or {}
    v5 = estado_rap.get("vineta_5_ejecucion_pre_gatillo_y_ganancias") or {}
    calc = v4.get("calculadora_meta") or {}
    apr = (v4.get("aprendizaje") or {}) or aprendizaje_legacy
    diag = apr.get("diagnostico_ia_salidas") or {}

    # Soporta V7.5.1 (historial_cierres) y legacy (cierres_sprint)
    cierres = (
        v5.get("historial_cierres")
        or v5.get("cierres_sprint")
        or apr.get("historial_cierres")
        or apr.get("cierres_sprint")
        or []
    )
    cierres_lento = estado_lento.get("historial_cierres") or []

    if not v2_rojos and isinstance(apr.get("posiciones_activas_sprint"), dict):
        for r_key in ["TRADER_ROJO_1", "TRADER_ROJO_2", "TRADER_ROJO_3"]:
            pos_a = apr["posiciones_activas_sprint"].get(r_key)
            if isinstance(pos_a, dict) and pos_a.get("ticker"):
                v2_rojos.append(pos_a)

    stop_pct_cfg = safe_float(estado_rap.get("stop_perdida_max_pct"), STOP_PERDIDA_MAX_PCT)
    tol0_pct_cfg = safe_float(estado_rap.get("activacion_tolerancia_cero_pct"), ACTIVACION_TOL_CERO_PCT)
    trail_t2_cfg = safe_float(estado_rap.get("retroceso_pico_tramo2_pct"), TRAIL_T2_PCT)
    trail_t3_cfg = safe_float(estado_rap.get("retroceso_pico_tramo3_pct"), TRAIL_T3_PCT)
    trail_t4_cfg = safe_float(estado_rap.get("retroceso_pico_tramo4_pct"), TRAIL_T4_PCT)

    cobrado_por_trader = {
        "TRADER_ROJO_1": 0.0,
        "TRADER_ROJO_2": 0.0,
        "TRADER_ROJO_3": 0.0,
    }
    perdidas_cerradas_detectadas = []
    total_perdidas_cerradas_usd = 0.0

    for c in cierres:
        tr_c = str(c.get("trader") or "").upper().strip()
        tk_c = normalizar_base(c.get("ticker") or c.get("moneda") or "")
        pnl_c = safe_float(c.get("pnl_usd"), 0.0)
        if tr_c in cobrado_por_trader:
            cobrado_por_trader[tr_c] = round(cobrado_por_trader[tr_c] + pnl_c, 2)
        if pnl_c < 0:
            total_perdidas_cerradas_usd = round(total_perdidas_cerradas_usd + pnl_c, 2)
            perdidas_cerradas_detectadas.append(f"{tr_c} ({tk_c}: {pnl_c:+.2f}$)")

    reg_perdidas_extra = (
        (v5.get("registro_perdidas") or [])
        + (apr.get("registro_perdidas_sprint") or [])
        + (apr.get("bitacora_perdidas_y_acciones") or [])
        + ((estado_rap.get("vineta_2_grupo_trader_rojo") or {}).get("registro_perdidas_rojas") or [])
    )
    for rp in reg_perdidas_extra:
        if isinstance(rp, dict):
            pnl_rp = safe_float(rp.get("pnl_usd") or rp.get("perdida_usd"), 0.0)
            if pnl_rp < 0:
                tk_rp = normalizar_base(rp.get("moneda") or rp.get("ticker") or "")
                tr_rp = str(rp.get("trader") or "TRADER").upper()
                etiq = f"{tr_rp} ({tk_rp}: {pnl_rp:+.2f}$)"
                if etiq not in perdidas_cerradas_detectadas:
                    total_perdidas_cerradas_usd = round(total_perdidas_cerradas_usd + pnl_rp, 2)
                    perdidas_cerradas_detectadas.append(etiq)

    cap_rap = safe_float(calc.get("capital_rapido_usd"), CAPITAL_RAPIDO_USD)
    cap_slot = safe_float(calc.get("capital_base_por_trader_usd"), round(cap_rap / 3.0, 2))
    cap_len = safe_float(estado_lento.get("capital_lento_usd"), CAPITAL_LENTO_USD)

    pnl_flotante_vivo = 0.0
    vivo_por_trader = {
        "TRADER_ROJO_1": 0.0,
        "TRADER_ROJO_2": 0.0,
        "TRADER_ROJO_3": 0.0,
    }
    traders_rojos_enriquecidos = []

    for idx, r_nombre in enumerate(["TRADER_ROJO_1", "TRADER_ROJO_2", "TRADER_ROJO_3"]):
        t = next((item for item in v2_rojos if str(item.get("trader") or "").upper() == r_nombre), None)
        if not t and idx < len(v2_rojos):
            t = v2_rojos[idx]

        if not t:
            traders_rojos_enriquecidos.append({"trader": r_nombre, "vacio": True, "en_guardia": False})
            continue

        estado_txt = str(t.get("estado") or "").strip()
        p_ent = safe_float(t.get("precio_entrada"), 0.0)
        tk_raw = str(t.get("ticker") or "").strip()
        tk = normalizar_base(tk_raw) if tk_raw and tk_raw != "—" else ""
        relevo_txt = extraer_relevo_texto(t)

        # Trader en guardia / esperando gatillo (sin posición abierta real)
        if p_ent <= 0 or "GUARDIA" in estado_txt.upper() or "LIBRE" in estado_txt.upper():
            traders_rojos_enriquecidos.append({
                "trader": r_nombre,
                "vacio": False,
                "en_guardia": True,
                "estado_txt": estado_txt or "EN_GUARDIA_3X3",
                "ticker": tk or "—",
                "pnl_vivo": 0.0,
                "relevo": relevo_txt,
            })
            continue

        p_act = precios_vivo.get(tk) or safe_float(t.get("precio_actual"), p_ent)
        p_max = max(safe_float(t.get("pico_subida") or t.get("precio_maximo"), p_ent), p_act)

        var_pct = round(((p_act - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
        max_sub_pct = round(((p_max - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
        ret_pico_pct = round(((p_act - p_max) / p_max) * 100.0, 2) if p_max > 0 else 0.0

        p_stop = safe_float(t.get("stop_loss"), 0.0)
        if p_stop <= 0:
            piso_p = round(p_ent * (1.0 + BLINDAJE_PISO_NETO_PCT / 100.0), 8)
            stop_corte = round(p_ent * (1.0 - stop_pct_cfg / 100.0), 8)
            p_stop = piso_p if max_sub_pct >= tol0_pct_cfg else stop_corte

        cap_asig = safe_float(
            t.get("asignacion_usd") or t.get("capital_restante_usd") or t.get("capital_usd"),
            cap_slot,
        )
        pnl_vivo_calc = safe_float(t.get("pnl_vivo_usd"), None)
        pnl_vivo = round(pnl_vivo_calc if pnl_vivo_calc is not None else (cap_asig * (var_pct / 100.0)), 2)
        pnl_parcial = round(safe_float(t.get("pnl_parcial_cobrado_op_usd"), 0.0), 2)
        frac_pct = int(safe_float(t.get("fraccion_restante_pct"), 100))

        pnl_flotante_vivo = round(pnl_flotante_vivo + pnl_vivo, 2)
        vivo_por_trader[r_nombre] = pnl_vivo

        traders_rojos_enriquecidos.append({
            "vacio": False,
            "en_guardia": False,
            "trader": r_nombre,
            "ticker": tk,
            "frac_pct": frac_pct,
            "p_ent": p_ent,
            "p_act": p_act,
            "p_stop": p_stop,
            "var_pct": var_pct,
            "max_sub_pct": max_sub_pct,
            "ret_pico_pct": ret_pico_pct,
            "pnl_vivo": pnl_vivo,
            "pnl_parcial": pnl_parcial,
            "relevo": relevo_txt,
        })

    meta_usd = safe_float(calc.get("meta_semanal_usd"), META_SEMANAL_USD)
    pnl_cerrado_calc = round(
        safe_float(calc.get("pnl_cerrado_sprint_usd") or apr.get("pnl_cerrado_sprint_usd"), 0.0), 2
    )
    pnl_cerrado = pnl_cerrado_calc if pnl_cerrado_calc != 0.0 else round(sum(cobrado_por_trader.values()), 2)

    ganancia_actual_usd = round(pnl_cerrado + pnl_flotante_vivo, 2)
    faltante_usd = round(max(0.0, meta_usd - ganancia_actual_usd), 2)
    dias_sprint = max(1, int(safe_float(calc.get("dias_sprint"), 7)))
    ritmo_diario = round(faltante_usd / dias_sprint, 2)

    progreso_pct = round(max(0.0, (ganancia_actual_usd / meta_usd) * 100.0), 1) if meta_usd > 0 else 0.0
    faltante_pct = round(max(0.0, 100.0 - progreso_pct), 1)

    total_por_trader = {
        tr: round(cobrado_por_trader[tr] + vivo_por_trader[tr], 2)
        for tr in ["TRADER_ROJO_1", "TRADER_ROJO_2", "TRADER_ROJO_3"]
    }

    traders_en_rojo_vivo = [
        f"{item['trader']} ({item['ticker']}: {item['pnl_vivo']:+.2f}$)"
        for item in traders_rojos_enriquecidos
        if (not item.get("vacio")) and (not item.get("en_guardia")) and item["pnl_vivo"] < 0
    ]

    if GUARDAR_DIARIO_JSON:
        try:
            with open(REPORTE_DIARIO_EVOLUCION_FILE, "w", encoding="utf-8") as f:
                json.dump(
                    {
                        "fecha": dt.strftime("%Y-%m-%d"),
                        "actualizado_art": dt.strftime("%Y-%m-%d %H:%M:%S ART"),
                        "version_motor": version_rap,
                        "semana": str(apr.get("semana_activa") or estado_rap.get("semana") or sem_id),
                        "capital_rapido_usd": cap_rap,
                        "capital_lento_usd": cap_len,
                        "meta_semanal_usd": meta_usd,
                        "ganancia_acumulada_usd": ganancia_actual_usd,
                        "perdidas_cerradas_usd": total_perdidas_cerradas_usd,
                        "perdidas_cerradas_detalle": perdidas_cerradas_detectadas,
                        "en_retroceso_vivo": traders_en_rojo_vivo,
                        "progreso_meta_pct": progreso_pct,
                        "faltante_meta_pct": faltante_pct,
                        "faltante_usd": faltante_usd,
                        "pnl_cerrado_usd": pnl_cerrado,
                        "pnl_flotante_usd": pnl_flotante_vivo,
                        "ganancia_total_por_trader": total_por_trader,
                        "posiciones_rojas": traders_rojos_enriquecidos,
                    },
                    f,
                    ensure_ascii=False,
                    indent=2,
                )
        except Exception as e:
            print("⚠️ Error guardando resumen diario:", e)

    lineas_totales_trader = []
    for tr_key in ["TRADER_ROJO_1", "TRADER_ROJO_2", "TRADER_ROJO_3"]:
        tot_t = total_por_trader[tr_key]
        cob_t = cobrado_por_trader[tr_key]
        viv_t = vivo_por_trader[tr_key]
        estado_icon = "🔴" if tot_t < 0 else "🟢"
        lineas_totales_trader.append(
            f"{estado_icon} {a_negrita_grande(tr_key)}: {a_negrita_grande(f'{tot_t:+.2f} USD')} "
            f"(Cobrado: <b>{cob_t:+.2f}$</b> | Vivo: <b>{viv_t:+.2f}$</b>)"
        )

    texto_meta_destacado = (
        f"🏆 {a_negrita_grande('META CUMPLIDA AL 100%')} ({a_negrita_grande('FALTA: 0.0%')})"
        if faltante_pct <= 0.0
        else f"🎯 {a_negrita_grande(f'FALTA PARA CUMPLIR LA META: {faltante_pct:.1f}%')} "
             f"(<b>${faltante_usd:.2f} USD</b> restantes de ${meta_usd:,.2f})"
    )

    if perdidas_cerradas_detectadas:
        mayor_corte = min(
            perdidas_cerradas_detectadas,
            key=lambda s: safe_float(s.split(":")[-1], 0.0),
        )
        linea_auditoria_perdida = (
            f"🚨 {a_negrita_grande(f'PERDIDAS CERRADAS: {total_perdidas_cerradas_usd:+.2f} USD')} "
            f"(<b>{len(perdidas_cerradas_detectadas)}</b> cortes • Mayor: <b>{html.escape(mayor_corte)}</b>)"
        )
    elif traders_en_rojo_vivo:
        linea_auditoria_perdida = (
            f"✅ {a_negrita_grande('PERDIDAS CERRADAS: $0.00 USD')}\n"
            f"   ↳ ⏳ Retroceso abierto vivo: <b>{html.escape(', '.join(traders_en_rojo_vivo))}</b>"
        )
    else:
        linea_auditoria_perdida = (
            f"✅ {a_negrita_grande('PERDIDAS CERRADAS: $0.00 USD')} (Sin cortes negativos)"
        )

    bloque_ganancia_acumulada = (
        f"<blockquote>"
        f"💰 {a_negrita_grande('GANANCIA ACUMULADA')}: {a_negrita_grande(f'{ganancia_actual_usd:+.2f} USD')}\n"
        f"{linea_auditoria_perdida}\n"
        f"{texto_meta_destacado}\n\n"
        f"🏅 {a_negrita_grande('TOTAL GANADO POR CADA TRADER')}:\n"
        + "\n".join(lineas_totales_trader)
        + f"</blockquote>"
    )

    lineas_rojas = []
    for item in traders_rojos_enriquecidos:
        r_name = html.escape(item["trader"])
        if item.get("vacio"):
            lineas_rojas.append(f"• 🟢 <b>{r_name}</b>: Filtrando pre-gatillo | 🟢 <b>+0.00 USD</b> | Relevo: <code>—</code>")
            continue

        if item.get("en_guardia"):
            est_g = html.escape(item["estado_txt"])
            rel_t = html.escape(item["relevo"])
            lineas_rojas.append(
                f"• 🟢 <b>{r_name}</b>: <i>{est_g}</i> | <b>+0.00 USD</b>\n"
                f"   ↳ Recámara 3x3: <b>{rel_t}</b>"
            )
            continue

        tk = html.escape(item["ticker"])
        p_ent_t = html.escape(formatear_precio(item["p_ent"]))
        p_act_t = html.escape(formatear_precio(item["p_act"]))
        p_stp_t = html.escape(formatear_precio(item["p_stop"]))
        rel_t = html.escape(item["relevo"])
        bola_op = "🟢" if item["pnl_vivo"] >= 0 else "🔴"
        parc_t = f" | Cobrado parcial: <b>+{item['pnl_parcial']:.2f}$</b>" if item["pnl_parcial"] > 0 else ""

        lineas_rojas.append(
            f"• {bola_op} <b>{r_name}</b> → <code>{tk}</code> ({item['frac_pct']}%): "
            f"Ent <code>{p_ent_t}</code> → Act <code>{p_act_t}</code> "
            f"(<b>{item['var_pct']:+.2f}%</b> / {bola_op} <b>{item['pnl_vivo']:+.2f} USD</b>{parc_t})\n"
            f"   ↳ Pico: <b>+{item['max_sub_pct']:.2f}%</b> (vs pico {item['ret_pico_pct']:.2f}%) | "
            f"Stop: <code>{p_stp_t}</code> | Relevo: <b>{rel_t}</b>"
        )

    bloque_rojas = "\n".join(lineas_rojas)

    # Radar Verde (desde estado_trader_lento.json o fallback)
    lineas_verdes = []
    for tv in v1_verdes[:5]:
        tk_raw = str(tv.get("ticker") or "").strip()
        if not tk_raw or tk_raw == "—":
            continue
        tk_v = html.escape(tk_raw)
        p_v_num = precios_vivo.get(normalizar_base(tk_raw)) or safe_float(tv.get("precio_actual"), 0.0)
        p_v = html.escape(formatear_precio(p_v_num))
        pnl_v = safe_float(tv.get("pnl_vivo_usd"), 0.0)
        dias_v = int(safe_float(tv.get("dias_en_cartera"), 0))
        lineas_verdes.append(f"• <code>{tk_v}</code> @ <code>{p_v}</code> | PnL: <b>{pnl_v:+.2f}$</b> ({dias_v}d)")
    bloque_verdes = "\n".join(lineas_verdes) if lineas_verdes else "• 5/5 cupos esperando piso 4H/1D en Bóveda."

    cierres_todos = list(cierres) + list(cierres_lento)
    cierres_todos.sort(key=lambda x: str(x.get("hora_cierre") or ""), reverse=True)
    if cierres_todos:
        lineas_cierres = [
            f"• <code>{html.escape(str(c.get('ticker') or c.get('moneda') or ''))}</code> "
            f"({html.escape(str(c.get('tipo_salida') or 'COBRO'))}): "
            f"<b>{safe_float(c.get('pnl_usd'), 0.0):+.2f} USD</b> "
            f"({safe_float(c.get('rend_pct') if c.get('rend_pct') is not None else c.get('rend_cobrado_pct'), 0.0):+.2f}%)"
            for c in cierres_todos[:3]
        ]
        bloque_cierres = "\n".join(lineas_cierres)
    else:
        bloque_cierres = "• Sin operaciones cerradas aún en esta semana."

    estado_blindaje = (
        f"🚨 Cortes negativos registrados: <b>{len(perdidas_cerradas_detectadas)}</b> ({total_perdidas_cerradas_usd:+.2f} USD)"
        if perdidas_cerradas_detectadas
        else (
            f"🛡️ Salida quirúrgica: <b>ACTIVA</b> (0 cierres negativos | En vivo: {', '.join(traders_en_rojo_vivo)})"
            if traders_en_rojo_vivo
            else f"🛡️ Salida quirúrgica: <b>ACTIVA</b> (Corte -{stop_pct_cfg:.2f}% | Tol.0 +{tol0_pct_cfg:.2f}% | Trail -{trail_t2_cfg:.2f}%/-{trail_t3_cfg:.2f}%/-{trail_t4_cfg:.2f}%)"
        )
    )

    semana_label = str(apr.get("semana_activa") or estado_rap.get("semana") or sem_id)
    return (
        f"📊 <b>RESUMEN EJECUTIVO • {html.escape(version_rap)}</b> | <code>{html.escape(semana_label)}</code>\n"
        f"🕒 Sincronizado en vivo: <code>{dt.strftime('%Y-%m-%d %H:%M:%S ART')}</code>\n\n"
        f"{bloque_ganancia_acumulada}\n\n"
        f"💼 <b>DETALLE CALCULADORA SEMANAL</b>\n"
        f"• Capital Rápido Rojo: <b>${cap_rap:,.2f} USD</b> (${cap_slot:,.2f} x 3) | Lento Verde: <b>${cap_len:,.2f} USD</b>\n"
        f"• Meta semanal: <b>${meta_usd:,.2f} USD</b> (Avance: <b>{progreso_pct:.1f}%</b> | Falta: <b>{faltante_pct:.1f}%</b>)\n"
        f"• Cobrado cerrado: <b>{pnl_cerrado:+.2f} USD</b> | Flotante vivo: <b>{pnl_flotante_vivo:+.2f} USD</b>\n"
        f"• Ritmo sugerido: <b>{ritmo_diario:.2f} USD/día</b>\n\n"
        f"🔴 <b>MESA ROJA EN VIVO (3/3 CUPOS • CORTE -{stop_pct_cfg:.2f}% | TRAIL -{trail_t2_cfg:.2f}%/-{trail_t3_cfg:.2f}%/-{trail_t4_cfg:.2f}%)</b>\n"
        f"{bloque_rojas}\n\n"
        f"🟢 <b>CARRIL LENTO VERDE (5 CUPOS SWING • ${cap_len:,.0f} USD)</b>\n"
        f"{bloque_verdes}\n\n"
        f"💵 <b>ÚLTIMOS COBROS REALIZADOS ({len(cierres_todos)} cerradas)</b>\n"
        f"{bloque_cierres}\n\n"
        f"🧠 <b>CEREBRO IA & BLINDAJE</b>\n"
        f"• {estado_blindaje}\n"
        f"• Post-Cierre IA (24h): <b>{int(safe_float(diag.get('salidas_optimas_o_acertadas'), 0))}</b> cortes óptimos validados"
    )


def enviar_telegram(texto: str, topic_id=None):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        print("⚠️ Faltan TELEGRAM_BOT_TOKEN o TELEGRAM_CHAT_ID en entorno. Imprimiendo resumen:")
        print(texto)
        return
    if not texto:
        print("⚠️ Texto de resumen vacío.")
        return

    texto_seguro = truncar_html_seguro(texto, limite=3900)
    url = f"{TELEGRAM_API_BASE}{TELEGRAM_BOT_TOKEN}/sendMessage"
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "text": texto_seguro,
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    if topic_id:
        payload["message_thread_id"] = int(topic_id)

    try:
        r = requests.post(url, json=payload, timeout=15).json()
        if r.get("ok"):
            print(f"✅ Resumen enviado correctamente a Telegram (topic_id={topic_id}).")
            return

        print("⚠️ Telegram rechazó el envío:", r)
        desc = str(r.get("description", "")).lower()

        if "parse entities" in desc or "start tag" in desc or "end tag" in desc:
            texto_plano = html.unescape(re.sub(r"<[^>]+>", "", texto_seguro))
            payload_fallback = {
                "chat_id": TELEGRAM_CHAT_ID,
                "text": texto_plano[:4000],
                "disable_web_page_preview": True,
            }
            if "message_thread_id" in payload:
                payload_fallback["message_thread_id"] = payload["message_thread_id"]
            r_fb = requests.post(url, json=payload_fallback, timeout=15).json()
            if r_fb.get("ok"):
                print("✅ Reenviado en texto plano como respaldo sin pérdida de reporte.")
                return

        if "thread" in desc or "topic" in desc or "message thread not found" in desc:
            payload.pop("message_thread_id", None)
            r2 = requests.post(url, json=payload, timeout=15).json()
            if r2.get("ok"):
                print("✅ Reintento sin message_thread_id enviado correctamente.")
            else:
                print("⚠️ Reintento sin topic también falló:", r2)
    except Exception as e:
        print("❌ Error enviando resumen a Telegram:", e)


if __name__ == "__main__":
    tid = obtener_o_crear_topic_resumen()
    msg = generar_texto_resumen()
    enviar_telegram(msg, topic_id=tid)
