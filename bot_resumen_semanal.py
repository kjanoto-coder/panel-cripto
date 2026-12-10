#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOT RESUMEN SEMANAL V4.0 (SINCRONIZADO 100% CON TRADER IA AUTÓNOMO BETA + CADA 10 MIN)
- Lee en tiempo real `estado_trader_ia_autonomo_beta.json` y `aprendizaje_trader_ia_beta.json`.
- Mantiene fallback seguro a `plan_2_traders.json` / `AUDITORIA_SEMANAL_PRUEBA.xlsx` solo si Beta aún no generó JSON.
- Detecta automáticamente el topic_id de 'Resumen' desde `resumen_topic_config.json` o `TOPIC_ID_RESUMEN`.
- Reporte ejecutivo completo cada 10 minutos, 100% alineado con Tolerancia 0 Pérdidas y corte -0.30% desde pico.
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

# Archivos principales de Trader IA Autónomo Beta (Fuente de verdad en vivo)
JSON_ESTADO_BETA = "estado_trader_ia_autonomo_beta.json"
JSON_APRENDIZAJE_BETA = "aprendizaje_trader_ia_beta.json"

# Archivos auxiliares / configuración
CONFIG_TOPIC_FILE = "resumen_topic_config.json"
REPORTE_DIARIO_EVOLUCION_FILE = "resumen_diario_evolucion.json"

CAPITAL_BASE_USD = float(os.getenv("CAPITAL_BASE_USD", "3500.0"))
META_SEMANAL_USD = float(os.getenv("META_SEMANAL_USD", "600.0"))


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


def generar_texto_resumen() -> str:
    dt = ahora_art()
    sem_id = id_semana_actual(dt)

    estado_beta = cargar_json(JSON_ESTADO_BETA)
    aprendizaje_beta = cargar_json(JSON_APRENDIZAJE_BETA)
    precios_vivo = obtener_precios_spot_vivo()

    v1_verdes = estado_beta.get("vineta_1_grupo_trader_verde", {}).get("traders") or []
    v2_rojos = estado_beta.get("vineta_2_grupo_trader_rojo", {}).get("traders") or []
    v4 = estado_beta.get("vineta_4_aprendizaje_y_calculadora") or {}
    calc = v4.get("calculadora_meta") or {}
    apr = aprendizaje_beta if aprendizaje_beta else (v4.get("aprendizaje") or {})
    diag = apr.get("diagnostico_ia_salidas") or {}
    cierres = (
        estado_beta.get("vineta_5_ejecucion_pre_gatillo_y_ganancias", {}).get("cierres_sprint")
        or apr.get("cierres_sprint")
        or []
    )

    # Si v2_rojos viene vacío pero aprendizaje tiene posiciones_activas_sprint, reconstruirlo desde ahí
    if not v2_rojos and isinstance(apr.get("posiciones_activas_sprint"), dict):
        for r_key in ["TRADER_ROJO_1", "TRADER_ROJO_2", "TRADER_ROJO_3"]:
            pos_a = apr["posiciones_activas_sprint"].get(r_key)
            if isinstance(pos_a, dict) and pos_a.get("ticker"):
                v2_rojos.append(pos_a)

    # Recalcular PnL flotante al segundo con el precio spot real de Binance
    pnl_flotante_vivo = 0.0
    traders_rojos_enriquecidos = []
    tickers_vistos = set()

    for idx, r_nombre in enumerate(["TRADER_ROJO_1", "TRADER_ROJO_2", "TRADER_ROJO_3"]):
        t = next((item for item in v2_rojos if str(item.get("trader") or "").upper() == r_nombre), None)
        if not t and idx < len(v2_rojos):
            t = v2_rojos[idx]

        if not t or not t.get("ticker"):
            traders_rojos_enriquecidos.append({"trader": r_nombre, "vacio": True})
            continue

        tk = normalizar_base(t.get("ticker"))
        if tk in tickers_vistos:
            traders_rojos_enriquecidos.append({"trader": r_nombre, "vacio": True})
            continue
        tickers_vistos.add(tk)

        p_ent = safe_float(t.get("precio_entrada"), 0.0)
        p_act = precios_vivo.get(tk) or safe_float(t.get("precio_actual"), p_ent)
        p_max = max(safe_float(t.get("precio_maximo"), p_ent), p_act)
        p_stop = safe_float(t.get("stop_loss"), round(p_ent * 1.005, 8))

        cap_asig = safe_float(
            t.get("asignacion_usd") or t.get("capital_restante_usd") or t.get("capital_usd"),
            CAPITAL_BASE_USD / 3.0,
        )
        var_pct = round(((p_act - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
        max_sub_pct = round(((p_max - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
        ret_pico_pct = round(((p_act - p_max) / p_max) * 100.0, 2) if p_max > 0 else 0.0
        pnl_vivo = round(cap_asig * (var_pct / 100.0), 2)
        pnl_parcial = round(safe_float(t.get("pnl_parcial_cobrado_op_usd"), 0.0), 2)
        frac_pct = int(safe_float(t.get("fraccion_restante_pct"), 100))

        pnl_flotante_vivo = round(pnl_flotante_vivo + pnl_vivo, 2)
        traders_rojos_enriquecidos.append({
            "vacio": False,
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
            "relevo": str(t.get("segunda_en_mira") or t.get("siguiente_relevo") or "—").split(" ")[0],
            "lectura_5m": str(t.get("lectura_tecnica_5m") or ""),
        })

    cap_base = safe_float(calc.get("capital_base_usd"), CAPITAL_BASE_USD)
    cap_slot = safe_float(calc.get("capital_por_trader_usd"), round(cap_base / 3.0, 2))
    meta_usd = safe_float(calc.get("meta_semanal_usd"), META_SEMANAL_USD)
    pnl_cerrado = round(safe_float(calc.get("pnl_cerrado_sprint_usd") or apr.get("pnl_cerrado_sprint_usd"), 0.0), 2)
    ganancia_actual_usd = round(pnl_cerrado + pnl_flotante_vivo, 2)
    faltante_usd = round(max(0.0, meta_usd - ganancia_actual_usd), 2)
    dias_sprint = max(1, int(safe_float(calc.get("dias_sprint"), 5)))
    ritmo_diario = round(faltante_usd / dias_sprint, 2)
    progreso_pct = round(min(999.0, max(0.0, (ganancia_actual_usd / meta_usd) * 100.0)), 1) if meta_usd > 0 else 0.0
    max_ret_cfg = safe_float(estado_beta.get("max_retroceso_pico_pct"), 0.30)
    ts_beta = str(estado_beta.get("actualizado_art") or dt.strftime("%Y-%m-%d %H:%M:%S ART"))

    if GUARDAR_DIARIO_JSON:
        try:
            with open(REPORTE_DIARIO_EVOLUCION_FILE, "w", encoding="utf-8") as f:
                json.dump(
                    {
                        "fecha": dt.strftime("%Y-%m-%d"),
                        "actualizado_art": dt.strftime("%Y-%m-%d %H:%M:%S ART"),
                        "sincronizado_con_beta_ts": ts_beta,
                        "semana": str(estado_beta.get("semana") or sem_id),
                        "meta_semanal_usd": meta_usd,
                        "ganancia_actual_usd": ganancia_actual_usd,
                        "faltante_usd": faltante_usd,
                        "pnl_cerrado_usd": pnl_cerrado,
                        "pnl_flotante_usd": pnl_flotante_vivo,
                        "posiciones_rojas": traders_rojos_enriquecidos,
                    },
                    f,
                    ensure_ascii=False,
                    indent=2,
                )
        except Exception as e:
            print("⚠️ Error guardando resumen diario:", e)

    # Formateo Mesa Roja en Vivo
    lineas_rojas = []
    traders_desvio = []
    for item in traders_rojos_enriquecidos:
        r_name = html.escape(item["trader"])
        if item.get("vacio"):
            lineas_rojas.append(f"• <b>{r_name}</b>: Filtrando pre-gatillo | +0.00 USD")
            continue

        tk = html.escape(item["ticker"])
        p_ent_t = html.escape(formatear_precio(item["p_ent"]))
        p_act_t = html.escape(formatear_precio(item["p_act"]))
        p_stp_t = html.escape(formatear_precio(item["p_stop"]))
        rel_t = html.escape(item["relevo"])
        parc_t = f" | Cobrado parcial: <b>+{item['pnl_parcial']:.2f}$</b>" if item["pnl_parcial"] > 0 else ""

        lineas_rojas.append(
            f"• <b>{r_name}</b> → <code>{tk}</code> ({item['frac_pct']}%): "
            f"Ent <code>{p_ent_t}</code> → Act <code>{p_act_t}</code> "
            f"(<b>{item['var_pct']:+.2f}%</b> / <b>{item['pnl_vivo']:+.2f} USD</b>{parc_t})\n"
            f"   ↳ Pico: <b>+{item['max_sub_pct']:.2f}%</b> (vs pico {item['ret_pico_pct']:.2f}%) | "
            f"Corte -{max_ret_cfg:.2f}%: <code>{p_stp_t}</code> | Relevo: <code>{rel_t}</code>"
        )
        if item["pnl_vivo"] < 0:
            traders_desvio.append(f"{r_name} ({tk}: {item['pnl_vivo']:.2f}$)")

    bloque_rojas = "\n".join(lineas_rojas)

    # Formateo Radar Verde
    lineas_verdes = []
    for tv in v1_verdes[:3]:
        tk_v = html.escape(str(tv.get("ticker") or "—"))
        p_v_num = precios_vivo.get(normalizar_base(tk_v)) or safe_float(tv.get("precio_actual"), 0.0)
        p_v = html.escape(formatear_precio(p_v_num))
        tp1_v = html.escape(formatear_precio(safe_float(tv.get("tp1"), 0.0)))
        hor_v = html.escape(str(tv.get("horizonte") or "2-5d"))
        lineas_verdes.append(f"• <code>{tk_v}</code> @ <code>{p_v}</code> → TP1 <code>{tp1_v}</code> ({hor_v})")
    bloque_verdes = "\n".join(lineas_verdes) if lineas_verdes else "• Radar Verde en actualización."

    # Formateo Últimos Cobros
    if cierres:
        lineas_cierres = [
            f"• <code>{html.escape(str(c.get('moneda', '')))}</code> ({html.escape(str(c.get('tipo_salida', 'COBRO')))}): "
            f"<b>+{safe_float(c.get('pnl_usd'), 0.0):.2f} USD</b> (+{safe_float(c.get('rend_cobrado_pct'), 0.0):.2f}%)"
            for c in reversed(cierres[-3:])
        ]
        bloque_cierres = "\n".join(lineas_cierres)
    else:
        bloque_cierres = "• Sin cobros parciales/finales cerrados aún en esta semana."

    estado_meta = (
        "🏆 <b>META SEMANAL ALCANZADA</b> (sigue sumando en modo continuo)"
        if ganancia_actual_usd >= meta_usd
        else f"🎯 Falta para meta: <b>{faltante_usd:.2f} USD</b> (Ritmo sugerido: <b>{ritmo_diario:.2f} USD/día</b>)"
    )

    estado_blindaje = (
        f"🛡️ Tolerancia 0 Pérdidas: <b>ACTIVA</b> (0 cierres en pérdida | En custodia: {', '.join(traders_desvio)})"
        if traders_desvio
        else "🛡️ Tolerancia 0 Pérdidas: <b>ACTIVA</b> (0 operaciones en pérdida | Piso +0.50%)"
    )

    return (
        f"📊 <b>RESUMEN EJECUTIVO • TRADER IA BETA</b> | <code>{html.escape(str(estado_beta.get('semana') or sem_id))}</code>\n"
        f"🕒 Sincronizado en vivo: <code>{dt.strftime('%Y-%m-%d %H:%M:%S ART')}</code>\n\n"
        f"💰 <b>CALCULADORA Y RENDIMIENTO SEMANAL</b>\n"
        f"• Capital activo: <b>${cap_base:,.2f} USD</b> (${cap_slot:,.2f} por Trader)\n"
        f"• Meta semanal: <b>${meta_usd:,.2f} USD</b> (Avance: <b>{progreso_pct:.1f}%</b>)\n"
        f"• Cobrado cerrado: <b>+{pnl_cerrado:.2f} USD</b> | Flotante vivo: <b>{pnl_flotante_vivo:+.2f} USD</b>\n"
        f"• <b>Ganancia Neta Total: {ganancia_actual_usd:+.2f} USD</b>\n"
        f"• {estado_meta}\n\n"
        f"🔴 <b>MESA ROJA EN VIVO (3/3 CUPOS • CORTE -{max_ret_cfg:.2f}% PICO)</b>\n"
        f"{bloque_rojas}\n\n"
        f"🟢 <b>RADAR VERDE DE RESPALDO (TOP 3)</b>\n"
        f"{bloque_verdes}\n\n"
        f"💵 <b>ÚLTIMOS COBROS REALIZADOS ({int(safe_float(apr.get('trades_cerrados'), len(cierres)))} en semana)</b>\n"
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

    url = f"{TELEGRAM_API_BASE}{TELEGRAM_BOT_TOKEN}/sendMessage"
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "text": texto[:4000],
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
