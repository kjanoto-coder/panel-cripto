#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOT RESUMEN SEMANAL V3.4 (SINCRONIZADO + DIAGNÓSTICO TELEGRAM)
- Prioriza los archivos del directorio actual (evita tomar copias viejas de otras rutas).
- Calcula cerrado, flotante y neto desde `plan_2_traders.json` (con respaldo en historial/Excel y precio spot vivo).
- Valida el envío a Telegram mostrando el error exacto si falla y reintentando sin topic_id si el hilo no existe.
"""

import os
import re
import glob
import json
import html
import requests
from datetime import datetime, timezone, timedelta
import openpyxl

TZ_ART = timezone(timedelta(hours=-3))
TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
TOPIC_ID_RESUMEN_ENV = (os.getenv("TOPIC_ID_RESUMEN") or "").strip()
GUARDAR_DIARIO_JSON = (os.getenv("GUARDAR_DIARIO_JSON") or "true").strip().lower() in ("1", "true", "si", "yes")

TELEGRAM_API_BASE = "https://api.telegram.org/bot"
PLAN_2_TRADERS_FILE = "plan_2_traders.json"
HISTORIAL_APRENDIZAJE_FILE = "historial_aprendizaje_traders.json"
REPORTE_IA_PRE_EXPLOSION_FILE = "reporte_ia_pre_explosion.json"
REPORTE_IA_TACTICO_FILE = "reporte_ia_tactico.json"
REPORTE_IA_GANADORAS_FILE = "reporte_ia_ganadoras.json"
EXCEL_AUDITORIA_SEMANAL_FILE = "AUDITORIA_SEMANAL_PRUEBA.xlsx"
CONFIG_TOPIC_FILE = "resumen_topic_config.json"
REPORTE_DIARIO_EVOLUCION_FILE = "resumen_diario_evolucion.json"

CAPITAL_BASE_USD = float(os.getenv("CAPITAL_BASE_USD", "3500.0"))
META_SEMANAL_USD = float(os.getenv("META_SEMANAL_USD", "600.0"))
TRADERS_OPERATIVOS = ["TRADER_1", "TRADER_2", "TRADER_3"]


def ahora_art():
    return datetime.now(TZ_ART)


def id_semana_actual(dt=None):
    dt = dt or ahora_art()
    y, w, _ = dt.isocalendar()
    return f"{y}-W{w:02d}"


def safe_float(val, default=0.0):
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


def _cargar_respaldo_excel(sem_id: str) -> list:
    xl_path = buscar_archivo(EXCEL_AUDITORIA_SEMANAL_FILE)
    if not xl_path:
        return []
    try:
        wb = openpyxl.load_workbook(xl_path, data_only=True)
        if "1_CARTERA_3_TRADERS" not in wb.sheetnames:
            return []
        ws = wb["1_CARTERA_3_TRADERS"]
        headers = [str(ws.cell(1, c).value or "").strip() for c in range(1, ws.max_column + 1)]
        idx_sem = next((i + 1 for i, h in enumerate(headers) if "Semana" in h), 1)
        idx_tr = next((i + 1 for i, h in enumerate(headers) if "Trader" in h), 2)
        idx_mon = next((i + 1 for i, h in enumerate(headers) if "Moneda" in h), 4)
        idx_dd = next((i + 1 for i, h in enumerate(headers) if "Drawdown" in h), 13)
        idx_rend = next((i + 1 for i, h in enumerate(headers) if "Rend. Neto" in h), 14)
        idx_pnl = next((i + 1 for i, h in enumerate(headers) if "PnL Neto" in h), 15)
        idx_est = next((i + 1 for i, h in enumerate(headers) if "Estado" in h), ws.max_column)

        abiertas = []
        for r in range(2, ws.max_row + 1):
            if str(ws.cell(r, idx_sem).value or "").strip() != sem_id:
                continue
            if str(ws.cell(r, idx_est).value or "").strip().upper() != "ABIERTA":
                continue
            rend_v = safe_float(ws.cell(r, idx_rend).value)
            abiertas.append({
                "trader": str(ws.cell(r, idx_tr).value or "").strip(),
                "base": str(ws.cell(r, idx_mon).value or "").strip(),
                "rend_neto_pct": rend_v,
                "pnl_neto_usd": safe_float(ws.cell(r, idx_pnl).value),
                "max_drawdown_pct": safe_float(ws.cell(r, idx_dd).value),
                "tp1_alcanzado": rend_v >= 7.8,
                "stop_pct": -4.2,
                "dias_objetivo": 1,
                "estado": "ABIERTA",
            })
        return abiertas
    except Exception:
        return []


def _enriquecer_posicion_con_vivo(pos: dict, precios_vivo: dict) -> dict:
    p = dict(pos)
    b = normalizar_base(p.get("base") or p.get("symbol"))
    p_ent = safe_float(p.get("precio_entrada") or p.get("entrada"), 0.0)
    p_act = safe_float(p.get("precio_actual") or p.get("actual"), 0.0)
    if b and b in precios_vivo and precios_vivo[b] > 0:
        p_act = precios_vivo[b]
        p["precio_actual"] = p_act

    cap = safe_float(p.get("capital_usd") or p.get("asignacion_usd"), CAPITAL_BASE_USD / len(TRADERS_OPERATIVOS))
    if p_ent > 0 and p_act > 0:
        rend_calc = round(((p_act - p_ent) / p_ent) * 100.0, 2)
        if "rend_neto_pct" not in p or p.get("rend_neto_pct") is None:
            p["rend_neto_pct"] = rend_calc
        if "pnl_neto_usd" not in p or p.get("pnl_neto_usd") is None:
            p["pnl_neto_usd"] = round(cap * (rend_calc / 100.0), 2)
    return p


def generar_texto_resumen() -> str:
    dt = ahora_art()
    sem_id = id_semana_actual(dt)

    plan = cargar_json(PLAN_2_TRADERS_FILE)
    mem = cargar_json(HISTORIAL_APRENDIZAJE_FILE)
    precios_vivo = obtener_precios_spot_vivo()

    abiertas_raw = [p for p in (plan.get("posiciones") or []) if p.get("estado") == "ABIERTA"]
    if not abiertas_raw:
        abiertas_raw = _cargar_respaldo_excel(sem_id)
    abiertas = [_enriquecer_posicion_con_vivo(p, precios_vivo) for p in abiertas_raw]

    cierres_plan = list(plan.get("cierres") or [])
    cierres_hist_sem = [
        c for c in (mem.get("cierres_historicos") or [])
        if str(c.get("semana") or "") == sem_id
    ]
    cierres_sem = cierres_plan if cierres_plan else cierres_hist_sem

    def _pnl_cierre(item: dict) -> float:
        if "pnl_neto_usd" in item and item.get("pnl_neto_usd") is not None:
            return safe_float(item.get("pnl_neto_usd"))
        return safe_float(item.get("pnl_cierre_usd"))

    pnl_cerrado = round(sum(_pnl_cierre(c) for c in cierres_sem), 2)
    pnl_flotante = round(sum(safe_float(p.get("pnl_neto_usd")) for p in abiertas), 2)
    ganancia_actual_usd = round(pnl_cerrado + pnl_flotante, 2)
    faltante_usd = round(max(0.0, META_SEMANAL_USD - ganancia_actual_usd), 2)

    if GUARDAR_DIARIO_JSON:
        try:
            with open(REPORTE_DIARIO_EVOLUCION_FILE, "w", encoding="utf-8") as f:
                json.dump(
                    {
                        "fecha": dt.strftime("%Y-%m-%d"),
                        "actualizado_art": dt.strftime("%Y-%m-%d %H:%M ART"),
                        "semana": sem_id,
                        "meta_semanal_usd": META_SEMANAL_USD,
                        "ganancia_actual_usd": ganancia_actual_usd,
                        "faltante_usd": faltante_usd,
                        "pnl_cerrado_usd": pnl_cerrado,
                        "pnl_flotante_usd": pnl_flotante,
                    },
                    f,
                    ensure_ascii=False,
                    indent=2,
                )
        except Exception as e:
            print("⚠️ Error guardando resumen diario:", e)

    lineas_traders = []
    traders_en_perdida = []

    for idx, tr in enumerate(TRADERS_OPERATIVOS):
        nombre_rojo = f"TRADER_ROJO_{idx + 1}"
        pos = next((p for p in abiertas if str(p.get("trader") or "").upper() == tr), None)
        if not pos and idx < len(abiertas):
            pos = abiertas[idx]

        if not pos:
            lineas_traders.append(f"{nombre_rojo}: — | Entrada: — | +0.00 USD")
            continue

        tk = str(pos.get("base") or pos.get("symbol") or "—").strip()
        p_ent = safe_float(pos.get("precio_entrada") or pos.get("entrada"), 0.0)
        res_usd = round(safe_float(pos.get("pnl_neto_usd")), 2)
        entrada_txt = formatear_precio(p_ent) if p_ent > 0 else "—"
        res_txt = f"{res_usd:+.2f} USD" if res_usd != 0 else "+0.00 USD"

        lineas_traders.append(
            f"{nombre_rojo}: {html.escape(tk)} | Entrada: {html.escape(entrada_txt)} | {res_txt}"
        )
        if res_usd < 0:
            traders_en_perdida.append(f"{nombre_rojo} ({html.escape(tk)}: {res_usd:.2f} USD)")

    if traders_en_perdida:
        alerta_perdidas = "⚠️ En pérdida: " + ", ".join(traders_en_perdida)
    else:
        alerta_perdidas = "✅ Sin traders en pérdida"

    return (
        f"Meta: {META_SEMANAL_USD:.2f} USD | Ganancia actual: {ganancia_actual_usd:+.2f} USD | Falta: {faltante_usd:.2f} USD\n"
        + "\n".join(lineas_traders)
        + f"\n{alerta_perdidas}"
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
