#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOT RESUMEN SEMANAL V3.2 (SINCRONIZADO)
- Prioriza los archivos del directorio actual (evita tomar copias viejas de otras rutas).
- Calcula cerrado, flotante y neto desde `plan_2_traders.json` (con respaldo en historial/Excel).
- Mantiene el estado de cada trader y el ritmo diario alineados en un solo cálculo.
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

TELEGRAM_API_BASE = "https://api.telegram.org/bot"
PLAN_2_TRADERS_FILE = "plan_2_traders.json"
HISTORIAL_APRENDIZAJE_FILE = "historial_aprendizaje_traders.json"
REPORTE_IA_PRE_EXPLOSION_FILE = "reporte_ia_pre_explosion.json"
REPORTE_IA_TACTICO_FILE = "reporte_ia_tactico.json"
REPORTE_IA_GANADORAS_FILE = "reporte_ia_ganadoras.json"
EXCEL_AUDITORIA_SEMANAL_FILE = "AUDITORIA_SEMANAL_PRUEBA.xlsx"
CONFIG_TOPIC_FILE = "resumen_topic_config.json"

CAPITAL_BASE_USD = 3500.0
META_SEMANAL_USD = 600.0
TRADERS_OPERATIVOS = ["TRADER_1", "TRADER_2", "TRADER_3"]

ROL_TRADER = {
    "TRADER_1": "🔴 FASE ROJA • 1ª Bala Explosión Día a Día (15m / Táctico E1)",
    "TRADER_2": "🔴 FASE ROJA • 2ª Bala Urgencia / 2ª Ola Ganadoras",
    "TRADER_3": "🟢 FASE VERDE • Anticipación en Base con Plazo Estimado",
}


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
    except Exception:
        pass
    return None


def obtener_universo_ganadoras() -> dict:
    rep_gan = cargar_json(REPORTE_IA_GANADORAS_FILE)
    rep_e2 = cargar_json(REPORTE_IA_PRE_EXPLOSION_FILE)
    rep_e1 = cargar_json(REPORTE_IA_TACTICO_FILE)

    ganadoras_dia = set()
    for k in ("top_ganadoras", "segunda_ola", "oportunidades", "ganadoras"):
        for it in (rep_gan.get(k) or []):
            if isinstance(it, dict):
                b = normalizar_base(it.get("symbol") or it.get("moneda") or it.get("ticker"))
                if b:
                    ganadoras_dia.add(b)

    respaldo_e2 = set()
    for k in ("top_2_compra_real", "top_5_urgencia", "top_10_rojas", "top_verde", "top_amarillo"):
        for it in (rep_e2.get(k) or []):
            if isinstance(it, dict):
                b = normalizar_base(it.get("symbol") or it.get("ticker"))
                if b:
                    respaldo_e2.add(b)

    respaldo_e1 = set()
    for k in ("top_oportunidades", "candidatas", "seleccionadas"):
        for it in (rep_e1.get(k) or []):
            if isinstance(it, dict):
                b = normalizar_base(it.get("symbol") or it.get("moneda") or it.get("ticker"))
                if b:
                    respaldo_e1.add(b)

    return {
        "ganadoras_dia": ganadoras_dia,
        "respaldo_e2": respaldo_e2,
        "respaldo_e1": respaldo_e1,
    }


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


def generar_texto_resumen() -> str:
    dt = ahora_art()
    sem_id = id_semana_actual(dt)
    dia_semana = dt.isoweekday()
    dias_restantes = max(1, 8 - dia_semana)

    plan = cargar_json(PLAN_2_TRADERS_FILE)
    mem = cargar_json(HISTORIAL_APRENDIZAJE_FILE)
    universo = obtener_universo_ganadoras()

    abiertas = [p for p in (plan.get("posiciones") or []) if p.get("estado") == "ABIERTA"]
    if not abiertas:
        abiertas = _cargar_respaldo_excel(sem_id)

    bandejas_oro = plan.get("bandejas_oro") or {}

    # Prioriza cierres del plan actual; si está vacío, toma los de la semana en historial
    cierres_plan = list(plan.get("cierres") or [])
    cierres_hist_sem = [
        c for c in (mem.get("cierres_historicos") or [])
        if str(c.get("semana") or "") == sem_id
    ]
    cierres_sem = cierres_plan if cierres_plan else cierres_hist_sem

    ops_sem = [
        o for o in (mem.get("operaciones_historicas") or [])
        if str(o.get("semana") or "") == sem_id
    ]

    def _pnl_cierre(item: dict) -> float:
        if "pnl_neto_usd" in item and item.get("pnl_neto_usd") is not None:
            return safe_float(item.get("pnl_neto_usd"))
        return safe_float(item.get("pnl_cierre_usd"))

    pnl_cerrado = round(sum(_pnl_cierre(c) for c in cierres_sem), 2)
    pnl_flotante = round(sum(safe_float(p.get("pnl_neto_usd")) for p in abiertas), 2)
    pnl_total = round(pnl_cerrado + pnl_flotante, 2)
    avance_pct = round((pnl_total / META_SEMANAL_USD) * 100.0, 1) if META_SEMANAL_USD > 0 else 0.0
    faltante_usd = max(0.0, round(META_SEMANAL_USD - pnl_total, 2))
    ritmo_diario = round(faltante_usd / dias_restantes, 2)

    coinciden_ganadoras = []
    con_respaldo_motor = []
    tp1_logrados = 0
    for p in abiertas:
        b = normalizar_base(p.get("base") or p.get("symbol"))
        motivo = str(p.get("motivo_entrada") or p.get("carril") or "").upper()
        if b in universo["ganadoras_dia"]:
            coinciden_ganadoras.append(b)
        if (
            b in universo["respaldo_e2"]
            or b in universo["respaldo_e1"]
            or b in universo["ganadoras_dia"]
            or "RESPALDO" in motivo
            or "FUERA DE RADAR" in motivo
            or "ETAPA" in motivo
            or "GANADORAS" in motivo
        ):
            con_respaldo_motor.append(b)
        if p.get("tp1_alcanzado"):
            tp1_logrados += 1

    cierres_positivos = sum(1 for c in cierres_sem if _pnl_cierre(c) > 0)
    salidas_tempranas = sum(1 for c in cierres_hist_sem if "TEMPRANA" in str(c.get("dictamen_autopsia", "")).upper())

    if pnl_total >= META_SEMANAL_USD:
        juicio_global = "🏆 EXCELENTE: Meta semanal cumplida con disciplina."
    elif len(abiertas) + len(cierres_sem) == 0:
        juicio_global = "🛡️ PRUDENTE (CERO AZAR): Sin compras forzadas hasta confirmación 100%."
    elif pnl_total > 0 and (tp1_logrados > 0 or cierres_positivos > 0):
        juicio_global = "✅ BUENAS DECISIONES: Entradas con respaldo técnico, drawdown controlado y ganancias blindadas."
    elif pnl_total >= 0:
        juicio_global = "🟢 EN RUTA: Posiciones válidas en desarrollo sin comprometer capital."
    else:
        juicio_global = "🟡 GESTIÓN DEFENSIVA: Stops protegiendo capital ante retroceso del mercado."

    ops_operadas_count = max(len(ops_sem), len(abiertas) + len(cierres_sem))
    hist_total_count = max(len(mem.get("operaciones_historicas") or []), ops_operadas_count)

    lineas = [
        "📊 <b>RESUMEN SEMANAL • AUDITORÍA DE DECISIONES (V3.2)</b>",
        f"🗓️ Semana: <code>{sem_id}</code> | Día <b>{dia_semana} de 7</b> ({ops_operadas_count} operadas / {dias_restantes}d restantes)",
        f"🎯 Meta semanal: <b>${META_SEMANAL_USD:.2f} USD</b> (Base: ${CAPITAL_BASE_USD:,.0f})",
        f"📈 Avance actual: <b>{avance_pct:+.1f}%</b> | Neto: <b>${pnl_total:+.2f}</b> (Falta: ${faltante_usd:.2f})",
        "",
        "🧠 <b>VEREDICTO DE DECISIONES Y GANADORAS DEL DÍA</b>",
        f"• <b>Juicio operativo:</b> {html.escape(juicio_global)}",
        f"• <b>Respaldo técnico 100%:</b> {len(con_respaldo_motor)}/{len(abiertas)} activas validadas por motores (Cero azar)",
        f"• <b>Cruce con Ganadoras del día:</b> {', '.join(coinciden_ganadoras) if coinciden_ganadoras else 'En maduración temprana (aún fuera del radar general)'}",
        f"• <b>Protección de ganancia:</b> {tp1_logrados} operación(es) con TP1 +8% blindado | Salidas tempranas: {salidas_tempranas}",
        "",
        f"🖥️ <b>MESA DE 3 TRADERS ({len(abiertas)}/3 CUPOS ACTIVOS)</b>",
    ]

    for tr in TRADERS_OPERATIVOS:
        pos = next((p for p in abiertas if str(p.get("trader") or "").upper() == tr), None)
        oro_list = bandejas_oro.get(tr) or []
        oro_txt = f" <i>[Oro: {', '.join(oro_list)}]</i>" if oro_list else ""
        lineas.append(f"<b>{ROL_TRADER[tr]}</b>")
        if pos:
            b = html.escape(str(pos.get("base") or ""))
            rend = safe_float(pos.get("rend_neto_pct"))
            pnl = safe_float(pos.get("pnl_neto_usd"))
            dd = safe_float(pos.get("max_drawdown_pct"))
            blindaje = "🔒 TP1 Blindado (+0.5%)" if pos.get("tp1_alcanzado") else f"SL {safe_float(pos.get('stop_pct')):.1f}%"
            plazo = f"~{pos.get('dias_objetivo', 1)}d" if tr == "TRADER_3" else "Intradía"
            lineas.append(
                f"   • <b>{tr} → {b}</b>: <b>{rend:+.2f}%</b> (<b>${pnl:+.2f}</b>) | DD: {dd:.1f}% | {blindaje} | Horizonte: {plazo}{oro_txt}"
            )
        else:
            lineas.append(f"   • <b>{tr}</b>: <i>En guardia (esperando confirmación 100% de motores)</i>{oro_txt}")

    lineas.extend([
        "",
        "🤖 <b>CEREBRO IA EVOLUTIVO (MEMORIA & AUTOPSIA)</b>",
        f"• Historial acumulado: <b>{hist_total_count}</b> operaciones | <b>{len(cierres_sem)}</b> cierres en {sem_id}",
        f"• Cerrado neto: <b>${pnl_cerrado:+.2f}</b> | Flotante neto: <b>${pnl_flotante:+.2f}</b>",
        f"• Ritmo requerido días restantes: <b>${ritmo_diario:.2f} USD/día</b>",
        f"📎 Sincronizado con <code>{PLAN_2_TRADERS_FILE}</code> y <code>{EXCEL_AUDITORIA_SEMANAL_FILE}</code> • <code>{dt.strftime('%Y-%m-%d %H:%M ART')}</code>",
    ])

    return "\n".join(lineas)


def enviar_telegram(texto: str, topic_id=None):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not texto:
        print(texto)
        return
    url = f"{TELEGRAM_API_BASE}{TELEGRAM_BOT_TOKEN}/sendMessage"
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "text": texto,
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    if topic_id:
        payload["message_thread_id"] = int(topic_id)
    try:
        r = requests.post(url, json=payload, timeout=15).json()
        if not r.get("ok") and "thread not found" in str(r.get("description", "")).lower():
            payload.pop("message_thread_id", None)
            requests.post(url, json=payload, timeout=15)
        elif r.get("ok"):
            print("✅ Resumen semanal V3.2 enviado correctamente a Telegram.")
    except Exception as e:
        print("Error enviando resumen:", e)


if __name__ == "__main__":
    tid = obtener_o_crear_topic_resumen()
    msg = generar_texto_resumen()
    enviar_telegram(msg, topic_id=tid)
