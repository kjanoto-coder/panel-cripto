#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
bot_auditoria_historica.py (auditoria_pre_explosion_global.py sincronizado)
Módulo de Auditoría Histórica y Backtesting de Pre-Explosión conectado al engranaje:
- Lee 'datos_pre_explosion_ia.json' (y respalda con 'historial_ganadoras.json').
- Filtra pares Spot USDT válidos (sin stablecoins, fiat ni apalancados).
- Evalúa contra precios en vivo de Binance Spot (lastPrice, highPrice, priceChangePercent).
- Unifica criterios: Ganadora >= +8.0%, Super-Ganadora >= +15.0%,
  Invalidada <= -7.0% o caída 24h <= -10.0%.
- Exporta 'reporte_auditoria_pre_explosion.json' y acumula 'historial_auditoria_pre_explosion.json'.
- Envía reporte claro en HTML seguro a Telegram con fragmentación automática y fallback de topic.
"""

import os
import json
import html
import logging
import requests
from datetime import datetime, timezone, timedelta

logging.basicConfig(level=logging.INFO, format="%(asctime)s [%(levelname)s] %(message)s")
log = logging.getLogger("auditoria_pre_explosion")

# ==============================================================================
# 1. CONFIGURACIÓN DEL ENGRANAJE Y VARIABLES DE ENTORNO
# ==============================================================================
TZ_ART = timezone(timedelta(hours=-3))

TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
TOPIC_ID_AUDITORIA = (
    os.getenv("TOPIC_ID_AUDITORIA")
    or os.getenv("TOPIC_ID_PRE_EXPLOSION")
    or os.getenv("TELEGRAM_MESSAGE_THREAD_ID")
    or os.getenv("TOPIC_ID_CENTRAL")
    or ""
).strip()

HISTORIAL_FILE = "datos_pre_explosion_ia.json"
FALLBACK_GANADORAS_FILE = "historial_ganadoras.json"
SALIDA_AUDITORIA_JSON = "reporte_auditoria_pre_explosion.json"
HISTORIAL_AUDITORIA_JSON = "historial_auditoria_pre_explosion.json"

UMBRAL_GANADORA_PCT = 8.0
UMBRAL_SUPER_GANADORA_PCT = 15.0
UMBRAL_INVALIDADA_PCT = -7.0

TOKENS_EXCLUIDOS = {
    "USDT", "USDC", "FDUSD", "TUSD", "BUSD", "USDP", "DAI",
    "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "AEUR", "EURI",
    "PAXG", "XAUT", "WBTC", "WBETH"
}
SUFIJOS_APALANCADOS = ("UP", "DOWN", "BULL", "BEAR")


# ==============================================================================
# 2. UTILIDADES DE MERCADO Y FORMATO
# ==============================================================================
def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def normalizar_symbol(raw) -> str:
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


def formatear_precio(precio: float) -> str:
    if precio is None or precio <= 0:
        return "$0.00"
    if precio >= 100:
        return f"${precio:,.2f}"
    if precio >= 1.0:
        return f"${precio:.4f}"
    if precio >= 0.01:
        return f"${precio:.5f}"
    if precio >= 0.0001:
        return f"${precio:.6f}"
    return f"${precio:.8f}"


def obtener_mercado_binance() -> dict:
    """Descarga precio actual, máximo 24h y variación 24h de pares Spot USDT válidos."""
    urls = [
        "https://api.binance.com/api/v3/ticker/24hr",
        "https://data-api.binance.vision/api/v3/ticker/24hr",
    ]
    session = requests.Session()
    session.headers.update({"User-Agent": "Mozilla/5.0", "Accept": "application/json"})

    for url in urls:
        try:
            res = session.get(url, timeout=15)
            if res.status_code == 200 and isinstance(res.json(), list):
                mercado = {}
                for t in res.json():
                    sym = str(t.get("symbol", "")).upper().strip()
                    if not es_spot_valida(sym):
                        continue
                    try:
                        lp = float(t.get("lastPrice", 0))
                        hp = float(t.get("highPrice", lp))
                        pct24 = float(t.get("priceChangePercent", 0))
                        if lp > 0:
                            mercado[sym] = {
                                "last": lp,
                                "high_24h": hp,
                                "pct_24h": pct24,
                            }
                    except (TypeError, ValueError):
                        continue
                if mercado:
                    return mercado
        except Exception as e:
            log.warning(f"Fallo consultando {url}: {e}")
    return {}


def _dividir_mensaje_html(mensaje: str, max_len: int = 3800) -> list[str]:
    mensaje = (mensaje or "").strip()
    if len(mensaje) <= max_len:
        return [mensaje] if mensaje else []
    partes, actual = [], ""
    for linea in mensaje.splitlines():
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


def enviar_telegram_html(mensaje: str) -> None:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID or not mensaje:
        log.warning("Faltan credenciales de Telegram (TELEGRAM_BOT_TOKEN / TELEGRAM_CHAT_ID).")
        return

    url = f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage"
    for parte in _dividir_mensaje_html(mensaje, max_len=3800):
        payload = {
            "chat_id": TELEGRAM_CHAT_ID,
            "text": parte,
            "parse_mode": "HTML",
            "disable_web_page_preview": True,
        }
        if TOPIC_ID_AUDITORIA.isdigit():
            payload["message_thread_id"] = int(TOPIC_ID_AUDITORIA)

        try:
            r = requests.post(url, json=payload, timeout=15).json()
            if not r.get("ok") and "thread not found" in str(r.get("description", "")).lower():
                payload.pop("message_thread_id", None)
                requests.post(url, json=payload, timeout=15)
        except Exception as e:
            log.error(f"Error enviando a Telegram: {e}")
    log.info("Auditoría histórica enviada a Telegram correctamente.")


# ==============================================================================
# 3. CARGA Y NORMALIZACIÓN DE DATOS
# ==============================================================================
def cargar_registros():
    """Lee datos_pre_explosion_ia.json y, si no existe o está vacío, respalda con historial_ganadoras.json."""
    if os.path.exists(HISTORIAL_FILE) and os.path.getsize(HISTORIAL_FILE) > 0:
        try:
            with open(HISTORIAL_FILE, "r", encoding="utf-8") as f:
                contenido = json.load(f)
            if isinstance(contenido, dict):
                regs = contenido.get("top_candidatas") or contenido.get("candidatas") or []
                ts = contenido.get("timestamp") or contenido.get("actualizado_art") or ""
                if regs:
                    return regs, ts, HISTORIAL_FILE
            elif isinstance(contenido, list) and contenido:
                return contenido, "", HISTORIAL_FILE
        except Exception as e:
            log.error(f"Error leyendo {HISTORIAL_FILE}: {e}")

    if os.path.exists(FALLBACK_GANADORAS_FILE) and os.path.getsize(FALLBACK_GANADORAS_FILE) > 0:
        try:
            with open(FALLBACK_GANADORAS_FILE, "r", encoding="utf-8") as f:
                hg = json.load(f)
            reg_v = hg.get("registro_verdes", {}) if isinstance(hg, dict) else {}
            regs = []
            for sym, info in reg_v.items():
                if not es_spot_valida(sym):
                    continue
                fase = "ROJO" if info.get("estado") == "GANADORA" else ("AMARILLO" if info.get("es_oro") else "VERDE")
                regs.append({
                    "ticker": info.get("ticker", normalizar_symbol(sym)[:-4]),
                    "symbol": normalizar_symbol(sym),
                    "price": info.get("precio_verde", 0),
                    "fase": fase,
                    "fecha_origen": info.get("fecha_verde", ""),
                })
            if regs:
                return regs, hg.get("ultima_actualizacion", ""), FALLBACK_GANADORAS_FILE
        except Exception as e:
            log.error(f"Error leyendo respaldo {FALLBACK_GANADORAS_FILE}: {e}")

    return [], "", HISTORIAL_FILE


def guardar_historial_auditoria(resumen_actual: dict, evaluaciones_por_sym: dict):
    """Conserva histórico de corridas y el mejor estado observado por símbolo para el engranaje."""
    hist = {"corridas": [], "por_moneda": {}}
    if os.path.exists(HISTORIAL_AUDITORIA_JSON) and os.path.getsize(HISTORIAL_AUDITORIA_JSON) > 0:
        try:
            with open(HISTORIAL_AUDITORIA_JSON, "r", encoding="utf-8") as f:
                loaded = json.load(f)
                if isinstance(loaded, dict):
                    hist["corridas"] = loaded.get("corridas") if isinstance(loaded.get("corridas"), list) else []
                    hist["por_moneda"] = loaded.get("por_moneda") if isinstance(loaded.get("por_moneda"), dict) else {}
        except Exception as e:
            log.warning(f"No se pudo leer {HISTORIAL_AUDITORIA_JSON}: {e}")

    hist["corridas"].insert(0, {
        "actualizado_art": resumen_actual["actualizado_art"],
        "fuente_datos": resumen_actual["fuente_datos"],
        "total_evaluadas": resumen_actual["total_evaluadas"],
        "por_fase": resumen_actual["por_fase"],
    })
    hist["corridas"] = hist["corridas"][:150]

    for sym, ev in evaluaciones_por_sym.items():
        prev = hist["por_moneda"].get(sym, {})
        mejor_prev = float(prev.get("mejor_rendimiento_pct", -999.0))
        mejor_act = max(mejor_prev, float(ev.get("rendimiento_pico", 0.0)))
        hist["por_moneda"][sym] = {
            "ticker": ev["ticker"],
            "symbol": sym,
            "ultima_fase": ev["fase"],
            "ultimo_rendimiento_pct": ev["rendimiento_actual"],
            "mejor_rendimiento_pct": round(mejor_act, 2),
            "ganadora_8": bool(prev.get("ganadora_8") or ev["ganadora_8"]),
            "super_15": bool(prev.get("super_15") or ev["super_15"]),
            "invalidada": bool(ev["invalidada"]),
            "actualizado_art": resumen_actual["actualizado_art"],
        }

    try:
        with open(HISTORIAL_AUDITORIA_JSON, "w", encoding="utf-8") as f:
            json.dump(hist, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning(f"No se pudo guardar {HISTORIAL_AUDITORIA_JSON}: {e}")


# ==============================================================================
# 4. MOTOR PRINCIPAL DE AUDITORÍA
# ==============================================================================
def main():
    log.info("Iniciando Auditoría Global de Pre-Explosión...")
    dt_now = ahora_art()
    hoy_str = dt_now.strftime("%Y-%m-%d")
    hoy_dt = datetime.strptime(hoy_str, "%Y-%m-%d")

    registros, timestamp_archivo, fuente_usada = cargar_registros()
    if not registros:
        msg_vacio = (
            f"⚠️ <b>Auditoría Global Pre-Explosión</b>\n"
            f"No hay candidatas cargadas en <code>{html.escape(HISTORIAL_FILE)}</code> ni en el respaldo.\n"
            f"Esperando próxima corrida del radar para auditar."
        )
        log.warning("Sin registros para auditar.")
        enviar_telegram_html(msg_vacio)
        return

    mercado = obtener_mercado_binance()
    if not mercado:
        log.error("No se pudieron obtener precios actuales de Binance.")
        return

    fecha_orig_str = hoy_str
    if isinstance(timestamp_archivo, str) and len(timestamp_archivo) >= 10:
        candidato_fecha = timestamp_archivo.split("T")[0].split(" ")[0]
        try:
            datetime.strptime(candidato_fecha, "%Y-%m-%d")
            fecha_orig_str = candidato_fecha
        except ValueError:
            pass

    fecha_orig_dt = datetime.strptime(fecha_orig_str, "%Y-%m-%d")
    dias_transcurridos = max((hoy_dt - fecha_orig_dt).days, 0)

    resultados_por_color = {
        "ROJO": {"total": 0, "ganadoras_8": 0, "super_15": 0, "invalidadas": 0, "items": []},
        "AMARILLO": {"total": 0, "ganadoras_8": 0, "super_15": 0, "invalidadas": 0, "items": []},
        "VERDE": {"total": 0, "ganadoras_8": 0, "super_15": 0, "invalidadas": 0, "items": []},
    }

    sin_cotizacion = 0
    total_evaluadas = 0
    evaluaciones_por_sym = {}

    for item in registros:
        sym = normalizar_symbol(item.get("symbol") or item.get("ticker") or "")
        if not es_spot_valida(sym):
            continue
        ticker = str(item.get("ticker") or sym[:-4]).upper().strip()

        try:
            precio_orig = float(item.get("price") or item.get("precio_verde") or 0.0)
        except (TypeError, ValueError):
            precio_orig = 0.0

        fase_raw = str(item.get("fase") or "VERDE").upper()
        if "ROJO" in fase_raw:
            color = "ROJO"
        elif "AMARILLO" in fase_raw:
            color = "AMARILLO"
        else:
            color = "VERDE"

        mkt = mercado.get(sym)
        if not mkt or precio_orig <= 0:
            sin_cotizacion += 1
            continue

        precio_actual = mkt["last"]
        high_24h = max(mkt["high_24h"], precio_actual)
        pct_24h = mkt["pct_24h"]

        rend_actual = ((precio_actual - precio_orig) / precio_orig) * 100.0
        rend_pico_24h = ((high_24h - precio_orig) / precio_orig) * 100.0
        mejor_rend = max(rend_actual, rend_pico_24h)

        es_ganadora_8 = mejor_rend >= UMBRAL_GANADORA_PCT
        es_super_15 = mejor_rend >= UMBRAL_SUPER_GANADORA_PCT
        es_invalidada = (rend_actual <= UMBRAL_INVALIDADA_PCT) or (pct_24h <= -10.0)

        info_eval = {
            "ticker": ticker,
            "symbol": sym,
            "fase": color,
            "precio_orig": precio_orig,
            "precio_actual": precio_actual,
            "rendimiento_actual": round(rend_actual, 2),
            "rendimiento_pico": round(mejor_rend, 2),
            "pct_24h": round(pct_24h, 2),
            "ganadora_8": es_ganadora_8,
            "super_15": es_super_15,
            "invalidada": es_invalidada,
        }

        bucket = resultados_por_color[color]
        bucket["total"] += 1
        if es_ganadora_8:
            bucket["ganadoras_8"] += 1
        if es_super_15:
            bucket["super_15"] += 1
        if es_invalidada:
            bucket["invalidadas"] += 1
        bucket["items"].append(info_eval)
        evaluaciones_por_sym[sym] = info_eval
        total_evaluadas += 1

    resumen_json = {
        "actualizado_art": dt_now.strftime("%Y-%m-%d %H:%M:%S ART"),
        "fuente_datos": fuente_usada,
        "fecha_origen": fecha_orig_str,
        "dias_transcurridos": dias_transcurridos,
        "total_evaluadas": total_evaluadas,
        "sin_cotizacion": sin_cotizacion,
        "por_fase": {
            k: {
                "total": v["total"],
                "ganadoras_8": v["ganadoras_8"],
                "super_15": v["super_15"],
                "invalidadas": v["invalidadas"],
                "tasa_exito_8_pct": round((v["ganadoras_8"] / v["total"] * 100.0), 1) if v["total"] else 0.0,
                "top_items": sorted(v["items"], key=lambda x: x["rendimiento_actual"], reverse=True)[:5],
            }
            for k, v in resultados_por_color.items()
        },
    }
    try:
        with open(SALIDA_AUDITORIA_JSON, "w", encoding="utf-8") as f:
            json.dump(resumen_json, f, ensure_ascii=False, indent=2)
    except Exception as e:
        log.warning(f"No se pudo guardar {SALIDA_AUDITORIA_JSON}: {e}")

    guardar_historial_auditoria(resumen_json, evaluaciones_por_sym)

    lineas = [
        "📈 <b>AUDITORÍA DE PRE-EXPLOSIÓN (BACKTESTING)</b>",
        f"📂 Fuente: <code>{html.escape(fuente_usada)}</code>",
        f"📅 Origen: <code>{fecha_orig_str}</code> (<code>{dias_transcurridos}d</code>) | Corte: <code>{hoy_str}</code>",
        f"🔎 Evaluadas: <b>{total_evaluadas}</b> (Sin precio: {sin_cotizacion})\n",
    ]

    etiquetas_color = {
        "ROJO": "🔴 <b>Fase Roja (Explosión Inminente)</b>",
        "AMARILLO": "🟡 <b>Fase Amarilla (Compresión)</b>",
        "VERDE": "🟢 <b>Fase Verde (Acumulación Silenciosa)</b>",
    }

    for color in ("ROJO", "AMARILLO", "VERDE"):
        datos_col = resultados_por_color[color]
        total = datos_col["total"]
        if total == 0:
            continue

        g8 = datos_col["ganadoras_8"]
        s15 = datos_col["super_15"]
        inv = datos_col["invalidadas"]
        tasa_8 = (g8 / total) * 100.0

        lineas.append(etiquetas_color[color])
        lineas.append(
            f"📊 Total: <code>{total}</code> | Ganadoras (&ge;8%): <b>{g8}</b> (<code>{tasa_8:.1f}%</code>) | "
            f"&ge;15%: <code>{s15}</code> | Inv.: <code>{inv}</code>"
        )

        ordenados = sorted(datos_col["items"], key=lambda x: x["rendimiento_actual"], reverse=True)
        mejores = ordenados[:3]
        if mejores:
            lineas.append("🏆 <i>Top Rendimiento Actual:</i>")
            for g in mejores:
                icono = "🚀" if g["rendimiento_actual"] >= UMBRAL_GANADORA_PCT else ("🟢" if g["rendimiento_actual"] > 0 else "📉")
                tk_esc = html.escape(g["ticker"])
                u_bin = f"https://www.binance.com/es/trade/{tk_esc}_USDT"
                lineas.append(
                    f"  • <a href=\"{u_bin}\"><b>{tk_esc}</b></a>: "
                    f"<code>{formatear_precio(g['precio_orig'])}</code> ➔ <code>{formatear_precio(g['precio_actual'])}</code> | "
                    f"<b>{g['rendimiento_actual']:+.1f}%</b> {icono}"
                )

        peor = ordenados[-1] if ordenados else None
        if peor and peor["rendimiento_actual"] < 0:
            lineas.append(
                f"⚠️ <i>Peor retroceso:</i> <b>{html.escape(peor['ticker'])}</b> "
                f"(<b>{peor['rendimiento_actual']:+.1f}%</b> | 24h: {peor['pct_24h']:+.1f}%)"
            )
        lineas.append("")

    enviar_telegram_html("\n".join(lineas))


if __name__ == "__main__":
    main()
