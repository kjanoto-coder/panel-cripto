#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
BOT AUDITOR / RESUMEN GENERAL HORARIO (PASADO ↔ FUTURO) • V1.0-TOP10
Cruza el Top 10 real de Principales Ganadoras 24h de Binance contra:
- estado_matriz_central.json
- pase_trader_ia.json
- estado_trader_ia_autonomo.json (Trader Carril Rápido V7.5)

Salida:
- resumen_auditoria_diaria.json (incluye cola reingreso_pre_explosion para el próximo ciclo)
- reporte_auditoria_horaria.txt (HTML listo para Telegram)
"""

import os
import re
import sys
import json
import glob
import time
import uuid
import math
import html
import subprocess
from datetime import datetime, timezone, timedelta

try:
    import requests
except ImportError:
    subprocess.check_call([sys.executable, "-m", "pip", "install", "-q", "requests"])
    import requests

TZ_ART = timezone(timedelta(hours=-3))
VERSION_AUDITOR = "V1.0-TOP10-HORARIO"
TOP_N = int(float(os.getenv("AUDITOR_TOP_N") or 10))
MIN_VOL_USDT_24H = float(os.getenv("AUDITOR_MIN_VOL_USDT") or 1_000_000.0)

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "BUSD",
    "USD1", "AEUR", "EURI", "USDE", "RLUSD", "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD",
    "PAXG", "XAUT", "GUSD", "SUSD", "FRAX_OLD",
}

EXCL_SYNTHETIC_B = {
    "WBTC", "WBETH", "BETH", "WETH", "USTC", "SOXLB", "SOXSB", "SQQQB", "TQQQB", "AXTIB", "BABAB",
    "BMNRB", "BNCB", "BOTB", "BRKBB", "CBRSB", "COHRB", "COINB", "CRCLB", "CRDOB", "CRWDB", "CRWVB",
    "CYPHB", "DELLB", "DJTB", "DRAMB", "FLNCB", "FRHCB", "FWDIB", "GLWB", "HOODB", "HPEB", "IBMB",
    "INTCB", "INTWB", "IRENB", "KORUB", "LITEB", "LLYB", "MINIMAXB", "MRNAB", "MRVLB", "MSTRB", "MUB",
    "MUUB", "MVLLB", "NBISB", "NVDAB", "POPMARTB", "SKDDB", "SKHYB", "SNDKB", "SNXXB", "AVGOB", "BEB",
    "QQQB", "TSLAB", "TSMB", "EWYB", "ANTB", "AAPLB", "AMZNB", "GOOGLB", "METAB", "MSFTB",
    "USDEB", "AAOIB", "ASTSB",
}

BINANCE_BASE_URLS = [
    "https://data-api.binance.vision",
    "https://api-gcp.binance.com",
    "https://api1.binance.com",
    "https://api2.binance.com",
    "https://api.binance.com",
]

ARCHIVO_MATRIZ = (os.getenv("ARCHIVO_MATRIZ_CENTRAL") or "estado_matriz_central.json").strip()
ARCHIVO_PASE = (os.getenv("ARCHIVO_PASE_JEFE") or "pase_trader_ia.json").strip()
ARCHIVO_TRADER = (os.getenv("ARCHIVO_ESTADO_TRADER") or "estado_trader_ia_autonomo.json").strip()
ARCHIVO_SALIDA_JSON = (os.getenv("ARCHIVO_AUDITORIA_JSON") or "resumen_auditoria_diaria.json").strip()
ARCHIVO_SALIDA_TXT = (os.getenv("ARCHIVO_AUDITORIA_TXT") or "reporte_auditoria_horaria.txt").strip()

TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or "").strip()
TELEGRAM_TOPIC_ID = int(float(os.getenv("TELEGRAM_AUDITORIA_TOPIC_ID") or os.getenv("TELEGRAM_TOPIC_ID") or 0))


def ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def a_float(val, default: float = 0.0) -> float:
    if val is None or isinstance(val, bool):
        return float(default)
    if isinstance(val, (int, float)):
        f = float(val)
        return f if math.isfinite(f) else float(default)
    s = str(val).replace("%", "").replace("+", "").replace("$", "").replace(",", ".").strip()
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return float(default)
    try:
        f = float(m.group(0))
        return f if math.isfinite(f) else float(default)
    except Exception:
        return float(default)


def fmt_precio(p: float) -> str:
    v = a_float(p, 0.0)
    if v <= 0:
        return "$0.00"
    if v >= 100:
        return f"${v:,.2f}"
    if v >= 1:
        return f"${v:,.4f}"
    if v >= 0.01:
        return f"${v:.5f}"
    return f"${v:.8f}".rstrip("0").rstrip(".")


def normalizar_ticker(raw) -> str:
    if not raw:
        return ""
    s = str(raw).strip().upper().replace("/USDT", "").replace("-USDT", "")
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    if not s or s in EXCL_BASE or s in EXCL_SYNTHETIC_B or s.isdigit() or not re.match(r"^[A-Z0-9]+$", s):
        return ""
    return s


def buscar_archivo(nombre: str) -> str:
    if not nombre:
        return ""
    if os.path.isfile(nombre):
        return os.path.abspath(nombre)
    for pat in (f"*/{nombre}", f"**/{nombre}"):
        hits = [p for p in glob.glob(pat, recursive=True) if os.path.isfile(p)]
        if hits:
            hits.sort(key=lambda p: -os.path.getmtime(p))
            return os.path.abspath(hits[0])
    return ""


def cargar_json_seguro(nombre: str) -> dict:
    ruta = buscar_archivo(nombre)
    if not ruta:
        return {}
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def escribir_atomico(ruta: str, contenido: str) -> None:
    tmp = f"{ruta}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp"
    carpeta = os.path.dirname(os.path.abspath(ruta))
    if carpeta and not os.path.exists(carpeta):
        os.makedirs(carpeta, exist_ok=True)
    try:
        with open(tmp, "w", encoding="utf-8") as f:
            f.write(contenido)
            f.flush()
            os.fsync(f.fileno())
        os.replace(tmp, ruta)
    finally:
        if os.path.exists(tmp):
            try:
                os.remove(tmp)
            except Exception:
                pass


def _request_json(session: requests.Session, bases: list, path: str, params: dict = None, timeout: float = 8.0):
    for base in bases:
        try:
            r = session.get(f"{base}{path}", params=params, timeout=timeout)
            if r.status_code == 200:
                return r.json(), base
        except Exception:
            continue
    return None, ""


def obtener_top10_ganadoras_binance(session: requests.Session) -> tuple:
    raw, base_ok = _request_json(session, BINANCE_BASE_URLS, "/api/v3/ticker/24hr", timeout=12.0)
    if not isinstance(raw, list):
        return [], {}, ""

    mapa_precios = {}
    candidatas = []
    for item in raw:
        if not isinstance(item, dict):
            continue
        sym = str(item.get("symbol") or "").upper()
        if not sym.endswith("USDT"):
            continue
        tk = normalizar_ticker(sym)
        if not tk or tk == "BTC":
            continue
        precio = a_float(item.get("lastPrice"), 0.0)
        chg_24h = a_float(item.get("priceChangePercent"), 0.0)
        vol_usdt = a_float(item.get("quoteVolume"), 0.0)
        high_24h = a_float(item.get("highPrice"), precio)
        low_24h = a_float(item.get("lowPrice"), precio)
        if precio <= 0:
            continue

        row = {
            "ticker": tk,
            "symbol": sym,
            "precio": precio,
            "cambio_24h_pct": round(chg_24h, 2),
            "vol_usdt_24h": round(vol_usdt, 2),
            "high_24h": high_24h,
            "low_24h": low_24h,
        }
        mapa_precios[tk] = row
        if vol_usdt >= MIN_VOL_USDT_24H and chg_24h > 0:
            candidatas.append(row)

    candidatas.sort(key=lambda x: -x["cambio_24h_pct"])
    top10 = candidatas[:TOP_N]
    for i, c in enumerate(top10, 1):
        c["rank_binance"] = i
    return top10, mapa_precios, base_ok


def investigar_moneda_escapada(session: requests.Session, base_pref: str, row: dict) -> dict:
    """Analiza velas 1h de una ganadora no detectada para entender por qué se escapó."""
    bases = ([base_pref] if base_pref else []) + [b for b in BINANCE_BASE_URLS if b != base_pref]
    klines, _ = _request_json(
        session, bases, "/api/v3/klines",
        params={"symbol": row["symbol"], "interval": "1h", "limit": 24},
        timeout=6.0,
    )
    motivo = "SIN_DATOS_1H"
    reingreso = False
    retroceso_desde_pico = 0.0

    if isinstance(klines, list) and len(klines) >= 12:
        closes = [a_float(k[4]) for k in klines]
        highs = [a_float(k[2]) for k in klines]
        vols = [a_float(k[5]) for k in klines]
        pico = max(highs) if highs else row["precio"]
        retroceso_desde_pico = round(((pico - row["precio"]) / pico) * 100.0, 2) if pico > 0 else 0.0

        vol_prev = sum(vols[:-6]) / max(1, len(vols[:-6]))
        vol_rec = sum(vols[-6:]) / max(1, len(vols[-6:]))
        ratio_vol = round(vol_rec / vol_prev, 2) if vol_prev > 0 else 1.0

        cuerpo_3h = ((closes[-1] - closes[-4]) / closes[-4]) * 100.0 if closes[-4] > 0 else 0.0
        if cuerpo_3h >= 10.0 and ratio_vol >= 2.5:
            motivo = f"PUMP_SUBITO_3H ({cuerpo_3h:+.1f}% | Vol {ratio_vol:.1f}x)"
        elif ratio_vol < 1.3:
            motivo = f"SUBIDA_LENTA_SIN_VOL ({ratio_vol:.1f}x)"
        else:
            motivo = f"FILTRO_COMPRESION_O_TIMING (Vol {ratio_vol:.1f}x)"

        # Si mantiene estructura y no está ni desplomada ni sobre-extendida en el techo extremo
        if 2.0 <= retroceso_desde_pico <= 12.0 and row["cambio_24h_pct"] >= 6.0:
            reingreso = True

    return {
        "ticker": row["ticker"],
        "rank_binance": row["rank_binance"],
        "cambio_24h_pct": row["cambio_24h_pct"],
        "precio": row["precio"],
        "retroceso_desde_pico_pct": retroceso_desde_pico,
        "motivo_escape": motivo,
        "apto_reingreso_pre_explosion": reingreso,
    }


def recolectar_tickers_en_sistema(matriz: dict, pase: dict, trader: dict) -> dict:
    """Devuelve {ticker: info_de_presencia} combinando Matriz, Jefe/Pase y Trader."""
    mapa = {}

    def _marcar(tk_raw, campo: str, extra: str = ""):
        tk = normalizar_ticker(tk_raw)
        if not tk:
            return
        d = mapa.setdefault(tk, {
            "en_matriz": False, "en_pase_jefe": False, "en_relevos": False,
            "en_salto_vr": False, "operada_trader": False, "pnl_usd": 0.0,
            "max_subida_trader_pct": 0.0, "trader_id": "", "estado_trader": "", "notas": [],
        })
        d[campo] = True
        if extra and extra not in d["notas"]:
            d["notas"].append(extra)

    # 1. Matriz Central
    for key in ("monedas", "rojas", "verdes", "comprimidas_pre_gatillo", "top_10_priorizadas", "ordenes_ejecutables"):
        arr = matriz.get(key)
        if isinstance(arr, list):
            for it in arr:
                if isinstance(it, dict):
                    _marcar(it.get("ticker") or it.get("moneda") or it.get("symbol"), "en_matriz", f"matriz:{key}")

    # 2. Pase del Jefe
    for key in (
        "ordenes_ejecutables", "listas_trader_activas", "relevos_urgentes_explotar",
        "relevos", "carril_verde_a_roja_pregatillo", "top_10_priorizadas", "ordenes_rojas",
        "comprimidas_pre_gatillo", "saltos_verde_a_rojo", "saltos_directos_verde_rojo",
    ):
        arr = pase.get(key)
        if isinstance(arr, list):
            for it in arr:
                if isinstance(it, dict):
                    tk = it.get("ticker") or it.get("coin") or it.get("moneda") or it.get("symbol")
                    _marcar(tk, "en_pase_jefe", f"pase:{key}")
                    fase_str = str(it.get("fase") or it.get("carril") or key).upper()
                    if "VERDE" in fase_str and "ROJ" in fase_str:
                        _marcar(tk, "en_salto_vr", "SALTO_VERDE_ROJO")

    # 3. Trader Carril Rápido
    for it in ((trader.get("vineta_3_mesa_limpia_jefe") or {}).get("rojas") or []):
        if isinstance(it, dict):
            _marcar(it.get("ticker"), "en_pase_jefe", "colchon_rojas")
            if "SALTO" in str(it.get("fase_origen") or "").upper() or it.get("salto_verde_rojo"):
                _marcar(it.get("ticker"), "en_salto_vr", "SALTO_VERDE_ROJO")

    traders_vivos = ((trader.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or [])
    for t in traders_vivos:
        if not isinstance(t, dict):
            continue
        tid = str(t.get("trader") or "")
        est = str(t.get("estado") or "")
        tk = normalizar_ticker(t.get("ticker"))
        if tk and est.startswith(("OPERANDO", "DISPARO_", "RELEVO_INMEDIATO")):
            _marcar(tk, "operada_trader", f"ACTIVA:{tid}")
            mapa[tk]["trader_id"] = tid
            mapa[tk]["estado_trader"] = est
            mapa[tk]["pnl_usd"] = round(mapa[tk]["pnl_usd"] + a_float(t.get("pnl_vivo_usd"), 0.0), 2)
            mapa[tk]["max_subida_trader_pct"] = max(mapa[tk]["max_subida_trader_pct"], a_float(t.get("max_subida_pct"), 0.0))
        elif tk:
            _marcar(tk, "en_relevos", f"APUNTANDO:{tid}")
            mapa[tk]["estado_trader"] = est

        for r_tk in (t.get("cola_cupo") or []):
            _marcar(r_tk, "en_relevos", f"RELEVO:{tid}")

    # Historial de cierres del carril rápido
    for c in ((trader.get("vineta_5_ejecucion_pre_gatillo_y_ganancias") or {}).get("historial_cierres") or []):
        if not isinstance(c, dict):
            continue
        if not str(c.get("trader") or "").startswith("TRADER_ROJO_"):
            continue
        tk = normalizar_ticker(c.get("ticker"))
        if not tk:
            continue
        _marcar(tk, "operada_trader", f"CERRADA:{c.get('trader')}")
        mapa[tk]["pnl_usd"] = round(mapa[tk]["pnl_usd"] + a_float(c.get("pnl_usd"), 0.0), 2)
        mapa[tk]["max_subida_trader_pct"] = max(mapa[tk]["max_subida_trader_pct"], a_float(c.get("max_subida_pct"), 0.0))

    return mapa


def construir_html_telegram(rep: dict) -> str:
    ts = html.escape(rep["actualizado_art"])
    met = rep["metricas"]
    pasado = rep["pasado_top10"]
    futuro = rep["futuro_pregatillo"]
    inv = rep["reingreso_pre_explosion"]

    lines = [
        f"🧭 <b>RESUMEN GENERAL HORARIO (PASADO ↔ FUTURO)</b> • <code>{ts}</code>",
        "",
        "<blockquote>"
        f"📡 <b>COBERTURA TOP {TOP_N}:</b> <b>{met['detectadas_top10']}/{len(pasado)}</b> ({met['cobertura_pct']:.0f}%)\n"
        f"🎯 <b>OPERADAS DEL TOP {TOP_N}:</b> <b>{met['operadas_top10']}</b> | ⚡ <b>Saltos V→R:</b> <b>{met['saltos_vr_top10']}</b>\n"
        f"🔍 <b>NO DETECTADAS (INVESTIGACIÓN):</b> <b>{met['no_detectadas_top10']}</b> | 🔄 <b>Reingreso Pre-Explosión:</b> <b>{len(inv)}</b>\n"
        f"🚀 <b>LISTAS EN RADAR / PRE-GATILLO:</b> <b>{len(futuro)}</b> (Operadas: <b>{met['futuro_operadas']}</b>)"
        "</blockquote>",
        "",
        f"📊 <b>PASADO • TOP {TOP_N} GANADORAS 24H BINANCE:</b>",
    ]

    for row in pasado:
        etq = row["clasificacion"]
        ico = {
            "PROCESO_COMPLETO": "✅",
            "SALTO_VERDE_ROJO": "⚡",
            "DETECTADA_SIN_ENTRADA": "🟡",
            "NO_DETECTADA_INVESTIGACION": "🔍",
        }.get(etq, "•")
        extra = ""
        if row["operada_trader"]:
            extra = f" | Trader: <b>{row['pnl_usd']:+.2f}$</b> (Pico +{row['max_subida_trader_pct']:.1f}%)"
        elif row.get("motivo_escape"):
            extra = f" | <i>{html.escape(row['motivo_escape'])}</i>"
        lines.append(
            f"{ico} <b>#{row['rank_binance']} {row['ticker']}</b> <code>{fmt_precio(row['precio'])}</code> "
            f"(<b>{row['cambio_24h_pct']:+.2f}%</b>){extra}"
        )

    lines.append("")
    lines.append("🔮 <b>FUTURO • ROJAS / PRE-GATILLO EN MIRA:</b>")
    for f in futuro[:8]:
        mark = "✅ EN OPERACIÓN" if f["operada_trader"] else "⏳ EN ESPERA"
        lines.append(
            f"• <b>{f['ticker']}</b> ({f['cambio_24h_pct']:+.2f}% 24h) → <i>{mark}</i>"
        )
    if not futuro:
        lines.append("• Sin monedas en cola pre-gatillo.")

    if inv:
        lines.append("")
        lines.append("🔄 <b>REINGRESO A PRE-EXPLOSIÓN (ESCAPADAS CON ESTRUCTURA):</b>")
        for r in inv[:5]:
            lines.append(
                f"• <b>{r['ticker']}</b> (+{r['cambio_24h_pct']:.2f}%, ret -{r['retroceso_desde_pico_pct']:.1f}%) — <i>{html.escape(r['motivo_escape'])}</i>"
            )

    return "\n".join(lines)


def enviar_telegram(session: requests.Session, texto_html: str) -> bool:
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return False
    payload = {
        "chat_id": TELEGRAM_CHAT_ID,
        "text": texto_html[:4000],
        "parse_mode": "HTML",
        "disable_web_page_preview": True,
    }
    if TELEGRAM_TOPIC_ID > 0:
        payload["message_thread_id"] = TELEGRAM_TOPIC_ID
    try:
        r = session.post(f"https://api.telegram.org/bot{TELEGRAM_BOT_TOKEN}/sendMessage", json=payload, timeout=15)
        return r.status_code == 200
    except Exception:
        return False


def main():
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    session = requests.Session()
    session.headers.update({"User-Agent": f"AuditorPasadoFuturo/{VERSION_AUDITOR}"})

    try:
        matriz = cargar_json_seguro(ARCHIVO_MATRIZ)
        pase = cargar_json_seguro(ARCHIVO_PASE)
        trader = cargar_json_seguro(ARCHIVO_TRADER)
        sistema = recolectar_tickers_en_sistema(matriz, pase, trader)

        top10, mapa_precios, base_ok = obtener_top10_ganadoras_binance(session)
        pasado = []
        reingreso = []
        detectadas = operadas = saltos = no_det = 0

        for row in top10:
            tk = row["ticker"]
            info = sistema.get(tk)
            if not info:
                no_det += 1
                inv = investigar_moneda_escapada(session, base_ok, row)
                if inv["apto_reingreso_pre_explosion"]:
                    reingreso.append(inv)
                pasado.append({
                    **row,
                    "clasificacion": "NO_DETECTADA_INVESTIGACION",
                    "operada_trader": False,
                    "pnl_usd": 0.0,
                    "max_subida_trader_pct": 0.0,
                    "motivo_escape": inv["motivo_escape"],
                    "apto_reingreso": inv["apto_reingreso_pre_explosion"],
                })
            else:
                detectadas += 1
                if info["operada_trader"]:
                    operadas += 1
                    clasif = "PROCESO_COMPLETO"
                elif info["en_salto_vr"]:
                    saltos += 1
                    clasif = "SALTO_VERDE_ROJO"
                else:
                    clasif = "DETECTADA_SIN_ENTRADA"
                pasado.append({
                    **row,
                    "clasificacion": clasif,
                    "operada_trader": info["operada_trader"],
                    "pnl_usd": info["pnl_usd"],
                    "max_subida_trader_pct": info["max_subida_trader_pct"],
                    "notas": info["notas"],
                })

        # Bloque FUTURO: monedas en pase/relevos del carril rápido
        futuro = []
        for tk, info in sistema.items():
            if not (info["en_pase_jefe"] or info["en_relevos"]):
                continue
            m = mapa_precios.get(tk) or {}
            futuro.append({
                "ticker": tk,
                "cambio_24h_pct": a_float(m.get("cambio_24h_pct"), 0.0),
                "precio": a_float(m.get("precio"), 0.0),
                "operada_trader": info["operada_trader"],
                "en_salto_vr": info["en_salto_vr"],
                "pnl_usd": info["pnl_usd"],
                "notas": info["notas"],
            })
        futuro.sort(key=lambda x: (-int(x["operada_trader"]), -x["cambio_24h_pct"]))

        cobertura_pct = round((detectadas / max(1, len(top10))) * 100.0, 1)
        reporte = {
            "version": VERSION_AUDITOR,
            "actualizado_art": ts_art,
            "metricas": {
                "top_n": TOP_N,
                "detectadas_top10": detectadas,
                "operadas_top10": operadas,
                "saltos_vr_top10": saltos,
                "no_detectadas_top10": no_det,
                "cobertura_pct": cobertura_pct,
                "futuro_operadas": sum(1 for f in futuro if f["operada_trader"]),
            },
            "pasado_top10": pasado,
            "futuro_pregatillo": futuro,
            "reingreso_pre_explosion": reingreso,
        }

        escribir_atomico(ARCHIVO_SALIDA_JSON, json.dumps(reporte, ensure_ascii=False, indent=2))
        msg_html = construir_html_telegram(reporte)
        escribir_atomico(ARCHIVO_SALIDA_TXT, msg_html + "\n")
        tg_ok = enviar_telegram(session, msg_html)
        print(f"[{ts_art}] Auditor OK | Cobertura Top{TOP_N}: {detectadas}/{len(top10)} ({cobertura_pct}%) | TG={'OK' if tg_ok else 'NO_ENVIADO'}", flush=True)
    finally:
        session.close()


if __name__ == "__main__":
    main()
