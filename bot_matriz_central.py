#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
bot_matriz_central.py — CEREBRO CENTRAL DEL ECOSISTEMA (TIEMPO REAL + ALINEACIÓN CARTERA/E3)
- Consolida Etapa 1 (Cazador Táctico), Etapa 2 (Pre-Explosión + Auditoría Histórica),
  Etapa 3 (Monedas Ganadoras) y Etapa 4 (Gestor 2 Traders: TRADER_VERDE y TRADER_ROJO).
- Sincroniza posiciones activas tanto desde plan_2_traders.json como desde 1_CARTERA_3_TRADERS
  en AUDITORIA_SEMANAL_PRUEBA.xlsx cuando el JSON está vacío o desfasado.
- Completa Subida Día Ganadora (%) en Etapa 3 con Subida desde Verde (%) o cálculo desde
  Precio Ganadora / Precio Verde cuando viene en 0.
- Fusiona respaldos JSON y exporta 'cerebro_matriz_central.json' y 'MATRIZ_CENTRAL_ECOSISTEMA.xlsx'.
"""

import os
import json
import html
import hashlib
import re
import requests
from datetime import datetime, timezone, timedelta
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment

TZ_ART = timezone(timedelta(hours=-3))
TELEGRAM_BOT_TOKEN = (os.getenv("TELEGRAM_BOT_TOKEN") or os.getenv("TELEGRAM_TOKEN") or "").strip()
TELEGRAM_CHAT_ID = (os.getenv("TELEGRAM_CHAT_ID") or os.getenv("CHAT_ID") or "").strip()
TOPIC_ID_MATRIZ_ENV = (os.getenv("TOPIC_ID_MATRIZ") or os.getenv("TOPIC_ID_CENTRAL") or "").strip()

TELEGRAM_API_BASE = "https://" + "api.telegram.org/bot"
BINANCE_API_BASES = [
    "https://" + "api.binance.com",
    "https://" + "data-api.binance.vision"
]

EXCEL_MATRIZ_CENTRAL_FILE = "MATRIZ_CENTRAL_ECOSISTEMA.xlsx"
CEREBRO_FEED_JSON = "cerebro_matriz_central.json"
MATRIZ_CONFIG_FILE = "matriz_topic_config.json"

PLAN_2_TRADERS_FILE = "plan_2_traders.json"
HISTORIAL_APRENDIZAJE_FILE = "historial_aprendizaje_traders.json"
REPORTE_AUDITORIA_PRE_FILE = "reporte_auditoria_pre_explosion.json"
HISTORIAL_AUDITORIA_PRE_FILE = "historial_auditoria_pre_explosion.json"

TOTAL_TRADERS_OPERATIVOS = 2
TOKENS_EXCLUIDOS = {
    "USDC", "FDUSD", "TUSD", "BUSD", "USDP", "DAI",
    "EUR", "GBP", "AUD", "BRL", "ARS", "TRY", "AEUR", "EURI",
    "PAXG", "XAUT", "WBTC", "WBETH"
}
SUFIJOS_APALANCADOS = ("UP", "DOWN", "BULL", "BEAR")
MESES_ES = [
    "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
    "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"
]


def ahora_art():
    return datetime.now(TZ_ART)


def cargar_json_seguro(ruta):
    if not os.path.exists(ruta):
        return {}
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def guardar_json_seguro(ruta, data):
    try:
        with open(ruta, "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=2)
    except Exception as e:
        print(f"⚠️ Error guardando {ruta}: {e}")


def normalizar_symbol(raw):
    if raw is None:
        return ""
    s = str(raw).strip().upper().replace("/USDT", "").replace("-USDT", "").replace("USDT", "")
    if not s or len(s) < 2 or len(s) > 14 or not s.isalnum():
        return ""
    if s in {"MONEDA", "NOMBRE", "SYMBOL", "BASE", "TOTAL", "PROMEDIO", "HORA", "ESTADO", "SEMANA"}:
        return ""
    return f"{s}USDT"


def es_spot_valida(sym: str) -> bool:
    s = normalizar_symbol(sym)
    if not s.endswith("USDT"):
        return False
    base = s[:-4]
    if not base or base in TOKENS_EXCLUIDOS or base.endswith(SUFIJOS_APALANCADOS):
        return False
    return True


def obtener_precios_vivos_binance():
    mapa = {}
    for base_url in BINANCE_API_BASES:
        try:
            r = requests.get(f"{base_url}/api/v3/ticker/24hr", timeout=12)
            if r.status_code == 200:
                for t in r.json():
                    sym = str(t.get("symbol", "")).upper().strip()
                    if not es_spot_valida(sym):
                        continue
                    try:
                        mapa[sym] = {
                            "precio": float(t.get("lastPrice", 0.0)),
                            "cambio_24h": float(t.get("priceChangePercent", 0.0)),
                            "vol_24h": float(t.get("quoteVolume", 0.0))
                        }
                    except Exception:
                        continue
                if mapa:
                    return mapa
        except Exception:
            continue
    return mapa


def a_float(val, default=None):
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


def es_fecha_valida(val):
    if val is None:
        return False
    if isinstance(val, datetime):
        return True
    s = str(val).strip()
    return bool(re.match(r"^(20\d{2}-\d{2}-\d{2}|\d{2}/\d{2}/20\d{2}|\d{2}-\d{2}-20\d{2})", s))


def limpiar_fecha(val):
    if val is None:
        return ""
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        try:
            ts = float(val)
            if ts > 1e11:
                ts /= 1000.0
            if ts > 1e8:
                return datetime.fromtimestamp(ts, TZ_ART).strftime("%Y-%m-%d %H:%M")
        except Exception:
            return ""
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d %H:%M")
    s = str(val).strip()
    if es_fecha_valida(s):
        return s[:16]
    m_iso = re.search(r"(20\d{2}-\d{2}-\d{2})(?:[T\s](\d{2}:\d{2}))?", s)
    if m_iso:
        return f"{m_iso.group(1)} {m_iso.group(2)}".strip()
    return ""


def _buscar_campo(dic, claves, default=None):
    if not isinstance(dic, dict):
        return default
    for c in claves:
        if c in dic and dic[c] is not None and str(dic[c]).strip() != "":
            return dic[c]
    for sub_k in ("metricas", "datos", "info", "detalle", "ia", "analisis"):
        sub = dic.get(sub_k)
        if isinstance(sub, dict):
            for c in claves:
                if c in sub and sub[c] is not None and str(sub[c]).strip() != "":
                    return sub[c]
    return default


def parsear_fecha_dt(fecha_str):
    if not fecha_str:
        return None
    s = str(fecha_str).strip()
    m = re.search(r"(20\d{2}-\d{2}-\d{2})(?:\s+(\d{2}:\d{2}))?", s)
    if m:
        f_part = m.group(1)
        h_part = m.group(2) or "00:00"
        try:
            return datetime.strptime(f"{f_part} {h_part}", "%Y-%m-%d %H:%M").replace(tzinfo=TZ_ART)
        except Exception:
            pass
    return None


def es_hoy_y_24h(fecha_str, ahora_dt):
    s = str(fecha_str or "").strip()
    hoy_iso = ahora_dt.strftime("%Y-%m-%d")
    ayer_iso = (ahora_dt - timedelta(days=1)).strftime("%Y-%m-%d")
    es_h = hoy_iso in s
    dt = parsear_fecha_dt(s)
    if dt:
        diff_h = (ahora_dt - dt).total_seconds() / 3600.0
        es_24 = es_h or (0 <= diff_h <= 30)
    else:
        es_24 = es_h or (ayer_iso in s)
    return es_h, es_24


def leer_hoja_tabular(ruta_xlsx, nombre_hoja):
    if not os.path.exists(ruta_xlsx):
        return [], []
    try:
        wb = openpyxl.load_workbook(ruta_xlsx, data_only=True)
    except Exception:
        return [], []
    if nombre_hoja not in wb.sheetnames:
        return [], []
    ws = wb[nombre_hoja]
    filas = [list(r) for r in ws.iter_rows(values_only=True) if any(c is not None and str(c).strip() != "" for c in r)]
    if not filas:
        return [], []

    idx_hdr = 0
    for i in range(min(3, len(filas))):
        fila_up = [str(c or "").upper() for c in filas[i]]
        if any(k in " ".join(fila_up) for k in ("MONEDA", "SYMBOL", "SEMANA", "PARÁMETRO", "PARAMETRO", "SEGMENTO", "BLOQUE", "RANKING", "FECHA AUDITORÍA")):
            idx_hdr = i
            break

    headers = [str(h or f"Col_{j+1}").strip() for j, h in enumerate(filas[idx_hdr])]
    rows = filas[idx_hdr + 1:]
    return headers, rows


def desdoblar_calendario_mensual(ruta_xlsx, hojas_candidatas, tipo="E2"):
    if not os.path.exists(ruta_xlsx):
        return []
    try:
        wb = openpyxl.load_workbook(ruta_xlsx, data_only=True)
    except Exception:
        return []
    hoja_elegida = next((h for h in hojas_candidatas if h in wb.sheetnames), None)
    if not hoja_elegida:
        return []
    ws = wb[hoja_elegida]
    matriz = list(ws.iter_rows(values_only=True))
    registros = []

    for r_idx, row in enumerate(matriz):
        for c_idx, cell in enumerate(row):
            txt = str(cell or "").strip().upper()
            if any(m in txt for m in MESES_ES):
                dia_titulo = str(cell).strip()
                sub_r = r_idx + 1
                if sub_r >= len(matriz):
                    continue
                for k in range(sub_r + 1, len(matriz)):
                    fila_k = matriz[k]
                    if c_idx + 4 >= len(fila_k):
                        continue
                    val_0 = str(fila_k[c_idx] or "").upper()
                    if any(m in val_0 for m in MESES_ES):
                        break

                    if tipo == "E2":
                        hora = str(fila_k[c_idx] or "").strip()
                        sym = normalizar_symbol(fila_k[c_idx + 1])
                        if not sym or not es_spot_valida(sym):
                            continue
                        sem = str(fila_k[c_idx + 2] or "").strip()
                        ia_pct = a_float(fila_k[c_idx + 3], 0.0)
                        p_ent = a_float(fila_k[c_idx + 4], 0.0)
                        est = str(fila_k[c_idx + 5] or "").strip() if c_idx + 5 < len(fila_k) else ""
                        registros.append({
                            "dia": dia_titulo,
                            "hora": hora,
                            "symbol": sym,
                            "moneda": sym[:-4],
                            "semaforo": sem,
                            "ia_pct": ia_pct,
                            "precio_entrada": p_ent,
                            "estado": est
                        })
                    else:
                        sym = normalizar_symbol(fila_k[c_idx + 1])
                        if not sym or not es_spot_valida(sym):
                            continue
                        p_base = a_float(fila_k[c_idx + 2], 0.0)
                        p_act = a_float(fila_k[c_idx + 3], 0.0)
                        pct_sub = a_float(fila_k[c_idx + 4], 0.0)
                        if pct_sub is not None and abs(pct_sub) < 1.0 and p_base and p_act and abs(((p_act - p_base) / p_base) * 100 - pct_sub * 100) < 1.0:
                            pct_sub = round(pct_sub * 100.0, 2)
                        registros.append({
                            "dia": dia_titulo,
                            "symbol": sym,
                            "moneda": sym[:-4],
                            "precio_base": p_base,
                            "precio_actual": p_act,
                            "subida_pct": pct_sub or 0.0
                        })
    return registros


def _respaldo_e1_desde_json(mapa_mkt):
    perlas = cargar_json_seguro("historial_perlas.json")
    ia_tactico = cargar_json_seguro("reporte_ia_tactico.json")
    salida = []
    fuentes = []
    for clave_p in ("posta", "historial", "activas", "perlas", "items"):
        if isinstance(perlas.get(clave_p), dict):
            fuentes.append(perlas[clave_p])
        elif isinstance(perlas.get(clave_p), list):
            fuentes.append({
                str(i): it for i, it in enumerate(perlas[clave_p]) if isinstance(it, dict)
            })
    if isinstance(ia_tactico, dict):
        for clave_t in ("items", "candidatas", "senales", "señales", "por_moneda"):
            if isinstance(ia_tactico.get(clave_t), dict):
                fuentes.append(ia_tactico[clave_t])
            elif isinstance(ia_tactico.get(clave_t), list):
                fuentes.append({
                    str(i): it for i, it in enumerate(ia_tactico[clave_t]) if isinstance(it, dict)
                })
        fuentes.append(ia_tactico)

    for bloque in fuentes:
        for k, v in bloque.items():
            if not isinstance(v, dict):
                continue
            sym = normalizar_symbol(_buscar_campo(v, ("symbol", "par", "moneda", "ticker"), k))
            if not sym or not es_spot_valida(sym):
                continue
            fecha = limpiar_fecha(_buscar_campo(v, (
                "fecha", "fecha_deteccion", "fecha_detección", "fecha_entrada",
                "fecha_inicio", "timestamp", "actualizado", "actualizado_art", "creado"
            )))
            p_ini = a_float(_buscar_campo(v, (
                "precio_entrada", "precio_ref", "precio_inicial", "p_entrada",
                "precio_base", "entry_price", "price"
            )), 0.0) or 0.0
            p_vivo = mapa_mkt.get(sym, {}).get("precio", a_float(_buscar_campo(v, (
                "precio_actual", "precio_vivo", "last_price", "precio_mercado"
            ), p_ini), p_ini) or p_ini)
            var_act = a_float(_buscar_campo(v, ("var_actual_pct", "variacion_pct", "rendimiento_pct")), None)
            if var_act is None:
                var_act = round(((p_vivo - p_ini) / p_ini) * 100.0, 2) if p_ini > 0 and p_vivo > 0 else 0.0
            max_sub = a_float(_buscar_campo(v, (
                "max_subida_pct", "subida_max_pct", "max_rebote_pct", "pico_pct", "max_pct"
            )), None)
            if max_sub is None:
                max_sub = max(var_act, 0.0)
            max_dd = a_float(_buscar_campo(v, (
                "max_dd_pct", "drawdown_pct", "max_caida_pct", "dd_pct"
            )), None)
            if max_dd is None:
                max_dd = min(var_act, 0.0)
            blind = a_float(_buscar_campo(v, (
                "blindaje_pct", "blindaje_etapa1", "blindaje", "probabilidad_pct"
            )), 75.0) or 75.0
            if blind <= 1.0:
                blind = round(blind * 100.0, 1)

            dictamen = str(_buscar_campo(v, (
                "dictamen", "dictamen_ia", "diagnostico_ia", "motivo", "resumen", "comentario", "razon"
            ), "") or "").strip()

            salida.append({
                "symbol": sym,
                "moneda": sym[:-4],
                "fecha": fecha,
                "etapa": str(_buscar_campo(v, ("etapa", "etapa_maxima", "semaforo", "fase"), "E1_POSTA") or "E1_POSTA"),
                "blindaje_pct": blind,
                "precio_ini": p_ini,
                "precio_vivo": p_vivo,
                "var_act_pct": round(var_act, 2),
                "max_subida_pct": round(max_sub, 2),
                "max_dd_pct": round(max_dd, 2),
                "estructura_1d": str(_buscar_campo(v, ("estructura_1d", "tendencia_1d", "estructura"), "-") or "-"),
                "fibonacci": str(_buscar_campo(v, ("fibonacci", "fib"), "-") or "-"),
                "rsi_1h": a_float(_buscar_campo(v, ("rsi_1h", "rsi")), 0.0) or 0.0,
                "resultado": str(_buscar_campo(v, ("estado", "resultado", "resultado_auditado"), "ACTIVA") or "ACTIVA"),
                "accion_ia": str(_buscar_campo(v, ("accion", "accion_ia"), "") or ""),
                "stop_sugerido": a_float(_buscar_campo(v, ("stop_sugerido", "stop_pct")), -3.5) or -3.5,
                "dictamen_ia": dictamen
            })
    return salida


def _respaldo_e2_desde_json(mapa_mkt):
    perlas = cargar_json_seguro("historial_perlas.json")
    pre_datos = cargar_json_seguro("datos_pre_explosion_ia.json")
    rep_aud = cargar_json_seguro(REPORTE_AUDITORIA_PRE_FILE)
    hist_aud = cargar_json_seguro(HISTORIAL_AUDITORIA_PRE_FILE)

    items_raw = []
    if isinstance(perlas.get("graduadas_pre_explosion"), dict):
        for k, v in perlas["graduadas_pre_explosion"].items():
            if isinstance(v, dict):
                items_raw.append((k, v))
    if isinstance(pre_datos, dict):
        for lista_k in ("top_candidatas", "candidatas", "senales", "señales", "items"):
            if isinstance(pre_datos.get(lista_k), list):
                for it in pre_datos[lista_k]:
                    if isinstance(it, dict):
                        items_raw.append((_buscar_campo(it, ("symbol", "ticker", "moneda")), it))
            elif isinstance(pre_datos.get(lista_k), dict):
                for k, v in pre_datos[lista_k].items():
                    if isinstance(v, dict):
                        items_raw.append((k, v))
        for k, v in pre_datos.items():
            if isinstance(v, dict):
                items_raw.append((k, v))

    if isinstance(hist_aud.get("por_moneda"), dict):
        for k, v in hist_aud["por_moneda"].items():
            if isinstance(v, dict):
                items_raw.append((k, v))
    elif isinstance(rep_aud.get("por_fase"), dict):
        for f_data in rep_aud["por_fase"].values():
            if isinstance(f_data, dict):
                for it in f_data.get("top_items") or []:
                    if isinstance(it, dict):
                        items_raw.append((_buscar_campo(it, ("symbol", "ticker", "moneda")), it))

    salida = []
    for k, v in items_raw:
        sym = normalizar_symbol(_buscar_campo(v, ("symbol", "ticker", "moneda", "par"), k))
        if not sym or not es_spot_valida(sym):
            continue
        fecha = limpiar_fecha(_buscar_campo(v, (
            "fecha", "fecha_verde", "primera_aparicion", "fecha_aparicion",
            "fecha_entrada", "actualizado_art", "actualizado", "timestamp", "creado"
        )))
        p_ent = a_float(_buscar_campo(v, (
            "precio_entrada", "precio_orig", "precio_verde", "precio_inicial",
            "p_entrada", "precio_base", "price"
        )), 0.0) or 0.0
        p_vivo = mapa_mkt.get(sym, {}).get("precio", a_float(_buscar_campo(v, (
            "precio_actual", "precio_vivo", "last_price", "precio_mercado"
        ), p_ent), p_ent) or p_ent)
        var_r = a_float(_buscar_campo(v, ("rendimiento_actual", "var_real_pct", "variacion_pct")), None)
        if var_r is None:
            var_r = round(((p_vivo - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 and p_vivo > 0 else 0.0
        pico_pct = a_float(_buscar_campo(v, (
            "rendimiento_pico", "mejor_rendimiento_pct", "max_subida_pico_pct", "pico_pct", "max_pct"
        )), None)
        if pico_pct is None:
            pico_pct = max(var_r, 0.0)
        p_pico = max(p_ent, p_vivo, a_float(_buscar_campo(v, ("precio_pico", "max_precio", "pico")), 0.0) or 0.0)
        if p_pico <= 0 and p_ent > 0 and pico_pct > 0:
            p_pico = round(p_ent * (1.0 + pico_pct / 100.0), 8)
        sem = str(_buscar_campo(v, ("semaforo", "fase", "ultima_fase", "semaforo_max"), "VERDE") or "VERDE").upper()
        dictamen = str(_buscar_campo(v, (
            "dictamen", "dictamen_ia", "diagnostico_ia", "motivo", "resumen", "comentario", "razon"
        ), "") or "").strip()

        salida.append({
            "symbol": sym,
            "moneda": sym[:-4],
            "fecha": fecha,
            "semaforo_ini": str(_buscar_campo(v, ("semaforo_ini", "semaforo_inicial"), sem) or sem).upper(),
            "semaforo_max": sem,
            "veces_vista": int(a_float(_buscar_campo(v, ("veces_vista", "veces", "apariciones")), 1) or 1),
            "ia_max_pct": a_float(_buscar_campo(v, ("probabilidad_pct", "blindaje_pct", "ia_max_pct", "score")), 0.0) or 0.0,
            "fibonacci": str(_buscar_campo(v, ("fibonacci", "fib"), "-") or "-"),
            "bids_asks": str(_buscar_campo(v, ("bids_asks", "order_book", "libro"), "-") or "-"),
            "precio_ini": p_ent,
            "precio_pico": p_pico,
            "precio_vivo": p_vivo,
            "subida_pico_pct": round(pico_pct, 2),
            "var_real_pct": round(var_r, 2),
            "estado": "INVALIDADA" if v.get("invalidada") else ("GANADORA_8" if v.get("ganadora_8") else str(_buscar_campo(v, ("estado",), "OBSERVACIÓN") or "OBSERVACIÓN")),
            "fecha_ganadora": limpiar_fecha(_buscar_campo(v, ("fecha_ganadora",))),
            "tiempo_maduracion": str(_buscar_campo(v, ("tiempo_maduracion", "maduracion"), "-") or "-"),
            "accion_ia": str(_buscar_campo(v, ("accion", "accion_ia"), "") or ""),
            "dictamen_ia": dictamen
        })
    return salida


def _fusionar_con_respaldo(lista_xls, lista_json, es_e2=False):
    if not lista_json:
        return lista_xls
    if not lista_xls:
        return lista_json

    by_sym_json = {}
    for it in lista_json:
        by_sym_json.setdefault(it["symbol"], it)

    completados = []
    vistos = set()
    for it in lista_xls:
        res = by_sym_json.get(it["symbol"])
        if res:
            if not it.get("fecha") and res.get("fecha"):
                it["fecha"] = res["fecha"]
            if not it.get("precio_ini") and res.get("precio_ini"):
                it["precio_ini"] = res["precio_ini"]
            if not it.get("dictamen_ia") and res.get("dictamen_ia"):
                it["dictamen_ia"] = res["dictamen_ia"]
            if es_e2:
                if not it.get("subida_pico_pct") and res.get("subida_pico_pct"):
                    it["subida_pico_pct"] = res["subida_pico_pct"]
                if not it.get("var_real_pct") and res.get("var_real_pct"):
                    it["var_real_pct"] = res["var_real_pct"]
            else:
                if not it.get("max_subida_pct") and res.get("max_subida_pct"):
                    it["max_subida_pct"] = res["max_subida_pct"]
                if not it.get("var_act_pct") and res.get("var_act_pct"):
                    it["var_act_pct"] = res["var_act_pct"]
        completados.append(it)
        vistos.add(it["symbol"])

    for sym, res in by_sym_json.items():
        if sym not in vistos:
            completados.append(res)

    return completados


def _extraer_posiciones_desde_excel_traders(h_tr, rows_tr):
    if not h_tr or not rows_tr:
        return []
    idx_map = {str(h).strip().lower(): i for i, h in enumerate(h_tr)}

    def _get(r, keys, default=""):
        for k in keys:
            idx = idx_map.get(k.lower())
            if idx is not None and idx < len(r) and r[idx] is not None:
                return r[idx]
        return default

    abiertas = []
    for r in rows_tr:
        est = str(_get(r, ("estado",), "")).strip().upper()
        if est != "ABIERTA":
            continue
        sym = normalizar_symbol(_get(r, ("moneda", "symbol", "par"), ""))
        if not sym or not es_spot_valida(sym):
            continue
        abiertas.append({
            "symbol": sym,
            "moneda": sym[:-4],
            "trader": str(_get(r, ("trader asignado", "trader"), "TRADER_VERDE")).strip(),
            "fecha_entrada": limpiar_fecha(_get(r, ("fecha entrada",), "")),
            "patron": str(_get(r, ("patrón origen", "patron origen", "patron"), "")).strip(),
            "motivo_entrada": str(_get(r, ("dictamen asistente", "operativa trader dedicado"), "")).strip(),
            "capital_usd": a_float(_get(r, ("capital ($)", "capital"), 0.0), 0.0) or 0.0,
            "precio_entrada": a_float(_get(r, ("precio entrada",), 0.0), 0.0) or 0.0,
            "precio_actual": a_float(_get(r, ("precio actual",), 0.0), 0.0) or 0.0,
            "rend_neto_pct": a_float(_get(r, ("rend. neto (%)", "rend neto (%)"), 0.0), 0.0) or 0.0,
            "pnl_neto_usd": a_float(_get(r, ("pnl neto ($)", "pnl neto"), 0.0), 0.0) or 0.0,
            "estado": "ABIERTA"
        })
    return abiertas


def diagnosticar_evolucion_y_mejoras(mapa_mkt, todos_syms, pos_map, ordenes_cerebro, rows_aut, traders_libres):
    mejoras = []

    top_runners_mkt = []
    for sym, info in mapa_mkt.items():
        if info.get("cambio_24h", 0.0) >= 12.0 and info.get("vol_24h", 0.0) >= 1_500_000:
            top_runners_mkt.append((sym, info["cambio_24h"]))
    top_runners_mkt.sort(key=lambda x: x[1], reverse=True)

    detectadas_en_radar = [s for s, _ in top_runners_mkt if s in todos_syms]
    operadas_en_cartera = [s for s, _ in top_runners_mkt if s in pos_map]
    no_detectadas = [s[:-4] for s, _ in top_runners_mkt if s not in todos_syms][:4]

    if top_runners_mkt:
        cobertura_pct = round(len(detectadas_en_radar) / len(top_runners_mkt) * 100.0, 1)
        mejoras.append(
            f"Radar 24h: detectó {len(detectadas_en_radar)}/{len(top_runners_mkt)} subidas >=+12% ({cobertura_pct}%), "
            f"y {len(operadas_en_cartera)} entraron a cartera."
        )
        if no_detectadas:
            mejoras.append(f"Fuera de radar temprano: {', '.join(no_detectadas)} (revisar filtro de volumen inicial E1/E2).")

    if traders_libres > 0 and ordenes_cerebro:
        mejoras.append(
            f"Cuello de botella: {traders_libres}/{TOTAL_TRADERS_OPERATIVOS} Trader(s) libre(s) con {len(ordenes_cerebro)} orden(es) listas "
            f"({', '.join(o['moneda'] for o in ordenes_cerebro[:3])})."
        )
    elif traders_libres > 0 and not ordenes_cerebro:
        mejoras.append(
            f"Filtro estricto: {traders_libres}/{TOTAL_TRADERS_OPERATIVOS} Trader(s) sin tickets 2/3 IA; evaluar bajar umbral de blindaje E1 a 80%."
        )

    prematuros = sum(1 for r in rows_aut if any("STOP_PREMATURO" in str(c or "") or "TEMPRANA" in str(c or "") for c in r))
    salvadores = sum(1 for r in rows_aut if any("STOP_SALVADOR" in str(c or "") or "CONTENIDO" in str(c or "") for c in r))
    ajuste_stop_global = -3.5
    if prematuros > salvadores and prematuros >= 2:
        ajuste_stop_global = -4.1
        mejoras.append(
            f"Autopsia ({prematuros} salidas tempranas vs {salvadores} cierres contenidos): ampliar stop sugerido a {ajuste_stop_global}%."
        )

    return mejoras, ajuste_stop_global


def construir_matriz_cerebro():
    ahora_dt = ahora_art()
    ahora_str = ahora_dt.strftime("%Y-%m-%d %H:%M ART")
    hoy_iso = ahora_dt.strftime("%Y-%m-%d")
    mes_actual_hoja = f"{MESES_ES[ahora_dt.month - 1]}_{ahora_dt.year}"
    hojas_cal = [mes_actual_hoja, "DICIEMBRE_2026", "NOVIEMBRE_2026"]

    mapa_mkt = obtener_precios_vivos_binance()
    plan_traders = cargar_json_seguro(PLAN_2_TRADERS_FILE) or cargar_json_seguro("plan_semanal.json")
    mem_traders = cargar_json_seguro(HISTORIAL_APRENDIZAJE_FILE)
    rep_aud_pre = cargar_json_seguro(REPORTE_AUDITORIA_PRE_FILE)
    hist_aud_pre = cargar_json_seguro(HISTORIAL_AUDITORIA_PRE_FILE)
    cerebro = cargar_json_seguro("cerebro_evolutivo.json")
    version_cerebro = cerebro.get("version_ciclo", 1) if isinstance(cerebro, dict) else 1

    aud_monedas = {}
    if isinstance(hist_aud_pre.get("por_moneda"), dict):
        for k, v in hist_aud_pre["por_moneda"].items():
            s = normalizar_symbol(k)
            if es_spot_valida(s) and isinstance(v, dict):
                aud_monedas[s] = v
    if isinstance(rep_aud_pre.get("por_fase"), dict):
        for f_data in rep_aud_pre["por_fase"].values():
            if isinstance(f_data, dict):
                for it in f_data.get("top_items") or []:
                    if isinstance(it, dict):
                        s = normalizar_symbol(it.get("symbol") or it.get("ticker") or "")
                        if es_spot_valida(s):
                            aud_monedas.setdefault(s, it)

    # 1. ETAPA 1: CAZADOR TÁCTICO
    _, rows_e1_raw = leer_hoja_tabular("HISTORICO_CAZADOR_TACTICO.xlsx", "HISTORICO_COMPLETO")
    _, rows_e1_ia = leer_hoja_tabular("HISTORICO_CAZADOR_TACTICO.xlsx", "ASISTENTE_IA_TACTICO")
    _, rows_e1_aud = leer_hoja_tabular("HISTORICO_CAZADOR_TACTICO.xlsx", "AUDITORIA_SETUPS")

    ia_e1_map = {}
    for r in rows_e1_ia:
        sym = normalizar_symbol(r[0] if len(r) > 0 else "")
        if sym and es_spot_valida(sym):
            blind = a_float(r[2], 0.0) if len(r) > 2 else 0.0
            if blind <= 1.0:
                blind = round(blind * 100.0, 1)
            stop_s = a_float(r[8], -3.5) if len(r) > 8 else -3.5
            if abs(stop_s) < 1.0:
                stop_s = round(stop_s * 100.0, 2)
            ia_e1_map[sym] = {
                "blindaje": blind,
                "stop_sugerido": stop_s,
                "accion": str(r[9] or "").strip() if len(r) > 9 else "",
                "dictamen": str(r[10] or "").strip() if len(r) > 10 else ""
            }

    lista_e1 = []
    for r in rows_e1_raw:
        sym = normalizar_symbol(r[1] if len(r) > 1 else "")
        if not sym or not es_spot_valida(sym):
            continue
        fecha = limpiar_fecha(r[0])
        etapa_max = str(r[2] or "").strip()
        blindaje = a_float(r[3], 0.0)
        if blindaje <= 1.0:
            blindaje = round(blindaje * 100.0, 1)
        p_ini = a_float(r[4], 0.0)
        p_act_xls = a_float(r[5], 0.0)
        p_vivo = mapa_mkt.get(sym, {}).get("precio", p_act_xls)

        var_act = a_float(r[6], 0.0)
        max_sub = a_float(r[7], 0.0)
        max_dd = a_float(r[8], 0.0)
        if abs(max_sub) < 1.5 and p_ini > 0:
            max_sub = round(max_sub * 100.0, 2)
        if abs(var_act) < 1.5 and p_ini > 0:
            var_act = round(var_act * 100.0, 2)
        if abs(max_dd) < 1.5 and p_ini > 0:
            max_dd = round(max_dd * 100.0, 2)

        est_1d = str(r[11] or "").strip() if len(r) > 11 else ""
        fib = str(r[12] or "").strip() if len(r) > 12 else ""
        rsi_1h = a_float(r[13], 0.0) if len(r) > 13 else 0.0
        res_aud = str(r[14] or "").strip() if len(r) > 14 else ""
        ia_info = ia_e1_map.get(sym, {})

        lista_e1.append({
            "symbol": sym,
            "moneda": sym[:-4],
            "fecha": fecha,
            "etapa": etapa_max,
            "blindaje_pct": blindaje,
            "precio_ini": p_ini,
            "precio_vivo": p_vivo,
            "var_act_pct": round(var_act, 2),
            "max_subida_pct": round(max_sub, 2),
            "max_dd_pct": round(max_dd, 2),
            "estructura_1d": est_1d,
            "fibonacci": fib,
            "rsi_1h": rsi_1h,
            "resultado": res_aud,
            "accion_ia": ia_info.get("accion", ""),
            "stop_sugerido": ia_info.get("stop_sugerido", -3.5),
            "dictamen_ia": ia_info.get("dictamen", "")
        })

    lista_e1 = _fusionar_con_respaldo(lista_e1, _respaldo_e1_desde_json(mapa_mkt), es_e2=False)
    map_e1_best = {}
    for reg in lista_e1:
        sym = reg["symbol"]
        if sym not in map_e1_best or reg["fecha"] >= map_e1_best[sym]["fecha"]:
            map_e1_best[sym] = reg
    lista_e1.sort(key=lambda x: (x["fecha"], x["max_subida_pct"]), reverse=True)

    # 2. ETAPA 2: PRE-EXPLOSIÓN + AUDITORÍA HISTÓRICA
    _, rows_e2_cruce = leer_hoja_tabular("AUDITORIA_PRE_EXPLOSION.xlsx", "CRUCE_TIEMPOS_GANADORA")
    _, rows_e2_ia = leer_hoja_tabular("AUDITORIA_PRE_EXPLOSION.xlsx", "ASISTENTE_IA_PRE_EXPLOSION")
    _, rows_e2_pat = leer_hoja_tabular("AUDITORIA_PRE_EXPLOSION.xlsx", "ANALISIS_PATRONES")
    cal_e2 = desdoblar_calendario_mensual("AUDITORIA_PRE_EXPLOSION.xlsx", hojas_cal, tipo="E2")

    ia_e2_map = {}
    for r in rows_e2_ia:
        sym = normalizar_symbol(r[0] if len(r) > 0 else "")
        if sym and es_spot_valida(sym):
            blind = a_float(r[3], 0.0) if len(r) > 3 else 0.0
            if blind <= 1.0:
                blind = round(blind * 100.0, 1)
            ia_e2_map[sym] = {
                "cert": str(r[2] or "").strip() if len(r) > 2 else "",
                "blindaje": blind,
                "accion": str(r[9] or "").strip() if len(r) > 9 else "",
                "dictamen": str(r[10] or "").strip() if len(r) > 10 else ""
            }

    lista_e2 = []
    map_e2_best = {}
    for r in rows_e2_cruce:
        sym = normalizar_symbol(r[0] if len(r) > 0 else "")
        if not sym or not es_spot_valida(sym):
            continue
        fecha_ap = limpiar_fecha(r[1])
        sem_ini = str(r[2] or "").strip()
        sem_max = str(r[3] or "").strip()
        veces = int(a_float(r[5], 1))
        ia_max = a_float(r[6], 0.0)
        fib = str(r[7] or "").strip()
        ba = str(r[8] or "").strip()
        p_ent = a_float(r[9], 0.0)
        p_pico = a_float(r[10], 0.0)
        sub_pico = a_float(r[11], 0.0)
        estado = str(r[12] or "").strip()
        fecha_gan = limpiar_fecha(r[13])
        p_vivo = mapa_mkt.get(sym, {}).get("precio", a_float(r[14], 0.0))
        var_real = a_float(r[15], 0.0)
        tiempo_gan = str(r[16] or "").strip()
        ia_info = ia_e2_map.get(sym, {})

        reg = {
            "symbol": sym,
            "moneda": sym[:-4],
            "fecha": fecha_ap,
            "semaforo_ini": sem_ini,
            "semaforo_max": sem_max,
            "veces_vista": veces,
            "ia_max_pct": ia_max,
            "fibonacci": fib,
            "bids_asks": ba,
            "precio_ini": p_ent,
            "precio_pico": p_pico,
            "precio_vivo": p_vivo,
            "subida_pico_pct": round(sub_pico, 2),
            "var_real_pct": round(var_real, 2),
            "estado": estado,
            "fecha_ganadora": fecha_gan,
            "tiempo_maduracion": tiempo_gan,
            "accion_ia": ia_info.get("accion", ""),
            "dictamen_ia": ia_info.get("dictamen", "")
        }
        lista_e2.append(reg)
        map_e2_best[sym] = reg

    for c_it in cal_e2:
        sym = c_it["symbol"]
        if sym not in map_e2_best:
            p_vivo = mapa_mkt.get(sym, {}).get("precio", c_it["precio_entrada"])
            p_ent = c_it["precio_entrada"] or p_vivo
            var_r = ((p_vivo - p_ent) / p_ent * 100.0) if p_ent > 0 else 0.0
            ia_info = ia_e2_map.get(sym, {})
            reg = {
                "symbol": sym,
                "moneda": sym[:-4],
                "fecha": c_it["dia"],
                "semaforo_ini": c_it["semaforo"],
                "semaforo_max": c_it["semaforo"],
                "veces_vista": 1,
                "ia_max_pct": c_it["ia_pct"],
                "fibonacci": "-",
                "bids_asks": "-",
                "precio_ini": p_ent,
                "precio_pico": max(p_ent, p_vivo),
                "precio_vivo": p_vivo,
                "subida_pico_pct": round(max(var_r, 0.0), 2),
                "var_real_pct": round(var_r, 2),
                "estado": c_it["estado"],
                "fecha_ganadora": "",
                "tiempo_maduracion": "-",
                "accion_ia": ia_info.get("accion", ""),
                "dictamen_ia": ia_info.get("dictamen", "")
            }
            lista_e2.append(reg)
            map_e2_best[sym] = reg

    lista_e2 = _fusionar_con_respaldo(lista_e2, _respaldo_e2_desde_json(mapa_mkt), es_e2=True)
    map_e2_best = {}
    for reg in lista_e2:
        map_e2_best.setdefault(reg["symbol"], reg)
    lista_e2.sort(key=lambda x: (x["fecha"], x["subida_pico_pct"]), reverse=True)

    # 3. ETAPA 3: MONEDAS GANADORAS
    _, rows_e3_det = leer_hoja_tabular("AUDITORIA_VERDE_GANADORAS.xlsx", "DETALLE_OPERACIONES")
    _, rows_e3_ia = leer_hoja_tabular("AUDITORIA_VERDE_GANADORAS.xlsx", "ASISTENTE_IA_GANADORAS")
    _, rows_e3_par = leer_hoja_tabular("AUDITORIA_VERDE_GANADORAS.xlsx", "PARAMETROS_RADAR")
    cal_e3 = desdoblar_calendario_mensual("AUDITORIA_VERDE_GANADORAS.xlsx", hojas_cal, tipo="E3")

    ia_e3_map = {}
    for r in rows_e3_ia:
        sym = normalizar_symbol(r[0] if len(r) > 0 else "")
        if sym and es_spot_valida(sym):
            veces_mes = int(a_float(r[1], 1))
            max_mes = a_float(r[3], 0.0)
            if abs(max_mes) < 1.5:
                max_mes = round(max_mes * 100.0, 2)
            ia_e3_map[sym] = {
                "veces_mes": veces_mes,
                "max_mes_pct": max_mes,
                "estado_tactico": str(r[8] or "").strip() if len(r) > 8 else "",
                "accion": str(r[9] or "").strip() if len(r) > 9 else "",
                "dictamen": str(r[10] or "").strip() if len(r) > 10 else ""
            }

    lista_e3 = []
    map_e3_best = {}
    for r in rows_e3_det:
        sym = normalizar_symbol(r[0] if len(r) > 0 else "")
        if not sym or not es_spot_valida(sym):
            continue
        cat = str(r[1] or "").strip()
        f_verde = limpiar_fecha(r[2])
        p_verde = a_float(r[3], 0.0) or 0.0
        estado = str(r[4] or "").strip()
        f_gan = limpiar_fecha(r[5])
        p_gan = a_float(r[6], 0.0) or 0.0
        sub_desde_verde = a_float(r[7], 0.0) or 0.0
        sub_dia_gan = a_float(r[8], 0.0) or 0.0
        if sub_dia_gan == 0.0 and estado.upper() == "ACIERTO":
            if sub_desde_verde != 0.0:
                sub_dia_gan = sub_desde_verde
            elif p_verde > 0 and p_gan > 0:
                sub_dia_gan = round(((p_gan - p_verde) / p_verde) * 100.0, 2)
        dias_demora = a_float(r[9], 0.0)
        p_vivo = mapa_mkt.get(sym, {}).get("precio", p_gan)
        ia_info = ia_e3_map.get(sym, {})

        reg = {
            "symbol": sym,
            "moneda": sym[:-4],
            "categoria": cat,
            "fecha": f_verde,
            "precio_ini": p_verde,
            "precio_ganadora": p_gan,
            "precio_vivo": p_vivo,
            "estado": estado,
            "fecha_ganadora": f_gan,
            "subida_desde_verde_pct": round(sub_desde_verde, 2),
            "subida_dia_gan_pct": round(sub_dia_gan, 2),
            "dias_demora": dias_demora,
            "veces_mes": ia_info.get("veces_mes", 1),
            "accion_ia": ia_info.get("accion", ""),
            "dictamen_ia": ia_info.get("dictamen", "")
        }
        lista_e3.append(reg)
        map_e3_best[sym] = reg

    for c_it in cal_e3:
        sym = c_it["symbol"]
        if sym not in map_e3_best:
            p_vivo = mapa_mkt.get(sym, {}).get("precio", c_it["precio_actual"])
            ia_info = ia_e3_map.get(sym, {})
            reg = {
                "symbol": sym,
                "moneda": sym[:-4],
                "categoria": "🏆 TOP GANADORA 24H",
                "fecha": c_it["dia"],
                "precio_ini": c_it["precio_base"],
                "precio_ganadora": c_it["precio_actual"],
                "precio_vivo": p_vivo,
                "estado": ia_info.get("estado_tactico") or "GANADORA_HIST",
                "fecha_ganadora": c_it["dia"],
                "subida_desde_verde_pct": c_it["subida_pct"],
                "subida_dia_gan_pct": c_it["subida_pct"],
                "dias_demora": 0,
                "veces_mes": ia_info.get("veces_mes", 1),
                "accion_ia": ia_info.get("accion", ""),
                "dictamen_ia": ia_info.get("dictamen", "")
            }
            lista_e3.append(reg)
            map_e3_best[sym] = reg

    lista_e3.sort(key=lambda x: (x["fecha"], x["subida_dia_gan_pct"]), reverse=True)

    # 4. GESTOR 2 TRADERS, MESA, AUTOPSIA Y CEREBRO
    archivo_sem = "AUDITORIA_SEMANAL_PRUEBA.xlsx"
    h_tr, rows_tr = leer_hoja_tabular(archivo_sem, "1_CARTERA_3_TRADERS")
    h_mesa, rows_mesa = leer_hoja_tabular(archivo_sem, "2_MESA_6_ASISTENTES")
    h_aud24, rows_aud24 = leer_hoja_tabular(archivo_sem, "3_AUDITORIA_IA_24H")
    h_aut, rows_aut = leer_hoja_tabular(archivo_sem, "5_AUTOPSIA_POST_CIERRE")
    h_cer, rows_cer = leer_hoja_tabular(archivo_sem, "6_EVOLUCION_CEREBRO_IA")

    posiciones_json = [p for p in (plan_traders.get("posiciones") or []) if p.get("estado", "ABIERTA") == "ABIERTA"]
    posiciones_xls = _extraer_posiciones_desde_excel_traders(h_tr, rows_tr)
    posiciones = posiciones_json if posiciones_json else posiciones_xls
    cierres = plan_traders.get("cierres") or plan_traders.get("historial_cierres") or []

    pos_map = {}
    for p in posiciones:
        sym_p = normalizar_symbol(p.get("symbol") or p.get("moneda") or "")
        if sym_p and sym_p not in pos_map:
            pos_map[sym_p] = p

    # 5. CONSENSO ACTIVO DE LOS 3 ASISTENTES IA + AUDITORÍA PRE-EXPLOSIÓN -> ORDEN PARA TRADERS
    todos_syms = sorted(
        s for s in (set(map_e1_best.keys()) | set(map_e2_best.keys()) | set(map_e3_best.keys()) | set(pos_map.keys()))
        if es_spot_valida(s)
    )
    filas_matriz = []
    ordenes_activas_cerebro = []

    for sym in todos_syms:
        mkt = mapa_mkt.get(sym, {})
        p_vivo = float(mkt.get("precio", 0.0))
        chg_24h = round(float(mkt.get("cambio_24h", 0.0)), 2)
        vol_24m = round(float(mkt.get("vol_24h", 0.0)) / 1e6, 2)

        d1 = map_e1_best.get(sym)
        d2 = map_e2_best.get(sym)
        d3 = map_e3_best.get(sym)
        aud_m = aud_monedas.get(sym, {})
        conf = sum([1 if d1 else 0, 1 if d2 else 0, 1 if d3 else 0])

        aud_ok = bool(aud_m.get("ganadora_8")) and not bool(aud_m.get("invalidada"))
        aud_inv = bool(aud_m.get("invalidada"))

        voto_ia_1 = bool(d1 and ("APTA" in d1.get("accion_ia", "").upper() or d1.get("blindaje_pct", 0) >= 85))
        voto_ia_2 = bool(d2 and ("COMPRA" in d2.get("accion_ia", "").upper() or d2.get("semaforo_max", "").endswith("ROJO") or aud_ok))
        voto_ia_3 = bool(d3 and ("BONUS" in d3.get("accion_ia", "").upper() or d3.get("veces_mes", 0) >= 3))
        votos_ia_total = sum([voto_ia_1, voto_ia_2, voto_ia_3])

        fechas_validas = [x["fecha"] for x in (d1, d2, d3) if x and es_fecha_valida(x.get("fecha"))]
        primera_fecha = min(fechas_validas) if fechas_validas else (d3["fecha"] if d3 else (d2["fecha"] if d2 else ""))

        aud_tag = " [Aud:+8%]" if aud_ok else (" [Aud:Inv]" if aud_inv else "")
        col_e1 = f"✅ {d1['etapa']} (Máx {d1['max_subida_pct']:+.1f}%)" if d1 else "—"
        col_e2 = f"⚡ {d2['semaforo_max']} (Pico {d2['subida_pico_pct']:+.1f}%){aud_tag}" if d2 else ("📊 Aud Pre-Exp" + aud_tag if aud_m else "—")
        col_e3 = f"🟢 {d3['estado']} (Verde {d3['subida_desde_verde_pct']:+.1f}% | Día +{d3['subida_dia_gan_pct']:.1f}% | {d3['veces_mes']}x)" if d3 else "—"

        stop_sug = d1.get("stop_sugerido", -3.5) if d1 else -3.5

        if sym in pos_map:
            po = pos_map[sym]
            tr_nom = po.get("trader") or po.get("trader_asignado") or "TRADER_VERDE"
            rend_p = float(po.get("rend_neto_pct") or po.get("pnl_pct") or 0.0)
            mesa_txt = "APROBADA (CARTERA)"
            estado_tr = f"🟢 {tr_nom} ({rend_p:+.2f}%)"
            orden_cerebro = f"CUSTODIAR_EN_{tr_nom}"
        elif votos_ia_total >= 2 and not aud_inv and chg_24h < 25.0:
            mesa_txt = f"CONSENSO IA {votos_ia_total}/3"
            estado_tr = "🚀 LISTA PARA TRADER LIBRE"
            orden_cerebro = f"EJECUTAR_TRADER (Stop {stop_sug}%)"
            ordenes_activas_cerebro.append({
                "symbol": sym,
                "moneda": sym[:-4],
                "votos_ia": votos_ia_total,
                "confluencia_etapas": conf,
                "precio_vivo": p_vivo,
                "chg_24h": chg_24h,
                "vol_24m": vol_24m,
                "stop_sugerido_pct": stop_sug,
                "orden": orden_cerebro
            })
        else:
            mesa_txt = f"IA {votos_ia_total}/3"
            estado_tr = "INVALIDADA AUD" if aud_inv else "OBSERVACIÓN"
            orden_cerebro = "DESCARTAR_AUDITORIA" if aud_inv else "ESPERAR_CONFIRMACION"

        notas = []
        if sym in pos_map:
            po = pos_map[sym]
            notas.append(f"[CARTERA] {po.get('motivo_entrada') or po.get('operativa_trader') or 'Posición activa protegida'}")
        if d1 and d1.get("dictamen_ia"):
            notas.append(f"[E1] {d1['dictamen_ia']}")
        if d2 and d2.get("dictamen_ia"):
            notas.append(f"[E2] {d2['dictamen_ia']}")
        if d3 and d3.get("dictamen_ia"):
            notas.append(f"[E3] {d3['dictamen_ia']}")
        if not notas:
            notas.append(f"Confluencia {conf}/3 • Var 24h: {chg_24h:+.2f}% • Vol: ${vol_24m:.2f}M")

        filas_matriz.append({
            "moneda": sym[:-4],
            "primera_fecha": primera_fecha,
            "precio_vivo": p_vivo,
            "chg_24h": chg_24h,
            "vol_24m": vol_24m,
            "confluencia": conf,
            "orden_cerebro": orden_cerebro,
            "col_e1": col_e1,
            "col_e2": col_e2,
            "col_e3": col_e3,
            "mesa_txt": mesa_txt,
            "estado_tr": estado_tr,
            "notas_ia": " | ".join(notas)[:260]
        })

    filas_matriz.sort(key=lambda x: (
        1 if "CUSTODIAR" in x["orden_cerebro"] else (2 if "EJECUTAR" in x["orden_cerebro"] else 0),
        x["confluencia"],
        x["chg_24h"]
    ), reverse=True)

    # 6. MÉTRICAS REALES + AUTODIAGNÓSTICO EVOLUTIVO (2 TRADERS)
    def _stats_etapa(lista, campo_pct):
        c_hoy, c_24h = 0, 0
        vals = []
        for it in lista:
            h_f, h24_f = es_hoy_y_24h(it["fecha"], ahora_dt)
            if h_f:
                c_hoy += 1
            if h24_f:
                c_24h += 1
            v = it.get(campo_pct, 0.0)
            if v is not None:
                vals.append(float(v))
        prom = round(sum(vals) / max(len(vals), 1), 2)
        return c_hoy, c_24h, prom

    e1_hoy, e1_24h, e1_prom = _stats_etapa(lista_e1, "max_subida_pct")
    e2_hoy, e2_24h, e2_prom = _stats_etapa(lista_e2, "subida_pico_pct")
    e3_hoy, e3_24h, e3_prom = _stats_etapa(lista_e3, "subida_dia_gan_pct")

    e4_hoy, e4_24h = 0, 0
    for op in list(cierres) + list(posiciones):
        h_f, h24_f = es_hoy_y_24h(op.get("fecha_cierre") or op.get("fecha_entrada"), ahora_dt)
        if h_f:
            e4_hoy += 1
        if h24_f:
            e4_24h += 1

    traders_libres = max(0, TOTAL_TRADERS_OPERATIVOS - len(pos_map))
    pnl_cerrado = sum(float(c.get("pnl_neto_usd") or c.get("pnl_usd") or 0.0) for c in cierres)
    pnl_flotante_json = sum(float(p.get("pnl_neto_usd") or p.get("pnl_usd") or 0.0) for p in posiciones_json)
    pnl_flotante_xls = sum(float(p.get("pnl_neto_usd") or 0.0) for p in posiciones_xls)
    pnl_flotante = pnl_flotante_json if posiciones_json else pnl_flotante_xls
    pnl_sem_neto = round(pnl_cerrado + pnl_flotante, 2)

    mejoras_ia, stop_calibrado = diagnosticar_evolucion_y_mejoras(
        mapa_mkt, set(todos_syms), pos_map, ordenes_activas_cerebro, rows_aut, traders_libres
    )

    alerta_flujo = (
        f"⚠️ {traders_libres}/{TOTAL_TRADERS_OPERATIVOS} Traders libres con {len(ordenes_activas_cerebro)} candidatas aprobadas por Consenso IA."
        if traders_libres > 0 and ordenes_activas_cerebro
        else f"Activas: {len(pos_map)}/{TOTAL_TRADERS_OPERATIVOS} | Órdenes listas en Cerebro: {len(ordenes_activas_cerebro)}"
    )

    total_ops_hist = max(len(rows_tr), len(mem_traders.get("operaciones_historicas") or []))

    resumen_bots = [
        {
            "emoji": "🎯",
            "etapa": "Etapa 1 • Cazador Táctico",
            "fuente": "HISTORICO_CAZADOR_TACTICO.xlsx",
            "hoy": e1_hoy,
            "h24": e1_24h,
            "total": len(lista_e1),
            "metrica": f"Máx Rebote Prom: {e1_prom:+.2f}% | Stop Calibrado: {stop_calibrado}%",
            "diag_ia": f"Base auditada de {len(lista_e1)} señales tácticas ({e1_hoy} hoy)."
        },
        {
            "emoji": "⚡",
            "etapa": "Etapa 2 • Pre-Explosión",
            "fuente": "AUDITORIA_PRE_EXPLOSION.xlsx",
            "hoy": e2_hoy,
            "h24": e2_24h,
            "total": len(lista_e2),
            "metrica": f"Pico Máx Prom: {e2_prom:+.2f}% | Aud. Histórica: {len(aud_monedas)} pares",
            "diag_ia": f"{len(lista_e2)} monedas monitoreadas en acumulación previa."
        },
        {
            "emoji": "🟢",
            "etapa": "Etapa 3 • Monedas Ganadoras",
            "fuente": "AUDITORIA_VERDE_GANADORAS.xlsx",
            "hoy": e3_hoy,
            "h24": e3_24h,
            "total": len(lista_e3),
            "metrica": f"Subida Día Ganadora Prom: {e3_prom:+.2f}%",
            "diag_ia": f"{len(lista_e3)} registros históricos de ganadoras y reincidentes."
        },
        {
            "emoji": "🏆",
            "etapa": f"Etapa 4 • Gestor 2 Traders (Cerebro v{version_cerebro})",
            "fuente": archivo_sem,
            "hoy": e4_hoy,
            "h24": e4_24h,
            "total": total_ops_hist,
            "metrica": f"Balance Semanal: ${pnl_sem_neto:+.2f} USD | Activas: {len(pos_map)}/{TOTAL_TRADERS_OPERATIVOS}",
            "diag_ia": alerta_flujo
        }
    ]

    guardar_json_seguro(CEREBRO_FEED_JSON, {
        "actualizado": ahora_str,
        "version_cerebro": version_cerebro,
        "traders_operativos": TOTAL_TRADERS_OPERATIVOS,
        "traders_libres": traders_libres,
        "stop_calibrado_pct": stop_calibrado,
        "ordenes_ejecutar": ordenes_activas_cerebro[:6],
        "diagnostico_flujo": alerta_flujo,
        "mejoras_detectadas": mejoras_ia
    })

    # 7. GENERAR EXCEL MAESTRO ORDENADO (10 PESTAÑAS)
    wb = openpyxl.Workbook()
    fill_hdr = PatternFill(start_color="0B132B", end_color="0B132B", fill_type="solid")
    fill_sub = PatternFill(start_color="1E293B", end_color="1E293B", fill_type="solid")
    font_hdr = Font(color="FFFFFF", bold=True)
    fill_verde = PatternFill(start_color="D1FAE5", end_color="D1FAE5", fill_type="solid")
    fill_amarillo = PatternFill(start_color="FEF3C7", end_color="FEF3C7", fill_type="solid")
    fill_azul = PatternFill(start_color="DBEAFE", end_color="DBEAFE", fill_type="solid")
    fill_zebra = PatternFill(start_color="F8FAFC", end_color="F8FAFC", fill_type="solid")

    def _preparar_hoja(ws, cols, tab_color_hex):
        ws.sheet_properties.tabColor = tab_color_hex
        ws.append(cols)
        ws.freeze_panes = "A2"
        for idx in range(1, len(cols) + 1):
            c = ws.cell(row=1, column=idx)
            c.fill = fill_hdr
            c.font = font_hdr
            c.alignment = Alignment(horizontal="center", vertical="center")
        ws.row_dimensions[1].height = 24

    ws0 = wb.active
    ws0.title = "0_TABLERO_EJECUTIVO"
    _preparar_hoja(ws0, [
        "Fecha", "Etapa del Embudo", "Archivo Fuente", "Señales Hoy",
        "Señales 24h", "Total Histórico", "Métrica Clave Calibrada", "Diagnóstico IA y Flujo"
    ], "0B132B")
    for rb in resumen_bots:
        ws0.append([
            hoy_iso, rb["etapa"], rb["fuente"], rb["hoy"],
            rb["h24"], rb["total"], rb["metrica"], rb["diag_ia"]
        ])

    if mejoras_ia:
        ws0.append([])
        ws0.append(["=== AUTODIAGNÓSTICO DE EVOLUCIÓN Y MEJORAS DETECTADAS POR LA IA ==="])
        ws0[ws0.max_row][0].fill = fill_sub
        ws0[ws0.max_row][0].font = font_hdr
        for m_txt in mejoras_ia:
            ws0.append([hoy_iso, "🧬 MEJORA SUGERIDA IA", "CEREBRO_CENTRAL", "-", "-", "-", f"Stop Ref: {stop_calibrado}%", m_txt])

    ws1 = wb.create_sheet(title="1_MATRIZ_MAESTRA_CRUZADA")
    _preparar_hoja(ws1, [
        "Moneda", "Primera Detección", "Precio Vivo ($)", "Var 24h (%)", "Vol 24h ($M)",
        "Confluencia", "Orden Cerebro -> Traders", "Etapa 1: Cazador Táctico",
        "Etapa 2: Pre-Explosión", "Etapa 3: Monedas Ganadoras", "Consenso IA / Mesa",
        "Estado 2 Traders", "Síntesis IA Combinada", "Actualizado"
    ], "1D4ED8")
    for r_idx, fm in enumerate(filas_matriz, start=2):
        ws1.append([
            fm["moneda"], fm["primera_fecha"], fm["precio_vivo"], fm["chg_24h"], fm["vol_24m"],
            f"{fm['confluencia']}/3 Etapas", fm["orden_cerebro"], fm["col_e1"], fm["col_e2"],
            fm["col_e3"], fm["mesa_txt"], fm["estado_tr"], fm["notas_ia"], ahora_str
        ])
        cel_c = ws1.cell(row=r_idx, column=6)
        cel_o = ws1.cell(row=r_idx, column=7)
        if fm["confluencia"] >= 2:
            cel_c.fill = fill_verde
        elif fm["confluencia"] == 1:
            cel_c.fill = fill_amarillo
        if "EJECUTAR" in fm["orden_cerebro"]:
            cel_o.fill = fill_azul
        elif "CUSTODIAR" in fm["orden_cerebro"]:
            cel_o.fill = fill_verde

    ws2 = wb.create_sheet(title="2_HIST_E1_CAZADOR_291")
    _preparar_hoja(ws2, [
        "Fecha Detección", "Moneda", "Etapa Máxima", "Blindaje IA (%)",
        "Precio Inicio ($)", "Precio Vivo ($)", "Var Actual (%)", "Máx Subida (%)",
        "Máx Caída DD (%)", "Estructura 1D", "Fibonacci", "RSI 1H",
        "Resultado Auditado", "Dictamen Asistente IA"
    ], "D97706")
    for idx_r, it in enumerate(lista_e1, start=2):
        ws2.append([
            it["fecha"], it["moneda"], it["etapa"], it["blindaje_pct"],
            it["precio_ini"], it["precio_vivo"], it["var_act_pct"], it["max_subida_pct"],
            it["max_dd_pct"], it["estructura_1d"], it["fibonacci"], it["rsi_1h"],
            it["resultado"], it["dictamen_ia"]
        ])
        if idx_r % 2 == 0:
            for c_i in range(1, 15):
                ws2.cell(row=idx_r, column=c_i).fill = fill_zebra

    ws3 = wb.create_sheet(title="3_HIST_E2_PRE_EXPLOSION")
    _preparar_hoja(ws3, [
        "1ª Aparición", "Moneda", "Semáforo Inicial", "Semáforo Máx", "Veces Vista",
        "IA Máx (%)", "Fibonacci", "Bids/Asks", "Precio Entrada ($)", "Precio Pico ($)",
        "Precio Vivo ($)", "Máx Subida Pico (%)", "Var Real Actual (%)",
        "Estado", "Fecha Ganadora", "Tiempo Maduración", "Dictamen Asistente IA"
    ], "7C3AED")
    for idx_r, it in enumerate(lista_e2, start=2):
        ws3.append([
            it["fecha"], it["moneda"], it["semaforo_ini"], it["semaforo_max"], it["veces_vista"],
            it["ia_max_pct"], it["fibonacci"], it["bids_asks"], it["precio_ini"], it["precio_pico"],
            it["precio_vivo"], it["subida_pico_pct"], it["var_real_pct"],
            it["estado"], it["fecha_ganadora"], it["tiempo_maduracion"], it["dictamen_ia"]
        ])
        if idx_r % 2 == 0:
            for c_i in range(1, 18):
                ws3.cell(row=idx_r, column=c_i).fill = fill_zebra

    ws4 = wb.create_sheet(title="4_HIST_E3_GANADORAS")
    _preparar_hoja(ws4, [
        "Fecha Verde", "Moneda", "Categoría", "Veces en el Mes", "Precio Verde ($)",
        "Precio Ganadora ($)", "Precio Vivo ($)", "Subida desde Verde (%)",
        "Subida Día Ganadora (%)", "Días Demora", "Estado", "Fecha Ganadora",
        "Dictamen Asistente IA"
    ], "059669")
    for idx_r, it in enumerate(lista_e3, start=2):
        ws4.append([
            it["fecha"], it["moneda"], it["categoria"], it["veces_mes"], it["precio_ini"],
            it["precio_ganadora"], it["precio_vivo"], it["subida_desde_verde_pct"],
            it["subida_dia_gan_pct"], it["dias_demora"], it["estado"], it["fecha_ganadora"],
            it["dictamen_ia"]
        ])
        if idx_r % 2 == 0:
            for c_i in range(1, 14):
                ws4.cell(row=idx_r, column=c_i).fill = fill_zebra

    ws5 = wb.create_sheet(title="5_AUDITORIA_ESTADISTICA")
    _preparar_hoja(ws5, [
        "Etapa", "Segmento / Parámetro", "Columna 1", "Columna 2", "Columna 3", "Columna 4", "Columna 5"
    ], "0284C7")
    for r in rows_e1_aud:
        ws5.append(["Etapa 1 • Táctico"] + list(r[:6]))
    ws5.append(["---", "---", "---", "---", "---", "---", "---"])
    for r in rows_e2_pat:
        if any(r):
            ws5.append(["Etapa 2 • Pre-Explosión"] + list(r[:6]))
    ws5.append(["---", "---", "---", "---", "---", "---", "---"])
    for r in rows_e3_par:
        if any(r):
            ws5.append(["Etapa 3 • Ganadoras"] + list(r[:6]))

    for titulo_e4, hdr_e4, rws_e4, color_e4 in [
        ("6_CARTERA_2_TRADERS", h_tr, rows_tr, "334155"),
        ("7_MESA_ASISTENTES", h_mesa, rows_mesa, "475569"),
        ("8_AUTOPSIA_Y_CEREBRO_IA", h_aut, rows_aut, "64748B"),
        ("9_BITACORA_AUDITORIA_24H", h_aud24, rows_aud24, "94A3B8")
    ]:
        ws_e4 = wb.create_sheet(title=titulo_e4)
        if hdr_e4:
            _preparar_hoja(ws_e4, hdr_e4, color_e4)
            for row_d in rws_e4:
                ws_e4.append(row_d)
        if titulo_e4 == "8_AUTOPSIA_Y_CEREBRO_IA" and h_cer:
            ws_e4.append([])
            ws_e4.append(["=== PARÁMETROS Y PATRONES • CEREBRO EVOLUTIVO ==="])
            ws_e4.append(h_cer)
            for c_cell in ws_e4[ws_e4.max_row]:
                c_cell.fill = fill_sub
                c_cell.font = font_hdr
            for row_c in rows_cer:
                ws_e4.append(row_c)

    for sheet in wb.worksheets:
        sheet.auto_filter.ref = sheet.dimensions
        for col in sheet.columns:
            max_len = max(len(str(c.value or "")) for c in col)
            sheet.column_dimensions[col[0].column_letter].width = min(max_len + 4, 48)

    wb.save(EXCEL_MATRIZ_CENTRAL_FILE)
    return ahora_str, hoy_iso, resumen_bots, filas_matriz, ordenes_activas_cerebro, mejoras_ia, version_cerebro, plan_traders, len(wb.sheetnames)


def tg_post(metodo, payload=None, files=None):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return {}
    url = f"{TELEGRAM_API_BASE}{TELEGRAM_BOT_TOKEN}/{metodo}"
    try:
        if files:
            r = requests.post(url, data=payload, files=files, timeout=25)
        else:
            r = requests.post(url, json=payload, timeout=20)
        return r.json()
    except Exception as e:
        print(f"⚠️ Error Telegram ({metodo}): {e}")
        return {}


def asegurar_topic_matriz(cfg):
    if TOPIC_ID_MATRIZ_ENV.isdigit():
        return int(TOPIC_ID_MATRIZ_ENV)
    tid = cfg.get("topic_id")
    if isinstance(tid, int) and tid > 0:
        return tid

    res = tg_post("createForumTopic", {
        "chat_id": TELEGRAM_CHAT_ID,
        "name": "Matriz Central"
    })
    nuevo_id = res.get("result", {}).get("message_thread_id")
    if nuevo_id:
        cfg["topic_id"] = int(nuevo_id)
        return int(nuevo_id)
    return None


def actualizar_tema_matriz_telegram(ahora_str, hoy_iso, resumen_bots, filas_matriz, ordenes_cerebro, mejoras_ia, version_cerebro, plan_traders, total_pestanas):
    if not TELEGRAM_BOT_TOKEN or not TELEGRAM_CHAT_ID:
        return

    cfg = cargar_json_seguro(MATRIZ_CONFIG_FILE)
    topic_id = asegurar_topic_matriz(cfg)

    sem_id = plan_traders.get("semana_id", "2026") if isinstance(plan_traders, dict) else "2026"
    total_hoy = sum(rb["hoy"] for rb in resumen_bots)
    total_24h = sum(rb["h24"] for rb in resumen_bots)
    en_cartera = [f for f in filas_matriz if "CUSTODIAR" in f["orden_cerebro"]]

    msg = (
        f"🧠 <b>MATRIZ CENTRAL • CEREBRO DE CONSENSO IA</b>\n"
        f"🗓️ <b>Fecha:</b> <code>{hoy_iso}</code> (Semana <code>{sem_id}</code>)\n"
        f"📈 <b>Actividad:</b> <b>{total_hoy} hoy</b> | <b>{total_24h} últimas 24h</b>\n"
        f"📁 <b>Excel Maestro:</b> <code>{EXCEL_MATRIZ_CENTRAL_FILE}</code> (<b>{total_pestanas} pestañas</b>)\n\n"
    )

    for rb in resumen_bots:
        msg += (
            f"{rb['emoji']} <b>{html.escape(rb['etapa'])}:</b> <b>{rb['hoy']} hoy</b> (<code>{rb['h24']} en 24h</code>)\n"
            f"• Total: <b>{rb['total']}</b> | {html.escape(rb['metrica'])}\n"
            f"• <i>{html.escape(rb['diag_ia'][:115])}</i>\n\n"
        )

    msg += "🚀 <b>ÓRDENES DE CONSENSO IA -> TRADERS LIBRES</b>\n"
    if ordenes_cerebro:
        for oc in ordenes_cerebro[:6]:
            msg += (
                f"• <b>{oc['moneda']}</b> (IA <code>{oc['votos_ia']}/3</code> | 24h: <b>{oc['chg_24h']:+.1f}%</b>) ➔ "
                f"<b>{html.escape(oc['orden'])}</b>\n"
            )
    else:
        msg += "• <i>Sin nuevas órdenes 2/3 IA en este corte.</i>\n"

    if en_cartera:
        msg += "\n🖥️ <b>EN CUSTODIA DE TRADERS</b>\n"
        for ec in en_cartera:
            msg += f"• <b>{ec['moneda']}</b>: {html.escape(ec['estado_tr'])}\n"

    if mejoras_ia:
        msg += "\n🧬 <b>DIAGNÓSTICO DE MEJORA Y EVOLUCIÓN IA</b>\n"
        for mj in mejoras_ia[:3]:
            msg += f"• <i>{html.escape(mj)}</i>\n"

    msg += (
        f"\n⚙️ <i>Cerebro v{version_cerebro} • Universo único: {len(filas_matriz)} monedas</i>\n"
        f"<i>Sincronizado • {ahora_str}</i>"
    )

    msg_id_tablero = cfg.get("tablero_message_id")
    editado_ok = False
    if msg_id_tablero and cfg.get("fecha_tablero") == hoy_iso:
        r_ed = tg_post("editMessageText", {
            "chat_id": TELEGRAM_CHAT_ID,
            "message_id": int(msg_id_tablero),
            "text": msg.strip(),
            "parse_mode": "HTML",
            "disable_web_page_preview": True
        })
        editado_ok = bool(r_ed.get("ok")) or ("message is not modified" in str(r_ed.get("description", "")).lower())

    if not editado_ok:
        send_payload = {
            "chat_id": TELEGRAM_CHAT_ID,
            "text": msg.strip(),
            "parse_mode": "HTML",
            "disable_web_page_preview": True
        }
        if topic_id:
            send_payload["message_thread_id"] = topic_id
        r_sn = tg_post("sendMessage", send_payload)
        if not r_sn.get("ok") and "thread not found" in str(r_sn.get("description", "")).lower():
            send_payload.pop("message_thread_id", None)
            r_sn = tg_post("sendMessage", send_payload)
        nuevo_msg_id = r_sn.get("result", {}).get("message_id")
        if nuevo_msg_id:
            cfg["tablero_message_id"] = int(nuevo_msg_id)
            cfg["fecha_tablero"] = hoy_iso
            tg_post("pinChatMessage", {
                "chat_id": TELEGRAM_CHAT_ID,
                "message_id": int(nuevo_msg_id),
                "disable_notification": True
            })

    hash_datos = hashlib.md5(
        json.dumps([
            resumen_bots,
            [(f["moneda"], f["precio_vivo"], f["chg_24h"], f["orden_cerebro"], f["estado_tr"]) for f in filas_matriz]
        ], sort_keys=True).encode()
    ).hexdigest()

    slot_30m = f"{ahora_art().strftime('%Y-%m-%d')} {ahora_art().hour:02d}:{0 if ahora_art().minute < 30 else 30:02d}"
    es_manual = (os.getenv("GITHUB_EVENT_NAME") == "workflow_dispatch")
    if cfg.get("ultimo_hash_excel") != hash_datos or cfg.get("ultimo_slot_excel") != slot_30m or es_manual:
        doc_data = {
            "chat_id": TELEGRAM_CHAT_ID,
            "caption": (
                f"📎 <b>{EXCEL_MATRIZ_CENTRAL_FILE}</b> ({total_pestanas} Pestañas • Cerebro Central)\n"
                f"🔄 Sincronizado: <code>{ahora_str}</code> | Órdenes IA listas: <b>{len(ordenes_cerebro)}</b>"
            ),
            "parse_mode": "HTML"
        }
        if topic_id:
            doc_data["message_thread_id"] = topic_id
        with open(EXCEL_MATRIZ_CENTRAL_FILE, "rb") as f_xls:
            r_doc = tg_post("sendDocument", payload=doc_data, files={"document": f_xls})
            if not r_doc.get("ok") and "thread not found" in str(r_doc.get("description", "")).lower():
                doc_data.pop("message_thread_id", None)
                f_xls.seek(0)
                r_doc = tg_post("sendDocument", payload=doc_data, files={"document": f_xls})
        if r_doc.get("ok"):
            cfg["ultimo_hash_excel"] = hash_datos
            cfg["ultimo_slot_excel"] = slot_30m

    guardar_json_seguro(MATRIZ_CONFIG_FILE, cfg)


if __name__ == "__main__":
    print(f"🧠 ACTUALIZANDO CEREBRO CENTRAL ({ahora_art().strftime('%H:%M:%S')} ART)...")
    ahora_s, hoy_s, res_bots, f_mat, ord_cer, mej_ia, v_cer, pl, tot_p = construir_matriz_cerebro()
    actualizar_tema_matriz_telegram(ahora_s, hoy_s, res_bots, f_mat, ord_cer, mej_ia, v_cer, pl, tot_p)
