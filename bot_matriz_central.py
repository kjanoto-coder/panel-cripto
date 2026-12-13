#!/usr/bin/env python3
"""
matriz_central_unificada_sincronizada.py
----------------------------------------
Consume estado_alertas_cripto.json (+ cadena_v12) y los libros Excel/JSON disponibles para:
  1) cargar_etapa_1 y cargar_etapa_2: inyecta alineacion_5m, bb_1h, vol_5m_mult y taker_buy_pct
     publicados por Pre-Explosión, eliminando '-' y '0/4' cuando el dato existe.
  2) Escribir MATRIZ_CENTRAL_MAESTRA.xlsx con exactamente 5 hojas limpias:
       - 0_RESUMEN_EJECUTIVO
       - 1_POOL_VERDE_ACUMULATIVO
       - 2_ETAPA2_AMARILLAS_SEGUIMIENTO
       - 3_ETAPA3_ROJAS_EXPANSION
       - 4_ETAPA4_ROJAS_PREGATILLO
  3) Persistir historial_pool_verde.json (escritura atómica).
  4) Generar pase_trader_ia.json con moneda principal y relevos listos (escritura atómica).
  5) Enviar resumen a Telegram (--topic-id 33812 por defecto).
"""

from __future__ import annotations

import argparse
import json
import logging
import math
import os
import re
import tempfile
import time
import urllib.request
from datetime import datetime, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Tuple
from urllib.parse import quote

import openpyxl
import pandas as pd

try:
    from zoneinfo import ZoneInfo
    ART_TZ = ZoneInfo("America/Argentina/Buenos_Aires")
except Exception:
    ART_TZ = timezone.utc

DEFAULT_STATE_JSON = Path(os.getenv("STATE_JSON_PATH", "estado_alertas_cripto.json").strip())
DEFAULT_SIGNALS_JSON = Path(os.getenv("SIGNALS_JSON_PATH", "senales_en_vivo.json").strip())
DEFAULT_V12_EXCEL = Path(os.getenv("AUDIT_EXCEL_PATH", "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v12_TESOROS_CICLO.xlsx").strip())
DEFAULT_CAZADOR_EXCEL = Path(os.getenv("CAZADOR_EXCEL_PATH", "HISTORICO_CAZADOR_TACTICO.xlsx").strip())
DEFAULT_MATRIZ_XLSX = Path(os.getenv("MATRIZ_EXCEL_PATH", "MATRIZ_CENTRAL_MAESTRA.xlsx").strip())
DEFAULT_HIST_VERDE_JSON = Path(os.getenv("HISTORIAL_POOL_VERDE_PATH", "historial_pool_verde.json").strip())
DEFAULT_PASE_IA_JSON = Path(os.getenv("PASE_TRADER_IA_PATH", "pase_trader_ia.json").strip())
DEFAULT_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "-1003937091631").strip() or "-1003937091631"
_raw_topic = os.getenv("TELEGRAM_TOPIC_ID", os.getenv("TELEGRAM_THREAD_ID", "33812")).strip()
DEFAULT_TOPIC_ID: Optional[int] = int(_raw_topic) if _raw_topic.isdigit() else 33812
DASHBOARD_BASE_URL = os.getenv("DASHBOARD_BASE_URL", "https://gregarious-frangollo-0346c5.netlify.app/").strip()
EXCLUDED_HIGH_CAP = {"BTC", "ETH", "BNB", "SOL", "QNT", "MSTRB", "COMP"}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] [matriz_central_sync] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("matriz_central_sync")


def ahora_art() -> datetime:
    return datetime.now(ART_TZ)


def safe_float(val: Any, default: float = 0.0) -> float:
    if val is None:
        return default
    if isinstance(val, (int, float)):
        fval = float(val)
        return fval if not (math.isnan(fval) or math.isinf(fval)) else default
    s = str(val).strip()
    if not s or s in ("-", "N/A", "NAN", "None", "null", "—", "0/4"):
        return default
    s = s.replace(",", "").replace("%", "").replace("$", "").strip()
    try:
        fval = float(s)
        return fval if not (math.isnan(fval) or math.isinf(fval)) else default
    except Exception:
        return default


def normalize_coin(raw: Any) -> str:
    s = str(raw or "").strip().upper()
    if not s or s in ("NAN", "NONE", "NULL", "-"):
        return ""
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    return s.strip()


def construir_dashboard_url(coin: str, price: float, change_24h: float) -> str:
    c = normalize_coin(coin)
    base = DASHBOARD_BASE_URL if DASHBOARD_BASE_URL.endswith("/") else f"{DASHBOARD_BASE_URL}/"
    return f"{base}?coin={quote(c)}&price={price}&change={change_24h}"


def escribir_json_atomico(target_path: Path, payload: Any) -> None:
    target_path.parent.mkdir(parents=True, exist_ok=True)
    raw = json.dumps(payload, ensure_ascii=False, indent=2)
    fd, tmp_name = tempfile.mkstemp(prefix=f".{target_path.name}.", suffix=".tmp", dir=str(target_path.parent))
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            fh.write(raw)
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(str(tmp_path), str(target_path))
    except Exception:
        try:
            if tmp_path.exists():
                tmp_path.unlink()
        except Exception:
            pass
        raise


def parse_telegram_target(raw_target: str, raw_topic: Optional[int] = None) -> Tuple[str, Optional[int]]:
    s = (raw_target or DEFAULT_CHAT_ID).strip()
    m = re.search(r"t\.me/c/(\d+)(?:/(\d+))?", s)
    if m:
        cid = f"-100{m.group(1)}"
        tid = raw_topic if raw_topic is not None else (int(m.group(2)) if m.group(2) else DEFAULT_TOPIC_ID)
        return cid, tid
    return s, (raw_topic if raw_topic is not None else DEFAULT_TOPIC_ID)


def send_telegram_message(token: str, chat_id: str, topic_id: Optional[int], text: str, timeout: int = 20) -> bool:
    if not token or not chat_id or not text:
        return False
    payload: Dict[str, Any] = {
        "chat_id": chat_id,
        "text": text[:4096],
        "disable_web_page_preview": True,
    }
    if topic_id is not None:
        payload["message_thread_id"] = topic_id
    req = urllib.request.Request(
        f"https://api.telegram.org/bot{token}/sendMessage",
        data=json.dumps(payload).encode("utf-8"),
        headers={"Content-Type": "application/json"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        resp.read()
    return True


def _extraer_metricas_item(item: Dict[str, Any]) -> Dict[str, Any]:
    """Extrae metricas estandarizadas (alineacion_5m, bb_1h, vol_5m_mult, taker_buy_pct, precio, cambio_24h_pct)."""
    tf15 = item.get("timeframes", {}).get("15m", {}) if isinstance(item.get("timeframes"), dict) else {}
    tf1h = item.get("timeframes", {}).get("1h", {}) if isinstance(item.get("timeframes"), dict) else {}
    ob = item.get("libro_ordenes", {}) if isinstance(item.get("libro_ordenes"), dict) else {}

    precio = safe_float(item.get("precio") if item.get("precio") is not None else item.get("precio_inicial"), 0.0)
    var_24h = safe_float(item.get("cambio_24h_pct") if item.get("cambio_24h_pct") is not None else item.get("var_24h"), 0.0)

    bb_raw = item.get("bb_1h")
    if bb_raw is None:
        bb_raw = tf1h.get("bollinger", {}).get("width_pct") if isinstance(tf1h.get("bollinger"), dict) else None
    bb_1h = safe_float(bb_raw, 0.0)

    vol_raw = item.get("vol_5m_mult")
    if vol_raw is None:
        vol_raw = tf15.get("vol_ratio") or tf1h.get("vol_ratio") or item.get("vol_1h")
    vol_5m_mult = safe_float(vol_raw, 1.0)

    taker_raw = item.get("taker_buy_pct")
    if taker_raw is None:
        taker_raw = ob.get("taker_buy_pct") or item.get("taker_buy")
    if taker_raw is None and ob.get("imbalance_bid_ask") is not None:
        imb = safe_float(ob.get("imbalance_bid_ask"), 1.0)
        taker_raw = round(min(95.0, max(5.0, (imb / (1.0 + imb)) * 100.0)), 1)
    taker_buy_pct = safe_float(taker_raw, 50.0)

    al_raw = str(item.get("alineacion_5m") or "").strip()
    if not al_raw or al_raw in ("-", "N/A", "0/4"):
        pts = 0
        if var_24h > 0:
            pts += 1
        if vol_5m_mult >= 1.2:
            pts += 1
        if taker_buy_pct >= 52.0:
            pts += 1
        if 0.0 < bb_1h <= 12.0:
            pts += 1
        al_5m = f"{max(1, pts)}/4" if (precio > 0 or var_24h != 0) else "1/4"
    else:
        al_5m = al_raw

    return {
        "precio": precio,
        "cambio_24h_pct": round(var_24h, 2),
        "alineacion_5m": al_5m,
        "bb_1h": round(bb_1h, 2),
        "vol_5m_mult": round(vol_5m_mult, 2),
        "taker_buy_pct": round(taker_buy_pct, 1),
        "dashboard_url": str(item.get("dashboard_url") or "").strip() or construir_dashboard_url(str(item.get("coin") or item.get("symbol") or ""), precio, var_24h),
    }


def cargar_estado_y_cadena(state_path: Path, signals_path: Path) -> Tuple[Dict[str, Dict[str, Any]], Dict[str, List[Dict[str, Any]]]]:
    """
    Lee estado_alertas_cripto.json y devuelve:
      - telemetria_por_moneda: dict[COIN, metricas]
      - cadena_v12: {"pregatillo_5m": [...], "comprimidas": [...], "ganadoras_hoy": [...]}
    """
    telemetria: Dict[str, Dict[str, Any]] = {}
    cadena: Dict[str, List[Dict[str, Any]]] = {
        "pregatillo_5m": [],
        "comprimidas": [],
        "ganadoras_hoy": [],
    }

    for jf in [signals_path, state_path]:
        if not jf or not jf.exists():
            continue
        try:
            data = json.loads(jf.read_text(encoding="utf-8"))
        except Exception as exc:
            logger.warning("No se pudo parsear %s: %s", jf.name, exc)
            continue

        if isinstance(data, dict):
            raw_activos = data.get("activos")
            if isinstance(raw_activos, list):
                for entry in raw_activos:
                    if not isinstance(entry, dict):
                        continue
                    c = normalize_coin(entry.get("coin") or entry.get("symbol") or entry.get("moneda"))
                    if not c or c in EXCLUDED_HIGH_CAP:
                        continue
                    m_info = _extraer_metricas_item(entry)
                    m_info["coin"] = c
                    m_info["symbol"] = f"{c}USDT"
                    telemetria[c] = m_info

            c12 = data.get("cadena_v12")
            if isinstance(c12, dict):
                for sec in ("pregatillo_5m", "comprimidas", "ganadoras_hoy"):
                    lst = c12.get(sec)
                    if isinstance(lst, list):
                        norm_lst: List[Dict[str, Any]] = []
                        for entry in lst:
                            if not isinstance(entry, dict):
                                continue
                            c = normalize_coin(entry.get("coin") or entry.get("symbol") or entry.get("moneda"))
                            if not c or c in EXCLUDED_HIGH_CAP:
                                continue
                            m_info = _extraer_metricas_item(entry)
                            m_info["coin"] = c
                            m_info["symbol"] = f"{c}USDT"
                            for extra_k in ("stop_loss", "tp1", "estado_cazador", "precio_inicial", "subida_hoy_pct", "max_subida_hoy_pct"):
                                if extra_k in entry:
                                    m_info[extra_k] = entry[extra_k]
                            norm_lst.append(m_info)
                            if c not in telemetria:
                                telemetria[c] = dict(m_info)
                            else:
                                for mk in ("alineacion_5m", "bb_1h", "vol_5m_mult", "taker_buy_pct", "dashboard_url"):
                                    if telemetria[c].get(mk) in (None, "", 0, 0.0, "0/4") and m_info.get(mk) not in (None, "", 0, 0.0, "0/4"):
                                        telemetria[c][mk] = m_info[mk]
                        if norm_lst:
                            cadena[sec] = norm_lst

        elif isinstance(data, list):
            for entry in data:
                if not isinstance(entry, dict):
                    continue
                c = normalize_coin(entry.get("coin") or entry.get("symbol") or entry.get("moneda"))
                if not c or c in EXCLUDED_HIGH_CAP:
                    continue
                m_info = _extraer_metricas_item(entry)
                m_info["coin"] = c
                m_info["symbol"] = f"{c}USDT"
                telemetria.setdefault(c, m_info)

    return telemetria, cadena


def cargar_etapa_1(
    v12_xlsx: Path,
    cazador_xlsx: Path,
    telemetria: Dict[str, Dict[str, Any]],
) -> List[Dict[str, Any]]:
    """
    Etapa 1 (Pool Verde / Cazador / Comprimidas): reúne candidatos base y les inyecta
    alineacion_5m, bb_1h, vol_5m_mult y taker_buy_pct desde estado_alertas_cripto.json.
    """
    candidatos: Dict[str, Dict[str, Any]] = {}

    for coin, tel in telemetria.items():
        if coin in EXCLUDED_HIGH_CAP:
            continue
        candidatos[coin] = {
            "moneda": coin,
            "symbol": f"{coin}USDT",
            "estado": "POOL_VERDE",
            "precio": tel["precio"],
            "var_24h_pct": tel["cambio_24h_pct"],
            "alineacion_5m": tel["alineacion_5m"],
            "bb_1h": tel["bb_1h"],
            "vol_5m_mult": tel["vol_5m_mult"],
            "taker_buy_pct": tel["taker_buy_pct"],
            "dashboard_url": tel["dashboard_url"],
            "fuente": "estado_alertas_cripto.json",
        }

    if v12_xlsx.exists():
        try:
            xls = pd.ExcelFile(v12_xlsx)
            if "5B_COMPRIMIDAS_TRADER" in xls.sheet_names:
                df5b = pd.read_excel(xls, sheet_name="5B_COMPRIMIDAS_TRADER", header=3)
                for _, row in df5b.iterrows():
                    coin = normalize_coin(row.get("Moneda"))
                    if not coin or coin in EXCLUDED_HIGH_CAP:
                        continue
                    p_val = safe_float(row.get("Precio_Actual"), 0.0)
                    bb_val = safe_float(row.get("BB_Width_1H"), 0.0)
                    rec = candidatos.setdefault(
                        coin,
                        {
                            "moneda": coin,
                            "symbol": f"{coin}USDT",
                            "estado": "COMPRIMIDA",
                            "precio": p_val,
                            "var_24h_pct": 0.0,
                            "alineacion_5m": "2/4",
                            "bb_1h": bb_val,
                            "vol_5m_mult": 1.0,
                            "taker_buy_pct": 50.0,
                            "dashboard_url": construir_dashboard_url(coin, p_val, 0.0),
                            "fuente": "5B_COMPRIMIDAS_TRADER",
                        },
                    )
                    if rec["precio"] <= 0 and p_val > 0:
                        rec["precio"] = p_val
                    if rec["bb_1h"] <= 0 and bb_val > 0:
                        rec["bb_1h"] = round(bb_val, 2)
        except Exception as exc:
            logger.warning("Error leyendo 5B_COMPRIMIDAS_TRADER en cargar_etapa_1: %s", exc)

    if cazador_xlsx.exists():
        try:
            xls_c = pd.ExcelFile(cazador_xlsx)
            if "3_REGISTRO_MAESTRO" in xls_c.sheet_names:
                df_c = pd.read_excel(xls_c, sheet_name="3_REGISTRO_MAESTRO", header=3)
                for _, row in df_c.iterrows():
                    coin = normalize_coin(row.get("Moneda"))
                    if not coin or coin in EXCLUDED_HIGH_CAP:
                        continue
                    cat = str(row.get("Catalogación") or "").strip().upper()
                    p_val = safe_float(row.get("Precio Inicial ($)"), 0.0)
                    chg_val = safe_float(row.get("Var. 24h Detec. (%)"), 0.0)
                    rec = candidatos.setdefault(
                        coin,
                        {
                            "moneda": coin,
                            "symbol": f"{coin}USDT",
                            "estado": cat or "CAZADOR",
                            "precio": p_val,
                            "var_24h_pct": chg_val,
                            "alineacion_5m": "2/4",
                            "bb_1h": 0.0,
                            "vol_5m_mult": 1.0,
                            "taker_buy_pct": 50.0,
                            "dashboard_url": construir_dashboard_url(coin, p_val, chg_val),
                            "fuente": "HISTORICO_CAZADOR_TACTICO",
                        },
                    )
                    if rec["precio"] <= 0 and p_val > 0:
                        rec["precio"] = p_val
        except Exception as exc:
            logger.warning("Error leyendo HISTORICO_CAZADOR_TACTICO en cargar_etapa_1: %s", exc)

    return sorted(candidatos.values(), key=lambda x: x["moneda"])


def cargar_etapa_2(
    v12_xlsx: Path,
    telemetria: Dict[str, Dict[str, Any]],
    cadena_v12: Dict[str, List[Dict[str, Any]]],
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]]]:
    """
    Etapa 2 (Clasificación Amarillas, Rojas Expansión y Rojas Pregatillo):
    incorpora automáticamente alineacion_5m, bb_1h, vol_5m_mult y taker_buy_pct publicados
    por Pre-Explosión, eliminando '-' y '0/4' cuando el dato viene del bot.
    """
    amarillas: List[Dict[str, Any]] = []
    rojas_expansion: List[Dict[str, Any]] = []
    rojas_pregatillo: List[Dict[str, Any]] = []

    pregatillo_map: Dict[str, Dict[str, Any]] = {}
    for item in cadena_v12.get("pregatillo_5m", []):
        c = normalize_coin(item.get("coin"))
        if c and c not in EXCLUDED_HIGH_CAP:
            pregatillo_map[c] = item

    if v12_xlsx.exists():
        try:
            xls = pd.ExcelFile(v12_xlsx)
            if "6_PREGATILLO_5M_CARRIL2" in xls.sheet_names:
                df6 = pd.read_excel(xls, sheet_name="6_PREGATILLO_5M_CARRIL2", header=4)
                for _, row in df6.iterrows():
                    raw_m = str(row.iloc[0] if len(row) > 0 else "").strip()
                    if not raw_m or raw_m.upper().startswith("2.") or raw_m.upper() == "RANK":
                        break
                    c = normalize_coin(raw_m)
                    if not c or c in EXCLUDED_HIGH_CAP:
                        continue
                    p_hoja = safe_float(row.iloc[1] if len(row) > 1 else 0.0, 0.0)
                    sl_hoja = safe_float(row.iloc[12] if len(row) > 12 else 0.0, 0.0)
                    tp1_hoja = safe_float(row.iloc[13] if len(row) > 13 else 0.0, 0.0)

                    src = dict(pregatillo_map.get(c) or telemetria.get(c) or {})
                    if c in telemetria:
                        for k, v in telemetria[c].items():
                            if src.get(k) in (None, "", 0, 0.0, "0/4") and v not in (None, "", 0, 0.0, "0/4"):
                                src[k] = v

                    m_norm = _extraer_metricas_item({**src, "coin": c, "precio": src.get("precio") or p_hoja})
                    precio = m_norm["precio"] or p_hoja
                    sl_val = safe_float(src.get("stop_loss"), sl_hoja or (round(precio * 0.965, 8) if precio > 0 else 0.0))
                    tp1_val = safe_float(src.get("tp1"), tp1_hoja or (round(precio * 1.155, 8) if precio > 0 else 0.0))

                    rojas_pregatillo.append({
                        "moneda": c,
                        "symbol": f"{c}USDT",
                        "precio": precio,
                        "var_24h_pct": m_norm["cambio_24h_pct"],
                        "alineacion_5m": m_norm["alineacion_5m"],
                        "bb_1h": m_norm["bb_1h"],
                        "vol_5m_mult": m_norm["vol_5m_mult"],
                        "taker_buy_pct": m_norm["taker_buy_pct"],
                        "stop_loss": sl_val,
                        "tp1": tp1_val,
                        "dashboard_url": m_norm["dashboard_url"],
                    })
        except Exception as exc:
            logger.warning("Error leyendo 6_PREGATILLO_5M_CARRIL2 en cargar_etapa_2: %s", exc)

    if not rojas_pregatillo and pregatillo_map:
        for c, item in pregatillo_map.items():
            m_norm = _extraer_metricas_item(item)
            precio = m_norm["precio"]
            rojas_pregatillo.append({
                "moneda": c,
                "symbol": f"{c}USDT",
                "precio": precio,
                "var_24h_pct": m_norm["cambio_24h_pct"],
                "alineacion_5m": m_norm["alineacion_5m"],
                "bb_1h": m_norm["bb_1h"],
                "vol_5m_mult": m_norm["vol_5m_mult"],
                "taker_buy_pct": m_norm["taker_buy_pct"],
                "stop_loss": safe_float(item.get("stop_loss"), round(precio * 0.965, 8) if precio > 0 else 0.0),
                "tp1": safe_float(item.get("tp1"), round(precio * 1.155, 8) if precio > 0 else 0.0),
                "dashboard_url": m_norm["dashboard_url"],
            })

    for c, tel in sorted(telemetria.items()):
        if c in EXCLUDED_HIGH_CAP:
            continue
        m_norm = _extraer_metricas_item(tel)
        row_obj = {
            "moneda": c,
            "symbol": f"{c}USDT",
            "precio": m_norm["precio"],
            "var_24h_pct": m_norm["cambio_24h_pct"],
            "alineacion_5m": m_norm["alineacion_5m"],
            "bb_1h": m_norm["bb_1h"],
            "vol_5m_mult": m_norm["vol_5m_mult"],
            "taker_buy_pct": m_norm["taker_buy_pct"],
            "dashboard_url": m_norm["dashboard_url"],
        }
        if m_norm["cambio_24h_pct"] >= 15.0 or m_norm["vol_5m_mult"] >= 2.2:
            rojas_expansion.append(row_obj)
        else:
            amarillas.append(row_obj)

    return amarillas[:25], rojas_expansion[:25], rojas_pregatillo[:25]


def actualizar_historial_pool_verde(hist_path: Path, etapa1_rows: List[Dict[str, Any]]) -> Dict[str, Any]:
    ts_iso = datetime.now(timezone.utc).isoformat()
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    existing: Dict[str, Any] = {"actualizado_utc": ts_iso, "actualizado_art": ts_art, "monedas": {}}
    if hist_path.exists():
        try:
            loaded = json.loads(hist_path.read_text(encoding="utf-8"))
            if isinstance(loaded, dict) and isinstance(loaded.get("monedas"), dict):
                existing = loaded
        except Exception as exc:
            logger.warning("No se pudo leer %s previo (%s); se inicializa nuevo.", hist_path.name, exc)

    monedas_hist: Dict[str, Any] = existing.get("monedas", {})
    for r in etapa1_rows:
        c = normalize_coin(r.get("moneda"))
        if not c:
            continue
        prev = monedas_hist.get(c, {})
        apariciones = int(safe_float(prev.get("apariciones"), 0)) + 1
        primera_vista = prev.get("primera_vista_art") or ts_art
        monedas_hist[c] = {
            "moneda": c,
            "symbol": f"{c}USDT",
            "apariciones": apariciones,
            "primera_vista_art": primera_vista,
            "ultima_vista_art": ts_art,
            "ultimo_precio": r.get("precio", 0.0),
            "var_24h_pct": r.get("var_24h_pct", 0.0),
            "alineacion_5m": r.get("alineacion_5m", "1/4"),
            "bb_1h": r.get("bb_1h", 0.0),
            "vol_5m_mult": r.get("vol_5m_mult", 1.0),
            "taker_buy_pct": r.get("taker_buy_pct", 50.0),
            "dashboard_url": r.get("dashboard_url", ""),
        }

    out_payload = {
        "actualizado_utc": ts_iso,
        "actualizado_art": ts_art,
        "total_monedas": len(monedas_hist),
        "monedas": monedas_hist,
    }
    escribir_json_atomico(hist_path, out_payload)
    return out_payload


def construir_y_guardar_pase_trader_ia(
    pase_path: Path,
    rojas_pregatillo: List[Dict[str, Any]],
    rojas_expansion: List[Dict[str, Any]],
    etapa1_rows: List[Dict[str, Any]],
) -> Dict[str, Any]:
    """Genera pase_trader_ia.json con moneda principal y relevos listos."""
    pool_candidatas = rojas_pregatillo or rojas_expansion or etapa1_rows

    def rank_key(item: Dict[str, Any]) -> Tuple[float, float, float]:
        al_str = str(item.get("alineacion_5m") or "0/4")
        al_num = safe_float(al_str.split("/")[0], 0.0)
        vol_m = safe_float(item.get("vol_5m_mult"), 1.0)
        taker = safe_float(item.get("taker_buy_pct"), 50.0)
        return (al_num, vol_m, taker)

    ranked = sorted(pool_candidatas, key=rank_key, reverse=True)
    principal = ranked[0] if ranked else None
    relevos = ranked[1:5] if len(ranked) > 1 else []

    payload = {
        "actualizado_utc": datetime.now(timezone.utc).isoformat(),
        "actualizado_art": ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"),
        "modo_operativo": "SPOT_SIN_APALANCAMIENTO",
        "moneda_principal": principal,
        "relevos": relevos,
        "total_candidatas": len(ranked),
    }
    escribir_json_atomico(pase_path, payload)
    return payload


def escribir_matriz_excel_5_hojas(
    matriz_path: Path,
    etapa1_rows: List[Dict[str, Any]],
    amarillas: List[Dict[str, Any]],
    rojas_expansion: List[Dict[str, Any]],
    rojas_pregatillo: List[Dict[str, Any]],
    pase_ia: Dict[str, Any],
) -> Path:
    """Escribe MATRIZ_CENTRAL_MAESTRA.xlsx con exactamente 5 hojas limpias."""
    wb = openpyxl.Workbook()
    # Eliminar hoja por defecto tras crear las 5 hojas limpias
    default_ws = wb.active

    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")

    # Hoja 0: 0_RESUMEN_EJECUTIVO
    ws0 = wb.create_sheet(title="0_RESUMEN_EJECUTIVO")
    ws0.append(["MATRIZ CENTRAL MAESTRA — RESUMEN EJECUTIVO", ts_art])
    ws0.append(["Métrica", "Valor"])
    ws0.append(["Candidatas Pool Verde / Etapa 1", len(etapa1_rows)])
    ws0.append(["Candidatas Etapa 2 Amarillas", len(amarillas)])
    ws0.append(["Candidatas Etapa 3 Rojas Expansión", len(rojas_expansion)])
    ws0.append(["Candidatas Etapa 4 Rojas Pregatillo", len(rojas_pregatillo)])
    mp = pase_ia.get("moneda_principal") or {}
    ws0.append(["Moneda Principal Pase IA", mp.get("moneda", "-")])
    ws0.append(["Relevos Listos", ", ".join(str(x.get("moneda", "")) for x in pase_ia.get("relevos", [])) or "-"])

    # Hoja 1: 1_POOL_VERDE_ACUMULATIVO
    ws1 = wb.create_sheet(title="1_POOL_VERDE_ACUMULATIVO")
    ws1.append(["Moneda", "Symbol", "Precio ($)", "Var 24h (%)", "Alineación 5m", "BB 1H (%)", "Vol 5m Mult", "Taker Buy (%)", "Dashboard URL"])
    for r in etapa1_rows:
        ws1.append([
            r["moneda"], r["symbol"], r["precio"], r["var_24h_pct"],
            r["alineacion_5m"], r["bb_1h"], r["vol_5m_mult"], r["taker_buy_pct"], r["dashboard_url"]
        ])

    # Hoja 2: 2_ETAPA2_AMARILLAS_SEGUIMIENTO
    ws2 = wb.create_sheet(title="2_ETAPA2_AMARILLAS_SEGUIMIENTO")
    ws2.append(["Moneda", "Symbol", "Precio ($)", "Var 24h (%)", "Alineación 5m", "BB 1H (%)", "Vol 5m Mult", "Taker Buy (%)", "Dashboard URL"])
    for r in amarillas:
        ws2.append([
            r["moneda"], r["symbol"], r["precio"], r["var_24h_pct"],
            r["alineacion_5m"], r["bb_1h"], r["vol_5m_mult"], r["taker_buy_pct"], r["dashboard_url"]
        ])

    # Hoja 3: 3_ETAPA3_ROJAS_EXPANSION
    ws3 = wb.create_sheet(title="3_ETAPA3_ROJAS_EXPANSION")
    ws3.append(["Moneda", "Symbol", "Precio ($)", "Var 24h (%)", "Alineación 5m", "BB 1H (%)", "Vol 5m Mult", "Taker Buy (%)", "Dashboard URL"])
    for r in rojas_expansion:
        ws3.append([
            r["moneda"], r["symbol"], r["precio"], r["var_24h_pct"],
            r["alineacion_5m"], r["bb_1h"], r["vol_5m_mult"], r["taker_buy_pct"], r["dashboard_url"]
        ])

    # Hoja 4: 4_ETAPA4_ROJAS_PREGATILLO
    ws4 = wb.create_sheet(title="4_ETAPA4_ROJAS_PREGATILLO")
    ws4.append(["Moneda", "Symbol", "Precio ($)", "Var 24h (%)", "Alineación 5m", "BB 1H (%)", "Vol 5m Mult", "Taker Buy (%)", "Stop Loss", "TP1", "Dashboard URL"])
    for r in rojas_pregatillo:
        ws4.append([
            r["moneda"], r["symbol"], r["precio"], r["var_24h_pct"],
            r["alineacion_5m"], r["bb_1h"], r["vol_5m_mult"], r["taker_buy_pct"],
            r.get("stop_loss", 0.0), r.get("tp1", 0.0), r["dashboard_url"]
        ])

    if default_ws and default_ws.title in wb.sheetnames and len(wb.sheetnames) > 5:
        wb.remove(default_ws)

    assert len(wb.sheetnames) == 5, f"Se esperaban 5 hojas limpias y se generaron {len(wb.sheetnames)}"
    wb.save(matriz_path)
    return matriz_path


def construir_mensaje_matriz(
    pase_ia: Dict[str, Any],
    etapa1_rows: List[Dict[str, Any]],
    rojas_pregatillo: List[Dict[str, Any]],
) -> str:
    ts = ahora_art().strftime("%Y-%m-%d %H:%M ART")
    mp = pase_ia.get("moneda_principal") or {}
    relevos = pase_ia.get("relevos") or []
    lines = [
        f"🧭 MATRIZ CENTRAL SINCRONIZADA • {ts}",
        f"• Pool Verde / Etapa 1: {len(etapa1_rows)} monedas | Pregatillo Etapa 4: {len(rojas_pregatillo)}",
    ]
    if mp:
        lines.append(
            f"• Principal Pase IA: {mp.get('moneda')} ({mp.get('alineacion_5m', '0/4')} | BB1H {mp.get('bb_1h', 0)}% | Vol5m {mp.get('vol_5m_mult', 1)}x | Taker {mp.get('taker_buy_pct', 50)}%)"
        )
    if relevos:
        rel_str = ", ".join(f"{r.get('moneda')} ({r.get('alineacion_5m', '0/4')})" for r in relevos)
        lines.append(f"• Relevos: {rel_str}")
    return "\n".join(lines)


def ejecutar_ciclo(
    state_json: Path = DEFAULT_STATE_JSON,
    signals_json: Path = DEFAULT_SIGNALS_JSON,
    v12_xlsx: Path = DEFAULT_V12_EXCEL,
    cazador_xlsx: Path = DEFAULT_CAZADOR_EXCEL,
    matriz_xlsx: Path = DEFAULT_MATRIZ_XLSX,
    hist_verde_json: Path = DEFAULT_HIST_VERDE_JSON,
    pase_ia_json: Path = DEFAULT_PASE_IA_JSON,
    chat_id: str = DEFAULT_CHAT_ID,
    topic_id: Optional[int] = DEFAULT_TOPIC_ID,
    use_telegram: bool = True,
    dry_run: bool = False,
) -> Path:
    telemetria, cadena_v12 = cargar_estado_y_cadena(state_json, signals_json)
    etapa1_rows = cargar_etapa_1(v12_xlsx, cazador_xlsx, telemetria)
    amarillas, rojas_expansion, rojas_pregatillo = cargar_etapa_2(v12_xlsx, telemetria, cadena_v12)

    if dry_run:
        pase_ia = construir_y_guardar_pase_trader_ia(Path(tempfile.gettempdir()) / "pase_trader_ia_preview.json", rojas_pregatillo, rojas_expansion, etapa1_rows)
        msg = construir_mensaje_matriz(pase_ia, etapa1_rows, rojas_pregatillo)
        logger.info("[dry-run] Matriz lista (%d E1 / %d Amarillas / %d Exp / %d Pregatillo):\n%s",
                    len(etapa1_rows), len(amarillas), len(rojas_expansion), len(rojas_pregatillo), msg)
        return matriz_xlsx

    actualizar_historial_pool_verde(hist_verde_json, etapa1_rows)
    pase_ia = construir_y_guardar_pase_trader_ia(pase_ia_json, rojas_pregatillo, rojas_expansion, etapa1_rows)
    escribir_matriz_excel_5_hojas(matriz_xlsx, etapa1_rows, amarillas, rojas_expansion, rojas_pregatillo, pase_ia)
    logger.info("Actualizados %s, %s y %s (5 hojas limpias).", matriz_xlsx.name, hist_verde_json.name, pase_ia_json.name)

    msg = construir_mensaje_matriz(pase_ia, etapa1_rows, rojas_pregatillo)
    if use_telegram:
        tg_token = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
        tg_chat_raw = os.getenv("TELEGRAM_CHAT_ID", chat_id).strip() or chat_id
        resolved_chat, resolved_topic = parse_telegram_target(tg_chat_raw, topic_id)
        if tg_token and resolved_chat:
            try:
                send_telegram_message(tg_token, resolved_chat, resolved_topic, msg)
                logger.info("Resumen de Matriz enviado a Telegram (%s / topic %s).", resolved_chat, resolved_topic)
            except Exception as exc:
                logger.warning("No se pudo enviar mensaje a Telegram en Matriz: %s", exc)
        else:
            logger.info("TELEGRAM_BOT_TOKEN no configurado; resumen:\n%s", msg)

    return matriz_xlsx


def parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Matriz Central Unificada Sincronizada")
    parser.add_argument("--state-json", type=Path, default=DEFAULT_STATE_JSON)
    parser.add_argument("--signals-json", type=Path, default=DEFAULT_SIGNALS_JSON)
    parser.add_argument("--v12-excel", type=Path, default=DEFAULT_V12_EXCEL)
    parser.add_argument("--cazador-excel", type=Path, default=DEFAULT_CAZADOR_EXCEL)
    parser.add_argument("--matriz-excel", type=Path, default=DEFAULT_MATRIZ_XLSX)
    parser.add_argument("--hist-verde", type=Path, default=DEFAULT_HIST_VERDE_JSON)
    parser.add_argument("--pase-ia", type=Path, default=DEFAULT_PASE_IA_JSON)
    parser.add_argument("--chat-id", type=str, default=DEFAULT_CHAT_ID)
    parser.add_argument("--topic-id", "--thread-id", dest="topic_id", type=int, default=DEFAULT_TOPIC_ID)
    parser.add_argument("--interval-min", type=float, default=15.0)
    parser.add_argument("--once", action="store_true")
    parser.add_argument("--no-telegram", action="store_true")
    parser.add_argument("--dry-run", action="store_true")
    return parser.parse_args(argv)


def main(argv: Optional[List[str]] = None) -> None:
    args = parse_args(argv)
    if args.once or args.dry_run:
        ejecutar_ciclo(
            state_json=args.state_json,
            signals_json=args.signals_json,
            v12_xlsx=args.v12_excel,
            cazador_xlsx=args.cazador_excel,
            matriz_xlsx=args.matriz_excel,
            hist_verde_json=args.hist_verde,
            pase_ia_json=args.pase_ia,
            chat_id=args.chat_id,
            topic_id=args.topic_id,
            use_telegram=not args.no_telegram,
            dry_run=args.dry_run,
        )
    else:
        sleep_s = int(max(1.0, args.interval_min) * 60)
        while True:
            try:
                ejecutar_ciclo(
                    state_json=args.state_json,
                    signals_json=args.signals_json,
                    v12_xlsx=args.v12_excel,
                    cazador_xlsx=args.cazador_excel,
                    matriz_xlsx=args.matriz_excel,
                    hist_verde_json=args.hist_verde,
                    pase_ia_json=args.pase_ia,
                    chat_id=args.chat_id,
                    topic_id=args.topic_id,
                    use_telegram=not args.no_telegram,
                    dry_run=args.dry_run,
                )
            except Exception as exc:
                logger.error("Error en ciclo de Matriz Central: %s", exc)
            time.sleep(sleep_s)


if __name__ == "__main__":
    main()
