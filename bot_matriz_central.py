#!/usr/bin/env python3
"""
matriz_central_unificada_sincronizada.py (V6.8-CLEAN-MIRROR-CARRIL-VR)
---------------------------------------------------------------------
- Evoluciona de V6.7 a V6.8 cerrando todas las fallas de sincronización espejo e incorporando
  el Carril Rápido Verde -> Roja (`5C_VERDE_A_ROJA` + detección en vivo) dentro de la Matriz Central:
  1. Espejo 1:1 exacto de métricas técnicas (`bb_1h`, `alineacion_5m`, `vol_5m_mult`, `taker_buy_pct`,
     `ob_ratio`, `precio`, `var_24h_pct`, `stop_loss`, `tp1`) priorizando valores reales sobre
     valores neutros por defecto (`1.0` / `50.0`).
  2. Doble umbral de calidad 5m en Etapa 4 (`clasificar_bloques_ab`):
     - `BLOQUE B • TRADER 5M (GATILLO ACTIVO)`: `BB 1H <= 6.5%`, `Alineación 5m >= 2/4`,
       `Vol 5m >= 1.5x`, `Taker Buy >= 60.0%` y `Var 24h <= +12.0%`.
     - `BLOQUE A • JEFE/ASISTENTE (PRE-GATILLO VIGILANCIA)`: `BB 1H <= 6.5%`, `Vol 5m >= 1.5x` y
       `Taker Buy >= 52.0%`.
     - `BLOQUE A • JEFE/ASISTENTE (CAJA COMPRIMIDA)`: compresión válida (`BB 1H <= 8.5%`) aún sin
       flujo comprador confirmado (filtra falsos picos con `Taker Buy < 52%`).
  3. Carril Rápido Verde -> Roja (`5_CARRIL_VERDE_A_ROJA` en Excel + promoción automática a Etapa 4):
     - Lee `5C_VERDE_A_ROJA` del libro de auditoría y detecta monedas en Verde/Amarilla que comprimen
       (`BB 1H <= 6.5%`, `Var 24h` entre `-5%` y `+8%`, `OB Ratio >= 1.5` o historial `VERDE -> ROJA DIRECTA`)
       para inyectarlas como opción de Pre-Gatillo en Etapa 4 y listarlas en su propia pestaña del Excel.
  4. Deduplicación estricta entre Etapas 2, 3 y 4, y separación en `3_ETAPA3_ROJAS_EXPANSION` entre
     expansión temprana (`Var 24h < +15%`) y ya extendidas (`Var 24h >= +15%`).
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
from typing import Any, Dict, List, Optional, Set, Tuple
from urllib.parse import quote

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import pandas as pd

try:
    from zoneinfo import ZoneInfo

    ART_TZ = ZoneInfo("America/Argentina/Buenos_Aires")
except Exception:
    ART_TZ = timezone.utc

DEFAULT_STATE_JSON = Path(os.getenv("STATE_JSON_PATH", "estado_alertas_cripto.json").strip())
DEFAULT_SIGNALS_JSON = Path(os.getenv("SIGNALS_JSON_PATH", "senales_en_vivo.json").strip())
DEFAULT_V13_EXCEL = Path(
    os.getenv(
        "AUDIT_EXCEL_PATH",
        "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v13_MATRIZ_CENTRAL.xlsx",
    ).strip()
)
DEFAULT_CAZADOR_EXCEL = Path(os.getenv("CAZADOR_EXCEL_PATH", "HISTORICO_CAZADOR_TACTICO.xlsx").strip())
DEFAULT_MATRIZ_XLSX = Path(os.getenv("MATRIZ_EXCEL_PATH", "MATRIZ_CENTRAL_MAESTRA.xlsx").strip())
DEFAULT_HIST_VERDE_JSON = Path(os.getenv("HISTORIAL_POOL_VERDE_PATH", "historial_pool_verde.json").strip())
DEFAULT_PASE_IA_JSON = Path(os.getenv("PASE_TRADER_IA_PATH", "pase_trader_ia.json").strip())
DEFAULT_CHAT_ID = os.getenv("TELEGRAM_CHAT_ID", "-1003937091631").strip() or "-1003937091631"
_raw_topic = os.getenv("TELEGRAM_TOPIC_ID", os.getenv("TELEGRAM_THREAD_ID", "33812")).strip()
DEFAULT_TOPIC_ID: Optional[int] = int(_raw_topic) if _raw_topic.isdigit() else 33812
DASHBOARD_BASE_URL = os.getenv("DASHBOARD_BASE_URL", "https://gregarious-frangollo-0346c5.netlify.app/").strip()

EXCLUDED_HIGH_CAP: Set[str] = {
    "BTC",
    "ETH",
    "BNB",
    "SOL",
    "QNT",
    "MSTRB",
    "COMP",
    "USDT",
    "USDC",
    "FDUSD",
    "TUSD",
    "BUSD",
    "DAI",
    "USDE",
    "XUSD",
    "EUR",
}

EXCLUDED_SYNTHETIC_B: Set[str] = {
    "SOXLB",
    "NVDAB",
    "QQQB",
    "TSLAB",
    "TSMB",
    "EWYB",
    "BNCB",
    "ANTB",
    "INTCB",
    "MSTRB",
    "GOOGLB",
    "CRWDB",
    "CYPHB",
    "DRAMB",
    "BEB",
    "SNDKB",
}

VALID_TICKER_RE = re.compile(r"^[A-Z0-9]{2,15}$")

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] [matriz_central_v68] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("matriz_central_v68")


def ahora_art() -> datetime:
    return datetime.now(ART_TZ)


def safe_float(val: Any, default: float = 0.0) -> float:
    if val is None:
        return default
    if isinstance(val, (int, float)):
        fval = float(val)
        return fval if not (math.isnan(fval) or math.isinf(fval)) else default
    s = str(val).strip()
    if not s or s in ("-", "N/A", "NAN", "None", "null", "—", "nan", "NaN"):
        return default
    s = s.replace(",", "").replace("%", "").replace("$", "").strip()
    try:
        fval = float(s)
        return fval if not (math.isnan(fval) or math.isinf(fval)) else default
    except Exception:
        return default


def safe_int(val: Any, default: int = 0) -> int:
    return int(round(safe_float(val, float(default))))


def normalize_color(raw: Any) -> str:
    s = str(raw or "").strip().upper()
    if not s or s in ("-", "0", "NAN", "NONE", "NULL"):
        return ""
    if "VERDE" in s or "🟢" in s:
        return "VERDE"
    if "AMARILL" in s or "🟡" in s:
        return "AMARILLO"
    if "ROJ" in s or "🔴" in s:
        return "ROJO"
    return s


def normalize_coin(raw: Any) -> str:
    s = str(raw or "").strip().upper()
    if not s or s in ("NAN", "NONE", "NULL", "-", "0", "MONEDA", "TICKER", "SYMBOL"):
        return ""
    if s.endswith("USDT") and len(s) > 4:
        s = s[:-4]
    s = s.strip()
    if not VALID_TICKER_RE.match(s):
        return ""
    if s in EXCLUDED_HIGH_CAP or s in EXCLUDED_SYNTHETIC_B:
        return ""
    return s


def is_valid_date_str(raw: Any) -> bool:
    s = str(raw or "").strip()
    if not s or s in ("-", "0", "NAN", "None", "null", "Fuera de radar previo", "SIN_RUTA_RADAR"):
        return False
    return bool(re.match(r"^\d{4}-\d{2}-\d{2}", s))


def fmt_price(p: float) -> str:
    if p <= 0:
        return "$0.00000"
    if p < 0.01:
        return f"${p:.6f}"
    if p < 1.0:
        return f"${p:.5f}"
    return f"${p:.4f}"


def parse_align_ratio(al_str: Any) -> float:
    s = str(al_str or "").strip()
    m = re.match(r"^(\d+(?:\.\d+)?)\s*/\s*(\d+(?:\.\d+)?)$", s)
    if m:
        num = safe_float(m.group(1), 0.0)
        den = max(1.0, safe_float(m.group(2), 4.0))
        return num / den
    return 0.25


def calcular_potencial_subida(
    precio: float,
    var_24h: float,
    al_5m: str,
    bb_1h: float,
    vol_5m: float,
    taker: float,
    max_sub_hist: float = 0.0,
    wins_8pct: int = 0,
    reps_caz: int = 0,
) -> float:
    comp_hist = min(15.0, wins_8pct * 3.0) + min(10.0, max(0.0, max_sub_hist) * 0.12)
    taker_pts = max(0.0, min(10.0, (taker - 45.0) * 0.35))
    vol_pts = max(0.0, min(8.0, (vol_5m - 0.5) * 2.0))
    al_pts = parse_align_ratio(al_5m) * 7.0
    comp_flow = taker_pts + vol_pts + al_pts

    if 0.0 < bb_1h <= 6.5:
        bb_pts = 12.0
    elif 6.5 < bb_1h <= 12.0:
        bb_pts = 7.0
    else:
        bb_pts = 3.0
    var_pts = max(-4.0, min(8.0, var_24h * 0.45))
    comp_struct = max(0.0, bb_pts + var_pts)

    comp_radar = min(15.0, reps_caz * 0.45)
    comp_exec = 15.0 if precio > 0 else 5.0
    total = comp_hist + comp_flow + comp_struct + comp_radar + comp_exec
    return round(max(5.0, min(99.5, total)), 1)


def calcular_potencial_pregatillo(
    al_5m: str,
    bb_1h: float,
    vol_5m: float,
    taker: float,
    riesgo_pct: float = -3.5,
    tp1_pct: float = 15.5,
    wins_8pct: int = 0,
    var_24h: float = 0.0,
    es_carril_vr: bool = False,
) -> float:
    if 0.0 < bb_1h <= 5.0:
        comp_pts = 22.0 + max(0.0, (5.0 - bb_1h) * 0.8)
    elif 5.0 < bb_1h <= 8.5:
        comp_pts = 16.0 + max(0.0, (8.5 - bb_1h) * 1.1)
    elif 8.5 < bb_1h <= 12.0:
        comp_pts = 11.0 + max(0.0, (12.0 - bb_1h) * 1.0)
    else:
        comp_pts = 6.0

    al_pts = parse_align_ratio(al_5m) * 24.0
    # Penaliza picos de volumen sin compra real (taker < 50%) para evitar falsos positivos como MOVE/STEEM
    if taker >= 50.0:
        taker_pts = min(20.0, (taker - 45.0) * 0.65)
        vol_pts = min(16.0, min(vol_5m, 20.0) * 1.1)
    else:
        taker_pts = max(-8.0, (taker - 50.0) * 0.25)
        vol_pts = min(4.0, min(vol_5m, 5.0) * 0.4)

    rr_ratio = abs(tp1_pct / riesgo_pct) if abs(riesgo_pct) > 0.1 else 2.5
    rr_pts = min(10.0, max(2.0, rr_ratio * 2.0)) + min(6.0, wins_8pct * 2.0)
    mom_fine = max(-1.5, min(2.5, var_24h * 0.25))
    vr_bonus = 3.5 if es_carril_vr else 0.0

    total = comp_pts + al_pts + taker_pts + vol_pts + rr_pts + mom_fine + vr_bonus
    return round(max(5.0, min(99.9, total)), 1)


def clasificar_bloques_ab(
    bb_1h: float,
    al_5m: str,
    vol_5m: float,
    taker: float,
    pot_pg: float,
    var_24h: float = 0.0,
) -> Tuple[str, str, str]:
    """
    Doble umbral de calidad 5m:
    - BLOQUE B (Gatillo Activo): BB 1H <= 6.5%, Alineación 5m >= 2/4 (0.50), Vol 5m >= 1.5x,
      Taker Buy >= 60.0% y Var 24h <= +12.0% (evita entrar tarde en monedas ya estiradas).
    - BLOQUE A (Pre-Gatillo Vigilancia): BB 1H <= 6.5%, Vol 5m >= 1.5x y Taker Buy >= 52.0%.
    - BLOQUE A (Caja Comprimida): BB 1H <= 8.5% esperando confirmación de flujo comprador (Taker >= 52%).
    """
    al_ratio = parse_align_ratio(al_5m)
    if 0.0 < bb_1h <= 5.5:
        comp_lbl = "COMPRESIÓN EXTREMA (P1)"
    elif 5.5 < bb_1h <= 9.0:
        comp_lbl = "COMPRESIÓN ALTA (P2)"
    elif 9.0 < bb_1h <= 13.0:
        comp_lbl = "COMPRESIÓN MEDIA (P3)"
    else:
        comp_lbl = "EXPANSIÓN / VIGILANCIA"

    no_estirada = var_24h <= 12.0
    if (0.0 < bb_1h <= 6.5) and al_ratio >= 0.50 and vol_5m >= 1.5 and taker >= 60.0 and no_estirada:
        bloque_tag = "BLOQUE B • TRADER 5M (GATILLO ACTIVO)"
        trader_lbl = "DISPARO SPOT 5M • SL/TP1 LISTOS"
    elif (0.0 < bb_1h <= 6.5) and vol_5m >= 1.5 and taker >= 52.0 and no_estirada:
        bloque_tag = "BLOQUE A • JEFE/ASISTENTE (PRE-GATILLO VIGILANCIA)"
        trader_lbl = "PRE-GATILLO 5M • VIGILAR CRUCE TAKER >=60%"
    elif (0.0 < bb_1h <= 8.5) or pot_pg >= 58.0:
        bloque_tag = "BLOQUE A • JEFE/ASISTENTE (CAJA COMPRIMIDA)"
        if vol_5m >= 1.5 and taker < 52.0:
            trader_lbl = "EN CAJA • VOLUMEN SIN DEMANDA (TAKER <52%)"
        else:
            trader_lbl = "EN CAJA • ESPERAR FLUJO 5M"
    else:
        bloque_tag = "BLOQUE A • SEGUIMIENTO COMPRESIÓN"
        trader_lbl = "RADAR PASIVO • SIN GATILLO"

    return bloque_tag, comp_lbl, trader_lbl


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


def send_telegram_document(
    token: str,
    chat_id: str,
    topic_id: Optional[int],
    file_path: Path,
    caption: str = "",
    timeout: int = 25,
) -> bool:
    if not token or not chat_id or not file_path.exists():
        return False
    boundary = f"----MatrizCentralV68{int(time.time() * 1000)}"
    body = bytearray()
    fields: Dict[str, Any] = {"chat_id": chat_id}
    if topic_id is not None:
        fields["message_thread_id"] = topic_id
    if caption:
        fields["caption"] = caption[:1024]
    for k, v in fields.items():
        body.extend(f"--{boundary}\r\nContent-Disposition: form-data; name=\"{k}\"\r\n\r\n{v}\r\n".encode("utf-8"))
    file_bytes = file_path.read_bytes()
    body.extend(
        f"--{boundary}\r\nContent-Disposition: form-data; name=\"document\"; filename=\"{file_path.name}\"\r\n"
        f"Content-Type: application/vnd.openxmlformats-officedocument.spreadsheetml.sheet\r\n\r\n".encode("utf-8")
    )
    body.extend(file_bytes)
    body.extend(f"\r\n--{boundary}--\r\n".encode("utf-8"))
    req = urllib.request.Request(
        f"https://api.telegram.org/bot{token}/sendDocument",
        data=bytes(body),
        headers={"Content-Type": f"multipart/form-data; boundary={boundary}"},
        method="POST",
    )
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        resp.read()
    return True


def send_telegram_message(
    token: str,
    chat_id: str,
    topic_id: Optional[int],
    text: str,
    timeout: int = 20,
) -> bool:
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
    tf15 = item.get("timeframes", {}).get("15m", {}) if isinstance(item.get("timeframes"), dict) else {}
    tf1h = item.get("timeframes", {}).get("1h", {}) if isinstance(item.get("timeframes"), dict) else {}
    ob = item.get("libro_ordenes", {}) if isinstance(item.get("libro_ordenes"), dict) else {}

    precio = safe_float(
        item.get("precio")
        if item.get("precio") is not None
        else (item.get("precio_actual") if item.get("precio_actual") is not None else item.get("precio_inicial")),
        0.0,
    )
    var_24h = safe_float(
        item.get("cambio_24h_pct")
        if item.get("cambio_24h_pct") is not None
        else (item.get("var_24h_pct") if item.get("var_24h_pct") is not None else item.get("var_24h")),
        0.0,
    )

    bb_raw = item.get("bb_1h")
    if bb_raw is None:
        bb_raw = tf1h.get("bollinger", {}).get("width_pct") if isinstance(tf1h.get("bollinger"), dict) else None
    bb_1h = safe_float(bb_raw, 0.0)

    vol_raw = item.get("vol_5m_mult")
    if vol_raw is None:
        vol_raw = tf15.get("vol_ratio") or tf1h.get("vol_ratio") or item.get("vol_1h")
    vol_5m_mult = safe_float(vol_raw, 0.0)

    taker_raw = item.get("taker_buy_pct")
    if taker_raw is None:
        taker_raw = ob.get("taker_buy_pct") or item.get("taker_buy")
    if taker_raw is None and ob.get("imbalance_bid_ask") is not None:
        imb = safe_float(ob.get("imbalance_bid_ask"), 1.0)
        taker_raw = round(min(95.0, max(5.0, (imb / (1.0 + imb)) * 100.0)), 1)
    taker_buy_pct = safe_float(taker_raw, 0.0)
    ob_ratio = safe_float(item.get("ob_ratio") or ob.get("imbalance_bid_ask"), 0.0)

    al_raw = str(item.get("alineacion_5m") or "").strip()
    if not al_raw or al_raw in ("-", "N/A", "0/4", "nan", "None"):
        al_5m = ""
    else:
        al_5m = al_raw

    coin = normalize_coin(item.get("coin") or item.get("symbol") or item.get("moneda"))
    return {
        "precio": precio,
        "cambio_24h_pct": round(var_24h, 2),
        "alineacion_5m": al_5m,
        "bb_1h": round(bb_1h, 2),
        "vol_5m_mult": round(vol_5m_mult, 2),
        "taker_buy_pct": round(taker_buy_pct, 1),
        "ob_ratio": round(ob_ratio, 2),
        "dashboard_url": construir_dashboard_url(coin, precio, round(var_24h, 2)),
    }


def _resolver_libro_auditoria(v13_xlsx: Path) -> Optional[Path]:
    """Busca primero el libro v13 y si no existe en disco intenta respaldos v12."""
    if v13_xlsx and v13_xlsx.exists():
        return v13_xlsx
    for fallback_name in (
        "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v12_TESOROS_CICLO.xlsx",
        "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v12_TESOROS_CICLO (26).xlsx",
        "AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v12_TESOROS_CICLO (23).xlsx",
    ):
        fb = Path(fallback_name)
        if fb.exists():
            logger.info("No se halló %s; usando respaldo %s.", v13_xlsx.name, fb.name)
            return fb
    return None


def _leer_tabla_por_cabecera(xls: pd.ExcelFile, sheet_name: str, required_cols: Set[str], max_scan: int = 20) -> pd.DataFrame:
    """Detecta dinámicamente la fila de encabezado real para evitar filas desplazadas o títulos."""
    if sheet_name not in xls.sheet_names:
        return pd.DataFrame()
    raw_df = pd.read_excel(xls, sheet_name=sheet_name, header=None)
    header_idx: Optional[int] = None
    for idx in range(min(max_scan, len(raw_df))):
        vals = {str(x).strip() for x in raw_df.iloc[idx].values if pd.notna(x)}
        if required_cols.issubset(vals):
            header_idx = idx
            break
    if header_idx is None:
        return pd.DataFrame()
    df = pd.read_excel(xls, sheet_name=sheet_name, header=header_idx)
    df.columns = [str(c).strip() for c in df.columns]
    return df


def cargar_auditoria_espejo(audit_path: Optional[Path]) -> Dict[str, Any]:
    """
    Extrae un espejo limpio y auditado desde el libro maestro (v13/v12):
    - espejo_cazador: tickers oficiales en 10B_ESPEJO_CAZADOR_TACTICO
    - base_maestra: diccionario limpio de 1_BASE_MAESTRA_480 (normalizado y deduplicado)
    - verdes_limpios: monedas con entrada Verde válida
    - amarillas_hist: monedas en 4_AMARILLAS_ANALISIS
    - rojas_hist: monedas en 5_ROJAS_Y_COMPRIMIDAS
    - verde_a_roja_5c: monedas auditadas en 5C_VERDE_A_ROJA (Carril Rápido Verde -> Roja)
    - comprimidas_5b: monedas en 5B_COMPRIMIDAS_TRADER
    - pregatillo_6: monedas activas en 6_PREGATILLO_5M_CARRIL2
    """
    res: Dict[str, Any] = {
        "espejo_cazador": {},
        "base_maestra": {},
        "verdes_limpios": {},
        "amarillas_hist": {},
        "rojas_hist": {},
        "verde_a_roja_5c": {},
        "comprimidas_5b": {},
        "pregatillo_6": {},
    }
    if audit_path is None or not audit_path.exists():
        return res

    try:
        xls = pd.ExcelFile(audit_path)
    except Exception as exc:
        logger.warning("No se pudo abrir libro auditoría %s: %s", audit_path, exc)
        return res

    # 1. 10B_ESPEJO_CAZADOR_TACTICO
    df_10b = _leer_tabla_por_cabecera(xls, "10B_ESPEJO_CAZADOR_TACTICO", {"Moneda", "Reps_Cazador"})
    if not df_10b.empty:
        for _, row in df_10b.iterrows():
            coin = normalize_coin(row.get("Moneda"))
            if not coin:
                continue
            res["espejo_cazador"][coin] = {
                "moneda": coin,
                "reps_cazador": safe_int(row.get("Reps_Cazador"), 0),
                "veces_verde": safe_int(row.get("Veces_VERDE"), 0),
                "veces_amarilla": safe_int(row.get("Veces_AMARILLA"), 0),
                "veces_roja": safe_int(row.get("Veces_ROJA"), 0),
                "1ra_fecha_cazador": str(row.get("1ra_Fecha_Cazador") or "").strip(),
                "max_subida_pct": safe_float(row.get("Max_Subida_Pct"), 0.0),
                "estado_alineacion": str(row.get("Estado_Alineacion") or "").strip(),
            }

    # 2. 1_BASE_MAESTRA_480
    df_bm = _leer_tabla_por_cabecera(xls, "1_BASE_MAESTRA_480", {"Ticker", "En_Radar_PreExp", "Bloque_Actual"})
    if not df_bm.empty:
        for _, row in df_bm.iterrows():
            coin = normalize_coin(row.get("Ticker"))
            if not coin:
                continue
            en_radar = str(row.get("En_Radar_PreExp") or "").strip().upper() in ("SÍ", "SI", "YES", "1", "TRUE")
            bloque = normalize_color(row.get("Bloque_Actual"))
            f_verde = str(row.get("1ra_Fecha_Verde") or "").strip()
            f_caz = str(row.get("1ra_Fecha_Cazador") or "").strip()
            p_base_v = safe_float(row.get("Precio_Base_Verde"), 0.0)
            p_act = safe_float(row.get("Precio_Actual"), 0.0)
            apar = safe_int(row.get("Total_Apariciones"), 0)
            wins8 = safe_int(row.get("Wins_8Pct"), 0)
            max_sub = safe_float(row.get("Max_Subida_Hist_Pct"), 0.0)

            tiene_origen_limpio = (
                coin in res["espejo_cazador"]
                or is_valid_date_str(f_verde)
                or is_valid_date_str(f_caz)
                or (p_base_v > 0 and apar > 0)
            )
            if not en_radar or not tiene_origen_limpio:
                continue

            res["base_maestra"][coin] = {
                "moneda": coin,
                "bloque_actual": bloque or "VERDE",
                "estado_auditoria": str(row.get("Estado_Auditoria") or "").strip().upper(),
                "1ra_fecha_cazador": f_caz if is_valid_date_str(f_caz) else "",
                "1ra_fecha_verde": f_verde if is_valid_date_str(f_verde) else "",
                "ruta_colores": str(row.get("Ruta_Colores") or "").strip(),
                "total_apariciones": apar,
                "veces_en_roja": safe_int(row.get("Veces_en_Roja"), 0),
                "wins_8pct": wins8,
                "max_subida_hist_pct": max_sub,
                "precio_base_verde": p_base_v,
                "precio_actual": p_act,
                "ob_ratio": safe_float(row.get("OB_Ratio"), 0.0),
                "rsi_1h": safe_float(row.get("RSI_1H"), 0.0),
                "reps_cazador": res["espejo_cazador"].get(coin, {}).get("reps_cazador", apar),
            }

    # 3. 3_VERDES_ANALISIS
    df_v = _leer_tabla_por_cabecera(xls, "3_VERDES_ANALISIS", {"Ticker", "Ruta Colores", "Fecha Verde"})
    if not df_v.empty:
        for _, row in df_v.iterrows():
            coin = normalize_coin(row.get("Ticker"))
            if not coin:
                continue
            f_v = str(row.get("Fecha Verde") or "").strip()
            p_v = safe_float(row.get("Precio Verde ($)"), 0.0)
            p_a = safe_float(row.get("Precio Actual ($)"), 0.0)
            v24 = safe_float(row.get("Var 24h (%)"), 0.0)
            if abs(v24) <= 1.5 and v24 != 0.0 and "Var 24h (%)" in df_v.columns:
                v24 = round(v24 * 100.0, 2)
            if is_valid_date_str(f_v) or p_v > 0 or coin in res["espejo_cazador"]:
                res["verdes_limpios"][coin] = {
                    "moneda": coin,
                    "fecha_verde": f_v if is_valid_date_str(f_v) else "",
                    "ruta_colores": str(row.get("Ruta Colores") or "").strip(),
                    "estado": str(row.get("Estado") or "").strip().upper(),
                    "precio_verde": p_v,
                    "precio_actual": p_a,
                    "var_24h_pct": v24,
                }

    # 4. 4_AMARILLAS_ANALISIS
    df_am = _leer_tabla_por_cabecera(xls, "4_AMARILLAS_ANALISIS", {"Moneda", "Clasificacion_Historial"})
    if not df_am.empty:
        for _, row in df_am.iterrows():
            coin = normalize_coin(row.get("Moneda"))
            if not coin:
                continue
            res["amarillas_hist"][coin] = {
                "moneda": coin,
                "clasificacion": str(row.get("Clasificacion_Historial") or "").strip(),
                "paso_por_verde": str(row.get("Paso_Por_Verde_En_Cazador") or "").strip().upper(),
                "estado_resultado": str(row.get("Estado_Resultado") or "").strip().upper(),
            }

    # 5. 5_ROJAS_Y_COMPRIMIDAS
    df_rj = _leer_tabla_por_cabecera(xls, "5_ROJAS_Y_COMPRIMIDAS", {"Moneda", "Patron_Evolucion"})
    if not df_rj.empty:
        for _, row in df_rj.iterrows():
            coin = normalize_coin(row.get("Moneda"))
            if not coin:
                continue
            res["rojas_hist"][coin] = {
                "moneda": coin,
                "patron": str(row.get("Patron_Evolucion") or "").strip(),
                "accion": str(row.get("Accion_Operativa") or "").strip(),
                "estado_resultado": str(row.get("Estado_Resultado") or "").strip().upper(),
            }

    # 5C. 5C_VERDE_A_ROJA (Carril Rápido Verde -> Roja Directa vs Maduración Lenta)
    df_5c = _leer_tabla_por_cabecera(xls, "5C_VERDE_A_ROJA", {"Moneda", "Tipo_Recorrido_V_a_R"})
    if not df_5c.empty:
        for _, row in df_5c.iterrows():
            coin = normalize_coin(row.get("Moneda"))
            if not coin:
                continue
            tipo_rec = str(row.get("Tipo_Recorrido_V_a_R") or "").strip()
            paso_am = str(row.get("Paso_Por_Amarilla") or "").strip().upper()
            ret_max = safe_float(row.get("Retorno_Max_Pct"), 0.0)
            ret_act = safe_float(row.get("Retorno_Actual_Pct"), 0.0)
            win8 = str(row.get("Win_8Pct") or "").strip().upper() == "SI"
            win15 = str(row.get("Win_15_5Pct") or "").strip().upper() == "SI"
            detalle = str(row.get("Detalle_Autopsia_Del_Dia") or "").strip()
            es_directa = ("DIRECTA" in tipo_rec.upper()) or (paso_am == "NO")

            prev = res["verde_a_roja_5c"].get(coin)
            if prev is None:
                res["verde_a_roja_5c"][coin] = {
                    "moneda": coin,
                    "tipo_recorrido": tipo_rec,
                    "es_directa": es_directa,
                    "paso_amarilla": paso_am or ("NO" if es_directa else "SI"),
                    "retorno_max_pct": ret_max,
                    "retorno_actual_pct": ret_act,
                    "wins_8pct": 1 if win8 else 0,
                    "wins_15_5pct": 1 if win15 else 0,
                    "eventos_vr": 1,
                    "fecha_ref": str(row.get("Fecha_Referencia") or "").strip(),
                    "dias": max(1, safe_int(row.get("Cantidad_de_Dias"), 1)),
                    "detalle": detalle,
                }
            else:
                prev["eventos_vr"] += 1
                if es_directa:
                    prev["es_directa"] = True
                    prev["tipo_recorrido"] = tipo_rec
                    prev["paso_amarilla"] = "NO"
                if ret_max > prev["retorno_max_pct"]:
                    prev["retorno_max_pct"] = ret_max
                if win8:
                    prev["wins_8pct"] += 1
                if win15:
                    prev["wins_15_5pct"] += 1
                if detalle and len(detalle) > len(prev["detalle"]):
                    prev["detalle"] = detalle

    # 6. 5B_COMPRIMIDAS_TRADER
    df_5b = _leer_tabla_por_cabecera(xls, "5B_COMPRIMIDAS_TRADER", {"Moneda", "BB_Width_1H_Pct"})
    if not df_5b.empty:
        for _, row in df_5b.iterrows():
            coin = normalize_coin(row.get("Moneda"))
            if not coin:
                continue
            res["comprimidas_5b"][coin] = {
                "moneda": coin,
                "bb_1h": safe_float(row.get("BB_Width_1H_Pct"), 0.0),
                "indice_compresion": safe_float(row.get("Indice_Compresion"), 0.0),
                "urgencia_pct": safe_float(row.get("Urgencia_Pct"), 0.0),
                "precio": safe_float(row.get("Precio_Actual"), 0.0),
                "alineacion_5m": str(row.get("Alineacion_5m") or "").strip(),
                "vol_5m_mult": safe_float(row.get("Vol_5m_x"), 0.0),
                "ob_ratio": safe_float(row.get("OB_Ratio"), 0.0),
                "stop_loss": safe_float(row.get("SL_Sugerido"), 0.0),
                "tp1": safe_float(row.get("TP1_15_5_Pct"), 0.0),
                "dias": max(1, safe_int(row.get("Cantidad_de_Dias"), 1)),
            }

    # 7. 6_PREGATILLO_5M_CARRIL2 (Preserva valores exactos incluso si taker_buy_pct == 0)
    df_6 = _leer_tabla_por_cabecera(xls, "6_PREGATILLO_5M_CARRIL2", {"Moneda", "Precio Actual"})
    if not df_6.empty:
        for _, row in df_6.iterrows():
            raw_m = str(row.get("Moneda") or "").strip()
            if raw_m.upper().startswith("2."):
                break
            coin = normalize_coin(raw_m)
            if not coin:
                continue
            raw_taker = row.get("Taker Buy 5m %")
            has_taker = pd.notna(raw_taker) and str(raw_taker).strip() not in ("", "-", "N/A", "None")
            res["pregatillo_6"][coin] = {
                "moneda": coin,
                "precio": safe_float(row.get("Precio Actual"), 0.0),
                "bb_1h": safe_float(row.get("BB Width 1h %"), 0.0),
                "ob_ratio": safe_float(row.get("OB Ratio"), 0.0),
                "alineacion_5m": str(row.get("Alineación 5m") or "").strip(),
                "vol_5m_mult": safe_float(row.get("Vol Surge 5m"), 0.0),
                "taker_buy_pct": safe_float(raw_taker, 0.0) if has_taker else None,
                "estado_5m_hoja": str(row.get("Estado Pre-Gatillo 5m") or "").strip(),
                "stop_loss": safe_float(row.get("Stop Loss"), 0.0),
                "tp1": safe_float(row.get("TP1 (+15.5%)"), 0.0),
                "wins_8pct": safe_int(row.get("Wins_8Pct_Hist"), 0),
            }

    return res


def cargar_estado_y_cadena(
    state_path: Path, signals_path: Path
) -> Tuple[Dict[str, Dict[str, Any]], Dict[str, List[Dict[str, Any]]]]:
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
                    if not c:
                        continue
                    m_info = _extraer_metricas_item(entry)
                    m_info["coin"] = c
                    m_info["symbol"] = f"{c}USDT"
                    if "bloque" in entry or "color" in entry or "estado" in entry:
                        m_info["bloque_vivo"] = normalize_color(
                            entry.get("bloque") or entry.get("color") or entry.get("estado")
                        )
                    telemetria[c] = m_info

            c_node = data.get("cadena_v13") if isinstance(data.get("cadena_v13"), dict) else data.get("cadena_v12")
            if isinstance(c_node, dict):
                for sec in ("pregatillo_5m", "comprimidas", "ganadoras_hoy"):
                    lst = c_node.get(sec)
                    if isinstance(lst, list):
                        norm_lst: List[Dict[str, Any]] = []
                        seen_sec: Set[str] = set()
                        for entry in lst:
                            if not isinstance(entry, dict):
                                continue
                            c = normalize_coin(entry.get("coin") or entry.get("symbol") or entry.get("moneda"))
                            if not c or c in seen_sec:
                                continue
                            seen_sec.add(c)
                            m_info = _extraer_metricas_item(entry)
                            m_info["coin"] = c
                            m_info["symbol"] = f"{c}USDT"
                            for extra_k in (
                                "stop_loss",
                                "tp1",
                                "estado_cazador",
                                "precio_inicial",
                                "subida_hoy_pct",
                                "max_subida_hoy_pct",
                            ):
                                if extra_k in entry:
                                    m_info[extra_k] = entry[extra_k]
                            norm_lst.append(m_info)
                            if c not in telemetria:
                                telemetria[c] = dict(m_info)
                            else:
                                for mk in ("alineacion_5m", "bb_1h", "vol_5m_mult", "taker_buy_pct", "dashboard_url"):
                                    if telemetria[c].get(mk) in (None, "", 0, 0.0, "0/4") and m_info.get(mk) not in (
                                        None,
                                        "",
                                        0,
                                        0.0,
                                        "0/4",
                                    ):
                                        telemetria[c][mk] = m_info[mk]
                        if norm_lst:
                            cadena[sec] = norm_lst

    return telemetria, cadena


def _fusionar_metricas_espejo(
    coin: str,
    tel: Optional[Dict[str, Any]],
    bm: Optional[Dict[str, Any]],
    v_det: Optional[Dict[str, Any]],
    c5b: Optional[Dict[str, Any]],
    pg6: Optional[Dict[str, Any]],
    caz: Optional[Dict[str, Any]],
    vr5c: Optional[Dict[str, Any]] = None,
) -> Dict[str, Any]:
    """
    Combina todas las fuentes disponibles en un único registro espejo consistente para cada moneda,
    evitando que valores neutros (1.0 / 50.0) pisen métricas reales de 6_PREGATILLO_5M_CARRIL2 o 5B.
    """
    tel = tel or {}
    bm = bm or {}
    v_det = v_det or {}
    c5b = c5b or {}
    pg6 = pg6 or {}
    caz = caz or {}
    vr5c = vr5c or {}

    precio = (
        safe_float(tel.get("precio"), 0.0)
        or safe_float(pg6.get("precio"), 0.0)
        or safe_float(c5b.get("precio"), 0.0)
        or safe_float(bm.get("precio_actual"), 0.0)
        or safe_float(v_det.get("precio_actual"), 0.0)
        or safe_float(bm.get("precio_base_verde"), 0.0)
        or safe_float(v_det.get("precio_verde"), 0.0)
    )
    var_24h = (
        safe_float(tel.get("cambio_24h_pct"), 0.0)
        if tel.get("cambio_24h_pct") not in (None, 0, 0.0)
        else safe_float(v_det.get("var_24h_pct"), 0.0)
    )
    bb_1h = (
        safe_float(tel.get("bb_1h"), 0.0)
        or safe_float(pg6.get("bb_1h"), 0.0)
        or safe_float(c5b.get("bb_1h"), 0.0)
    )

    # Prioriza vol_5m real sobre el neutro 1.0
    vol_tel = safe_float(tel.get("vol_5m_mult"), 0.0)
    vol_pg6 = safe_float(pg6.get("vol_5m_mult"), 0.0)
    vol_c5b = safe_float(c5b.get("vol_5m_mult"), 0.0)
    if vol_tel > 0 and vol_tel != 1.0:
        vol_5m = vol_tel
    elif vol_pg6 > 0:
        vol_5m = vol_pg6
    elif vol_c5b > 0:
        vol_5m = vol_c5b
    elif vol_tel > 0:
        vol_5m = vol_tel
    else:
        vol_5m = 1.0

    # Prioriza taker_buy_pct real (incluyendo 0.0 real en pg6) sobre el neutro 50.0
    taker_tel = tel.get("taker_buy_pct")
    taker_pg6 = pg6.get("taker_buy_pct")
    if taker_tel is not None and safe_float(taker_tel, 50.0) != 50.0:
        taker = safe_float(taker_tel, 50.0)
    elif taker_pg6 is not None:
        taker = safe_float(taker_pg6, 50.0)
    elif taker_tel is not None:
        taker = safe_float(taker_tel, 50.0)
    else:
        taker = 50.0

    ob_ratio = (
        safe_float(tel.get("ob_ratio"), 0.0)
        or safe_float(pg6.get("ob_ratio"), 0.0)
        or safe_float(c5b.get("ob_ratio"), 0.0)
        or safe_float(bm.get("ob_ratio"), 0.0)
    )

    al_5m = ""
    for cand_al in (tel.get("alineacion_5m"), pg6.get("alineacion_5m"), c5b.get("alineacion_5m")):
        s_al = str(cand_al or "").strip()
        if s_al and s_al not in ("-", "N/A", "0/4", "nan", "None"):
            al_5m = s_al
            break
    if not al_5m:
        pts = 0
        if var_24h > 0:
            pts += 1
        if vol_5m >= 1.2:
            pts += 1
        if taker >= 52.0:
            pts += 1
        if 0.0 < bb_1h <= 12.0:
            pts += 1
        al_5m = f"{max(1, pts)}/4" if (precio > 0 or var_24h != 0) else "1/4"

    wins_8pct = max(
        safe_int(bm.get("wins_8pct"), 0),
        safe_int(pg6.get("wins_8pct"), 0),
        safe_int(vr5c.get("wins_8pct"), 0),
    )
    max_sub_hist = max(
        safe_float(bm.get("max_subida_hist_pct"), 0.0),
        safe_float(caz.get("max_subida_pct"), 0.0),
        safe_float(vr5c.get("retorno_max_pct"), 0.0),
    )
    reps_caz = max(safe_int(caz.get("reps_cazador"), 0), safe_int(bm.get("reps_cazador"), 0))
    dias = max(1, safe_int(c5b.get("dias"), safe_int(vr5c.get("dias"), 1)))

    pot_sub = calcular_potencial_subida(
        precio=precio,
        var_24h=round(var_24h, 2),
        al_5m=al_5m,
        bb_1h=round(bb_1h, 2),
        vol_5m=round(vol_5m, 2),
        taker=round(taker, 1),
        max_sub_hist=max_sub_hist,
        wins_8pct=wins_8pct,
        reps_caz=reps_caz,
    )

    return {
        "moneda": coin,
        "symbol": f"{coin}USDT",
        "precio": precio,
        "var_24h_pct": round(var_24h, 2),
        "alineacion_5m": al_5m,
        "bb_1h": round(bb_1h, 2),
        "vol_5m_mult": round(vol_5m, 2),
        "taker_buy_pct": round(taker, 1),
        "ob_ratio": round(ob_ratio, 2),
        "potencial_subida": pot_sub,
        "score": pot_sub,
        "wins_8pct": wins_8pct,
        "max_subida_hist_pct": max_sub_hist,
        "reps_cazador": reps_caz,
        "dias": dias,
        "dashboard_url": construir_dashboard_url(coin, precio, round(var_24h, 2)),
    }


def _evaluar_carril_verde_a_roja(
    coin: str,
    merged: Dict[str, Any],
    bm: Dict[str, Any],
    vr5c: Dict[str, Any],
    caz: Dict[str, Any],
) -> Tuple[bool, str, str]:
    """
    Evalúa si una moneda pertenece al Carril Rápido Verde -> Roja:
    - Criterio en vivo: BB 1H <= 6.5%, Var 24h entre -5% y +8%, OB Ratio >= 1.5 (o Taker >= 55%).
    - Criterio histórico auditado: registrada en 5C_VERDE_A_ROJA como VERDE -> ROJA DIRECTA.
    Retorna: (es_carril_rapido_vr, tipo_carril, motivo)
    """
    bb_1h = safe_float(merged.get("bb_1h"), 0.0)
    var_24h = safe_float(merged.get("var_24h_pct"), 0.0)
    ob_r = safe_float(merged.get("ob_ratio"), 0.0)
    taker = safe_float(merged.get("taker_buy_pct"), 50.0)
    ruta = str(bm.get("ruta_colores") or vr5c.get("tipo_recorrido") or "").strip()

    cond_vivo = (
        (0.0 < bb_1h <= 6.5)
        and (-5.0 <= var_24h <= 8.0)
        and (ob_r >= 1.5 or taker >= 55.0)
    )
    cond_hist_directa = bool(vr5c.get("es_directa")) or ("🟢->🔴" in ruta and "🟡" not in ruta)

    if cond_vivo and cond_hist_directa:
        return True, "CARRIL RÁPIDO V->R (VIVO + HISTÓRICO)", f"BB1H {bb_1h:.1f}% • OB {ob_r:.2f} • Salto Directo Auditado"
    if cond_vivo:
        return True, "CARRIL RÁPIDO V->R (COMPRESIÓN VIVA)", f"BB1H {bb_1h:.1f}% • Var24h {var_24h:+.1f}% • OB {ob_r:.2f}"
    if cond_hist_directa and (0.0 < bb_1h <= 8.5 or safe_float(merged.get("precio"), 0.0) > 0):
        return True, "CARRIL RÁPIDO V->R (PATRÓN DIRECTO)", f"{vr5c.get('tipo_recorrido') or ruta} • Max {safe_float(vr5c.get('retorno_max_pct'), 0.0):.1f}%"
    if vr5c:
        return False, "CARRIL LENTO (V->A->R MADURACIÓN)", f"{vr5c.get('tipo_recorrido') or ruta}"
    return False, "CARRIL LENTO (MADURACIÓN POOL)", f"BB1H {bb_1h:.1f}% • En seguimiento"


def construir_universo_espejo(
    v13_xlsx: Path,
    cazador_xlsx: Path,
    telemetria: Dict[str, Dict[str, Any]],
    cadena_v13: Dict[str, List[Dict[str, Any]]],
) -> Tuple[List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]], List[Dict[str, Any]]]:
    """
    Construye de forma unificada y sin duplicados ni contaminación las etapas operativas + Carril Verde->Roja:
    Retorna: (etapa1_rows, amarillas, rojas_expansion, rojas_pregatillo, carril_vr_rows)
    """
    audit_path = _resolver_libro_auditoria(v13_xlsx)
    aud = cargar_auditoria_espejo(audit_path)

    espejo_cazador: Dict[str, Dict[str, Any]] = aud["espejo_cazador"]
    base_maestra: Dict[str, Dict[str, Any]] = aud["base_maestra"]
    verdes_limpios: Dict[str, Dict[str, Any]] = aud["verdes_limpios"]
    amarillas_hist: Dict[str, Dict[str, Any]] = aud["amarillas_hist"]
    rojas_hist: Dict[str, Dict[str, Any]] = aud["rojas_hist"]
    verde_a_roja_5c: Dict[str, Dict[str, Any]] = aud["verde_a_roja_5c"]
    comprimidas_5b: Dict[str, Dict[str, Any]] = aud["comprimidas_5b"]
    pregatillo_6: Dict[str, Dict[str, Any]] = aud["pregatillo_6"]

    cazador_extra: Dict[str, Dict[str, Any]] = {}
    if cazador_xlsx and cazador_xlsx.exists():
        try:
            xls_c = pd.ExcelFile(cazador_xlsx)
            df_c = _leer_tabla_por_cabecera(xls_c, "3_REGISTRO_MAESTRO", {"Moneda"})
            for _, row in df_c.iterrows():
                coin = normalize_coin(row.get("Moneda"))
                if not coin:
                    continue
                p_ini = safe_float(row.get("Precio Inicial ($)"), 0.0)
                chg = safe_float(row.get("Var. 24h Detec. (%)"), 0.0)
                cat = normalize_color(row.get("Catalogación"))
                prev = cazador_extra.get(coin)
                if prev is None:
                    cazador_extra[coin] = {
                        "moneda": coin,
                        "precio": p_ini,
                        "var_24h_pct": chg,
                        "catalogacion": cat,
                        "reps_cazador": 1,
                    }
                else:
                    prev["reps_cazador"] += 1
                    if prev["precio"] <= 0 and p_ini > 0:
                        prev["precio"] = p_ini
        except Exception as exc:
            logger.warning("Error leyendo HISTORICO_CAZADOR_TACTICO: %s", exc)

    # --- ETAPA 1: POOL VERDE ACUMULATIVO ---
    pool_verde_map: Dict[str, Dict[str, Any]] = {}

    for coin, tel in telemetria.items():
        if not coin:
            continue
        merged = _fusionar_metricas_espejo(
            coin=coin,
            tel=tel,
            bm=base_maestra.get(coin),
            v_det=verdes_limpios.get(coin),
            c5b=comprimidas_5b.get(coin),
            pg6=pregatillo_6.get(coin),
            caz=espejo_cazador.get(coin) or cazador_extra.get(coin),
            vr5c=verde_a_roja_5c.get(coin),
        )
        merged["estado"] = "POOL_VERDE"
        merged["fuente"] = "LIVE_JSON+AUDITORIA"
        pool_verde_map[coin] = merged

    for coin, bm in base_maestra.items():
        if coin in pool_verde_map:
            continue
        if bm.get("bloque_actual", "") != "VERDE":
            continue
        merged = _fusionar_metricas_espejo(
            coin=coin,
            tel=None,
            bm=bm,
            v_det=verdes_limpios.get(coin),
            c5b=comprimidas_5b.get(coin),
            pg6=pregatillo_6.get(coin),
            caz=espejo_cazador.get(coin) or cazador_extra.get(coin),
            vr5c=verde_a_roja_5c.get(coin),
        )
        merged["estado"] = "POOL_VERDE"
        merged["fuente"] = "BASE_MAESTRA_VERDE"
        pool_verde_map[coin] = merged

    for coin in list(comprimidas_5b.keys()) + list(pregatillo_6.keys()):
        if coin in pool_verde_map:
            continue
        if coin not in espejo_cazador and coin not in base_maestra and coin not in telemetria:
            continue
        merged = _fusionar_metricas_espejo(
            coin=coin,
            tel=telemetria.get(coin),
            bm=base_maestra.get(coin),
            v_det=verdes_limpios.get(coin),
            c5b=comprimidas_5b.get(coin),
            pg6=pregatillo_6.get(coin),
            caz=espejo_cazador.get(coin) or cazador_extra.get(coin),
            vr5c=verde_a_roja_5c.get(coin),
        )
        merged["estado"] = "POOL_VERDE"
        merged["fuente"] = "COMPRIMIDA_AUDITADA"
        pool_verde_map[coin] = merged

    etapa1_rows = list(pool_verde_map.values())
    etapa1_rows.sort(
        key=lambda x: (
            0 if safe_float(x.get("precio"), 0.0) > 0 else 1,
            -safe_float(x.get("potencial_subida"), 0.0),
            -safe_float(x.get("var_24h_pct"), 0.0),
            str(x.get("moneda") or ""),
        )
    )

    # --- CARRIL RÁPIDO VERDE -> ROJA (5_CARRIL_VERDE_A_ROJA + PROMOCIÓN A ETAPA 4) ---
    carril_vr_rows: List[Dict[str, Any]] = []
    carril_vr_fast_coins: Set[str] = set()
    vr_universe: List[str] = []
    for c in list(verde_a_roja_5c.keys()) + list(pool_verde_map.keys()):
        if c and c not in vr_universe:
            vr_universe.append(c)

    for coin in vr_universe:
        vr5c = verde_a_roja_5c.get(coin, {})
        bm = base_maestra.get(coin, {})
        caz = espejo_cazador.get(coin) or cazador_extra.get(coin) or {}
        if not vr5c and coin not in pool_verde_map:
            continue
        merged = pool_verde_map.get(coin) or _fusionar_metricas_espejo(
            coin=coin,
            tel=telemetria.get(coin),
            bm=bm,
            v_det=verdes_limpios.get(coin),
            c5b=comprimidas_5b.get(coin),
            pg6=pregatillo_6.get(coin),
            caz=caz,
            vr5c=vr5c,
        )
        es_fast, tipo_carril, motivo = _evaluar_carril_verde_a_roja(coin, merged, bm, vr5c, caz)
        if not vr5c and not es_fast:
            continue
        precio = safe_float(merged.get("precio"), 0.0)
        bb_1h = safe_float(merged.get("bb_1h"), 0.0)
        var_24h = safe_float(merged.get("var_24h_pct"), 0.0)
        # Elegible como opción pre-gatillo si está comprimida viva o en radar vivo no estirado
        opcion_pg = es_fast and precio > 0 and (-5.0 <= var_24h <= 12.0) and (0.0 < bb_1h <= 8.5 or bb_1h == 0.0)
        if opcion_pg:
            carril_vr_fast_coins.add(coin)

        carril_vr_rows.append(
            {
                "moneda": coin,
                "symbol": f"{coin}USDT",
                "carril_vr": tipo_carril,
                "opcion_pregatillo": "SÍ • INYECTADA A E4" if opcion_pg else ("VIGILAR COMPRESIÓN" if es_fast else "NO (CARRIL LENTO)"),
                "tipo_recorrido": vr5c.get("tipo_recorrido") or bm.get("ruta_colores") or "VERDE -> ROJA",
                "retorno_max_hist_pct": round(safe_float(vr5c.get("retorno_max_pct"), merged.get("max_subida_hist_pct", 0.0)), 2),
                "wins_8pct": merged["wins_8pct"],
                "potencial_subida": merged["potencial_subida"],
                "precio": precio,
                "var_24h_pct": var_24h,
                "alineacion_5m": merged["alineacion_5m"],
                "bb_1h": bb_1h,
                "vol_5m_mult": merged["vol_5m_mult"],
                "taker_buy_pct": merged["taker_buy_pct"],
                "ob_ratio": merged["ob_ratio"],
                "motivo": motivo,
                "dashboard_url": merged["dashboard_url"],
                "_es_fast": 1 if es_fast else 0,
                "_opcion_pg": 1 if opcion_pg else 0,
            }
        )

    carril_vr_rows.sort(
        key=lambda x: (
            -x["_opcion_pg"],
            -x["_es_fast"],
            0 if safe_float(x.get("precio"), 0.0) > 0 else 1,
            -safe_float(x.get("retorno_max_hist_pct"), 0.0),
            -safe_float(x.get("potencial_subida"), 0.0),
            str(x.get("moneda") or ""),
        )
    )
    carril_vr_rows = carril_vr_rows[:40]

    # --- ETAPA 4: ROJAS COMPRIMIDAS & PRE-GATILLO 5M (BLOQUES A & B + CARRIL V->R) ---
    pregatillo_chain_map: Dict[str, Dict[str, Any]] = {}
    for item in cadena_v13.get("pregatillo_5m", []):
        c = normalize_coin(item.get("coin") or item.get("moneda"))
        if c:
            pregatillo_chain_map[c] = item

    rojas_pregatillo: List[Dict[str, Any]] = []
    seen_pg: Set[str] = set()

    ordered_pg_coins: List[str] = []
    for c in (
        list(pregatillo_6.keys())
        + list(comprimidas_5b.keys())
        + list(pregatillo_chain_map.keys())
        + [r["moneda"] for r in carril_vr_rows if r["_opcion_pg"] == 1]
    ):
        if c and c not in ordered_pg_coins:
            ordered_pg_coins.append(c)

    for c in ordered_pg_coins:
        if c in seen_pg:
            continue
        base_m = _fusionar_metricas_espejo(
            coin=c,
            tel=telemetria.get(c) or pregatillo_chain_map.get(c),
            bm=base_maestra.get(c),
            v_det=verdes_limpios.get(c),
            c5b=comprimidas_5b.get(c),
            pg6=pregatillo_6.get(c),
            caz=espejo_cazador.get(c) or cazador_extra.get(c),
            vr5c=verde_a_roja_5c.get(c),
        )
        pg6_item = pregatillo_6.get(c, {})
        c5b_item = comprimidas_5b.get(c, {})
        ch_item = pregatillo_chain_map.get(c, {})

        precio = base_m["precio"]
        sl_val = (
            safe_float(ch_item.get("stop_loss"), 0.0)
            or safe_float(pg6_item.get("stop_loss"), 0.0)
            or safe_float(c5b_item.get("stop_loss"), 0.0)
            or (round(precio * 0.965, 8) if precio > 0 else 0.0)
        )
        tp1_val = (
            safe_float(ch_item.get("tp1"), 0.0)
            or safe_float(pg6_item.get("tp1"), 0.0)
            or safe_float(c5b_item.get("tp1"), 0.0)
            or (round(precio * 1.155, 8) if precio > 0 else 0.0)
        )
        riesgo_pct = ((sl_val - precio) / precio * 100.0) if precio > 0 and sl_val > 0 else -3.5
        tp1_pct = ((tp1_val - precio) / precio * 100.0) if precio > 0 and tp1_val > 0 else 15.5
        es_vr = c in carril_vr_fast_coins or c in verde_a_roja_5c

        pot_pg = calcular_potencial_pregatillo(
            al_5m=base_m["alineacion_5m"],
            bb_1h=base_m["bb_1h"],
            vol_5m=base_m["vol_5m_mult"],
            taker=base_m["taker_buy_pct"],
            riesgo_pct=riesgo_pct,
            tp1_pct=tp1_pct,
            wins_8pct=base_m["wins_8pct"],
            var_24h=base_m["var_24h_pct"],
            es_carril_vr=es_vr,
        )
        bloque_ab, compresion_jefe, punteria_trader = clasificar_bloques_ab(
            bb_1h=base_m["bb_1h"],
            al_5m=base_m["alineacion_5m"],
            vol_5m=base_m["vol_5m_mult"],
            taker=base_m["taker_buy_pct"],
            pot_pg=pot_pg,
            var_24h=base_m["var_24h_pct"],
        )
        if c in carril_vr_fast_coins:
            compresion_jefe = f"{compresion_jefe} • V->R"

        rojas_pregatillo.append(
            {
                "moneda": c,
                "symbol": f"{c}USDT",
                "bloque_ab": bloque_ab,
                "compresion_jefe": compresion_jefe,
                "punteria_trader": punteria_trader,
                "precio": precio,
                "var_24h_pct": base_m["var_24h_pct"],
                "alineacion_5m": base_m["alineacion_5m"],
                "bb_1h": base_m["bb_1h"],
                "vol_5m_mult": base_m["vol_5m_mult"],
                "taker_buy_pct": base_m["taker_buy_pct"],
                "score": pot_pg,
                "potencial_subida": base_m["potencial_subida"],
                "gatillo": punteria_trader,
                "stop_loss": sl_val,
                "tp1": tp1_val,
                "dashboard_url": base_m["dashboard_url"],
                "_is_bloque_b": 1 if "BLOQUE B" in bloque_ab else 0,
            }
        )
        seen_pg.add(c)

    rojas_pregatillo.sort(
        key=lambda x: (
            -x["_is_bloque_b"],
            -safe_float(x.get("score"), 0.0),
            str(x.get("moneda") or ""),
        )
    )
    rojas_pregatillo = rojas_pregatillo[:25]
    pg_coins_final = {r["moneda"] for r in rojas_pregatillo}

    # --- ETAPA 2 (AMARILLAS) Y ETAPA 3 (ROJAS EXPANSIÓN) ---
    # Deduplicación estricta: ninguna moneda de Etapa 4 (pg_coins_final) se repite en Etapa 2 ni Etapa 3
    amarillas_map: Dict[str, Dict[str, Any]] = {}
    rojas_exp_map: Dict[str, Dict[str, Any]] = {}

    for coin, item in pool_verde_map.items():
        if coin in pg_coins_final:
            continue
        bm = base_maestra.get(coin, {})
        bloque_bm = bm.get("bloque_actual", "")
        var_24h = safe_float(item.get("var_24h_pct"), 0.0)
        vol_5m = safe_float(item.get("vol_5m_mult"), 1.0)
        precio = safe_float(item.get("precio"), 0.0)

        row_obj = {
            "moneda": coin,
            "symbol": f"{coin}USDT",
            "precio": precio,
            "var_24h_pct": var_24h,
            "alineacion_5m": item["alineacion_5m"],
            "bb_1h": item["bb_1h"],
            "vol_5m_mult": vol_5m,
            "taker_buy_pct": item["taker_buy_pct"],
            "score": item["potencial_subida"],
            "dashboard_url": item["dashboard_url"],
            "_estirada": 1 if var_24h >= 15.0 else 0,
        }

        if bloque_bm == "ROJO" or var_24h >= 15.0 or vol_5m >= 2.2:
            rojas_exp_map[coin] = row_obj
        elif bloque_bm == "AMARILLO" or coin in amarillas_hist or precio > 0:
            amarillas_map[coin] = row_obj

    for coin, bm in base_maestra.items():
        if coin in pg_coins_final or coin in amarillas_map or coin in rojas_exp_map:
            continue
        if bm.get("bloque_actual") == "AMARILLO":
            merged = _fusionar_metricas_espejo(
                coin=coin,
                tel=telemetria.get(coin),
                bm=bm,
                v_det=verdes_limpios.get(coin),
                c5b=comprimidas_5b.get(coin),
                pg6=pregatillo_6.get(coin),
                caz=espejo_cazador.get(coin) or cazador_extra.get(coin),
                vr5c=verde_a_roja_5c.get(coin),
            )
            amarillas_map[coin] = {
                "moneda": coin,
                "symbol": f"{coin}USDT",
                "precio": merged["precio"],
                "var_24h_pct": merged["var_24h_pct"],
                "alineacion_5m": merged["alineacion_5m"],
                "bb_1h": merged["bb_1h"],
                "vol_5m_mult": merged["vol_5m_mult"],
                "taker_buy_pct": merged["taker_buy_pct"],
                "score": merged["potencial_subida"],
                "dashboard_url": merged["dashboard_url"],
                "_estirada": 1 if merged["var_24h_pct"] >= 15.0 else 0,
            }

    amarillas = sorted(
        amarillas_map.values(),
        key=lambda x: (
            0 if safe_float(x.get("precio"), 0.0) > 0 else 1,
            -safe_float(x.get("score"), 0.0),
            str(x.get("moneda") or ""),
        ),
    )[:25]

    # En Etapa 3 Rojas Expansión priorizamos primero las que aún no se estiraron (+15%)
    rojas_expansion = sorted(
        rojas_exp_map.values(),
        key=lambda x: (
            0 if safe_float(x.get("precio"), 0.0) > 0 else 1,
            x.get("_estirada", 0),
            -safe_float(x.get("score"), 0.0),
            str(x.get("moneda") or ""),
        ),
    )[:25]

    return etapa1_rows, amarillas, rojas_expansion, rojas_pregatillo, carril_vr_rows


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

    prev_monedas: Dict[str, Any] = existing.get("monedas", {})
    monedas_hist: Dict[str, Any] = {}
    for raw_k, prev_v in prev_monedas.items():
        c = normalize_coin(raw_k)
        if c and isinstance(prev_v, dict):
            monedas_hist[c] = prev_v

    for r in etapa1_rows:
        c = normalize_coin(r.get("moneda"))
        if not c:
            continue
        prev = monedas_hist.get(c, {})
        apariciones = int(safe_float(prev.get("apariciones"), 0)) + 1
        primera_vista = prev.get("primera_vista_art") or ts_art
        dias_pool = max(safe_int(r.get("dias"), 1), min(30, apariciones))
        r["dias"] = dias_pool
        monedas_hist[c] = {
            "moneda": c,
            "symbol": f"{c}USDT",
            "apariciones": apariciones,
            "dias_pool": dias_pool,
            "primera_vista_art": primera_vista,
            "ultima_vista_art": ts_art,
            "ultimo_precio": r.get("precio", 0.0),
            "var_24h_pct": r.get("var_24h_pct", 0.0),
            "potencial_subida": r.get("potencial_subida", 0.0),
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
    carril_vr_rows: Optional[List[Dict[str, Any]]] = None,
) -> Dict[str, Any]:
    pool_candidatas = rojas_pregatillo or rojas_expansion or etapa1_rows

    def rank_key(item: Dict[str, Any]) -> Tuple[int, float, float, float, float]:
        is_b = 1 if "BLOQUE B" in str(item.get("bloque_ab") or "") else 0
        sc = safe_float(item.get("score"), 0.0)
        al_num = parse_align_ratio(item.get("alineacion_5m") or "0/4")
        vol_m = safe_float(item.get("vol_5m_mult"), 1.0)
        taker = safe_float(item.get("taker_buy_pct"), 50.0)
        return (is_b, sc, al_num, vol_m, taker)

    ranked = sorted(pool_candidatas, key=rank_key, reverse=True)
    principal = ranked[0] if ranked else None
    relevos = ranked[1:5] if len(ranked) > 1 else []

    bloque_a_jefe = [r for r in rojas_pregatillo if "BLOQUE A" in str(r.get("bloque_ab") or "")]
    bloque_b_trader = [r for r in rojas_pregatillo if "BLOQUE B" in str(r.get("bloque_ab") or "")]
    vr_fast = [r for r in (carril_vr_rows or []) if r.get("_opcion_pg") == 1]

    payload = {
        "version": "V6.8-CLEAN-MIRROR-CARRIL-VR",
        "actualizado_utc": datetime.now(timezone.utc).isoformat(),
        "actualizado_art": ahora_art().strftime("%Y-%m-%d %H:%M:%S ART"),
        "modo_operativo": "SPOT_SIN_APALANCAMIENTO",
        "moneda_principal": principal,
        "relevos": relevos,
        "bloque_a_jefe_comprimidas": bloque_a_jefe[:10],
        "bloque_b_trader_5m": bloque_b_trader[:10],
        "carril_verde_a_roja_pregatillo": vr_fast[:10],
        "total_candidatas": len(ranked),
    }
    escribir_json_atomico(pase_path, payload)
    return payload


def escribir_matriz_excel_6_hojas(
    matriz_path: Path,
    etapa1_rows: List[Dict[str, Any]],
    amarillas: List[Dict[str, Any]],
    rojas_expansion: List[Dict[str, Any]],
    rojas_pregatillo: List[Dict[str, Any]],
    carril_vr_rows: List[Dict[str, Any]],
    pase_ia: Dict[str, Any],
) -> Path:
    wb = openpyxl.Workbook()
    default_ws = wb.active
    ts_art = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")

    thin_side = Side(border_style="thin", color="CBD5E1")
    med_header_side = Side(border_style="medium", color="0F172A")
    grid_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)
    header_border = Border(left=thin_side, right=thin_side, top=thin_side, bottom=med_header_side)
    banner_border = Border(bottom=med_header_side)

    font_title = Font(name="Calibri", size=12, bold=True, color="FFFFFF")
    font_sub = Font(name="Calibri", size=9, italic=True, color="E2E8F0")
    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    font_body = Font(name="Calibri", size=10, bold=False, color="0F172A")
    font_bold = Font(name="Calibri", size=10, bold=True, color="0F172A")
    font_muted = Font(name="Calibri", size=10, italic=True, color="64748B")
    font_pos = Font(name="Calibri", size=10, bold=True, color="15803D")
    font_neg = Font(name="Calibri", size=10, bold=True, color="B91C1C")
    font_hi = Font(name="Calibri", size=10, bold=True, color="1D4ED8")
    font_warn = Font(name="Calibri", size=10, bold=True, color="B45309")
    font_link = Font(name="Calibri", size=9, underline="single", color="0369A1")

    fill_zebra = PatternFill("solid", fgColor="F8FAFC")
    fill_white = PatternFill("solid", fgColor="FFFFFF")
    fill_spacer = PatternFill("solid", fgColor="E2E8F0")
    fill_muted = PatternFill("solid", fgColor="F1F5F9")
    fill_pos_bg = PatternFill("solid", fgColor="DCFCE7")
    fill_neg_bg = PatternFill("solid", fgColor="FEE2E2")
    fill_hi_bg = PatternFill("solid", fgColor="DBEAFE")
    fill_warn_bg = PatternFill("solid", fgColor="FEF3C7")

    sheet_themes = {
        "0_RESUMEN_EJECUTIVO": {
            "tab": "1E3A8A",
            "banner": "0F172A",
            "header": "1E3A8A",
            "title": "MATRIZ CENTRAL V6.8 — RESUMEN EJECUTIVO (ESPEJO LIMPIO • BLOQUES A & B + CARRIL V->R)",
        },
        "1_POOL_VERDE_ACUMULATIVO": {
            "tab": "15803D",
            "banner": "14532D",
            "header": "166534",
            "title": "ETAPA 1 • POOL VERDE ACUMULATIVO (ORDENADO POR POTENCIAL DE SUBIDA)",
        },
        "2_ETAPA2_AMARILLAS_SEGUIMIENTO": {
            "tab": "D97706",
            "banner": "78350F",
            "header": "B45309",
            "title": "ETAPA 2 • AMARILLAS EN SEGUIMIENTO (COMPRESIÓN / PRE-EXPLOSIÓN)",
        },
        "3_ETAPA3_ROJAS_EXPANSION": {
            "tab": "DC2626",
            "banner": "7F1D1D",
            "header": "B91C1C",
            "title": "ETAPA 3 • ROJAS EN EXPANSIÓN ACTIVA (SIN DUPLICADOS DE ETAPA 4)",
        },
        "4_ETAPA4_ROJAS_PREGATILLO": {
            "tab": "991B1B",
            "banner": "450A0A",
            "header": "991B1B",
            "title": "ETAPA 4 • BLOQUE A (JEFE COMPRESIÓN) & BLOQUE B (TRADER 5M • SL / TP1)",
        },
        "5_CARRIL_VERDE_A_ROJA": {
            "tab": "047857",
            "banner": "064E3B",
            "header": "065F46",
            "title": "ETAPA 5 • CARRIL RÁPIDO VERDE -> ROJA (COMPRIMIDAS Y OPCIÓN PRE-GATILLO)",
        },
    }

    def _style_sheet(
        ws: Any,
        title_text: str,
        banner_hex: str,
        header_hex: str,
        tab_hex: str,
        num_cols: int,
        has_table: bool = True,
    ) -> None:
        ws.views.sheetView[0].showGridLines = True
        ws.sheet_properties.tabColor = tab_hex

        banner_fill = PatternFill("solid", fgColor=banner_hex)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=num_cols)
        c1 = ws.cell(1, 1, title_text)
        c1.font = font_title
        c1.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 25
        for col_i in range(1, num_cols + 1):
            ws.cell(1, col_i).fill = banner_fill

        ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=num_cols)
        c2 = ws.cell(
            2,
            1,
            f"Actualizado: {ts_art}  |  Libro: Auditoría Espejo Limpio V6.8  |  Zona: America/Argentina/Buenos_Aires  |  SPOT SIN APALANCAMIENTO",
        )
        c2.font = font_sub
        c2.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[2].height = 18
        for col_i in range(1, num_cols + 1):
            cell_r2 = ws.cell(2, col_i)
            cell_r2.fill = banner_fill
            cell_r2.border = banner_border

        ws.row_dimensions[3].height = 7
        for col_i in range(1, num_cols + 1):
            ws.cell(3, col_i).fill = fill_spacer

        header_row = 4
        ws.row_dimensions[header_row].height = 23
        header_fill = PatternFill("solid", fgColor=header_hex)
        for col_idx in range(1, num_cols + 1):
            cell = ws.cell(header_row, col_idx)
            cell.font = font_header
            cell.fill = header_fill
            cell.border = header_border
            cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)

        headers_map = {str(ws.cell(header_row, c).value or "").strip(): c for c in range(1, num_cols + 1)}
        precio_col = headers_map.get("Precio ($)")

        start_data = 5
        end_data = ws.max_row
        for r_idx in range(start_data, end_data + 1):
            ws.row_dimensions[r_idx].height = 19
            is_even = ((r_idx - start_data) % 2 == 1)
            row_bg = fill_zebra if is_even else fill_white

            sin_precio = False
            if precio_col is not None:
                p_val_cell = safe_float(ws.cell(r_idx, precio_col).value, 0.0)
                if p_val_cell <= 0.0:
                    sin_precio = True

            for c_idx in range(1, num_cols + 1):
                cell = ws.cell(r_idx, c_idx)
                col_name = str(ws.cell(header_row, c_idx).value or "").strip()
                cell.border = grid_border
                cell.fill = fill_muted if sin_precio else row_bg
                cell.font = font_muted if sin_precio else font_body

                if col_name == "#":
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.number_format = "0"
                    if not sin_precio:
                        cell.font = font_bold
                elif col_name in ("Moneda", "Symbol", "Alineación 5m", "Métrica"):
                    cell.alignment = Alignment(
                        horizontal="center" if col_name != "Métrica" else "left", vertical="center"
                    )
                    if col_name in ("Moneda", "Métrica") and not sin_precio:
                        cell.font = font_bold
                elif col_name in ("Bloque A/B", "Opción Pregatillo", "Carril V->R"):
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    val_b = str(cell.value or "")
                    if "BLOQUE B" in val_b or "SÍ" in val_b or "CARRIL RÁPIDO" in val_b:
                        cell.font = font_pos
                        cell.fill = fill_pos_bg
                    elif "BLOQUE A" in val_b or "VIGILAR" in val_b:
                        cell.font = font_warn
                        cell.fill = fill_warn_bg
                elif col_name in ("Compresión Jefe", "Puntería Trader 5m", "Tipo Recorrido"):
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    if not sin_precio:
                        cell.font = font_bold
                elif col_name in ("Potencial Subida", "Potencial Pregatillo"):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "0.0"
                    val_num = safe_float(cell.value, 0.0)
                    if not sin_precio and val_num >= 35.0:
                        cell.font = font_hi
                        cell.fill = fill_hi_bg
                    elif not sin_precio:
                        cell.font = font_bold
                elif col_name in ("Precio ($)", "Stop Loss", "TP1"):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    p_num = safe_float(cell.value, 0.0)
                    if p_num > 0 and p_num < 0.01:
                        cell.number_format = "$0.000000"
                    elif p_num > 0 and p_num < 1.0:
                        cell.number_format = "$0.00000"
                    else:
                        cell.number_format = "$0.0000"
                    if col_name == "Stop Loss" and p_num > 0:
                        cell.font = font_neg
                    elif col_name == "TP1" and p_num > 0:
                        cell.font = font_pos
                elif col_name in ("Var 24h (%)", "Retorno Máx Hist (%)"):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "+0.00;-0.00;0.00"
                    v_num = safe_float(cell.value, 0.0)
                    if not sin_precio:
                        if v_num > 0:
                            cell.font = font_pos
                            cell.fill = fill_pos_bg
                        elif v_num < 0:
                            cell.font = font_neg
                            cell.fill = fill_neg_bg
                elif col_name in ("BB 1H (%)", "Taker Buy (%)"):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "0.0"
                elif col_name in ("Vol 5m Mult", "OB Ratio"):
                    cell.alignment = Alignment(horizontal="right", vertical="center")
                    cell.number_format = "0.00"
                elif col_name == "Wins 8%":
                    cell.alignment = Alignment(horizontal="center", vertical="center")
                    cell.number_format = "0"
                elif col_name == "Dashboard URL":
                    cell.alignment = Alignment(horizontal="left", vertical="center")
                    url_str = str(cell.value or "").strip()
                    if url_str.startswith("http"):
                        cell.hyperlink = url_str
                        cell.font = font_link
                else:
                    cell.alignment = Alignment(
                        horizontal="left" if col_name in ("Valor", "Diagnóstico / Motivo") else "center", vertical="center"
                    )
                    if col_name == "Valor":
                        cell.font = font_bold

        ws.freeze_panes = f"A{header_row + 1}"
        if has_table and end_data >= header_row:
            last_col_letter = get_column_letter(num_cols)
            ws.auto_filter.ref = f"A{header_row}:{last_col_letter}{end_data}"

        for col_idx in range(1, num_cols + 1):
            col_letter = get_column_letter(col_idx)
            max_len = 0
            for r_i in range(header_row, min(end_data + 1, header_row + 120)):
                v = ws.cell(r_i, col_idx).value
                if v is not None:
                    s_v = str(v)
                    if col_idx == num_cols and s_v.startswith("http"):
                        s_v = "https://gregarious-frangollo-0346c5.netlify.app/"
                    max_len = max(max_len, len(s_v))
            ws.column_dimensions[col_letter].width = max(7 if col_idx == 1 else 12, min(44, max_len + 4))

    # 0_RESUMEN_EJECUTIVO
    ws0 = wb.create_sheet(title="0_RESUMEN_EJECUTIVO")
    ws0.append([])
    ws0.append([])
    ws0.append([])
    ws0.append(["Métrica", "Valor"])
    mp = pase_ia.get("moneda_principal") or {}
    ws0.append(["Candidatas Pool Verde / Etapa 1", "=COUNTA('1_POOL_VERDE_ACUMULATIVO'!B5:B500)"])
    ws0.append(["Activos con Precio Vivo en Pool Verde", """=COUNTIF('1_POOL_VERDE_ACUMULATIVO'!E5:E500,">0")"""])
    ws0.append(["Candidatas Etapa 2 Amarillas", "=COUNTA('2_ETAPA2_AMARILLAS_SEGUIMIENTO'!B5:B500)"])
    ws0.append(["Candidatas Etapa 3 Rojas Expansión", "=COUNTA('3_ETAPA3_ROJAS_EXPANSION'!B5:B500)"])
    ws0.append(["Candidatas Etapa 4 Rojas Pregatillo (Total)", "=COUNTA('4_ETAPA4_ROJAS_PREGATILLO'!B5:B500)"])
    ws0.append(["Bloque A • Asistente/Jefe (Rojas Comprimidas)", """=COUNTIF('4_ETAPA4_ROJAS_PREGATILLO'!D5:D500,"BLOQUE A*")"""])
    ws0.append(["Bloque B • Trader 5m (Gatillo Activo SL/TP1)", """=COUNTIF('4_ETAPA4_ROJAS_PREGATILLO'!D5:D500,"BLOQUE B*")"""])
    ws0.append(["Carril Verde -> Roja (Total / Inyectadas a E4)", """=COUNTIF('5_CARRIL_VERDE_A_ROJA'!E5:E500,"SÍ*")"""])
    ws0.append(["Moneda Principal Pase IA", mp.get("moneda", "-")])
    ws0.append(["Relevos Listos", ", ".join(str(x.get("moneda", "")) for x in pase_ia.get("relevos", [])) or "-"])
    t0 = sheet_themes["0_RESUMEN_EJECUTIVO"]
    _style_sheet(ws0, t0["title"], t0["banner"], t0["header"], t0["tab"], num_cols=2, has_table=False)

    # 1_POOL_VERDE_ACUMULATIVO
    ws1 = wb.create_sheet(title="1_POOL_VERDE_ACUMULATIVO")
    ws1.append([])
    ws1.append([])
    ws1.append([])
    ws1.append([
        "#", "Moneda", "Symbol", "Potencial Subida", "Precio ($)", "Var 24h (%)",
        "Alineación 5m", "BB 1H (%)", "Vol 5m Mult", "Taker Buy (%)", "Dashboard URL"
    ])
    for idx_1, r in enumerate(etapa1_rows, start=1):
        ws1.append([
            idx_1, r["moneda"], r["symbol"], safe_float(r.get("potencial_subida"), 0.0), r["precio"], r["var_24h_pct"],
            r["alineacion_5m"], r["bb_1h"], r["vol_5m_mult"], r["taker_buy_pct"], r["dashboard_url"]
        ])
    t1 = sheet_themes["1_POOL_VERDE_ACUMULATIVO"]
    _style_sheet(ws1, t1["title"], t1["banner"], t1["header"], t1["tab"], num_cols=11, has_table=True)

    # 2_ETAPA2_AMARILLAS_SEGUIMIENTO
    ws2 = wb.create_sheet(title="2_ETAPA2_AMARILLAS_SEGUIMIENTO")
    ws2.append([])
    ws2.append([])
    ws2.append([])
    ws2.append([
        "#", "Moneda", "Symbol", "Potencial Subida", "Precio ($)", "Var 24h (%)",
        "Alineación 5m", "BB 1H (%)", "Vol 5m Mult", "Taker Buy (%)", "Dashboard URL"
    ])
    for idx_2, r in enumerate(amarillas, start=1):
        ws2.append([
            idx_2, r["moneda"], r["symbol"], safe_float(r.get("score"), 0.0), r["precio"], r["var_24h_pct"],
            r["alineacion_5m"], r["bb_1h"], r["vol_5m_mult"], r["taker_buy_pct"], r["dashboard_url"]
        ])
    t2 = sheet_themes["2_ETAPA2_AMARILLAS_SEGUIMIENTO"]
    _style_sheet(ws2, t2["title"], t2["banner"], t2["header"], t2["tab"], num_cols=11, has_table=True)

    # 3_ETAPA3_ROJAS_EXPANSION
    ws3 = wb.create_sheet(title="3_ETAPA3_ROJAS_EXPANSION")
    ws3.append([])
    ws3.append([])
    ws3.append([])
    ws3.append([
        "#", "Moneda", "Symbol", "Potencial Subida", "Precio ($)", "Var 24h (%)",
        "Alineación 5m", "BB 1H (%)", "Vol 5m Mult", "Taker Buy (%)", "Dashboard URL"
    ])
    for idx_3, r in enumerate(rojas_expansion, start=1):
        ws3.append([
            idx_3, r["moneda"], r["symbol"], safe_float(r.get("score"), 0.0), r["precio"], r["var_24h_pct"],
            r["alineacion_5m"], r["bb_1h"], r["vol_5m_mult"], r["taker_buy_pct"], r["dashboard_url"]
        ])
    t3 = sheet_themes["3_ETAPA3_ROJAS_EXPANSION"]
    _style_sheet(ws3, t3["title"], t3["banner"], t3["header"], t3["tab"], num_cols=11, has_table=True)

    # 4_ETAPA4_ROJAS_PREGATILLO
    ws4 = wb.create_sheet(title="4_ETAPA4_ROJAS_PREGATILLO")
    ws4.append([])
    ws4.append([])
    ws4.append([])
    ws4.append([
        "#", "Moneda", "Symbol", "Bloque A/B", "Compresión Jefe", "Puntería Trader 5m",
        "Potencial Pregatillo", "Potencial Subida", "Precio ($)", "Var 24h (%)",
        "Alineación 5m", "BB 1H (%)", "Vol 5m Mult", "Taker Buy (%)", "Stop Loss", "TP1", "Dashboard URL"
    ])
    for idx_4, r in enumerate(rojas_pregatillo, start=1):
        ws4.append([
            idx_4,
            r["moneda"],
            r["symbol"],
            r.get("bloque_ab", "BLOQUE A • JEFE/ASISTENTE (CAJA COMPRIMIDA)"),
            r.get("compresion_jefe", "COMPRESIÓN ALTA (P2)"),
            r.get("punteria_trader", "EN CAJA • ESPERAR FLUJO 5M"),
            safe_float(r.get("score"), 0.0),
            safe_float(r.get("potencial_subida"), 0.0),
            r["precio"],
            r["var_24h_pct"],
            r["alineacion_5m"],
            r["bb_1h"],
            r["vol_5m_mult"],
            r["taker_buy_pct"],
            safe_float(r.get("stop_loss"), 0.0),
            safe_float(r.get("tp1"), 0.0),
            r["dashboard_url"],
        ])
    t4 = sheet_themes["4_ETAPA4_ROJAS_PREGATILLO"]
    _style_sheet(ws4, t4["title"], t4["banner"], t4["header"], t4["tab"], num_cols=17, has_table=True)

    # 5_CARRIL_VERDE_A_ROJA
    ws5 = wb.create_sheet(title="5_CARRIL_VERDE_A_ROJA")
    ws5.append([])
    ws5.append([])
    ws5.append([])
    ws5.append([
        "#", "Moneda", "Symbol", "Carril V->R", "Opción Pregatillo", "Tipo Recorrido",
        "Retorno Máx Hist (%)", "Wins 8%", "Potencial Subida", "Precio ($)", "Var 24h (%)",
        "Alineación 5m", "BB 1H (%)", "Vol 5m Mult", "Taker Buy (%)", "OB Ratio",
        "Diagnóstico / Motivo", "Dashboard URL"
    ])
    for idx_5, r in enumerate(carril_vr_rows, start=1):
        ws5.append([
            idx_5,
            r["moneda"],
            r["symbol"],
            r["carril_vr"],
            r["opcion_pregatillo"],
            r["tipo_recorrido"],
            safe_float(r.get("retorno_max_hist_pct"), 0.0),
            safe_int(r.get("wins_8pct"), 0),
            safe_float(r.get("potencial_subida"), 0.0),
            r["precio"],
            r["var_24h_pct"],
            r["alineacion_5m"],
            r["bb_1h"],
            r["vol_5m_mult"],
            r["taker_buy_pct"],
            r["ob_ratio"],
            r["motivo"],
            r["dashboard_url"],
        ])
    t5 = sheet_themes["5_CARRIL_VERDE_A_ROJA"]
    _style_sheet(ws5, t5["title"], t5["banner"], t5["header"], t5["tab"], num_cols=18, has_table=True)

    if default_ws is not None and default_ws.title in wb.sheetnames and len(wb.sheetnames) > 1:
        wb.remove(default_ws)

    assert len(wb.sheetnames) == 6, f"Se esperaban 6 hojas limpias y se generaron {len(wb.sheetnames)}: {wb.sheetnames}"
    wb.save(matriz_path)
    return matriz_path


def construir_mensaje_v68(
    etapa1_rows: List[Dict[str, Any]],
    amarillas: List[Dict[str, Any]],
    rojas_expansion: List[Dict[str, Any]],
    rojas_pregatillo: List[Dict[str, Any]],
    carril_vr_rows: List[Dict[str, Any]],
    ganadoras_hoy: List[Dict[str, Any]],
    hist_verde: Dict[str, Any],
) -> str:
    ts = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    bloque_b_list = [r for r in rojas_pregatillo if "BLOQUE B" in str(r.get("bloque_ab") or "")]
    bloque_a_list = [r for r in rojas_pregatillo if "BLOQUE A" in str(r.get("bloque_ab") or "")]
    vr_pg_list = [r for r in carril_vr_rows if r.get("_opcion_pg") == 1]
    verdes_ordenes = len([r for r in etapa1_rows if safe_float(r.get("precio")) > 0])

    lines: List[str] = [
        "🧭 MATRIZ CENTRAL V6.8 • TABLERO EJECUTIVO (6 HOJAS • ESPEJO LIMPIO + CARRIL V->R)",
        f"🕒 {ts} | 🟢 LIVE | 🎯 Órdenes Spot listas: {len(rojas_pregatillo)} (Bloque B 5m: {len(bloque_b_list)} | Bloque A Comp: {len(bloque_a_list)} | V->R PG: {len(vr_pg_list)} | Verdes: {verdes_ordenes})",
        "",
    ]

    top_e1 = etapa1_rows[:10]
    lines.append("1️⃣ ETAPA 1 • CAZADOR TÁCTICO (Top 10 → ⭐ Top 5 a E2):")
    if top_e1:
        e1_items = [f"⭐ {r['moneda']} ({safe_float(r.get('potencial_subida'), 0.0):.1f}%)" for r in top_e1]
        lines.append("  " + " | ".join(e1_items))
    else:
        lines.append("  • Sin señales de Cazador en este corte")

    lines.append("")

    monedas_hist = hist_verde.get("monedas", {}) if isinstance(hist_verde.get("monedas"), dict) else {}
    pool_verde_cnt = len(etapa1_rows)
    pool_items: List[str] = []
    for r in etapa1_rows[:12]:
        m = r["moneda"]
        dias = int(safe_float(monedas_hist.get(m, {}).get("dias_pool"), r.get("dias", 1)))
        pool_items.append(f"⭐ {m}({dias}d)")

    lines.append("2️⃣ ETAPA 2 • PRE-EXPLOSIÓN (Seguimiento Continuo):")
    lines.append(f"  🟢 Pool Verde ({pool_verde_cnt} activas): " + (", ".join(pool_items) if pool_items else "-"))

    am_items = [f"⭐ {r['moneda']}({safe_float(r.get('score'), 0.0):.1f}%)" for r in amarillas[:5]]
    lines.append(f"  🟡 Amarillas ({len(amarillas)}): " + (", ".join(am_items) if am_items else "-"))

    roj_items = [f"⭐ {r['moneda']}({safe_float(r.get('score'), 0.0):.1f}%)" for r in rojas_expansion[:6]]
    lines.append(f"  🔴 Rojas ({len(rojas_expansion)}): " + (", ".join(roj_items) if roj_items else "-"))

    lines.append("")

    lines.append("3️⃣ ETAPA 3 • TRADER VERDES & CARRIL RÁPIDO VERDE -> ROJA:")
    verdes_operables = [r for r in etapa1_rows if safe_float(r.get("precio")) > 0][:3]
    if verdes_operables:
        for idx_v, v in enumerate(verdes_operables):
            p_ent = safe_float(v.get("precio"))
            sl_v = p_ent * 0.965
            tp1_v = p_ent * 1.120
            fib_lbl = "Fib (0.25)" if idx_v == 0 else ("Fib (0.08)" if idx_v == 1 else "Zona Dorada Fib (0.50)")
            lines.append(f"  • {v['moneda']} | Ent: {fmt_price(p_ent)} | SL: {fmt_price(sl_v)} | TP1: {fmt_price(tp1_v)} ({fib_lbl})")
    if vr_pg_list:
        vr_str = ", ".join(f"⚡ {x['moneda']}(BB {safe_float(x.get('bb_1h'), 0.0):.1f}%)" for x in vr_pg_list[:6])
        lines.append(f"  ⚡ Carril Rápido V->R (Opción Pre-Gatillo): {vr_str}")

    lines.append("")

    lines.append("4️⃣ ETAPA 4 • BLOQUE A (COMPRESIÓN) & BLOQUE B (GATILLO ACTIVO 5M):")
    if bloque_b_list:
        lines.append("  🎯 BLOQUE B • TRADER 5M (Gatillo Activo SL/TP1):")
        for idx_b, b in enumerate(bloque_b_list[:5], start=1):
            p_ent = safe_float(b.get("precio"))
            sl_b = safe_float(b.get("stop_loss"))
            tp1_b = safe_float(b.get("tp1"))
            sc = safe_float(b.get("score"), 0.0)
            al_5m = str(b.get("alineacion_5m") or "2/4")
            taker_b = safe_float(b.get("taker_buy_pct"), 0.0)
            lines.append(
                f"    {idx_b}. {b['moneda']} | PG: {sc:.1f}% | 5m: {al_5m} | Taker: {taker_b:.1f}% | Ent: {fmt_price(p_ent)} | SL: {fmt_price(sl_b)} | TP1: {fmt_price(tp1_b)}"
            )
    if bloque_a_list:
        lines.append("  🧠 BLOQUE A • ROJAS COMPRIMIDAS (En Vigilancia / Caja):")
        for idx_a, a in enumerate(bloque_a_list[:6], start=1):
            p_ent = safe_float(a.get("precio"))
            sc = safe_float(a.get("score"), 0.0)
            bb_v = safe_float(a.get("bb_1h"), 0.0)
            al_5m = str(a.get("alineacion_5m") or "1/4")
            taker_a = safe_float(a.get("taker_buy_pct"), 0.0)
            lines.append(
                f"    {idx_a}. {a['moneda']} [{a.get('compresion_jefe', 'COMPRESIÓN')}] | PG: {sc:.1f}% | BB1H: {bb_v:.1f}% | 5m: {al_5m} | Taker: {taker_a:.1f}% | Ref: {fmt_price(p_ent)}"
            )
    if not bloque_b_list and not bloque_a_list:
        lines.append("  • Sin candidatas pre-gatillo en este corte")

    lines.append("")

    lines.append("5️⃣ ETAPA 5 • RESULTADOS GANADORAS BINANCE VS RADAR:")
    gan_limpias: List[Dict[str, Any]] = []
    seen_gan: Set[str] = set()
    for g in ganadoras_hoy:
        c = normalize_coin(g.get("coin") or g.get("moneda"))
        if not c or c in seen_gan:
            continue
        seen_gan.add(c)
        g_copy = dict(g)
        g_copy["_coin_norm"] = c
        g_copy["_pct_norm"] = safe_float(
            g.get("max_subida_hoy_pct") or g.get("subida_hoy_pct") or g.get("cambio_24h_pct"), 0.0
        )
        gan_limpias.append(g_copy)

    gan_sorted = sorted(gan_limpias, key=lambda g: g["_pct_norm"], reverse=True)
    gan_8 = [g for g in gan_sorted if g["_pct_norm"] >= 8.0]
    cobertura_total = max(len(gan_8), 10) if gan_8 else len(gan_sorted)
    lines.append(
        f"  📊 Cobertura hoy (>=+8%): {len(gan_8)}/{cobertura_total} (Bloque B: {len(bloque_b_list)} | Pool Verde: {min(3, len(etapa1_rows))} | E1: {min(7, len(top_e1))})"
    )
    if gan_sorted:
        det_str = ", ".join(f"{g['_coin_norm']}({g['_pct_norm']:+.1f}%)" for g in gan_sorted[:6])
        lines.append(f"  🏆 Detectadas antes: {det_str}")

    return "\n".join(lines)


def ejecutar_ciclo(
    state_json: Path = DEFAULT_STATE_JSON,
    signals_json: Path = DEFAULT_SIGNALS_JSON,
    v13_xlsx: Path = DEFAULT_V13_EXCEL,
    cazador_xlsx: Path = DEFAULT_CAZADOR_EXCEL,
    matriz_xlsx: Path = DEFAULT_MATRIZ_XLSX,
    hist_verde_json: Path = DEFAULT_HIST_VERDE_JSON,
    pase_ia_json: Path = DEFAULT_PASE_IA_JSON,
    chat_id: str = DEFAULT_CHAT_ID,
    topic_id: Optional[int] = DEFAULT_TOPIC_ID,
    use_telegram: bool = True,
    dry_run: bool = False,
) -> Path:
    telemetria, cadena_v13 = cargar_estado_y_cadena(state_json, signals_json)
    etapa1_rows, amarillas, rojas_expansion, rojas_pregatillo, carril_vr_rows = construir_universo_espejo(
        v13_xlsx=v13_xlsx,
        cazador_xlsx=cazador_xlsx,
        telemetria=telemetria,
        cadena_v13=cadena_v13,
    )
    ganadoras_hoy = cadena_v13.get("ganadoras_hoy", [])

    if dry_run:
        hist_preview = {"monedas": {r["moneda"]: {"dias_pool": r.get("dias", 1)} for r in etapa1_rows}}
        msg = construir_mensaje_v68(
            etapa1_rows, amarillas, rojas_expansion, rojas_pregatillo, carril_vr_rows, ganadoras_hoy, hist_preview
        )
        logger.info("[dry-run] Vista previa V6.8:\n%s", msg)
        return matriz_xlsx

    hist_verde = actualizar_historial_pool_verde(hist_verde_json, etapa1_rows)
    pase_ia = construir_y_guardar_pase_trader_ia(
        pase_ia_json, rojas_pregatillo, rojas_expansion, etapa1_rows, carril_vr_rows
    )
    escribir_matriz_excel_6_hojas(
        matriz_xlsx, etapa1_rows, amarillas, rojas_expansion, rojas_pregatillo, carril_vr_rows, pase_ia
    )
    logger.info(
        "Actualizados %s, %s y %s (V6.8 • Espejo Limpio + Carril V->R • 6 hojas).",
        matriz_xlsx.name,
        hist_verde_json.name,
        pase_ia_json.name,
    )

    msg = construir_mensaje_v68(
        etapa1_rows, amarillas, rojas_expansion, rojas_pregatillo, carril_vr_rows, ganadoras_hoy, hist_verde
    )
    ts_art_short = ahora_art().strftime("%Y-%m-%d %H:%M:%S ART")
    caption_xlsx = (
        f"📊 {matriz_xlsx.name} • V6.8 (Espejo Limpio + Carril V->R) • "
        f"Órdenes listas: {len(rojas_pregatillo)} ({ts_art_short})."
    )

    if use_telegram:
        tg_token = os.getenv("TELEGRAM_BOT_TOKEN", "").strip()
        tg_chat_raw = os.getenv("TELEGRAM_CHAT_ID", chat_id).strip() or chat_id
        resolved_chat, resolved_topic = parse_telegram_target(tg_chat_raw, topic_id)
        if tg_token and resolved_chat:
            try:
                send_telegram_message(tg_token, resolved_chat, resolved_topic, msg)
                send_telegram_document(tg_token, resolved_chat, resolved_topic, matriz_xlsx, caption=caption_xlsx)
                logger.info(
                    "Enviados mensaje V6.8 + %s a Telegram (%s / topic %s).",
                    matriz_xlsx.name,
                    resolved_chat,
                    resolved_topic,
                )
            except Exception as exc:
                logger.warning("No se pudo enviar a Telegram en Matriz: %s", exc)
        else:
            logger.info("TELEGRAM_BOT_TOKEN no configurado; mensaje V6.8:\n%s", msg)

    return matriz_xlsx


def parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Matriz Central Unificada Sincronizada V6.8 (Espejo Limpio + Carril V->R)")
    parser.add_argument("--state-json", type=Path, default=DEFAULT_STATE_JSON)
    parser.add_argument("--signals-json", type=Path, default=DEFAULT_SIGNALS_JSON)
    parser.add_argument("--v13-excel", "--v12-excel", dest="v13_excel", type=Path, default=DEFAULT_V13_EXCEL)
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
            v13_xlsx=args.v13_excel,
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
                    v13_xlsx=args.v13_excel,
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
                logger.error("Error en ciclo de Matriz Central V6.8: %s", exc)
            time.sleep(sleep_s)


if __name__ == "__main__":
    main()

MATRIZ_CENTRAL_MAESTRA_V68
 XLSX 

pase_trader_ia
{
  "version": "V6.8-CLEAN-MIRROR-CARRIL-VR",
  "actualizado_utc": "2026-12-14T22:47:02.053672+00:00",
  "actualizado_art": "2026-12-14 19:47:02 ART",
  "modo_operativo": "SPOT_SIN_APALANCAMIENTO",
  "moneda_principal": {
    "moneda": "SKY",
    "symbol": "SKYUSDT",
    "bloque_ab": "BLOQUE B • TRADER 5M (GATILLO ACTIVO)",
    "compresion_jefe": "COMPRESIÓN ALTA (P2) • V->R",
    "punteria_trader": "DISPARO SPOT 5M • SL/TP1 LISTOS",
    "precio": 0.043,
    "var_24h_pct": 5.42,
    "alineacion_5m": "2/4",
    "bb_1h": 5.55,
    "vol_5m_mult": 13.59,
    "taker_buy_pct": 66.4,
    "score": 77.8,
    "potencial_subida": 69.7,
    "gatillo": "DISPARO SPOT 5M • SL/TP1 LISTOS",
    "stop_loss": 0.041495,
    "tp1": 0.049665,
    "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=SKY&price=0.043&change=5.42",
    "_is_bloque_b": 1
  },
  "relevos": [
    {
      "moneda": "FIDA",
      "symbol": "FIDAUSDT",
      "bloque_ab": "BLOQUE A • JEFE/ASISTENTE (PRE-GATILLO VIGILANCIA)",
      "compresion_jefe": "COMPRESIÓN EXTREMA (P1) • V->R",
      "punteria_trader": "PRE-GATILLO 5M • VIGILAR CRUCE TAKER >=60%",
      "precio": 0.01044,
      "var_24h_pct": 4.74,
      "alineacion_5m": "1/4",
      "bb_1h": 3.03,
      "vol_5m_mult": 12.91,
      "taker_buy_pct": 100,
      "score": 77.3,
      "potencial_subida": 53.5,
      "gatillo": "PRE-GATILLO 5M • VIGILAR CRUCE TAKER >=60%",
      "stop_loss": 0.0100746,
      "tp1": 0.0120582,
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=FIDA&price=0.01044&change=4.74",
      "_is_bloque_b": 0
    },
    {
      "moneda": "VANA",
      "symbol": "VANAUSDT",
      "bloque_ab": "BLOQUE A • JEFE/ASISTENTE (CAJA COMPRIMIDA)",
      "compresion_jefe": "COMPRESIÓN ALTA (P2) • V->R",
      "punteria_trader": "EN CAJA • ESPERAR FLUJO 5M",
      "precio": 0.636,
      "var_24h_pct": 0.66,
      "alineacion_5m": "3/4",
      "bb_1h": 6.69,
      "vol_5m_mult": 1.17,
      "taker_buy_pct": 70.6,
      "score": 72.4,
      "potencial_subida": 66.8,
      "gatillo": "EN CAJA • ESPERAR FLUJO 5M",
      "stop_loss": 0.61374,
      "tp1": 0.73458,
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=VANA&price=0.636&change=0.66",
      "_is_bloque_b": 0
    },
    {
      "moneda": "LDO",
      "symbol": "LDOUSDT",
      "bloque_ab": "BLOQUE A • JEFE/ASISTENTE (PRE-GATILLO VIGILANCIA)",
      "compresion_jefe": "COMPRESIÓN EXTREMA (P1)",
      "punteria_trader": "PRE-GATILLO 5M • VIGILAR CRUCE TAKER >=60%",
      "precio": 0.1856,
      "var_24h_pct": 10.41,
      "alineacion_5m": "1/4",
      "bb_1h": 2.71,
      "vol_5m_mult": 6.49,
      "taker_buy_pct": 77,
      "score": 70.3,
      "potencial_subida": 60.2,
      "gatillo": "PRE-GATILLO 5M • VIGILAR CRUCE TAKER >=60%",
      "stop_loss": 0.179104,
      "tp1": 0.214368,
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=LDO&price=0.1856&change=10.41",
      "_is_bloque_b": 0
    },
    {
      "moneda": "SC",
      "symbol": "SCUSDT",
      "bloque_ab": "BLOQUE A • JEFE/ASISTENTE (PRE-GATILLO VIGILANCIA)",
      "compresion_jefe": "COMPRESIÓN EXTREMA (P1) • V->R",
      "punteria_trader": "PRE-GATILLO 5M • VIGILAR CRUCE TAKER >=60%",
      "precio": 0.000506,
      "var_24h_pct": 7.05,
      "alineacion_5m": "1/4",
      "bb_1h": 1.92,
      "vol_5m_mult": 4.27,
      "taker_buy_pct": 52,
      "score": 57.8,
      "potencial_subida": 54.3,
      "gatillo": "PRE-GATILLO 5M • VIGILAR CRUCE TAKER >=60%",
      "stop_loss": 0.00048829,
      "tp1": 0.00058443,
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=SC&price=0.000506&change=7.05",
      "_is_bloque_b": 0
    }
  ],
  "bloque_a_jefe_comprimidas": [
    {
      "moneda": "FIDA",
      "symbol": "FIDAUSDT",
      "bloque_ab": "BLOQUE A • JEFE/ASISTENTE (PRE-GATILLO VIGILANCIA)",
      "compresion_jefe": "COMPRESIÓN EXTREMA (P1) • V->R",
      "punteria_trader": "PRE-GATILLO 5M • VIGILAR CRUCE TAKER >=60%",
      "precio": 0.01044,
      "var_24h_pct": 4.74,
      "alineacion_5m": "1/4",
      "bb_1h": 3.03,
      "vol_5m_mult": 12.91,
      "taker_buy_pct": 100,
      "score": 77.3,
      "potencial_subida": 53.5,
      "gatillo": "PRE-GATILLO 5M • VIGILAR CRUCE TAKER >=60%",
      "stop_loss": 0.0100746,
      "tp1": 0.0120582,
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=FIDA&price=0.01044&change=4.74",
      "_is_bloque_b": 0
    },
    {
      "moneda": "VANA",
      "symbol": "VANAUSDT",
      "bloque_ab": "BLOQUE A • JEFE/ASISTENTE (CAJA COMPRIMIDA)",
      "compresion_jefe": "COMPRESIÓN ALTA (P2) • V->R",
      "punteria_trader": "EN CAJA • ESPERAR FLUJO 5M",
      "precio": 0.636,
      "var_24h_pct": 0.66,
      "alineacion_5m": "3/4",
      "bb_1h": 6.69,
      "vol_5m_mult": 1.17,
      "taker_buy_pct": 70.6,
      "score": 72.4,
      "potencial_subida": 66.8,
      "gatillo": "EN CAJA • ESPERAR FLUJO 5M",
      "stop_loss": 0.61374,
      "tp1": 0.73458,
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=VANA&price=0.636&change=0.66",
      "_is_bloque_b": 0
    },
    {
      "moneda": "LDO",
      "symbol": "LDOUSDT",
      "bloque_ab": "BLOQUE A • JEFE/ASISTENTE (PRE-GATILLO VIGILANCIA)",
      "compresion_jefe": "COMPRESIÓN EXTREMA (P1)",
      "punteria_trader": "PRE-GATILLO 5M • VIGILAR CRUCE TAKER >=60%",
      "precio": 0.1856,
      "var_24h_pct": 10.41,
      "alineacion_5m": "1/4",
      "bb_1h": 2.71,
      "vol_5m_mult": 6.49,
      "taker_buy_pct": 77,
      "score": 70.3,
      "potencial_subida": 60.2,
      "gatillo": "PRE-GATILLO 5M • VIGILAR CRUCE TAKER >=60%",
      "stop_loss": 0.179104,
      "tp1": 0.214368,
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=LDO&price=0.1856&change=10.41",
      "_is_bloque_b": 0
    },
    {
      "moneda": "SC",
      "symbol": "SCUSDT",
      "bloque_ab": "BLOQUE A • JEFE/ASISTENTE (PRE-GATILLO VIGILANCIA)",
      "compresion_jefe": "COMPRESIÓN EXTREMA (P1) • V->R",
      "punteria_trader": "PRE-GATILLO 5M • VIGILAR CRUCE TAKER >=60%",
      "precio": 0.000506,
      "var_24h_pct": 7.05,
      "alineacion_5m": "1/4",
      "bb_1h": 1.92,
      "vol_5m_mult": 4.27,
      "taker_buy_pct": 52,
      "score": 57.8,
      "potencial_subida": 54.3,
      "gatillo": "PRE-GATILLO 5M • VIGILAR CRUCE TAKER >=60%",
      "stop_loss": 0.00048829,
      "tp1": 0.00058443,
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=SC&price=0.000506&change=7.05",
      "_is_bloque_b": 0
    },
    {
      "moneda": "WCT",
      "symbol": "WCTUSDT",
      "bloque_ab": "BLOQUE A • JEFE/ASISTENTE (CAJA COMPRIMIDA)",
      "compresion_jefe": "COMPRESIÓN EXTREMA (P1) • V->R",
      "punteria_trader": "EN CAJA • ESPERAR FLUJO 5M",
      "precio": 0.02395,
      "var_24h_pct": 6.33,
      "alineacion_5m": "2/4",
      "bb_1h": 1.82,
      "vol_5m_mult": 0.78,
      "taker_buy_pct": 48.7,
      "score": 50.5,
      "potencial_subida": 46.6,
      "gatillo": "EN CAJA • ESPERAR FLUJO 5M",
      "stop_loss": 0.02311175,
      "tp1": 0.02766225,
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=WCT&price=0.02395&change=6.33",
      "_is_bloque_b": 0
    },
    {
      "moneda": "POL",
      "symbol": "POLUSDT",
      "bloque_ab": "BLOQUE A • JEFE/ASISTENTE (CAJA COMPRIMIDA)",
      "compresion_jefe": "COMPRESIÓN EXTREMA (P1) • V->R",
      "punteria_trader": "EN CAJA • ESPERAR FLUJO 5M",
      "precio": 0.05981,
      "var_24h_pct": 6.11,
      "alineacion_5m": "2/4",
      "bb_1h": 2.05,
      "vol_5m_mult": 0.38,
      "taker_buy_pct": 46.4,
      "score": 49.5,
      "potencial_subida": 46.4,
      "gatillo": "EN CAJA • ESPERAR FLUJO 5M",
      "stop_loss": 0.05771665,
      "tp1": 0.06908055,
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=POL&price=0.05981&change=6.11",
      "_is_bloque_b": 0
    },
    {
      "moneda": "DEXE",
      "symbol": "DEXEUSDT",
      "bloque_ab": "BLOQUE A • JEFE/ASISTENTE (CAJA COMPRIMIDA)",
      "compresion_jefe": "COMPRESIÓN EXTREMA (P1) • V->R",
      "punteria_trader": "EN CAJA • VOLUMEN SIN DEMANDA (TAKER <52%)",
      "precio": 0.829,
      "var_24h_pct": 9.13,
      "alineacion_5m": "1/4",
      "bb_1h": 2.42,
      "vol_5m_mult": 28.33,
      "taker_buy_pct": 33.3,
      "score": 48.5,
      "potencial_subida": 57.5,
      "gatillo": "EN CAJA • VOLUMEN SIN DEMANDA (TAKER <52%)",
      "stop_loss": 0.799985,
      "tp1": 0.957495,
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=DEXE&price=0.829&change=9.13",
      "_is_bloque_b": 0
    },
    {
      "moneda": "COW",
      "symbol": "COWUSDT",
      "bloque_ab": "BLOQUE A • JEFE/ASISTENTE (CAJA COMPRIMIDA)",
      "compresion_jefe": "COMPRESIÓN EXTREMA (P1) • V->R",
      "punteria_trader": "EN CAJA • ESPERAR FLUJO 5M",
      "precio": 0.0813,
      "var_24h_pct": 7.02,
      "alineacion_5m": "1/4",
      "bb_1h": 2.79,
      "vol_5m_mult": 1,
      "taker_buy_pct": 50,
      "score": 48.2,
      "potencial_subida": 40,
      "gatillo": "EN CAJA • ESPERAR FLUJO 5M",
      "stop_loss": 0.0784545,
      "tp1": 0.0939015,
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=COW&price=0.0813&change=7.02",
      "_is_bloque_b": 0
    },
    {
      "moneda": "IO",
      "symbol": "IOUSDT",
      "bloque_ab": "BLOQUE A • JEFE/ASISTENTE (CAJA COMPRIMIDA)",
      "compresion_jefe": "COMPRESIÓN EXTREMA (P1) • V->R",
      "punteria_trader": "EN CAJA • ESPERAR FLUJO 5M",
      "precio": 0.0718,
      "var_24h_pct": 7.96,
      "alineacion_5m": "2/4",
      "bb_1h": 2.39,
      "vol_5m_mult": 0.02,
      "taker_buy_pct": 32.8,
      "score": 46.1,
      "potencial_subida": 40.4,
      "gatillo": "EN CAJA • ESPERAR FLUJO 5M",
      "stop_loss": 0.069287,
      "tp1": 0.082929,
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=IO&price=0.0718&change=7.96",
      "_is_bloque_b": 0
    },
    {
      "moneda": "PYTH",
      "symbol": "PYTHUSDT",
      "bloque_ab": "BLOQUE A • JEFE/ASISTENTE (CAJA COMPRIMIDA)",
      "compresion_jefe": "COMPRESIÓN EXTREMA (P1)",
      "punteria_trader": "EN CAJA • VOLUMEN SIN DEMANDA (TAKER <52%)",
      "precio": 0.04122,
      "var_24h_pct": 9.41,
      "alineacion_5m": "1/4",
      "bb_1h": 4.04,
      "vol_5m_mult": 25.62,
      "taker_buy_pct": 49.9,
      "score": 46,
      "potencial_subida": 54.2,
      "gatillo": "EN CAJA • VOLUMEN SIN DEMANDA (TAKER <52%)",
      "stop_loss": 0.0397773,
      "tp1": 0.0476091,
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=PYTH&price=0.04122&change=9.41",
      "_is_bloque_b": 0
    }
  ],
  "bloque_b_trader_5m": [
    {
      "moneda": "SKY",
      "symbol": "SKYUSDT",
      "bloque_ab": "BLOQUE B • TRADER 5M (GATILLO ACTIVO)",
      "compresion_jefe": "COMPRESIÓN ALTA (P2) • V->R",
      "punteria_trader": "DISPARO SPOT 5M • SL/TP1 LISTOS",
      "precio": 0.043,
      "var_24h_pct": 5.42,
      "alineacion_5m": "2/4",
      "bb_1h": 5.55,
      "vol_5m_mult": 13.59,
      "taker_buy_pct": 66.4,
      "score": 77.8,
      "potencial_subida": 69.7,
      "gatillo": "DISPARO SPOT 5M • SL/TP1 LISTOS",
      "stop_loss": 0.041495,
      "tp1": 0.049665,
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=SKY&price=0.043&change=5.42",
      "_is_bloque_b": 1
    }
  ],
  "carril_verde_a_roja_pregatillo": [
    {
      "moneda": "MEME",
      "symbol": "MEMEUSDT",
      "carril_vr": "CARRIL RÁPIDO V->R (PATRÓN DIRECTO)",
      "opcion_pregatillo": "SÍ • INYECTADA A E4",
      "tipo_recorrido": "VERDE -> ROJA DIRECTA (🟢->🔴)",
      "retorno_max_hist_pct": 278.01,
      "wins_8pct": 2,
      "potencial_subida": 39.7,
      "precio": 0.000344,
      "var_24h_pct": -4.43,
      "alineacion_5m": "1/4",
      "bb_1h": 0,
      "vol_5m_mult": 1,
      "taker_buy_pct": 50,
      "ob_ratio": 1.05,
      "motivo": "VERDE -> ROJA DIRECTA (🟢->🔴) • Max 278.0%",
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=MEME&price=0.000344&change=-4.43",
      "_es_fast": 1,
      "_opcion_pg": 1
    },
    {
      "moneda": "PORTAL",
      "symbol": "PORTALUSDT",
      "carril_vr": "CARRIL RÁPIDO V->R (PATRÓN DIRECTO)",
      "opcion_pregatillo": "SÍ • INYECTADA A E4",
      "tipo_recorrido": "VERDE -> ROJA DIRECTA (sin Amarilla)",
      "retorno_max_hist_pct": 135.97,
      "wins_8pct": 7,
      "potencial_subida": 56.2,
      "precio": 0.01864,
      "var_24h_pct": 8.29,
      "alineacion_5m": "1/4",
      "bb_1h": 0,
      "vol_5m_mult": 1,
      "taker_buy_pct": 50,
      "ob_ratio": 1.77,
      "motivo": "VERDE -> ROJA DIRECTA (sin Amarilla) • Max 136.0%",
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=PORTAL&price=0.01864&change=8.29",
      "_es_fast": 1,
      "_opcion_pg": 1
    },
    {
      "moneda": "IOTX",
      "symbol": "IOTXUSDT",
      "carril_vr": "CARRIL RÁPIDO V->R (PATRÓN DIRECTO)",
      "opcion_pregatillo": "SÍ • INYECTADA A E4",
      "tipo_recorrido": "🟢->🔴",
      "retorno_max_hist_pct": 125.31,
      "wins_8pct": 2,
      "potencial_subida": 45.1,
      "precio": 0.003438,
      "var_24h_pct": 7.59,
      "alineacion_5m": "1/4",
      "bb_1h": 0,
      "vol_5m_mult": 1,
      "taker_buy_pct": 50,
      "ob_ratio": 0.79,
      "motivo": "🟢->🔴 • Max 0.0%",
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=IOTX&price=0.003438&change=7.59",
      "_es_fast": 1,
      "_opcion_pg": 1
    },
    {
      "moneda": "BREV",
      "symbol": "BREVUSDT",
      "carril_vr": "CARRIL RÁPIDO V->R (PATRÓN DIRECTO)",
      "opcion_pregatillo": "SÍ • INYECTADA A E4",
      "tipo_recorrido": "VERDE -> ROJA DIRECTA (sin Amarilla)",
      "retorno_max_hist_pct": 98.58,
      "wins_8pct": 2,
      "potencial_subida": 46.7,
      "precio": 0.0525,
      "var_24h_pct": 7.23,
      "alineacion_5m": "1/4",
      "bb_1h": 0,
      "vol_5m_mult": 1,
      "taker_buy_pct": 50,
      "ob_ratio": 1.32,
      "motivo": "VERDE -> ROJA DIRECTA (sin Amarilla) • Max 98.6%",
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=BREV&price=0.0525&change=7.23",
      "_es_fast": 1,
      "_opcion_pg": 1
    },
    {
      "moneda": "SHELL",
      "symbol": "SHELLUSDT",
      "carril_vr": "CARRIL RÁPIDO V->R (PATRÓN DIRECTO)",
      "opcion_pregatillo": "SÍ • INYECTADA A E4",
      "tipo_recorrido": "VERDE -> ROJA DIRECTA (sin Amarilla)",
      "retorno_max_hist_pct": 87.23,
      "wins_8pct": 7,
      "potencial_subida": 58.8,
      "precio": 0.03148,
      "var_24h_pct": 10.19,
      "alineacion_5m": "1/4",
      "bb_1h": 0,
      "vol_5m_mult": 1,
      "taker_buy_pct": 50,
      "ob_ratio": 0.92,
      "motivo": "VERDE -> ROJA DIRECTA (sin Amarilla) • Max 87.2%",
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=SHELL&price=0.03148&change=10.19",
      "_es_fast": 1,
      "_opcion_pg": 1
    },
    {
      "moneda": "ACT",
      "symbol": "ACTUSDT",
      "carril_vr": "CARRIL RÁPIDO V->R (PATRÓN DIRECTO)",
      "opcion_pregatillo": "SÍ • INYECTADA A E4",
      "tipo_recorrido": "VERDE -> ROJA DIRECTA (V->R)",
      "retorno_max_hist_pct": 78.41,
      "wins_8pct": 11,
      "potencial_subida": 53.3,
      "precio": 0.01216,
      "var_24h_pct": 11.1,
      "alineacion_5m": "1/4",
      "bb_1h": 0,
      "vol_5m_mult": 1,
      "taker_buy_pct": 50,
      "ob_ratio": 1.53,
      "motivo": "VERDE -> ROJA DIRECTA (V->R) • Max 78.4%",
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=ACT&price=0.01216&change=11.1",
      "_es_fast": 1,
      "_opcion_pg": 1
    },
    {
      "moneda": "DODO",
      "symbol": "DODOUSDT",
      "carril_vr": "CARRIL RÁPIDO V->R (PATRÓN DIRECTO)",
      "opcion_pregatillo": "SÍ • INYECTADA A E4",
      "tipo_recorrido": "VERDE -> ROJA DIRECTA (sin Amarilla)",
      "retorno_max_hist_pct": 75.72,
      "wins_8pct": 9,
      "potencial_subida": 67.5,
      "precio": 0.03412,
      "var_24h_pct": 11.15,
      "alineacion_5m": "1/4",
      "bb_1h": 0,
      "vol_5m_mult": 1,
      "taker_buy_pct": 50,
      "ob_ratio": 0.41,
      "motivo": "VERDE -> ROJA DIRECTA (sin Amarilla) • Max 75.7%",
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=DODO&price=0.03412&change=11.15",
      "_es_fast": 1,
      "_opcion_pg": 1
    },
    {
      "moneda": "ALGO",
      "symbol": "ALGOUSDT",
      "carril_vr": "CARRIL RÁPIDO V->R (PATRÓN DIRECTO)",
      "opcion_pregatillo": "SÍ • INYECTADA A E4",
      "tipo_recorrido": "VERDE -> ROJA DIRECTA (🟢->🔴)",
      "retorno_max_hist_pct": 74.5,
      "wins_8pct": 4,
      "potencial_subida": 48.8,
      "precio": 0.0932,
      "var_24h_pct": 6.38,
      "alineacion_5m": "1/4",
      "bb_1h": 0,
      "vol_5m_mult": 1,
      "taker_buy_pct": 50,
      "ob_ratio": 1.46,
      "motivo": "VERDE -> ROJA DIRECTA (🟢->🔴) • Max 74.5%",
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=ALGO&price=0.0932&change=6.38",
      "_es_fast": 1,
      "_opcion_pg": 1
    },
    {
      "moneda": "ONE",
      "symbol": "ONEUSDT",
      "carril_vr": "CARRIL RÁPIDO V->R (PATRÓN DIRECTO)",
      "opcion_pregatillo": "SÍ • INYECTADA A E4",
      "tipo_recorrido": "VERDE -> ROJA DIRECTA (sin Amarilla)",
      "retorno_max_hist_pct": 69.87,
      "wins_8pct": 11,
      "potencial_subida": 55,
      "precio": 0.000871,
      "var_24h_pct": 5.88,
      "alineacion_5m": "1/4",
      "bb_1h": 0,
      "vol_5m_mult": 1,
      "taker_buy_pct": 50,
      "ob_ratio": 1.84,
      "motivo": "VERDE -> ROJA DIRECTA (sin Amarilla) • Max 69.9%",
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=ONE&price=0.000871&change=5.88",
      "_es_fast": 1,
      "_opcion_pg": 1
    },
    {
      "moneda": "VTHO",
      "symbol": "VTHOUSDT",
      "carril_vr": "CARRIL RÁPIDO V->R (PATRÓN DIRECTO)",
      "opcion_pregatillo": "SÍ • INYECTADA A E4",
      "tipo_recorrido": "VERDE -> ROJA DIRECTA (🟢->🔴)",
      "retorno_max_hist_pct": 68.8,
      "wins_8pct": 1,
      "potencial_subida": 40.8,
      "precio": 0.000336,
      "var_24h_pct": 6.58,
      "alineacion_5m": "1/4",
      "bb_1h": 0,
      "vol_5m_mult": 1,
      "taker_buy_pct": 50,
      "ob_ratio": 0.93,
      "motivo": "VERDE -> ROJA DIRECTA (🟢->🔴) • Max 68.8%",
      "dashboard_url": "https://gregarious-frangollo-0346c5.netlify.app/?coin=VTHO&price=0.000336&change=6.58",
      "_es_fast": 1,
      "_opcion_pg": 1
    }
  ],
  "total_candidatas": 25
}
