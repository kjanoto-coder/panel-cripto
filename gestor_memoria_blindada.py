#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
gestor_memoria_blindada.py (PASO 2 • GUARDIÁN INMUTABLE DE MEMORIA + SEGUIMIENTO)
================================================================================
Módulo central de persistencia para `panel-cripto`.
- Garantiza política APPEND-ONLY (Cero borrados): ninguna moneda detectada sale jamás
  de `historial_maestro_blindado.json`.
- Aplica candado físico anti-borrado: aborta con RuntimeError si len(nuevo) < len(previo).
- Sincroniza `historial_maestro_blindado.json` con:
    * `estado_alertas_cripto.json`
    * `senales_en_vivo.json`
    * `historico_alertas.csv`
    * `AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v12_TESOROS_CICLO.xlsx`
    * Binance Spot en vivo (barrido abierto de compresión 1H BB_Width <= 3.5%)
"""

from __future__ import annotations

import csv
import json
import logging
import math
import os
import re
import shutil
import tempfile
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional, Set, Tuple
from urllib.request import Request, urlopen

try:
    from zoneinfo import ZoneInfo

    ART_TZ = ZoneInfo("America/Argentina/Buenos_Aires")
except Exception:
    ART_TZ = timezone(timedelta(hours=-3))

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | [memoria_blindada] %(message)s",
    datefmt="%Y-%m-%d %H:%M:%S",
)
logger = logging.getLogger("gestor_memoria_blindada")

BOVEDA_PATH = Path(os.getenv("BOVEDA_JSON_PATH", "historial_maestro_blindado.json").strip())
STATE_JSON_PATH = Path(os.getenv("STATE_JSON_PATH", "estado_alertas_cripto.json").strip())
SIGNALS_JSON_PATH = Path(os.getenv("SIGNALS_JSON_PATH", "senales_en_vivo.json").strip())
HIST_CSV_PATH = Path(os.getenv("HISTORICO_ALERTAS_CSV", "historico_alertas.csv").strip())
BACKUPS_DIR = Path("backups")

BINANCE_ENDPOINTS = [
    "https://data-api.binance.vision",
    "https://api.binance.com",
]

EXCLUDED_TOKENS = {
    "BTC", "ETH", "BNB", "SOL", "USDT", "USDC", "FDUSD", "TUSD", "BUSD", "DAI",
    "USDE", "XUSD", "EUR", "USD1", "U", "WBTC", "WETH", "STETH", "PAXG",
}
VALID_TICKER_RE = re.compile(r"^[A-Z0-9]{2,15}$")


def ahora_art() -> datetime:
    return datetime.now(ART_TZ)


def normalize_coin(raw: Any) -> str:
    if raw is None:
        return ""
    s = str(raw).strip().upper()
    for suf in ("/USDT", "-USDT", "_USDT", "USDT"):
        if s.endswith(suf) and len(s) > len(suf):
            s = s[: -len(suf)]
            break
    if not VALID_TICKER_RE.match(s) or s in EXCLUDED_TOKENS:
        return ""
    if s.endswith("B") and len(s) >= 4 and s[:-1].isalpha():
        return ""
    return s


def safe_float(val: Any, default: float = 0.0) -> float:
    try:
        if val is None or val == "":
            return default
        if isinstance(val, str):
            val = val.replace("$", "").replace("%", "").replace(",", "").strip()
        f = float(val)
        return default if (math.isnan(f) or math.isinf(f)) else f
    except Exception:
        return default


def safe_int(val: Any, default: int = 0) -> int:
    return int(round(safe_float(val, float(default))))


def _http_get_json(path_q: str, timeout: int = 6) -> Any:
    last_exc: Optional[Exception] = None
    for base in BINANCE_ENDPOINTS:
        try:
            req = Request(
                f"{base}{path_q}",
                headers={"User-Agent": "MemoriaBlindada/1.0", "Accept": "application/json"},
            )
            with urlopen(req, timeout=timeout) as resp:
                return json.loads(resp.read().decode("utf-8"))
        except Exception as exc:
            last_exc = exc
    if last_exc:
        raise last_exc
    return None


def cargar_boveda(path: Path = BOVEDA_PATH) -> Dict[str, Dict[str, Any]]:
    """Carga la bóveda inmutable. Si no existe aún, ejecuta inicializar_boveda automáticamente."""
    if not path.exists():
        logger.info("Bóveda %s no encontrada; ejecutando migración inicial...", path.name)
        try:
            import inicializar_boveda
            inicializar_boveda.main()
        except Exception as exc:
            logger.warning("No se pudo ejecutar inicializar_boveda (%s); iniciando vacía.", exc)
            return {}

    if not path.exists():
        return {}

    data = json.loads(path.read_text(encoding="utf-8"))
    if isinstance(data, dict) and isinstance(data.get("monedas"), dict):
        return data["monedas"]
    raise RuntimeError(f"Formato corrupto en {path.name}: abortando para evitar sobrescritura.")


def guardar_boveda_blindada(
    boveda: Dict[str, Dict[str, Any]],
    path: Path = BOVEDA_PATH,
) -> None:
    """Guarda la bóveda aplicando el Candado Anti-Borrado y Backup Diario."""
    prev_count = 0
    if path.exists():
        prev_data = json.loads(path.read_text(encoding="utf-8"))
        prev_monedas = prev_data.get("monedas", {}) if isinstance(prev_data, dict) else {}
        prev_count = len(prev_monedas)

        # CANDADO 1: Jamás permitir pérdida de monedas registradas
        if len(boveda) < prev_count:
            raise RuntimeError(
                f"CANDADO ANTI-BORRADO DISPARADO: intento de guardar {len(boveda)} monedas "
                f"cuando había {prev_count}. Escritura bloqueada."
            )

        # CANDADO 2: Asegurar que ninguna clave previa haya desaparecido
        faltantes = set(prev_monedas.keys()) - set(boveda.keys())
        if faltantes:
            raise RuntimeError(
                f"CANDADO ANTI-BORRADO DISPARADO: faltan {len(faltantes)} monedas previas "
                f"({sorted(list(faltantes))[:10]}). Escritura bloqueada."
            )

        # CANDADO 3: Backup rotativo diario antes de sobrescribir
        BACKUPS_DIR.mkdir(parents=True, exist_ok=True)
        bkp_file = BACKUPS_DIR / f"historial_{ahora_art().strftime('%Y%m%d')}.json"
        if not bkp_file.exists():
            shutil.copy2(path, bkp_file)

    ts_art = ahora_art()
    payload = {
        "version": "1.0-BOVEDA-INMUTABLE",
        "politica_retencion": "APPEND_ONLY_ZERO_DELETE",
        "actualizado_utc": datetime.now(timezone.utc).isoformat(),
        "actualizado_art": ts_art.strftime("%Y-%m-%d %H:%M:%S ART"),
        "total_monedas_blindadas": len(boveda),
        "monedas": dict(sorted(boveda.items(), key=lambda x: x[0])),
    }

    # CANDADO 4: Serializar primero en memoria (falla si hay NaN/Inf) y escribir atómicamente
    raw = json.dumps(payload, ensure_ascii=False, indent=2, allow_nan=False)
    fd, tmp_name = tempfile.mkstemp(prefix=".boveda_", suffix=".tmp", dir=str(path.parent))
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            fh.write(raw)
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(str(tmp_path), str(path))
        logger.info("Bóveda sellada OK: %d monedas blindadas (previas=%d).", len(boveda), prev_count)
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except Exception:
                pass


def registrar_o_actualizar_moneda(
    boveda: Dict[str, Dict[str, Any]],
    coin: str,
    precio: float = 0.0,
    color: str = "",
    estado_ciclo: str = "",
    fuente: str = "SCAN_VIVO",
    bb_1h: float = 0.0,
    vol_5m: float = 0.0,
    taker_buy: float = 0.0,
    ob_ratio: float = 0.0,
    alineacion_5m: str = "",
    es_tesoro_rojo: bool = False,
) -> Dict[str, Any]:
    """Inserta una moneda nueva o actualiza métricas de seguimiento sin borrar su piso inicial."""
    c = normalize_coin(coin)
    if not c:
        return {}

    hoy = ahora_art().strftime("%Y-%m-%d")
    c_norm = color.strip().upper() if color else ""

    if c not in boveda:
        boveda[c] = {
            "moneda": c,
            "symbol": f"{c}USDT",
            "id_registro": f"{c}_{hoy.replace('-', '')}",
            "fecha_primera_deteccion": hoy,
            "fecha_ultima_actividad": hoy,
            "precio_piso_inicial": precio,
            "precio_actual": precio,
            "precio_maximo_alcanzado": precio,
            "max_subida_pct": 0.0,
            "color_origen": c_norm or "VERDE",
            "color_actual": c_norm or "VERDE",
            "estado_ciclo": estado_ciclo or "DETECTADA_PISO",
            "es_tesoro_rojo": bool(es_tesoro_rojo or c_norm == "ROJO"),
            "total_apariciones": 1,
            "wins_8pct_hist": 0,
            "metricas_vivas": {
                "bb_1h": round(bb_1h, 2),
                "vol_5m_mult": round(vol_5m, 2),
                "taker_buy_pct": round(taker_buy, 1),
                "ob_ratio": round(ob_ratio, 2),
                "alineacion_5m": alineacion_5m or "1/4",
            },
            "fuentes_confirmadas": [fuente],
            "historial_fases": [
                {"fecha": hoy, "color": c_norm or "VERDE", "precio": precio, "fuente": fuente}
            ],
        }
        return boveda[c]

    reg = boveda[c]
    reg["fecha_ultima_actividad"] = hoy
    reg["total_apariciones"] = safe_int(reg.get("total_apariciones"), 0) + 1
    if fuente and fuente not in reg.setdefault("fuentes_confirmadas", []):
        reg["fuentes_confirmadas"].append(fuente)

    if precio > 0:
        if safe_float(reg.get("precio_piso_inicial"), 0.0) <= 0:
            reg["precio_piso_inicial"] = precio
        reg["precio_actual"] = precio
        p_max = max(precio, safe_float(reg.get("precio_maximo_alcanzado"), 0.0))
        reg["precio_maximo_alcanzado"] = p_max
        p_ini = safe_float(reg.get("precio_piso_inicial"), 0.0)
        if p_ini > 0 and p_max > p_ini:
            reg["max_subida_pct"] = round(((p_max - p_ini) / p_ini) * 100.0, 2)

    if c_norm:
        reg["color_actual"] = c_norm
        if c_norm == "ROJO":
            reg["es_tesoro_rojo"] = True
    if es_tesoro_rojo:
        reg["es_tesoro_rojo"] = True
    if estado_ciclo:
        reg["estado_ciclo"] = estado_ciclo

    mv = reg.setdefault("metricas_vivas", {})
    if bb_1h > 0:
        mv["bb_1h"] = round(bb_1h, 2)
    if vol_5m > 0:
        mv["vol_5m_mult"] = round(vol_5m, 2)
    if taker_buy > 0:
        mv["taker_buy_pct"] = round(taker_buy, 1)
    if ob_ratio > 0:
        mv["ob_ratio"] = round(ob_ratio, 2)
    if alineacion_5m and alineacion_5m not in ("-", "0/4", "N/A"):
        mv["alineacion_5m"] = alineacion_5m

    return reg


def _analizar_compresion_binance(coin: str, timeout: int = 5) -> Optional[Dict[str, Any]]:
    sym = f"{coin}USDT"
    try:
        k1h = _http_get_json(f"/api/v3/klines?symbol={sym}&interval=1h&limit=25", timeout=timeout)
        if not isinstance(k1h, list) or len(k1h) < 20:
            return None
        closes_1h = [safe_float(x[4]) for x in k1h[-20:]]
        sma20 = sum(closes_1h) / 20.0
        if sma20 <= 0:
            return None
        std20 = math.sqrt(sum((c - sma20) ** 2 for c in closes_1h) / 20.0)
        bb_1h = round(((4.0 * std20) / sma20) * 100.0, 2)

        k5m = _http_get_json(f"/api/v3/klines?symbol={sym}&interval=5m&limit=100", timeout=timeout)
        if not isinstance(k5m, list) or len(k5m) < 25:
            return None
        closes_5m = [safe_float(x[4]) for x in k5m]
        vols_5m = [safe_float(x[5]) for x in k5m]
        tvols_5m = [safe_float(x[9]) for x in k5m]

        def _ema(vals: List[float], p: int) -> float:
            k = 2.0 / (p + 1)
            e = vals[0]
            for v in vals[1:]:
                e = v * k + e * (1.0 - k)
            return e

        ema7 = _ema(closes_5m[-35:], 7)
        ema25 = _ema(closes_5m[-60:], 25)
        ema99 = _ema(closes_5m, len(closes_5m))
        precio = closes_5m[-1]
        al_pts = sum([
            1 if ema7 > ema25 else 0,
            1 if ema25 > ema99 else 0,
            1 if precio > ema7 else 0,
            1 if closes_5m[-1] > closes_5m[-2] else 0,
        ])

        avg_v = sum(vols_5m[-21:-1]) / 20.0 if len(vols_5m) >= 21 else max(vols_5m[-1], 1e-9)
        vol_mult = round(vols_5m[-1] / avg_v, 2) if avg_v > 0 else 1.0
        sv3 = sum(vols_5m[-3:])
        stv3 = sum(tvols_5m[-3:])
        taker_pct = round((stv3 / sv3) * 100.0, 1) if sv3 > 0 else 50.0

        return {
            "moneda": coin,
            "precio": precio,
            "bb_1h": bb_1h,
            "alineacion_5m": f"{al_pts}/4",
            "vol_5m_mult": vol_mult,
            "taker_buy_pct": taker_pct,
        }
    except Exception:
        return None


def sincronizar_boveda_con_mercado_y_jsons() -> Dict[str, Dict[str, Any]]:
    """Sincroniza la bóveda con los JSON vivos y actualiza seguimiento en Binance Spot."""
    boveda = cargar_boveda(BOVEDA_PATH)

    # 1. Absorber cualquier señal recién generada por bot_pre_explosion_v3 en senales_en_vivo.json / estado_alertas_cripto.json
    for jpath in (SIGNALS_JSON_PATH, STATE_JSON_PATH):
        if not jpath.exists():
            continue
        try:
            data = json.loads(jpath.read_text(encoding="utf-8"))
            if not isinstance(data, dict):
                continue
            items = []
            if isinstance(data.get("activos"), list):
                items.extend(data["activos"])
            c13 = data.get("cadena_v13") or data.get("cadena_v12") or {}
            if isinstance(c13, dict):
                for sec in ("pregatillo_5m", "comprimidas", "ganadoras_hoy"):
                    if isinstance(c13.get(sec), list):
                        items.extend(c13[sec])
            for it in items:
                if not isinstance(it, dict):
                    continue
                c = normalize_coin(it.get("coin") or it.get("moneda") or it.get("symbol"))
                if not c:
                    continue
                registrar_o_actualizar_moneda(
                    boveda,
                    coin=c,
                    precio=safe_float(it.get("precio") or it.get("precio_actual"), 0.0),
                    color=str(it.get("bloque") or it.get("color") or ""),
                    estado_ciclo="PRE_GATILLO_5M" if safe_float(it.get("bb_1h"), 0.0) <= 3.8 else "EN_ACUMULACION",
                    fuente=f"VIVO:{jpath.name}",
                    bb_1h=safe_float(it.get("bb_1h"), 0.0),
                    vol_5m=safe_float(it.get("vol_5m_mult"), 0.0),
                    taker_buy=safe_float(it.get("taker_buy_pct"), 0.0),
                    ob_ratio=safe_float(it.get("ob_ratio"), 0.0),
                    alineacion_5m=str(it.get("alineacion_5m") or ""),
                )
        except Exception as exc:
            logger.warning("Error leyendo %s: %s", jpath.name, exc)

    # 2. Actualizar precios y compresión en vivo desde Binance para toda la bóveda + barrido abierto
    try:
        tickers_raw = _http_get_json("/api/v3/ticker/24hr", timeout=8)
        tickers_map: Dict[str, Dict[str, float]] = {}
        if isinstance(tickers_raw, list):
            for row in tickers_raw:
                sym = str(row.get("symbol") or "").upper()
                if not sym.endswith("USDT"):
                    continue
                c = normalize_coin(sym)
                if not c:
                    continue
                lp = safe_float(row.get("lastPrice"), 0.0)
                qv = safe_float(row.get("quoteVolume"), 0.0)
                chg = safe_float(row.get("priceChangePercent"), 0.0)
                if lp > 0:
                    tickers_map[c] = {"precio": lp, "quote_vol": qv, "var_24h": chg}

        # Actualizar precios de TODAS las monedas ya guardadas en la bóveda (sin borrar ninguna)
        for c, reg in boveda.items():
            if c in tickers_map:
                p_live = tickers_map[c]["precio"]
                reg["precio_actual"] = p_live
                p_max = max(p_live, safe_float(reg.get("precio_maximo_alcanzado"), 0.0))
                reg["precio_maximo_alcanzado"] = p_max
                p_ini = safe_float(reg.get("precio_piso_inicial"), 0.0)
                if p_ini > 0 and p_max > p_ini:
                    reg["max_subida_pct"] = round(((p_max - p_ini) / p_ini) * 100.0, 2)

        # Seleccionar candidatas a medir BB 1H: Tesoros Rojos + monedas en acumulación + líquidas silenciosas
        eval_coins: List[str] = [
            c for c, r in boveda.items()
            if c in tickers_map and (r.get("es_tesoro_rojo") or r.get("estado_ciclo") in ("EN_ACUMULACION", "PRE_GATILLO_5M", "DETECTADA_PISO"))
        ][:110]

        silenciosas = sorted(
            [
                (c, t["quote_vol"])
                for c, t in tickers_map.items()
                if c not in eval_coins and t["quote_vol"] >= 1_200_000.0 and -7.0 <= t["var_24h"] <= 9.0
            ],
            key=lambda x: -x[1],
        )[:90]
        eval_coins.extend([c for c, _ in silenciosas])

        comprimidas_vivas: List[Dict[str, Any]] = []
        with ThreadPoolExecutor(max_workers=14) as ex:
            futs = {ex.submit(_analizar_compresion_binance, c): c for c in eval_coins}
            for fut in as_completed(futs):
                res = fut.result()
                if not res:
                    continue
                c = res["moneda"]
                bb = res["bb_1h"]
                if c in boveda or (0.0 < bb <= 3.4):
                    est = "PRE_GATILLO_5M" if (0.0 < bb <= 3.6) else "EN_ACUMULACION"
                    reg = registrar_o_actualizar_moneda(
                        boveda,
                        coin=c,
                        precio=res["precio"],
                        estado_ciclo=est,
                        fuente="BINANCE_COMPRESION_1H" if c not in boveda else "SEGUIMIENTO_VIVO",
                        bb_1h=bb,
                        vol_5m=res["vol_5m_mult"],
                        taker_buy=res["taker_buy_pct"],
                        alineacion_5m=res["alineacion_5m"],
                    )
                    if 0.0 < bb <= 3.6:
                        comprimidas_vivas.append(reg)

        # 3. Volcar las comprimidas activas hacia senales_en_vivo.json para que Matriz Central las tome directo
        if comprimidas_vivas and SIGNALS_JSON_PATH.exists():
            try:
                sig_data = json.loads(SIGNALS_JSON_PATH.read_text(encoding="utf-8"))
                if isinstance(sig_data, dict):
                    c13 = sig_data.setdefault("cadena_v13", {})
                    if isinstance(c13, dict):
                        prev_comp = [x for x in c13.get("comprimidas", []) if isinstance(x, dict)]
                        seen_c = {normalize_coin(x.get("coin") or x.get("moneda")) for x in prev_comp}
                        for r in sorted(comprimidas_vivas, key=lambda x: safe_float(x.get("metricas_vivas", {}).get("bb_1h"), 99.0))[:30]:
                            cm = r["moneda"]
                            if cm not in seen_c:
                                mv = r.get("metricas_vivas", {})
                                prev_comp.append({
                                    "coin": cm,
                                    "symbol": f"{cm}USDT",
                                    "precio": r.get("precio_actual", 0.0),
                                    "bb_1h": mv.get("bb_1h", 0.0),
                                    "alineacion_5m": mv.get("alineacion_5m", "1/4"),
                                    "vol_5m_mult": mv.get("vol_5m_mult", 1.0),
                                    "taker_buy_pct": mv.get("taker_buy_pct", 50.0),
                                    "estado_cazador": "🔒 BÓVEDA BLINDADA • COMPRESIÓN 1H",
                                })
                                seen_c.add(cm)
                        c13["comprimidas"] = prev_comp
                        SIGNALS_JSON_PATH.write_text(json.dumps(sig_data, ensure_ascii=False, indent=2), encoding="utf-8")
            except Exception as exc:
                logger.warning("No se pudo inyectar comprimidas en %s: %s", SIGNALS_JSON_PATH.name, exc)

    except Exception as exc:
        logger.warning("Error en actualización Binance (%s); se conserva bóveda intacta.", exc)

    guardar_boveda_blindada(boveda, BOVEDA_PATH)
    return boveda


if __name__ == "__main__":
    sincronizar_boveda_con_mercado_y_jsons()
