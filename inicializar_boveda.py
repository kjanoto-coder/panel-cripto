#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
inicializar_boveda.py (PASO 1 • MIGRADOR HISTÓRICO A BÓVEDA INMUTABLE)
====================================================================
Barre TODAS las fuentes históricas y vivas presentes en el repositorio `panel-cripto`:
  1. `historico_alertas.csv` y cualquier respaldo `*alertas*.csv` / `*telegram*.csv`
  2. `HISTORICO_CAZADOR_TACTICO_MAESTRO_V6.xlsx` (hojas 2_RADAR_ACTIVO_IA, 3_REGISTRO_MAESTRO, 7_SEGUIMIENTO_GRADUADAS_30D)
  3. `AUDITORIA_MAESTRA_UNIFICADA_OCT_DIC_2026_v12_TESOROS_CICLO.xlsx` (1_BASE_MAESTRA_480, 5B, 5C, 5D, 5E, 6, 10)
  4. `MATRIZ_CENTRAL_MAESTRA.xlsx` (si existe)
  5. `estado_alertas_cripto.json`, `senales_en_vivo.json`, `historial_pool_verde.json`, `reporte_ia_tactico.json`

Construye y sella `historial_maestro_blindado.json` (y su primer backup en `backups/`)
sin descartar ni una sola moneda desde octubre de 2026 en adelante.
"""

from __future__ import annotations

import csv
import glob
import json
import math
import os
import re
import shutil
import tempfile
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any, Dict, List, Optional

try:
    import pandas as pd
except ImportError:
    pd = None

try:
    from zoneinfo import ZoneInfo

    ART_TZ = ZoneInfo("America/Argentina/Buenos_Aires")
except Exception:
    ART_TZ = timezone(timedelta(hours=-3))

BOVEDA_PATH = Path(os.getenv("BOVEDA_JSON_PATH", "historial_maestro_blindado.json").strip())
BACKUPS_DIR = Path("backups")

EXCLUDED_TOKENS = {
    "BTC", "ETH", "BNB", "SOL", "USDT", "USDC", "FDUSD", "TUSD", "BUSD", "DAI",
    "USDE", "XUSD", "EUR", "USD1", "U", "WBTC", "WETH", "STETH", "PAXG",
    "MONEDA", "TICKER", "SYMBOL", "COIN", "PAR", "ACTIVO",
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
    if not VALID_TICKER_RE.match(s):
        return ""
    if s in EXCLUDED_TOKENS:
        return ""
    if s.endswith("B") and len(s) >= 4 and s[:-1].isalpha():
        return ""
    return s


def safe_float(val: Any, default: float = 0.0) -> float:
    if val is None:
        return default
    if isinstance(val, (int, float)):
        f = float(val)
        return default if (math.isnan(f) or math.isinf(f)) else f
    s = str(val).strip()
    if not s or s.upper() in ("-", "N/A", "NAN", "NONE", "NULL", "—"):
        return default
    s = s.replace("$", "").replace("%", "").replace(",", "").strip()
    try:
        f = float(s)
        return default if (math.isnan(f) or math.isinf(f)) else f
    except Exception:
        return default


def safe_int(val: Any, default: int = 0) -> int:
    return int(round(safe_float(val, float(default))))


def clean_date(raw: Any) -> str:
    s = str(raw or "").strip()
    m = re.search(r"(\d{4}-\d{2}-\d{2})", s)
    if m:
        return m.group(1)
    m2 = re.search(r"(\d{2})[-/](\d{2})[-/](\d{4})", s)
    if m2:
        return f"{m2.group(3)}-{m2.group(2)}-{m2.group(1)}"
    return ""


def normalize_color(raw: Any) -> str:
    s = str(raw or "").strip().upper()
    if "ROJ" in s or "🔴" in s or "3⭐" in s:
        return "ROJO"
    if "AMARILL" in s or "🟡" in s or "2⭐" in s:
        return "AMARILLO"
    if "VERDE" in s or "🟢" in s or "1⭐" in s:
        return "VERDE"
    return ""


def _registrar_evento(
    boveda: Dict[str, Dict[str, Any]],
    coin: str,
    fecha: str = "",
    precio: float = 0.0,
    precio_max: float = 0.0,
    color: str = "",
    estado_ciclo: str = "",
    fuente: str = "",
    bb_1h: float = 0.0,
    vol_5m: float = 0.0,
    taker_buy: float = 0.0,
    ob_ratio: float = 0.0,
    alineacion_5m: str = "",
    wins_8pct: int = 0,
    reps: int = 1,
    es_tesoro_rojo: bool = False,
) -> None:
    c = normalize_coin(coin)
    if not c:
        return

    hoy = ahora_art().strftime("%Y-%m-%d")
    f_clean = clean_date(fecha)
    c_norm = normalize_color(color)

    if c not in boveda:
        p_ini = precio if precio > 0 else precio_max
        p_top = max(p_ini, precio_max)
        rec_pct = round(((p_top - p_ini) / p_ini) * 100.0, 2) if (p_ini > 0 and p_top > p_ini) else 0.0
        boveda[c] = {
            "moneda": c,
            "symbol": f"{c}USDT",
            "id_registro": f"{c}_{(f_clean or hoy).replace('-', '')}",
            "fecha_primera_deteccion": f_clean or hoy,
            "fecha_ultima_actividad": f_clean or hoy,
            "precio_piso_inicial": p_ini,
            "precio_actual": precio if precio > 0 else p_ini,
            "precio_maximo_alcanzado": p_top,
            "max_subida_pct": rec_pct,
            "color_origen": c_norm or "VERDE",
            "color_actual": c_norm or "VERDE",
            "estado_ciclo": estado_ciclo or "EN_ACUMULACION",
            "es_tesoro_rojo": bool(es_tesoro_rojo or c_norm == "ROJO"),
            "total_apariciones": max(1, reps),
            "wins_8pct_hist": max(0, wins_8pct),
            "metricas_vivas": {
                "bb_1h": round(bb_1h, 2),
                "vol_5m_mult": round(vol_5m, 2),
                "taker_buy_pct": round(taker_buy, 1),
                "ob_ratio": round(ob_ratio, 2),
                "alineacion_5m": alineacion_5m or "1/4",
            },
            "fuentes_confirmadas": [fuente] if fuente else [],
            "historial_fases": [
                {
                    "fecha": f_clean or hoy,
                    "color": c_norm or "VERDE",
                    "precio": p_ini,
                    "fuente": fuente or "MIGRACION",
                }
            ],
        }
        return

    reg = boveda[c]
    if fuente and fuente not in reg["fuentes_confirmadas"]:
        reg["fuentes_confirmadas"].append(fuente)

    if f_clean:
        if not reg["fecha_primera_deteccion"] or f_clean < reg["fecha_primera_deteccion"]:
            reg["fecha_primera_deteccion"] = f_clean
            reg["id_registro"] = f"{c}_{f_clean.replace('-', '')}"
            if precio > 0:
                reg["precio_piso_inicial"] = precio
        if f_clean >= reg["fecha_ultima_actividad"]:
            reg["fecha_ultima_actividad"] = f_clean
            if c_norm:
                reg["color_actual"] = c_norm

    if precio > 0:
        if reg["precio_piso_inicial"] <= 0 or precio < reg["precio_piso_inicial"]:
            reg["precio_piso_inicial"] = precio
        reg["precio_actual"] = precio

    top_cand = max(precio, precio_max, reg["precio_maximo_alcanzado"])
    reg["precio_maximo_alcanzado"] = top_cand
    if reg["precio_piso_inicial"] > 0 and top_cand > reg["precio_piso_inicial"]:
        reg["max_subida_pct"] = round(
            ((top_cand - reg["precio_piso_inicial"]) / reg["precio_piso_inicial"]) * 100.0, 2
        )

    reg["total_apariciones"] = max(reg["total_apariciones"] + (1 if reps == 1 else 0), reps)
    reg["wins_8pct_hist"] = max(reg["wins_8pct_hist"], wins_8pct)
    if es_tesoro_rojo or c_norm == "ROJO":
        reg["es_tesoro_rojo"] = True
    if estado_ciclo in ("PRE_GATILLO_5M", "EXPANSION_ACTIVA"):
        reg["estado_ciclo"] = estado_ciclo

    mv = reg["metricas_vivas"]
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

    if f_clean and (precio > 0 or c_norm):
        ya_existe_hito = any(
            h.get("fecha") == f_clean and h.get("fuente") == fuente
            for h in reg["historial_fases"]
        )
        if not ya_existe_hito and len(reg["historial_fases"]) < 120:
            reg["historial_fases"].append(
                {
                    "fecha": f_clean,
                    "color": c_norm or reg["color_actual"],
                    "precio": precio or reg["precio_actual"],
                    "fuente": fuente or "MIGRACION",
                }
            )


def ingestar_csvs(boveda: Dict[str, Dict[str, Any]]) -> int:
    archivos = sorted(set(glob.glob("*.csv")))
    count = 0
    for fp in archivos:
        p = Path(fp)
        try:
            raw = p.read_text(encoding="utf-8", errors="ignore")
            delim = ";" if raw[:2048].count(";") > raw[:2048].count(",") else ","
            reader = csv.DictReader(raw.splitlines(), delimiter=delim)
            for row in reader:
                if not row:
                    continue
                coin, fecha, color, precio = "", "", "", 0.0
                for k, v in row.items():
                    kl = (k or "").strip().lower()
                    vs = (v or "").strip()
                    if not vs:
                        continue
                    if kl in ("moneda", "ticker", "coin", "symbol", "par", "activo"):
                        coin = normalize_coin(vs)
                    elif kl in ("fecha", "date", "timestamp", "fecha_alerta", "dia"):
                        fecha = clean_date(vs)
                    elif kl in ("color", "fase", "semaforo", "catalogacion", "estado"):
                        color = vs
                    elif kl in ("precio", "price", "precio_inicial", "precio_alerta"):
                        precio = safe_float(vs, 0.0)
                if not coin:
                    for vs in row.values():
                        c_try = normalize_coin(vs)
                        if c_try:
                            coin = c_try
                            break
                if coin:
                    _registrar_evento(
                        boveda,
                        coin=coin,
                        fecha=fecha,
                        precio=precio,
                        color=color or "AMARILLO",
                        estado_ciclo="EN_ACUMULACION",
                        fuente=f"CSV:{p.name}",
                    )
                    count += 1
        except Exception as exc:
            print(f"[WARN] No se pudo leer {p.name}: {exc}")
    return count


def ingestar_jsons(boveda: Dict[str, Dict[str, Any]]) -> int:
    json_files = [
        "historial_maestro_blindado.json",
        "historial_pool_verde.json",
        "estado_alertas_cripto.json",
        "senales_en_vivo.json",
        "reporte_ia_tactico.json",
        "pase_trader_ia.json",
    ]
    count = 0
    for jf_name in json_files:
        p = Path(jf_name)
        if not p.exists():
            continue
        try:
            data = json.loads(p.read_text(encoding="utf-8"))
        except Exception as exc:
            print(f"[WARN] JSON inválido {p.name}: {exc}")
            continue

        if not isinstance(data, dict):
            continue

        # Caso 1: bóveda previa o historial_pool_verde
        monedas_dict = data.get("monedas")
        if isinstance(monedas_dict, dict):
            for k, item in monedas_dict.items():
                if not isinstance(item, dict):
                    continue
                coin = normalize_coin(item.get("moneda") or k)
                if not coin:
                    continue
                mv = item.get("metricas_vivas") if isinstance(item.get("metricas_vivas"), dict) else item
                _registrar_evento(
                    boveda,
                    coin=coin,
                    fecha=item.get("fecha_primera_deteccion") or item.get("primera_vista_art") or "",
                    precio=safe_float(item.get("precio_actual") or item.get("ultimo_precio") or item.get("precio_piso_inicial"), 0.0),
                    precio_max=safe_float(item.get("precio_maximo_alcanzado"), 0.0),
                    color=item.get("color_actual") or item.get("color_origen") or "VERDE",
                    estado_ciclo=item.get("estado_ciclo") or "EN_ACUMULACION",
                    fuente=f"JSON:{p.name}",
                    bb_1h=safe_float(mv.get("bb_1h"), 0.0),
                    vol_5m=safe_float(mv.get("vol_5m_mult"), 0.0),
                    taker_buy=safe_float(mv.get("taker_buy_pct"), 0.0),
                    ob_ratio=safe_float(mv.get("ob_ratio"), 0.0),
                    alineacion_5m=str(mv.get("alineacion_5m") or ""),
                    reps=safe_int(item.get("total_apariciones") or item.get("apariciones"), 1),
                    es_tesoro_rojo=bool(item.get("es_tesoro_rojo", False)),
                )
                count += 1

        # Caso 2: listas en estado_alertas_cripto / senales_en_vivo / reporte_ia_tactico
        listas = []
        for k_list in ("activos", "senales_activas_evaluadas", "listas_trader_activas", "relevos_urgentes_explotar", "en_caja_vigilancia"):
            if isinstance(data.get(k_list), list):
                listas.extend(data[k_list])
        c13 = data.get("cadena_v13") or data.get("cadena_v12") or {}
        if isinstance(c13, dict):
            for k_sub in ("pregatillo_5m", "comprimidas", "ganadoras_hoy"):
                if isinstance(c13.get(k_sub), list):
                    listas.extend(c13[k_sub])

        for item in listas:
            if not isinstance(item, dict):
                continue
            coin = normalize_coin(item.get("coin") or item.get("moneda") or item.get("ticker") or item.get("symbol"))
            if not coin:
                continue
            _registrar_evento(
                boveda,
                coin=coin,
                fecha=item.get("fecha") or item.get("actualizado_art") or "",
                precio=safe_float(item.get("precio") or item.get("precio_actual") or item.get("precio_inicio"), 0.0),
                color=item.get("bloque") or item.get("color") or item.get("etapa_base") or "AMARILLO",
                estado_ciclo="PRE_GATILLO_5M" if safe_float(item.get("bb_1h"), 0.0) <= 3.8 else "EN_ACUMULACION",
                fuente=f"JSON:{p.name}",
                bb_1h=safe_float(item.get("bb_1h"), 0.0),
                vol_5m=safe_float(item.get("vol_5m_mult"), 0.0),
                taker_buy=safe_float(item.get("taker_buy_pct"), 0.0),
                ob_ratio=safe_float(item.get("ob_ratio"), 0.0),
                alineacion_5m=str(item.get("alineacion_5m") or ""),
            )
            count += 1
    return count


def ingestar_excels(boveda: Dict[str, Dict[str, Any]]) -> int:
    if pd is None:
        print("[WARN] pandas no instalado; se omite lectura de Excel en migración.")
        return 0
    xlsx_files = sorted(glob.glob("*.xlsx"))
    count = 0
    for fp in xlsx_files:
        p = Path(fp)
        try:
            xls = pd.ExcelFile(p)
        except Exception as exc:
            print(f"[WARN] No se pudo abrir {p.name}: {exc}")
            continue

        for sname in xls.sheet_names:
            try:
                raw_df = pd.read_excel(xls, sheet_name=sname, header=None)
                if raw_df.empty:
                    continue
                hdr_idx = None
                for idx in range(min(15, len(raw_df))):
                    row_vals = {str(x).strip().upper() for x in raw_df.iloc[idx].values if pd.notna(x)}
                    if row_vals.intersection({"MONEDA", "TICKER", "SYMBOL"}):
                        hdr_idx = idx
                        break
                if hdr_idx is None:
                    continue
                df = pd.read_excel(xls, sheet_name=sname, header=hdr_idx)
                df.columns = [str(c).strip() for c in df.columns]

                col_coin = next((c for c in df.columns if c.upper() in ("MONEDA", "TICKER", "SYMBOL")), None)
                if not col_coin:
                    continue

                col_fecha = next((c for c in df.columns if "FECHA" in c.upper()), None)
                col_p_ini = next((c for c in df.columns if any(k in c.upper() for k in ("PRECIO INIC", "PRECIO_BASE", "PRECIO VERDE", "PRECIO_DETEC", "PRECIO ($)", "PRECIO_ACTUAL", "PRECIO ACTUAL"))), None)
                col_p_max = next((c for c in df.columns if "MÁX" in c.upper() or "MAX" in c.upper()), None)
                col_color = next((c for c in df.columns if any(k in c.upper() for k in ("CATALOG", "ETAPA", "BLOQUE", "COLOR"))), None)
                col_bb = next((c for c in df.columns if "BB" in c.upper()), None)
                col_wins = next((c for c in df.columns if "WINS" in c.upper()), None)
                col_reps = next((c for c in df.columns if "REPS" in c.upper() or "APARIC" in c.upper()), None)

                es_tesoro_sheet = "5E_" in sname.upper() or "TESORO" in sname.upper()
                es_pg_sheet = "6_PREGATILLO" in sname.upper() or "5B_COMPRIMIDAS" in sname.upper()

                for _, row in df.iterrows():
                    coin = normalize_coin(row.get(col_coin))
                    if not coin:
                        continue
                    _registrar_evento(
                        boveda,
                        coin=coin,
                        fecha=clean_date(row.get(col_fecha)) if col_fecha else "",
                        precio=safe_float(row.get(col_p_ini), 0.0) if col_p_ini else 0.0,
                        precio_max=safe_float(row.get(col_p_max), 0.0) if col_p_max else 0.0,
                        color=str(row.get(col_color) or ("ROJO" if es_tesoro_sheet else "VERDE")) if col_color else ("ROJO" if es_tesoro_sheet else "VERDE"),
                        estado_ciclo="PRE_GATILLO_5M" if es_pg_sheet else "EN_ACUMULACION",
                        fuente=f"XLSX:{p.name}:{sname}",
                        bb_1h=safe_float(row.get(col_bb), 0.0) if col_bb else 0.0,
                        wins_8pct=safe_int(row.get(col_wins), 0) if col_wins else 0,
                        reps=safe_int(row.get(col_reps), 1) if col_reps else 1,
                        es_tesoro_rojo=es_tesoro_sheet,
                    )
                    count += 1
            except Exception:
                continue
    return count


def guardar_boveda_atomica(boveda: Dict[str, Dict[str, Any]], target_path: Path = BOVEDA_PATH) -> None:
    if target_path.exists():
        try:
            prev_data = json.loads(target_path.read_text(encoding="utf-8"))
            prev_monedas = prev_data.get("monedas", {}) if isinstance(prev_data, dict) else {}
            if len(boveda) < len(prev_monedas):
                raise RuntimeError(
                    f"CANDADO ANTI-BORRADO ACTIVADO: nuevo={len(boveda)} < previo={len(prev_monedas)}"
                )
            BACKUPS_DIR.mkdir(parents=True, exist_ok=True)
            bkp_file = BACKUPS_DIR / f"historial_{ahora_art().strftime('%Y%m%d')}.json"
            shutil.copy2(target_path, bkp_file)
        except RuntimeError:
            raise
        except Exception as exc:
            print(f"[WARN] No se pudo respaldar bóveda previa: {exc}")

    ts_now = ahora_art()
    payload = {
        "version": "1.0-BOVEDA-INMUTABLE",
        "politica_retencion": "APPEND_ONLY_ZERO_DELETE",
        "actualizado_utc": datetime.now(timezone.utc).isoformat(),
        "actualizado_art": ts_now.strftime("%Y-%m-%d %H:%M:%S ART"),
        "total_monedas_blindadas": len(boveda),
        "monedas": dict(sorted(boveda.items(), key=lambda x: x[0])),
    }

    raw = json.dumps(payload, ensure_ascii=False, indent=2)
    fd, tmp_name = tempfile.mkstemp(prefix=".boveda_", suffix=".tmp", dir=str(target_path.parent))
    tmp_path = Path(tmp_name)
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            fh.write(raw)
            fh.flush()
            os.fsync(fh.fileno())
        os.replace(str(tmp_path), str(target_path))
    finally:
        if tmp_path.exists():
            try:
                tmp_path.unlink()
            except Exception:
                pass


def main() -> None:
    print("=== PASO 1: INICIALIZANDO BÓVEDA HISTÓRICA BLINDADA ===")
    boveda: Dict[str, Dict[str, Any]] = {}

    n_json = ingestar_jsons(boveda)
    n_csv = ingestar_csvs(boveda)
    n_xlsx = ingestar_excels(boveda)

    guardar_boveda_atomica(boveda, BOVEDA_PATH)

    # También generamos el primer backup del día explícitamente
    BACKUPS_DIR.mkdir(parents=True, exist_ok=True)
    bkp_init = BACKUPS_DIR / f"historial_{ahora_art().strftime('%Y%m%d')}.json"
    shutil.copy2(BOVEDA_PATH, bkp_init)

    print(f"Registros procesados -> JSONs: {n_json} | CSVs: {n_csv} | Excels: {n_xlsx}")
    print(f"TOTAL MONEDAS ÚNICAS SELLADAS EN {BOVEDA_PATH.name}: {len(boveda)}")
    print(f"Backup creado en: {bkp_init}")


if __name__ == "__main__":
    main()
