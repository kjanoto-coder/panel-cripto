from __future__ import annotations

import argparse
from datetime import datetime, timedelta, timezone
import json
import math
import os
from pathlib import Path
import re
import tempfile
from typing import Any

TZ_ART = timezone(timedelta(hours=-3))

EXCL_BASE = {
    # Stablecoins y fiat
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD",
    "BRL", "ARS", "TRY", "BUSD", "USD1", "AEUR", "EURI", "USDE", "RLUSD",
    "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD", "PAXG", "XAUT",
    "GUSD", "SUSD",
    # High-caps excluidas (sincronizadas con bot_pre_explosion_v3_sincronizado.py)
    "BTC", "ETH", "BNB", "SOL", "QNT", "COMP", "XRP", "ADA", "DOGE", "TRX",
    # Congeladas / delistadas
    "CLV", "CREAM", "ELF", "ERN", "FLM", "HIFI", "HOOK", "KDA", "REN",
}

EXCL_SYNTHETIC_B = {
    "WBTC", "WBETH", "BETH", "WETH", "USTC", "CBBTC", "WSTETH", "STETH",
    "RETH", "CBETH", "BNSOL",
    "SOXLB", "SOXSB", "SQQQB", "TQQQB", "AXTIB", "BABAB", "BMNRB", "BNCB",
    "BOTB", "BRKBB", "CBRSB", "COHRB", "COINB", "CRCLB", "CRDOB", "CRWDB",
    "CRWVB", "CYPHB", "DELLB", "DJTB", "DRAMB", "FLNCB", "FRHCB", "FWDIB",
    "GLWB", "HOODB", "HPEB", "IBMB", "INTCB", "INTWB", "IRENB", "KORUB",
    "LITEB", "LLYB", "MINIMAXB", "MRNAB", "MRVLB", "MSTRB", "MUB", "MUUB",
    "MVLLB", "NBISB", "NVDAB", "POPMARTB", "QNTB", "SKDDB", "SKHYB", "SNDKB",
    "SNXXB", "AVGOB", "BEB", "QQQB", "TSLAB", "TSMB", "EWYB", "ANTB", "AAPLB",
    "AMZNB", "GOOGLB", "METAB", "MSFTB", "USDEB", "USARB", "SECZB", "AGPUB",
    "SKUUB", "BBB", "ZHIPUB", "SHAZB", "UVXYB", "STXB", "AAOIB", "ASTSB",
}


def _to_float(val: Any, default: float = 0.0) -> float:
    if val is None or isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        f = float(val)
        return f if math.isfinite(f) else default
    s = str(val).replace("%", "").replace("+", "").replace("$", "").strip()
    if "," in s and "." in s:
        if s.rfind(",") > s.rfind("."):
            s = s.replace(".", "").replace(",", ".")
        else:
            s = s.replace(",", "")
    elif "," in s:
        s = s.replace(",", ".")
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    if not m:
        return default
    try:
        f = float(m.group(0))
        return f if math.isfinite(f) else default
    except (TypeError, ValueError):
        return default


def _ticker_de(item: dict[str, Any]) -> str:
    raw = (
        item.get("moneda")
        or item.get("ticker")
        or item.get("coin")
        or item.get("symbol")
        or ""
    )
    tk = str(raw).strip().upper().replace("/USDT", "").replace("-USDT", "")
    if tk.endswith("USDT") and len(tk) > 4:
        tk = tk[:-4]
    if (
        not tk
        or tk in EXCL_BASE
        or tk in EXCL_SYNTHETIC_B
        or tk.isdigit()
        or not re.match(r"^[A-Z0-9]{2,15}$", tk)
    ):
        return ""
    return tk


def _symbol_de(item: dict[str, Any], ticker: str) -> str:
    sym = str(item.get("symbol") or "").strip().upper()
    if sym.endswith("USDT") and len(sym) > 4 and _ticker_de({"symbol": sym}) == ticker:
        return sym
    return f"{ticker}USDT" if ticker else ""


def _extraer_ganadoras_excluidas(data: dict[str, Any]) -> set[str]:
    excl: set[str] = set()
    v12 = data.get("cadena_v12") if isinstance(data.get("cadena_v12"), dict) else {}
    for fuente in (
        data.get("rojas_hoy_ya_ganadoras"),
        v12.get("ganadoras_hoy"),
    ):
        if not isinstance(fuente, list):
            continue
        for entry in fuente:
            tk = _ticker_de(entry) if isinstance(entry, dict) else _ticker_de({"ticker": entry})
            if tk:
                excl.add(tk)
    return excl


def _parse_ts_art(ts_str: Any) -> datetime | None:
    if not ts_str or not isinstance(ts_str, str):
        return None
    limpio = ts_str.replace(" ART", "").strip()
    try:
        dt = datetime.fromisoformat(limpio)
        return dt.astimezone(TZ_ART) if dt.tzinfo else dt.replace(tzinfo=TZ_ART)
    except ValueError:
        pass
    for fmt in ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d"):
        try:
            return datetime.strptime(limpio, fmt).replace(tzinfo=TZ_ART)
        except ValueError:
            continue
    return None


def _es_placeholder_5m(item: dict[str, Any]) -> bool:
    vol = item.get("vol_5m_mult")
    taker = item.get("taker_buy_pct")
    bb1h = item.get("bb_1h")
    if vol is None or taker is None:
        return True
    vol_f = _to_float(vol, -1.0)
    taker_f = _to_float(taker, -1.0)
    bb_f = _to_float(bb1h, 0.0) if bb1h is not None else 0.0
    return vol_f == 1.0 and taker_f == 50.0 and bb_f == 0.0


def _detectar_anomalia(item: dict[str, Any]) -> str | None:
    bb1h = item.get("bb_1h")
    vol = item.get("vol_5m_mult")
    taker = item.get("taker_buy_pct")
    chg24 = item.get("cambio_24h_pct", item.get("var_24h_pct"))

    bb_f = _to_float(bb1h, 0.0) if bb1h is not None else 0.0
    vol_f = _to_float(vol, 0.0) if vol is not None else 0.0
    taker_f = _to_float(taker, -1.0) if taker is not None else -1.0
    chg_f = _to_float(chg24, 0.0) if chg24 is not None else 0.0

    if bb1h is not None and bb_f > 25.0:
        return f"outlier_bb1h:{bb_f}"
    if vol is not None and vol_f >= 5.0 and taker_f == 100.0 and chg_f == 0.0:
        return "falso_positivo_baja_liquidez"
    if vol is not None and vol_f >= 25.0 and 48.0 <= taker_f <= 52.0:
        return "pico_extremo_neutro"
    if vol is not None and vol_f >= 10.0 and 0.0 < taker_f <= 35.0:
        return "presion_vendedora"
    return None


def _cumple_gatillo_5m(item: dict[str, Any]) -> bool:
    txt_estado = " ".join(
        str(item.get(k) or "") for k in ("accion", "estado", "condicion_entrada", "motivo")
    ).upper()
    if "ESPERAR" in txt_estado:
        return False

    vol_m = _to_float(item.get("vol_5m_mult"), 0.0)
    vol_min = _to_float(item.get("vol_min_relevo"), 1.5)
    taker = _to_float(item.get("taker_buy_pct"), -1.0)
    taker_min = _to_float(item.get("taker_min_relevo"), 50.0)

    alin_raw = str(item.get("alineacion_5m") or "").strip()
    alin_ok = True
    if "/" in alin_raw:
        m = re.match(r"(\d+)\s*/\s*(\d+)", alin_raw)
        if m:
            alin_ok = int(m.group(1)) >= 3

    return alin_ok and vol_m >= vol_min and taker >= taker_min


def _pick_list(
    out: dict[str, Any],
    v12: dict[str, Any],
    keys_out: tuple[str, ...],
    keys_v12: tuple[str, ...],
) -> list[Any]:
    for k in keys_v12:
        val = v12.get(k)
        if isinstance(val, list) and len(val) > 0:
            return val
    for k in keys_out:
        val = out.get(k)
        if isinstance(val, list) and len(val) > 0:
            return val
    for k in keys_v12:
        val = v12.get(k)
        if isinstance(val, list):
            return val
    return []


def sanear_pase_trader_json(
    data: dict[str, Any],
    max_age_hours: float = 24.0,
    max_saltos_dias: float = 3.0,
) -> dict[str, Any]:
    out: dict[str, Any] = dict(data) if isinstance(data, dict) else {}
    v12 = out.get("cadena_v12") if isinstance(out.get("cadena_v12"), dict) else {}
    excl_ganadoras = _extraer_ganadoras_excluidas(out)

    estado_prev = str(out.get("estado_frescura") or "").strip().upper()
    degradado_prev = estado_prev.startswith("DEGRADED")

    relevos_src = _pick_list(out, v12, ("relevos_urgentes_explotar", "relevos"), ("pregatillo_5m",))
    caja_src = _pick_list(out, v12, ("en_caja_vigilancia",), ("armadas_5m",))
    saltos_src = _pick_list(out, v12, ("carril_verde_a_roja_pregatillo",), ("saltos_verde_a_rojo",))
    verdes_src = _pick_list(out, v12, ("pool_verde_carril_lento", "ordenes_verdes"), ("comprimidas",))

    precio_canon: dict[str, float] = {}
    fuentes_precio: list[Any] = [relevos_src, caja_src, verdes_src]
    if isinstance(v12.get("ganadoras_hoy"), list):
        fuentes_precio.append(v12["ganadoras_hoy"])
    if isinstance(out.get("radar_vivo"), list):
        fuentes_precio.append(out["radar_vivo"])

    for bloque in fuentes_precio:
        for it in bloque:
            if not isinstance(it, dict):
                continue
            tk = _ticker_de(it)
            if not tk or tk in precio_canon:
                continue
            p = _to_float(it.get("precio"), -1.0)
            if p <= 0:
                p = _to_float(it.get("precio_ref"), -1.0)
            if p > 0:
                precio_canon[tk] = p

    ahora_art = datetime.now(TZ_ART)
    btc_obj = out.get("btc_vivo") if isinstance(out.get("btc_vivo"), dict) else {}
    dt_datos = (
        _parse_ts_art(out.get("actualizado_art"))
        or _parse_ts_art(btc_obj.get("btc_vela_utc"))
    )
    ref_tiempo = dt_datos or ahora_art
    limite_saltos = ref_tiempo - timedelta(days=max_saltos_dias)

    def _norm_item(it: Any, carril_default: str, exigir_precio: bool = False) -> dict[str, Any] | None:
        if not isinstance(it, dict):
            return None
        tk = _ticker_de(it)
        if not tk:
            return None

        item = dict(it)
        item["moneda"] = tk
        item["symbol"] = _symbol_de(item, tk)
        item["carril"] = str(item.get("carril") or carril_default).strip() or carril_default

        precio_raw = precio_canon.get(tk, _to_float(item.get("precio"), -1.0))
        if precio_raw > 0:
            item["precio"] = precio_raw
            item["precio_faltante"] = False
        else:
            if exigir_precio:
                return None
            item["precio"] = None
            item["precio_faltante"] = True

        var_24h = _to_float(
            item.get("var_24h") if item.get("var_24h") is not None else item.get("var_24h_pct"),
            0.0,
        )
        item["var_24h"] = var_24h
        item["var_24h_pct"] = var_24h

        for nivel in ("stop_loss", "tp1", "precio_gatillo"):
            if nivel in item and item[nivel] is not None:
                val = _to_float(item[nivel], -1.0)
                item[nivel] = val if val > 0 else None

        urg_ef = _to_float(item.get("urg_efectiva"), 0.0)
        score_val = _to_float(
            item.get("score"),
            _to_float(item.get("prioridad_pct"), urg_ef),
        )
        item["score"] = score_val
        item["prioridad_pct"] = _to_float(item.get("prioridad_pct"), score_val)

        if item.get("vol_5m_mult") is None and item.get("taker_buy_pct") is None and item.get("vol_5m_pico_x") is not None:
            item["fuente_5m"] = "pico_v12"
            item["dato_5m_valido"] = False
        elif _es_placeholder_5m(item):
            item["dato_5m_valido"] = False
            item["motivo_dato_invalido"] = "placeholder_o_nulo"
        item["anomalia_detectada"] = _detectar_anomalia(item)
        return item

    relevos_limpios = [x for x in (_norm_item(i, "ROJO") for i in relevos_src) if x]
    caja_limpia = [x for x in (_norm_item(i, "ROJO") for i in caja_src) if x]

    saltos_recientes: list[Any] = []
    saltos_descartados_fecha = 0
    for i in saltos_src:
        if not isinstance(i, dict):
            continue
        dt_salto = _parse_ts_art(i.get("fecha"))
        if dt_salto is not None and dt_salto < limite_saltos:
            saltos_descartados_fecha += 1
            continue
        saltos_recientes.append(i)

    saltos_limpios = [x for x in (_norm_item(i, "SALTO_VERDE_ROJO") for i in saltos_recientes) if x]
    verdes_limpios = [x for x in (_norm_item(i, "TRADER_VERDE_DIAS") for i in verdes_src) if x]

    if isinstance(out.get("moneda_principal"), dict):
        mp = _norm_item(out["moneda_principal"], "ROJO")
        if mp:
            out["moneda_principal"] = mp

    candidatas_activas = [x for x in relevos_limpios if x["moneda"] not in excl_ganadoras]
    mp_obj = out.get("moneda_principal")
    if isinstance(mp_obj, dict) and mp_obj.get("moneda") and mp_obj["moneda"] not in excl_ganadoras:
        if all(x["moneda"] != mp_obj["moneda"] for x in candidatas_activas):
            candidatas_activas.append(mp_obj)

    candidatas_activas.sort(
        key=lambda x: (
            -_to_float(x.get("prioridad_pct"), 0.0),
            -_to_float(x.get("score"), 0.0),
            -_to_float(x.get("urg_efectiva"), 0.0),
            x["moneda"],
        )
    )

    listas_activas: list[dict[str, Any]] = []
    relevos_espera: list[dict[str, Any]] = []
    vistos_activas: set[str] = set()

    for x in candidatas_activas:
        tk = x["moneda"]
        if tk in vistos_activas:
            continue
        taker = _to_float(x.get("taker_buy_pct"), -1.0)
        vol_m = _to_float(x.get("vol_5m_mult"), 0.0)
        if taker >= 0.0 and vol_m >= 2.0 and taker < 45.0:
            continue
        if not _cumple_gatillo_5m(x):
            relevos_espera.append(x)
            continue
        vistos_activas.add(tk)
        listas_activas.append({
            "moneda": tk,
            "symbol": x["symbol"],
            "carril": "ROJO",
            "accion": "GATILLO_5M_ROJO",
            "prioridad_pct": _to_float(x.get("prioridad_pct"), 50.0),
            "score": _to_float(x.get("score"), 0.0),
            "precio": x.get("precio"),
            "var_24h": _to_float(x.get("var_24h"), 0.0),
            "var_24h_pct": _to_float(x.get("var_24h_pct"), 0.0),
            "stop_loss": x.get("stop_loss"),
            "tp1": x.get("tp1"),
        })

    rojas_ocupadas: set[str] = {x["moneda"] for x in listas_activas}

    def _dedup(items: list[dict[str, Any]], check_excl: bool = False) -> list[dict[str, Any]]:
        res: list[dict[str, Any]] = []
        for x in items:
            tk = x["moneda"]
            if tk in rojas_ocupadas or (check_excl and tk in excl_ganadoras):
                continue
            rojas_ocupadas.add(tk)
            res.append(x)
        return res

    relevos_dedup = _dedup(relevos_espera)
    caja_dedup = _dedup(caja_limpia)
    saltos_dedup = _dedup(saltos_limpios, check_excl=True)

    verdes_vistos: set[str] = set()
    verdes_dedup: list[dict[str, Any]] = []
    overlap_vr = 0
    for x in verdes_limpios:
        tk = x["moneda"]
        if tk in rojas_ocupadas or tk in excl_ganadoras:
            overlap_vr += 1
            continue
        if tk in verdes_vistos:
            continue
        verdes_vistos.add(tk)
        verdes_dedup.append(x)

    out["listas_trader_activas"] = listas_activas
    out["relevos_urgentes_explotar"] = relevos_dedup
    out["en_caja_vigilancia"] = caja_dedup
    out["carril_verde_a_roja_pregatillo"] = saltos_dedup
    out["ordenes_verdes"] = verdes_dedup
    out["ordenes_verdes_count"] = len(verdes_dedup)

    out.pop("relevos", None)
    out.pop("pool_verde_carril_lento", None)

    if dt_datos is not None:
        antig_h = round((ahora_art - dt_datos).total_seconds() / 3600.0, 2)
        out["antiguedad_datos_horas"] = antig_h
        frescos = (antig_h <= max_age_hours) and (not degradado_prev)
        out["datos_frescos"] = frescos
        if not frescos:
            out["estado_frescura"] = estado_prev if degradado_prev else "STALE"
    else:
        out["antiguedad_datos_horas"] = None
        out["datos_frescos"] = False
        out["estado_frescura"] = "SIN_TIMESTAMP"

    unicas = rojas_ocupadas | verdes_vistos
    out["total_candidatas"] = len(unicas)
    out["overlap_vr_eliminados"] = overlap_vr
    out["saltos_historicos_descartados"] = saltos_descartados_fecha
    out["saneado_en_art"] = ahora_art.strftime("%Y-%m-%d %H:%M:%S ART")
    out["saneador_version"] = "v2.8"
    return out


def escribir_json_atomico(ruta: Path, payload: dict[str, Any]) -> None:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".tmp_pase_", suffix=".json", dir=str(ruta.parent))
    try:
        with os.fdopen(fd, "w", encoding="utf-8") as fh:
            json.dump(payload, fh, ensure_ascii=False, indent=2)
            fh.write("\n")
            fh.flush()
            os.fsync(fh.fileno())
        try:
            os.chmod(tmp_name, 0o644)
        except OSError:
            pass
        os.replace(tmp_name, ruta)
    except Exception:
        try:
            os.unlink(tmp_name)
        except OSError:
            pass
        raise


def main() -> int:
    parser = argparse.ArgumentParser(description="Sanea pase_trader_ia.json de forma atómica.")
    parser.add_argument("--input", default="estado_alertas_cripto.json", help="Ruta del JSON de entrada")
    parser.add_argument("--output", default="pase_trader_ia.json", help="Ruta del JSON de salida")
    parser.add_argument("--max-age-hours", type=float, default=24.0, help="Umbral de frescura en horas")
    parser.add_argument("--max-saltos-dias", type=float, default=3.0, help="Ventana en días para saltos verde->rojo")
    args = parser.parse_args()

    src_path = Path(args.input)
    dst_path = Path(args.output)
    if not src_path.exists():
        print(f"[SANEADOR] No existe {src_path}; nada que corregir.")
        return 0

    try:
        raw = json.loads(src_path.read_text(encoding="utf-8-sig"))
    except Exception as exc:
        print(f"[SANEADOR] Error leyendo {src_path}: {exc}")
        return 1

    if not isinstance(raw, dict):
        print(f"[SANEADOR] JSON inválido en {src_path} (se esperaba objeto).")
        return 1

    saneado = sanear_pase_trader_json(
        raw,
        max_age_hours=args.max_age_hours,
        max_saltos_dias=args.max_saltos_dias,
    )
    escribir_json_atomico(dst_path, saneado)
    print(
        f"[SANEADOR] OK -> {dst_path} | activas={len(saneado['listas_trader_activas'])} "
        f"| caja={len(saneado['en_caja_vigilancia'])} "
        f"| saltos={len(saneado['carril_verde_a_roja_pregatillo'])} "
        f"| verdes={saneado['ordenes_verdes_count']} "
        f"| overlap_vr={saneado['overlap_vr_eliminados']} "
        f"| frescos={saneado['datos_frescos']}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
