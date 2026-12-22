from __future__ import annotations

import argparse
import json
import math
import os
import re
import tempfile
from datetime import datetime, timedelta, timezone
from pathlib import Path
from typing import Any

TZ_ART = timezone(timedelta(hours=-3))

EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD",
    "BRL", "ARS", "TRY", "BUSD", "USD1", "AEUR", "EURI", "USDE", "RLUSD",
    "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD", "PAXG", "XAUT",
    "GUSD", "SUSD",
}

EXCL_SYNTHETIC_B = {
    "WBTC", "WBETH", "BETH", "WETH", "USTC", "SOXLB", "SOXSB", "SQQQB",
    "TQQQB", "AXTIB", "BABAB", "BMNRB", "BNCB", "BOTB", "BRKBB", "CBRSB",
    "COHRB", "COINB", "CRCLB", "CRDOB", "CRWDB", "CRWVB", "CYPHB", "DELLB",
    "DJTB", "DRAMB", "FLNCB", "FRHCB", "FWDIB", "GLWB", "HOODB", "HPEB",
    "IBMB", "INTCB", "INTWB", "IRENB", "KORUB", "LITEB", "LLYB", "MINIMAXB",
    "MRNAB", "MRVLB", "MSTRB", "MUB", "MUUB", "MVLLB", "NBISB", "NVDAB",
    "POPMARTB", "SKDDB", "SKHYB", "SNDKB", "SNXXB", "AVGOB", "BEB", "QQQB",
    "TSLAB", "TSMB", "EWYB", "ANTB", "AAPLB", "AMZNB", "GOOGLB", "METAB",
    "MSFTB", "USDEB", "AAOIB", "ASTSB",
}


def _to_float(val: Any, default: float = 0.0) -> float:
    if val is None or isinstance(val, bool):
        return default
    if isinstance(val, (int, float)):
        f = float(val)
        return f if math.isfinite(f) else default
    s = str(val).replace("%", "").replace("+", "").replace("$", "").replace(",", ".").strip()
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
    raw_list = data.get("rojas_hoy_ya_ganadoras")
    if not isinstance(raw_list, list):
        return excl
    for entry in raw_list:
        if isinstance(entry, dict):
            tk = _ticker_de(entry)
        else:
            tk = _ticker_de({"ticker": entry})
        if tk:
            excl.add(tk)
    return excl


def sanear_pase_trader_json(data: dict[str, Any]) -> dict[str, Any]:
    if not isinstance(data, dict):
        data = {}

    out: dict[str, Any] = dict(data)
    excl_ganadoras = _extraer_ganadoras_excluidas(out)

    relevos_src = (
        out.get("relevos_urgentes_explotar")
        if isinstance(out.get("relevos_urgentes_explotar"), list)
        else (out.get("relevos") if isinstance(out.get("relevos"), list) else [])
    )
    caja_src = (
        out.get("en_caja_vigilancia")
        if isinstance(out.get("en_caja_vigilancia"), list)
        else []
    )
    saltos_src = (
        out.get("carril_verde_a_roja_pregatillo")
        if isinstance(out.get("carril_verde_a_roja_pregatillo"), list)
        else []
    )
    verdes_src = (
        out.get("pool_verde_carril_lento")
        if isinstance(out.get("pool_verde_carril_lento"), list)
        else (
            out.get("ordenes_verdes")
            if isinstance(out.get("ordenes_verdes"), list)
            else []
        )
    )

    # 1. Precio canónico por ticker (prioriza relevos -> caja -> saltos -> verdes)
    precio_canon: dict[str, float] = {}
    for bloque in (relevos_src, caja_src, saltos_src, verdes_src):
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

    def _norm_item(it: Any, carril_default: str) -> dict[str, Any] | None:
        if not isinstance(it, dict):
            return None
        tk = _ticker_de(it)
        if not tk:
            return None

        item = dict(it)
        item["moneda"] = tk
        item["symbol"] = _symbol_de(item, tk)
        item["carril"] = str(item.get("carril") or carril_default).strip() or carril_default

        precio_final = precio_canon.get(tk, _to_float(item.get("precio"), 0.0))
        item["precio"] = precio_final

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

        score_val = _to_float(item.get("score"), _to_float(item.get("prioridad_pct"), 0.0))
        prio_val = _to_float(item.get("prioridad_pct"), score_val)
        item["score"] = score_val
        item["prioridad_pct"] = prio_val

        return item

    relevos_limpios = [x for x in (_norm_item(i, "ROJO") for i in relevos_src) if x]
    caja_limpia = [x for x in (_norm_item(i, "ROJO") for i in caja_src) if x]
    saltos_limpios = [x for x in (_norm_item(i, "SALTO_VERDE_ROJO") for i in saltos_src) if x]
    verdes_limpios = [x for x in (_norm_item(i, "TRADER_VERDE_DIAS") for i in verdes_src) if x]

    # 2. Normalizar moneda_principal si existe
    if isinstance(out.get("moneda_principal"), dict):
        mp = _norm_item(out["moneda_principal"], "ROJO")
        if mp:
            out["moneda_principal"] = mp

    # 3. Construir listas_trader_activas ordenadas por prioridad, excluyendo ganadoras del día y trampas
    candidatas_activas = [
        x for x in relevos_limpios if x["moneda"] not in excl_ganadoras
    ]
    candidatas_activas.sort(
        key=lambda x: (-_to_float(x.get("prioridad_pct"), 0.0), -_to_float(x.get("score"), 0.0), x["moneda"])
    )

    listas_activas: list[dict[str, Any]] = []
    vistos_activas: set[str] = set()
    for x in candidatas_activas:
        tk = x["moneda"]
        if tk in vistos_activas:
            continue
        taker_raw = x.get("taker_buy_pct")
        taker = _to_float(taker_raw, -1.0)
        vol_m = _to_float(x.get("vol_5m_mult"), 0.0)
        if taker >= 0.0 and vol_m >= 2.0 and taker < 45.0:
            continue
        vistos_activas.add(tk)
        activa: dict[str, Any] = {
            "moneda": tk,
            "symbol": x["symbol"],
            "carril": "ROJO",
            "accion": "GATILLO_5M_ROJO",
            "prioridad_pct": _to_float(x.get("prioridad_pct"), 50.0),
            "score": _to_float(x.get("score"), 0.0),
            "precio": _to_float(x.get("precio"), 0.0),
            "var_24h": _to_float(x.get("var_24h"), 0.0),
            "var_24h_pct": _to_float(x.get("var_24h_pct"), 0.0),
            "stop_loss": x.get("stop_loss"),
            "tp1": x.get("tp1"),
        }
        for k_extra in (
            "bb_1h",
            "BB_Width_1H_Pct",
            "indice_compresion",
            "Indice_Compresion",
            "condicion_entrada",
            "precio_gatillo",
            "vol_min_relevo",
            "taker_min_relevo",
            "expira_en",
            "senales",
            "motivo",
        ):
            if k_extra in x and x[k_extra] is not None:
                activa[k_extra] = x[k_extra]
        listas_activas.append(activa)

    out["listas_trader_activas"] = listas_activas
    out["relevos_urgentes_explotar"] = relevos_limpios
    out["relevos"] = relevos_limpios
    out["en_caja_vigilancia"] = caja_limpia
    out["carril_verde_a_roja_pregatillo"] = saltos_limpios
    out["pool_verde_carril_lento"] = verdes_limpios
    out["ordenes_verdes"] = verdes_limpios
    out["ordenes_verdes_count"] = len(verdes_limpios)

    unicas = {
        x["moneda"]
        for x in (relevos_limpios + caja_limpia + saltos_limpios + verdes_limpios)
        if x.get("moneda")
    }
    out["total_candidatas"] = len(unicas)
    out["saneado_en_art"] = datetime.now(TZ_ART).strftime("%Y-%m-%d %H:%M:%S ART")
    out["saneador_version"] = "v2.1"
    return out


def escribir_json_atomico(ruta: Path, payload: dict[str, Any]) -> None:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".tmp_", suffix=".json", dir=str(ruta.parent))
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
    parser.add_argument("--input", default="pase_trader_ia.json", help="Ruta del JSON de entrada")
    parser.add_argument("--output", default="pase_trader_ia.json", help="Ruta del JSON de salida")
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

    saneado = sanear_pase_trader_json(raw)
    escribir_json_atomico(dst_path, saneado)
    print(
        f"[SANEADOR] OK -> {dst_path} | activas={len(saneado['listas_trader_activas'])} "
        f"| relevos={len(saneado['relevos_urgentes_explotar'])} "
        f"| verdes={saneado['ordenes_verdes_count']} "
        f"| unicas={saneado['total_candidatas']}"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
