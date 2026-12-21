from __future__ import annotations

import argparse
import json
import os
import tempfile
from pathlib import Path
from typing import Any


def _to_float(val: Any, default: float = 0.0) -> float:
    if val is None or isinstance(val, bool):
        return default
    try:
        out = float(val)
        return out if out == out and abs(out) != float("inf") else default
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
    tk = str(raw).strip().upper()
    if tk.endswith("USDT"):
        tk = tk[:-4]
    return tk


def _symbol_de(item: dict[str, Any], ticker: str) -> str:
    sym = str(item.get("symbol") or "").strip().upper()
    if sym.endswith("USDT") and len(sym) > 4:
        return sym
    return f"{ticker}USDT" if ticker else ""


def sanear_pase_trader_json(data: dict[str, Any]) -> dict[str, Any]:
    if not isinstance(data, dict):
        data = {}

    out: dict[str, Any] = dict(data)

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
        else (out.get("ordenes_verdes") if isinstance(out.get("ordenes_verdes"), list) else [])
    )

    # 1. Precio canónico por ticker (prioriza relevos -> caja -> saltos -> verdes)
    precio_canon: dict[str, float] = {}
    for bloque in (relevos_src, caja_src, saltos_src, verdes_src):
        for it in bloque:
            if not isinstance(it, dict):
                continue
            tk = _ticker_de(it)
            p = _to_float(it.get("precio"), -1.0)
            if tk and p > 0 and tk not in precio_canon:
                precio_canon[tk] = p

    def _norm_item(it: Any, carril_default: str) -> dict[str, Any] | None:
        if not isinstance(it, dict):
            return None
        item = dict(it)
        tk = _ticker_de(item)
        if not tk:
            return None

        item["moneda"] = tk
        item["symbol"] = _symbol_de(item, tk)
        item["carril"] = str(item.get("carril") or carril_default).strip() or carril_default

        if tk in precio_canon:
            item["precio"] = precio_canon[tk]

        if "var_24h" not in item or item.get("var_24h") is None:
            item["var_24h"] = _to_float(item.get("var_24h_pct"), 0.0)
        if "var_24h_pct" not in item or item.get("var_24h_pct") is None:
            item["var_24h_pct"] = _to_float(item.get("var_24h"), 0.0)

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

    # 3. Construir listas_trader_activas filtrando trampas reales (vol alto + taker bajo informado)
    listas_activas: list[dict[str, Any]] = []
    vistos_activas: set[str] = set()
    for x in relevos_limpios:
        tk = x["moneda"]
        if tk in vistos_activas:
            continue
        taker_raw = x.get("taker_buy_pct")
        taker = _to_float(taker_raw, 0.0)
        vol_m = _to_float(x.get("vol_5m_mult"), 0.0)
        if taker_raw is not None and taker > 0 and vol_m >= 2.0 and taker < 45.0:
            continue
        vistos_activas.add(tk)
        activa: dict[str, Any] = {
            "moneda": tk,
            "symbol": x["symbol"],
            "carril": "ROJO",
            "accion": "GATILLO_5M_ROJO",
            "prioridad_pct": _to_float(x.get("prioridad_pct"), _to_float(x.get("score"), 50.0)),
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
        raw = json.loads(src_path.read_text(encoding="utf-8"))
    except Exception as exc:
        print(f"[SANEADOR] Error leyendo {src_path}: {exc}")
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
