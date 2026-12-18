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


def _dedup_registros(items: list[Any]) -> list[dict[str, Any]]:
    seen: set[tuple[str, str, str, str]] = set()
    out: list[dict[str, Any]] = []
    for it in items:
        if not isinstance(it, dict):
            continue
        hora = str(it.get("hora") or it.get("hora_cierre") or it.get("ts_art") or "")
        trader = str(it.get("trader") or "")
        ticker = str(it.get("ticker") or it.get("moneda") or "")
        pnl = f"{_to_float(it.get('pnl_usd'), 0.0):.2f}"
        key = (hora, trader, ticker, pnl)
        if key in seen:
            continue
        seen.add(key)
        out.append(dict(it))
    return out


def sanear_estado_trader_json(data: dict[str, Any]) -> dict[str, Any]:
    if not isinstance(data, dict):
        return {}

    out: dict[str, Any] = dict(data)
    ts_root = str(out.get("actualizado_art") or "")

    # 1. Sincronizar flag salto_verde_rojo en viñeta 3
    v3 = out.get("vineta_3_mesa_limpia_jefe")
    if isinstance(v3, dict) and isinstance(v3.get("rojas"), list):
        rojas_limpias: list[dict[str, Any]] = []
        for r in v3["rojas"]:
            if not isinstance(r, dict):
                continue
            item = dict(r)
            fase = str(item.get("fase_origen") or "").upper()
            if "SALTO_VERDE_ROJO" in fase:
                item["salto_verde_rojo"] = True
            rojas_limpias.append(item)
        v3["rojas"] = rojas_limpias

    # 2. Deduplicar bitácoras, limpiar deudas a 0.0 y recalcular PnL
    v4 = out.get("vineta_4_aprendizaje_y_calculadora")
    if isinstance(v4, dict):
        apr = v4.get("aprendizaje")
        if isinstance(apr, dict):
            bitacora = _dedup_registros(apr.get("bitacora_perdidas_y_acciones") or [])
            cierres_hist = _dedup_registros(apr.get("historial_cierres") or [])
            obs_post = _dedup_registros(apr.get("observacion_post_cierre") or [])

            apr["bitacora_perdidas_y_acciones"] = bitacora
            apr["historial_cierres"] = cierres_hist
            apr["observacion_post_cierre"] = obs_post

            deuda_map = apr.get("deuda_recuperacion_trader")
            if isinstance(deuda_map, dict):
                for k in list(deuda_map.keys()):
                    deuda_map[k] = 0.0
            else:
                apr["deuda_recuperacion_trader"] = {
                    "TRADER_ROJO_1": 0.0,
                    "TRADER_ROJO_2": 0.0,
                    "TRADER_ROJO_3": 0.0,
                    "TRADER_VERDE_1": 0.0,
                    "TRADER_VERDE_2": 0.0,
                    "TRADER_VERDE_3": 0.0,
                }

            ops_apr = apr.get("operaciones_aprendizaje")
            if isinstance(ops_apr, dict):
                for op in ops_apr.values():
                    if isinstance(op, dict):
                        op["deuda_recuperacion_usd"] = 0.0

            pnl_por_trader = apr.get("pnl_cerrado_por_trader")
            if isinstance(pnl_por_trader, dict) and pnl_por_trader:
                pnl_total = round(sum(_to_float(v, 0.0) for v in pnl_por_trader.values()), 2)
            else:
                pnl_total = round(sum(_to_float(x.get("pnl_usd"), 0.0) for x in bitacora), 2)

            apr["pnl_cerrado_sprint_usd"] = pnl_total
            apr["pnl_sprint_actual_usd"] = pnl_total
            apr["trades_cerrados"] = len(bitacora)
            apr["perdedoras"] = sum(1 for x in bitacora if _to_float(x.get("pnl_usd"), 0.0) < 0)
            apr["ganadoras"] = sum(1 for x in bitacora if _to_float(x.get("pnl_usd"), 0.0) > 0)

            diag = apr.get("diagnostico_ia_salidas")
            if isinstance(diag, dict):
                diag["deuda_recuperacion_activa_usd"] = 0.0

            if ts_root:
                apr["actualizado_art"] = ts_root

            calc = v4.get("calculadora_meta")
            if isinstance(calc, dict):
                flotante = _to_float(calc.get("pnl_flotante_vivo_usd"), 0.0)
                calc["pnl_cerrado_sprint_usd"] = pnl_total
                calc["pnl_neto_semana_usd"] = round(pnl_total + flotante, 2)
                calc["deuda_recuperacion_activa_usd"] = 0.0

            v5 = out.get("vineta_5_ejecucion_pre_gatillo_y_ganancias")
            if isinstance(v5, dict):
                v5["historial_cierres"] = list(cierres_hist)

            v7 = out.get("vineta_7_bitacora_perdidas_ia")
            if isinstance(v7, dict):
                v7["registros"] = list(bitacora)

            v2 = out.get("vineta_2_grupo_trader_rojo")
            if isinstance(v2, dict) and isinstance(v2.get("traders"), list):
                for tr in v2["traders"]:
                    if isinstance(tr, dict):
                        tr["deuda_recuperacion_usd"] = 0.0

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
    parser = argparse.ArgumentParser(description="Sanea el JSON de estado de Trader IA con deuda en 0.")
    parser.add_argument("--input", default="estado_trader_ia.json", help="Ruta JSON entrada")
    parser.add_argument("--output", default="estado_trader_ia.json", help="Ruta JSON salida")
    args = parser.parse_args()

    src_path = Path(args.input)
    dst_path = Path(args.output)
    if not src_path.exists():
        print(f"[SANEADOR_ESTADO] No existe {src_path}")
        return 0

    raw = json.loads(src_path.read_text(encoding="utf-8"))
    saneado = sanear_estado_trader_json(raw)
    escribir_json_atomico(dst_path, saneado)
    print(f"[SANEADOR_ESTADO] OK -> {dst_path} | deuda_recuperacion=0.0")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
