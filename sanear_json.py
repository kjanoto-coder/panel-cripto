from __future__ import annotations

import argparse
from datetime import datetime, timedelta, timezone
import json
import math
import os
from pathlib import Path
import re
import sys
import tempfile
from typing import Any

# Zona horaria ART (UTC-3)
ART = timezone(timedelta(hours=-3))

# Exclusiones alineadas con bot_pre_explosion_v3_sincronizado.py (sin LIT para preservar ganadoras_hoy)
EXCL_BASE = {
    "USDT", "USDC", "FDUSD", "DAI", "TUSD", "USDP", "EUR", "GBP", "AUD",
    "BRL", "ARS", "TRY", "BUSD", "USD1", "AEUR", "EURI", "USDE", "RLUSD",
    "RWUSD", "XUSD", "BFUSD", "U", "USDG", "USDS", "PYUSD", "PAXG", "XAUT",
    "GUSD", "SUSD",
    "BTC", "ETH", "BNB", "SOL", "QNT", "COMP", "XRP", "ADA", "DOGE", "TRX",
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

ARCHIVOS_PROTEGIDOS = {
    "estado_alertas_cripto.json",
    "pase_trader_ia.json",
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


def _ticker_limpio(item: dict[str, Any]) -> str:
    raw = (
        item.get("symbol")
        or item.get("moneda")
        or item.get("ticker")
        or item.get("coin")
        or ""
    )
    tk = str(raw).strip().upper().replace("/USDT", "").replace("-USDT", "")
    if tk.endswith("USDT") and len(tk) > 4:
        tk = tk[:-4]
    if not tk or tk.isdigit() or not re.match(r"^[A-Z0-9]{2,15}$", tk):
        return ""
    return tk


def parse_ultima_vista(ts_str: str | None) -> datetime | None:
    """Convierte '2026-12-18 09:47:15 ART' a datetime con zona horaria."""
    if not ts_str or not isinstance(ts_str, str):
        return None
    limpio = ts_str.replace(" ART", "").strip()
    try:
        dt = datetime.strptime(limpio, "%Y-%m-%d %H:%M:%S")
        return dt.replace(tzinfo=ART)
    except ValueError:
        return None


def es_placeholder_5m(item: dict[str, Any]) -> bool:
    """Detecta valores por defecto camuflados con dato_5m_valido=True."""
    vol = item.get("vol_5m_mult")
    taker = item.get("taker_buy_pct")
    bb1h = item.get("bb_1h")

    if vol is None or taker is None:
        return True

    vol_f = _to_float(vol, -1.0)
    taker_f = _to_float(taker, -1.0)
    bb_f = _to_float(bb1h, 0.0) if bb1h is not None else 0.0
    return vol_f == 1.0 and taker_f == 50.0 and bb_f == 0.0


def detectar_anomalia(item: dict[str, Any]) -> str | None:
    """Marca ruido estadístico para no disparar alertas falsas."""
    bb1h = item.get("bb_1h")
    vol = item.get("vol_5m_mult")
    taker = item.get("taker_buy_pct")
    chg24 = item.get("cambio_24h_pct", item.get("var_24h_pct", None))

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

    if vol is not None and vol_f >= 10.0 and 0.0 <= taker_f <= 35.0:
        return "presion_vendedora"

    return None


def sanear_monedas(
    monedas: list[Any],
    max_antiguedad_horas: float = 24.0,
    ahora_art: datetime | None = None,
) -> tuple[list[Any], dict[str, int]]:
    """Limpia el listado de monedas y devuelve (lista_limpia, reporte)."""
    ahora = ahora_art or datetime.now(ART)
    limite = ahora - timedelta(hours=max_antiguedad_horas)

    limpias: list[Any] = []
    stats = {
        "total_entrada": len(monedas),
        "purgadas_congeladas": 0,
        "placeholders_corregidos": 0,
        "anomalias_marcadas": 0,
        "total_salida": 0,
    }

    for m in monedas:
        if not isinstance(m, dict):
            limpias.append(m)
            continue

        item = dict(m)
        sym = _ticker_limpio(item)
        dt_vista = parse_ultima_vista(item.get("ultima_vista_art"))

        # 1. Purgar congeladas/excluidas por blacklist o timestamp vencido
        if (
            (sym and (sym in EXCL_BASE or sym in EXCL_SYNTHETIC_B))
            or (dt_vista is not None and dt_vista < limite)
        ):
            stats["purgadas_congeladas"] += 1
            continue

        # 2. Corregir falsos dato_5m_valido: true
        if es_placeholder_5m(item):
            if item.get("dato_5m_valido") is True:
                stats["placeholders_corregidos"] += 1
            item["dato_5m_valido"] = False
            item["motivo_dato_invalido"] = "placeholder_o_nulo"

        # 3. Marcar anomalías sin borrar historial
        anomalia = detectar_anomalia(item)
        item["anomalia_detectada"] = anomalia
        if anomalia:
            stats["anomalias_marcadas"] += 1

        limpias.append(item)

    stats["total_salida"] = len(limpias)
    return limpias, stats


def escribir_json_atomico(ruta: Path, payload: Any) -> None:
    ruta.parent.mkdir(parents=True, exist_ok=True)
    fd, tmp_name = tempfile.mkstemp(prefix=".tmp_cat_", suffix=".json", dir=str(ruta.parent))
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


def sanear_archivo_json(ruta_json: str | Path, max_antiguedad_horas: float = 24.0) -> dict[str, int] | None:
    """Lee, sanea y sobrescribe el JSON de forma atómica."""
    path = Path(ruta_json)
    if not path.exists():
        print(f"[SKIP] No existe: {path.name}")
        return None

    if path.name in ARCHIVOS_PROTEGIDOS:
        print(f"[SKIP] Protegido (usar saneador_pase_trader.py): {path.name}")
        return None

    try:
        data = json.loads(path.read_text(encoding="utf-8-sig"))
    except Exception as exc:
        print(f"[ERR] Leyendo {path.name}: {exc}")
        return None

    if isinstance(data, list):
        limpias, stats = sanear_monedas(data, max_antiguedad_horas=max_antiguedad_horas)
        data_out: Any = limpias
    elif isinstance(data, dict):
        clave = next(
            (k for k in ("monedas", "items", "data", "activos") if isinstance(data.get(k), list)),
            None,
        )
        if not clave:
            print(f"[SKIP] {path.name} no tiene lista de monedas reconocible.")
            return None
        limpias, stats = sanear_monedas(data[clave], max_antiguedad_horas=max_antiguedad_horas)
        data_out = dict(data)
        data_out[clave] = limpias
        data_out["total_monedas"] = len(limpias)
        data_out["reporte_saneamiento"] = stats
    else:
        print(f"[SKIP] Formato no soportado en {path.name}")
        return None

    escribir_json_atomico(path, data_out)
    print(f"[OK] {path.name} -> {stats}")
    return stats


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description="Sanea catálogos JSON de monedas de forma atómica.")
    parser.add_argument("archivos", nargs="*", help="Archivos JSON de catálogo a sanear")
    parser.add_argument("--max-age-hours", type=float, default=24.0, help="Antigüedad máxima en horas")
    args = parser.parse_args(argv)

    if not args.archivos:
        print("[SKIP] No se pasaron archivos de catálogo; nada que modificar.")
        return 0

    for archivo in args.archivos:
        sanear_archivo_json(archivo, max_antiguedad_horas=args.max_age_hours)
    return 0


if __name__ == "__main__":
    raise SystemExit(main(sys.argv[1:]))
