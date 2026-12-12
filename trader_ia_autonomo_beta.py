#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
TRADER EJECUTOR IA • OPERA LO SERVIDO POR ASISTENTE + JEFE Y ROTA SIN TIEMPOS MUERTOS
- Lee `pase_trader_ia.json` (generado por Asistente + Jefe sobre Matriz Central V6.2).
- Entra en el precio/zona calculada con anticipación.
- Gestiona salida/cierre (SL, TP1/TP2, o retroceso tras tramo alcista de ~3h sin continuidad)
  y toma inmediatamente el siguiente relevo ya calculado.
"""

import os
import json
import time
from datetime import datetime, timezone, timedelta

TZ_ART = timezone(timedelta(hours=-3))
JSON_PASE_TRADER = os.getenv("JSON_PASE_TRADER", "pase_trader_ia.json").strip() or "pase_trader_ia.json"
JSON_ESTADO_TRADER = os.getenv("JSON_ESTADO_TRADER", "estado_trader_ia.json").strip() or "estado_trader_ia.json"
MAX_DURACION_TRAMO_HORAS = float(os.getenv("MAX_DURACION_TRAMO_HORAS", "3.0"))


def _ahora_art() -> datetime:
    return datetime.now(TZ_ART)


def _cargar_pase(ruta: str) -> dict:
    if not os.path.exists(ruta):
        return {}
    try:
        with open(ruta, "r", encoding="utf-8") as f:
            data = json.load(f)
            return data if isinstance(data, dict) else {}
    except Exception:
        return {}


def _guardar_estado_trader(ruta: str, estado: dict) -> None:
    tmp = f"{ruta}.{os.getpid()}.tmp"
    with open(tmp, "w", encoding="utf-8") as f:
        json.dump(estado, f, ensure_ascii=False, indent=2)
        f.flush()
        os.fsync(f.fileno())
    os.replace(tmp, ruta)


def _tomar_siguiente_relevo(pase: dict, excluidos: set) -> dict:
    candidatos = []
    if isinstance(pase.get("moneda_principal"), dict):
        candidatos.append(pase["moneda_principal"])
    for r in pase.get("relevos_listos") or []:
        if isinstance(r, dict):
            candidatos.append(r)

    for c in candidatos:
        tk = str(c.get("ticker") or "").upper()
        if tk and tk not in excluidos and c.get("habilitada_trader", True):
            return c
    return {}


def evaluar_paso_trader(estado_actual: dict, pase: dict, precio_actual_mercado: float = None) -> dict:
    """
    Evalúa un paso del Trader:
    - Si no tiene posición activa, toma la moneda servida (o relevo listo) y entra si el precio alcanza la zona.
    - Si tiene posición activa, verifica SL, TP1/TP2, o retroceso tras tramo (~3h) sin continuidad -> cierra y rota.
    """
    ahora = _ahora_art()
    ts_art = ahora.strftime("%Y-%m-%d %H:%M:%S ART")
    excluidos = set(estado_actual.get("cerradas_recientes") or [])
    pos = estado_actual.get("posicion_activa")

    if not pos:
        boleto = _tomar_siguiente_relevo(pase, excluidos)
        if not boleto:
            estado_actual["actualizado_art"] = ts_art
            estado_actual["estado_trader"] = "ESPERANDO_PASE_O_RELEVO"
            return estado_actual

        p_ent = float(boleto.get("precio_entrada_calculado") or boleto.get("precio_entrada") or 0.0)
        p_merc = float(precio_actual_mercado) if precio_actual_mercado and precio_actual_mercado > 0 else p_ent
        # Entra si el precio de mercado está en o por debajo de la entrada calculada (o con margen de gatillo +0.8%)
        habilitado_entrar = (p_ent > 0) and (p_merc <= p_ent * 1.008)

        if habilitado_entrar:
            estado_actual["posicion_activa"] = {
                "ticker": boleto.get("ticker"),
                "symbol": boleto.get("symbol"),
                "carril": boleto.get("carril"),
                "precio_entrada": p_merc,
                "max_alcanzado": p_merc,
                "stop_loss": float(boleto.get("stop_loss") or round(p_merc * 0.965, 8)),
                "tp1": float(boleto.get("tp1") or round(p_merc * 1.12, 8)),
                "tp2": float(boleto.get("tp2") or round(p_merc * 1.20, 8)),
                "modo_entrada": boleto.get("modo_entrada"),
                "apertura_art": ts_art,
                "apertura_ts": ahora.timestamp(),
            }
            estado_actual["estado_trader"] = f"EN_OPERACION_{boleto.get('ticker')}"
        else:
            estado_actual["estado_trader"] = f"AGUARDANDO_ZONA_{boleto.get('ticker')}"
        estado_actual["actualizado_art"] = ts_art
        return estado_actual

    # Gestión de posición activa
    p_ent = float(pos.get("precio_entrada") or 0.0)
    p_act = float(precio_actual_mercado) if precio_actual_mercado and precio_actual_mercado > 0 else p_ent
    max_alc = max(float(pos.get("max_alcanzado") or p_act), p_act)
    pos["max_alcanzado"] = max_alc

    sl = float(pos.get("stop_loss") or 0.0)
    tp1 = float(pos.get("tp1") or 0.0)
    horas_abierta = (ahora.timestamp() - float(pos.get("apertura_ts") or ahora.timestamp())) / 3600.0
    subio_tramo = ((max_alc - p_ent) / p_ent * 100.0) if p_ent > 0 else 0.0
    retroceso_desde_max = ((max_alc - p_act) / max_alc * 100.0) if max_alc > 0 else 0.0

    motivo_cierre = ""
    if sl > 0 and p_act <= sl:
        motivo_cierre = "STOP_LOSS"
    elif tp1 > 0 and p_act >= tp1:
        motivo_cierre = "OBJETIVO_TP1_ALCANZADO"
    elif horas_abierta >= MAX_DURACION_TRAMO_HORAS and subio_tramo >= 4.0 and retroceso_desde_max >= 2.0:
        # Subió en ~3h a su máximo, retrocede y no muestra continuidad -> cierra y toma relevo listo
        motivo_cierre = "RETROCESO_TRAS_MAXIMO_SIN_CONTINUIDAD"

    if motivo_cierre:
        tk_cerrado = pos.get("ticker")
        pnl_pct = round(((p_act - p_ent) / p_ent) * 100.0, 2) if p_ent > 0 else 0.0
        historial = list(estado_actual.get("historial_cierres") or [])
        historial.append({
            "ticker": tk_cerrado,
            "entrada": p_ent,
            "salida": p_act,
            "pnl_pct": pnl_pct,
            "motivo": motivo_cierre,
            "cerrado_art": ts_art,
        })
        estado_actual["historial_cierres"] = historial[-30:]
        if tk_cerrado:
            excluidos.add(tk_cerrado)
            estado_actual["cerradas_recientes"] = sorted(list(excluidos))[-15:]
        estado_actual["posicion_activa"] = None

        # Toma de inmediato el relevo ya preparado por Asistente + Jefe para no quedar parado
        relevo = _tomar_siguiente_relevo(pase, excluidos)
        if relevo:
            p_rel = float(relevo.get("precio_entrada_calculado") or relevo.get("precio_entrada") or 0.0)
            estado_actual["posicion_activa"] = {
                "ticker": relevo.get("ticker"),
                "symbol": relevo.get("symbol"),
                "carril": relevo.get("carril"),
                "precio_entrada": p_rel,
                "max_alcanzado": p_rel,
                "stop_loss": float(relevo.get("stop_loss") or round(p_rel * 0.965, 8)),
                "tp1": float(relevo.get("tp1") or round(p_rel * 1.12, 8)),
                "tp2": float(relevo.get("tp2") or round(p_rel * 1.20, 8)),
                "modo_entrada": relevo.get("modo_entrada"),
                "apertura_art": ts_art,
                "apertura_ts": ahora.timestamp(),
            }
            estado_actual["estado_trader"] = f"ROTADO_A_RELEVO_{relevo.get('ticker')}"
        else:
            estado_actual["estado_trader"] = "CERRADA_ESPERANDO_RELEVO"

    estado_actual["actualizado_art"] = ts_art
    return estado_actual


def main():
    pase = _cargar_pase(JSON_PASE_TRADER)
    estado = _cargar_pase(JSON_ESTADO_TRADER) or {
        "posicion_activa": None,
        "cerradas_recientes": [],
        "historial_cierres": [],
    }
    estado = evaluar_paso_trader(estado, pase)
    _guardar_estado_trader(JSON_ESTADO_TRADER, estado)
    print(f"⚡ Trader IA -> {estado.get('estado_trader')} | Relevos en pase: {pase.get('relevos_disponibles_count', 0)}")


if __name__ == "__main__":
    main()
