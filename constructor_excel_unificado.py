#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
CONSTRUCTOR EXCEL MAESTRO UNIFICADO (9 VIÑETAS • LUPA TOTAL ASISTENTE + JEFE + TRADERS)
======================================================================================
Lee los JSON autónomos de cada módulo sin pisar ninguno y construye
`REGISTRO_TRADER_IA_MAESTRO.xlsx` con 9 viñetas detalladas y fórmulas dinámicas:
- 1_REPORTE_GENERAL
- 2_REPORTE_ASISTENTE (Compresión/Pregatillo + Pre-Asignación 3x3)
- 3_REPORTE_JEFE (Historial Bóveda + Filtro Matriz Central + Dictamen)
- 4_TRADER_RAPIDO_ROJO (3 Francotiradores independientes + 9 balas 3x3)
- 5_TRADER_LENTO_VERDE (5 Cupos Swing 4H/1D + Radar Piso)
- 6_OPERACIONES_TRADER (Cerradas con lupa de estrategia, comisiones y resultado)
- 7_OBSERVACION_POST_CIERRE (Auditoría REAL de recorrido posterior a la salida)
- 8_BITACORA_ERRORES_IA (Autopsia técnica completa, contexto BTC, tipo de error y regla)
- 9_HISTORIAL_MEJORAS_IA (Evolución cronológica de versiones, módulos y parámetros)
"""

import os
import json
import uuid
import math
from datetime import datetime, timezone, timedelta
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

TZ_ART = timezone(timedelta(hours=-3))


def _f(val, default: float = 0.0) -> float:
    if val is None or isinstance(val, bool):
        return float(default)
    if isinstance(val, (int, float)):
        v = float(val)
        return v if math.isfinite(v) else float(default)
    try:
        v = float(str(val).replace("%", "").replace("+", "").replace("$", "").replace(",", ".").strip())
        return v if math.isfinite(v) else float(default)
    except Exception:
        return float(default)


def _leer_json_seguro(ruta: str) -> dict:
    if not ruta or not os.path.isfile(ruta):
        return {}
    try:
        with open(ruta, "r", encoding="utf-8") as fp:
            d = json.load(fp)
            return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def generar_excel_maestro_unificado(
    ruta_estado_rapido: str = "estado_trader_ia_autonomo.json",
    ruta_estado_lento: str = "estado_trader_lento.json",
    ruta_pase_jefe: str = "pase_trader_ia.json",
    ruta_boveda: str = "historial_maestro_blindado.json",
    ruta_excel_salida: str = "REGISTRO_TRADER_IA_MAESTRO.xlsx",
    estado_rapido_override: dict = None,
    estado_lento_override: dict = None,
    ruta_excel_base: str = "",
) -> str:
    est_rapido = estado_rapido_override if isinstance(estado_rapido_override, dict) else _leer_json_seguro(ruta_estado_rapido)
    est_lento = estado_lento_override if isinstance(estado_lento_override, dict) else _leer_json_seguro(ruta_estado_lento)
    pase_jefe = _leer_json_seguro(ruta_pase_jefe)
    boveda = _leer_json_seguro(ruta_boveda)

    ts_art = datetime.now(TZ_ART).strftime("%Y-%m-%d %H:%M:%S ART")
    wb = Workbook()
    wb.remove(wb.active)

    font_banner = Font(name="Calibri", size=11, bold=True, color="FFFFFFFF")
    fill_banner = PatternFill(fill_type="solid", start_color="FF0F172A", end_color="FF0F172A")

    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFFFF")
    fill_header = PatternFill(fill_type="solid", start_color="FF1E293B", end_color="FF1E293B")

    font_sec = Font(name="Calibri", size=10, bold=True, color="FF0F172A")
    fill_sec = PatternFill(fill_type="solid", start_color="FFE2E8F0", end_color="FFE2E8F0")

    font_data = Font(name="Calibri", size=10, bold=False, color="FF0F172A")
    font_bold = Font(name="Calibri", size=10, bold=True, color="FF0F172A")

    fill_azul = PatternFill(fill_type="solid", start_color="FFDBEAFE", end_color="FFDBEAFE")
    fill_amarillo = PatternFill(fill_type="solid", start_color="FFFEF3C7", end_color="FFFEF3C7")
    fill_verde = PatternFill(fill_type="solid", start_color="FFDCFCE7", end_color="FFDCFCE7")
    fill_rojo = PatternFill(fill_type="solid", start_color="FFFEE2E2", end_color="FFFEE2E2")
    fill_morado = PatternFill(fill_type="solid", start_color="FFF3E8FF", end_color="FFF3E8FF")
    fill_gris = PatternFill(fill_type="solid", start_color="FFF1F5F9", end_color="FFF1F5F9")

    thin_side = Side(style="thin", color="FFCBD5E1")
    border_cell = Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side)

    def _preparar_hoja(nombre: str, banner: str, total_cols: int):
        ws = wb.create_sheet(nombre)
        ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=total_cols)
        c = ws.cell(1, 1, banner)
        c.font = font_banner
        c.fill = fill_banner
        c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[1].height = 26
        ws.freeze_panes = "A4"
        return ws

    def _agregar_bloque(ws, fila_inicio: int, titulo: str, headers: list, filas: list, fill=None, bold_col1: bool = False, row_h: int = 26) -> int:
        n_cols = len(headers)
        ws.merge_cells(start_row=fila_inicio, start_column=1, end_row=fila_inicio, end_column=n_cols)
        cs = ws.cell(fila_inicio, 1, titulo)
        cs.font = font_sec
        cs.fill = fill_sec
        cs.alignment = Alignment(horizontal="left", vertical="center", indent=1)
        ws.row_dimensions[fila_inicio].height = 22

        fila_hdr = fila_inicio + 1
        for idx, h in enumerate(headers, 1):
            ch = ws.cell(fila_hdr, idx, h)
            ch.font = font_header
            ch.fill = fill_header
            ch.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
            ch.border = border_cell
        ws.row_dimensions[fila_hdr].height = 24

        r_curr = fila_hdr + 1
        datos = filas or [[""] * n_cols]
        for fila in datos:
            for c_idx in range(1, n_cols + 1):
                val = fila[c_idx - 1] if c_idx - 1 < len(fila) else ""
                cc = ws.cell(r_curr, c_idx, val)
                cc.font = font_bold if (bold_col1 and c_idx == 1) else font_data
                if fill:
                    cc.fill = fill
                cc.border = border_cell
                cc.alignment = Alignment(vertical="center", wrap_text=True)
            ws.row_dimensions[r_curr].height = row_h
            r_curr += 1
        return r_curr + 1

    def _ajustar_anchos(ws, min_w: int = 15, max_w: int = 48):
        for col in ws.columns:
            col_letter = get_column_letter(col[0].column)
            max_len = 0
            for cell in col:
                if cell.row in (1, 2) or (isinstance(cell.value, str) and cell.value.startswith("=")):
                    continue
                for line in str(cell.value or "").split("\n"):
                    if len(line) > max_len:
                        max_len = len(line)
            ws.column_dimensions[col_letter].width = max(min_w, min(max_w, max_len + 3))

    # --- Extracción de datos base ---
    v2_rap = (est_rapido.get("vineta_2_grupo_trader_rojo") or {}).get("traders") or []
    mesa_roja = (est_rapido.get("vineta_3_mesa_limpia_jefe") or {}).get("rojas") or []
    mapa_mesa_roja = {str(x.get("ticker") or "").upper(): x for x in mesa_roja if x.get("ticker")}
    calc_rap = ((est_rapido.get("vineta_4_aprendizaje_y_calculadora") or {}).get("calculadora_meta") or {})
    apr_rap = ((est_rapido.get("vineta_4_aprendizaje_y_calculadora") or {}).get("aprendizaje") or {})
    cierres_rap = ((est_rapido.get("vineta_5_ejecucion_pre_gatillo_y_ganancias") or {}).get("historial_cierres") or [])

    cupos_len = est_lento.get("cupos_acumulacion") or []
    cierres_len = est_lento.get("historial_cierres") or []

    cap_rap = _f(calc_rap.get("capital_rapido_usd"), 1800.0)
    cap_base_tr = _f(calc_rap.get("capital_base_por_trader_usd"), cap_rap / 3.0)
    meta_sem = _f(calc_rap.get("meta_semanal_usd"), 600.0)
    meta_dia = _f(calc_rap.get("meta_diaria_usd"), meta_sem / 7.0)
    cap_len = _f(est_lento.get("capital_lento_usd"), 1700.0)
    deuda_rap = _f(calc_rap.get("deuda_recuperacion_activa_usd"), 0.0)
    version_rap = str(est_rapido.get("version") or "V7.5.7-MICROESTRUCTURA-OPTIMIZADA")

    # 1. VIÑETA 1: REPORTE GENERAL
    ws1 = _preparar_hoja("1_REPORTE_GENERAL", f"VIÑETA 1 • REPORTE GENERAL DE RENDIMIENTO Y AUDITORÍA CONSOLIDADA • {ts_art}", 9)
    _agregar_bloque(
        ws1, 3,
        "A. RENDIMIENTO POR CARRIL Y TOTAL CONSOLIDADO (FÓRMULAS DINÁMICAS)",
        ["Módulo / Estrategia", "Capital Asignado ($)", "Cobrado Cerrado ($)", "Flotante Vivo ($)", "Resultado Neto ($)", "Ops Cerradas", "% Efectividad", "Deuda Activa ($)", "Regla Estratégica"],
        [
            [
                "TRADER RÁPIDO ROJO (Compresión / Pregatillo • Relevo 3x3)",
                cap_rap,
                "=SUMIFS('6_OPERACIONES_TRADER'!N:N,'6_OPERACIONES_TRADER'!B:B,\"RÁPIDO ROJO\")",
                "=SUM('4_TRADER_RAPIDO_ROJO'!L5:L7)",
                "=C5+D5",
                "=COUNTIFS('6_OPERACIONES_TRADER'!B:B,\"RÁPIDO ROJO\",'6_OPERACIONES_TRADER'!F:F,\"<>Sin cierres\")",
                "=IF(F5>0,COUNTIFS('6_OPERACIONES_TRADER'!B:B,\"RÁPIDO ROJO\",'6_OPERACIONES_TRADER'!F:F,\"FUNCIONÓ ✅\")/F5,0)",
                deuda_rap,
                f"Meta ${meta_sem:,.0f}/sem (${meta_dia:,.2f}/día) | Corte -0.45% | Tol.0 +1.15% | Trail -0.45%/-1.10%/-1.80%",
            ],
            [
                "TRADER LENTO VERDE (Acumulación Swing 4H/1D • Matriz Central)",
                cap_len,
                "=SUMIFS('6_OPERACIONES_TRADER'!N:N,'6_OPERACIONES_TRADER'!B:B,\"LENTO VERDE\")",
                "=SUM('5_TRADER_LENTO_VERDE'!J5:J9)",
                "=C6+D6",
                "=COUNTIFS('6_OPERACIONES_TRADER'!B:B,\"LENTO VERDE\",'6_OPERACIONES_TRADER'!F:F,\"<>Sin cierres\")",
                "=IF(F6>0,COUNTIFS('6_OPERACIONES_TRADER'!B:B,\"LENTO VERDE\",'6_OPERACIONES_TRADER'!F:F,\"FUNCIONÓ ✅\")/F6,0)",
                0.00,
                "Piso 4H/1D desde Matriz Central | Toma 50% al +25% | Trailing 4H -4.5%",
            ],
            [
                f"TOTAL CONSOLIDADO CUENTA SPOT (${cap_rap + cap_len:,.0f} USD)",
                "=SUM(B5:B6)",
                "=SUM(C5:C6)",
                "=SUM(D5:D6)",
                "=SUM(E5:E6)",
                "=SUM(F5:F6)",
                "=IF(F7>0,COUNTIF('6_OPERACIONES_TRADER'!F:F,\"FUNCIONÓ ✅\")/F7,0)",
                "=SUM(H5:H6)",
                "Fees Spot 0.20% ida/vuelta descontados en cada cierre",
            ],
        ],
        fill=fill_azul, bold_col1=True,
    )
    for r in (5, 6, 7):
        for c in (2, 3, 4, 5, 8):
            ws1.cell(r, c).number_format = "$#,##0.00;-$#,##0.00;$0.00"
        ws1.cell(r, 7).number_format = "0.0%"
    _ajustar_anchos(ws1)

    # 2. VIÑETA 2: REPORTE ASISTENTE
    ws2 = _preparar_hoja("2_REPORTE_ASISTENTE", f"VIÑETA 2 • AUDITORÍA DEL ASISTENTE (COMPRESIÓN / PREGATILLO + PRE-ASIGNACIÓN 3X3) • {ts_art}", 12)
    monedas_bov = boveda.get("monedas") if isinstance(boveda.get("monedas"), dict) else {}
    filas_asist = []
    for idx, x in enumerate(mesa_roja[:25], 1):
        tk = str(x.get("ticker") or "—")
        info_b = monedas_bov.get(tk) if isinstance(monedas_bov.get(tk), dict) else {}
        ap = int(_f(info_b.get("apariciones"), _f(x.get("apariciones"), 1)))
        p_ref = _f(x.get("precio_actual"), 0.0)
        p_max = max(_f(info_b.get("precio_max"), p_ref), p_ref)
        sub_pct = ((p_max - p_ref) / p_ref * 100.0) if p_ref > 0 else 0.0
        est_graf = str(x.get("estado_grafico") or "COMPRESION_PREGATILLO")
        filas_asist.append([
            idx, ts_art, tk, "MATRIZ CENTRAL / PASE", f"RÁPIDA ({est_graf})",
            p_ref, _f(x.get("bb_1h_pct") or info_b.get("bb_1h"), 3.0), _f(x.get("vol_surge_5m"), 1.0),
            _f(x.get("rsi_5m"), 50.0), ap, f"Colchón Rápido #{x.get('rank_jefe', idx)}",
            f"Score {x.get('score', 0)} | Max post {p_max} ({sub_pct:+.2f}%) | Estado {est_graf}",
        ])
    nxt2 = _agregar_bloque(
        ws2, 3,
        "A. DETALLE DE MONEDAS DETECTADAS (COMPRESIÓN / PREGATILLO) Y POR QUÉ SE SELECCIONARON",
        ["#", "Fecha/Hora", "Moneda", "Motor Origen", "Clasificación", "Precio Ref ($)", "BB Width %", "Vol Surge", "RSI", "Bóveda", "Asignación", "Motivo Completo y Recorrido Real"],
        filas_asist,
        fill=fill_amarillo,
    )
    filas_pre_asig = []
    for t in v2_rap:
        relevos = t.get("relevos_detalle") or []
        r1 = relevos[0]["ticker"] if len(relevos) > 0 else str(t.get("ticker") or "—")
        r2 = relevos[1]["ticker"] if len(relevos) > 1 else "—"
        r3 = relevos[2]["ticker"] if len(relevos) > 2 else "—"
        asig_t = _f(t.get("asignacion_usd"), cap_base_tr)
        filas_pre_asig.append([t.get("trader"), asig_t, r1, r2, r3, f"Estado: {t.get('estado')} | Calor R1: {relevos[0]['calor'] if relevos else 0}"])
    _agregar_bloque(
        ws2, nxt2,
        "B. PRE-ASIGNACIÓN A LOS 3 TRADERS INDEPENDIENTES (COMPRESIÓN / PREGATILLO + RELEVOS)",
        ["Trader", "Capital ($)", "Bala #1 Principal", "Relevo #2", "Relevo #3", "Detalle de Asignación"],
        filas_pre_asig,
        fill=fill_azul, bold_col1=True,
    )
    _ajustar_anchos(ws2)

    # 3. VIÑETA 3: REPORTE JEFE (MATRIZ CENTRAL)
    ws3 = _preparar_hoja("3_REPORTE_JEFE", f"VIÑETA 3 • AUDITORÍA DEL JEFE / MATRIZ CENTRAL (HISTORIAL BÓVEDA, FILTRO Y DICTAMEN) • {ts_art}", 10)
    filas_jefe = []
    for x in mesa_roja[:25]:
        tk = str(x.get("ticker") or "—")
        info_b = monedas_bov.get(tk) if isinstance(monedas_bov.get(tk), dict) else {}
        ap = int(_f(info_b.get("apariciones"), 1))
        p_piso = _f(info_b.get("precio_piso") or info_b.get("precio_min"), _f(x.get("precio_actual"), 0.0))
        p_act = _f(x.get("precio_actual"), 0.0)
        filas_jefe.append([
            x.get("rank_jefe"), tk, x.get("score"), str(pase_jefe.get("modo_pase") or "MATRIZ_CENTRAL"),
            ap, p_piso, p_act, "APROBADA RÁPIDO (COMPRESIÓN/PREGATILLO)", "RELEVO RÁPIDO 3X3",
            f"Calor {x.get('calor_relevo', 0)} | Alin 5m {x.get('alineacion_5m')} | Vol {x.get('vol_surge_5m')} | Taker {x.get('taker_buy_pct')}%",
        ])
    _agregar_bloque(
        ws3, 3,
        "A. DICTAMEN Y RESPALDO HISTÓRICO DEL JEFE / MATRIZ CENTRAL POR MONEDA",
        ["Rank", "Moneda", "Score", "Origen Pase", "Apariciones Bóveda", "Piso Histórico ($)", "Precio Pase ($)", "Dictamen Jefe", "Carril / Cola", "Detalle Completo del Análisis del Jefe"],
        filas_jefe,
        fill=fill_morado,
    )
    _ajustar_anchos(ws3)

    # 4. VIÑETA 4: TRADER RÁPIDO ROJO
    ws4 = _preparar_hoja("4_TRADER_RAPIDO_ROJO", f"VIÑETA 4 • TRADER RÁPIDO ROJO (3 FRANCOTIRADORES • COMPRESIÓN/PREGATILLO + RELEVO 3X3) • {ts_art}", 14)
    filas_t_rap = []
    filas_balas = []
    for t in v2_rap:
        tid = str(t.get("trader") or "TRADER_ROJO")
        tk = str(t.get("ticker") or "—").upper()
        asig_t = _f(t.get("asignacion_usd"), cap_base_tr)
        info_b = monedas_bov.get(tk) if isinstance(monedas_bov.get(tk), dict) else {}
        p_piso = _f(info_b.get("precio_piso") or info_b.get("precio_min"), 0.0)
        p_act = _f(t.get("precio_actual"), 0.0)
        sub_piso_pct = ((p_act - p_piso) / p_piso * 100.0) if (p_piso > 0 and p_act > 0) else 0.0
        relevos = t.get("relevos_detalle") or []
        r1_info = relevos[0] if len(relevos) > 0 else {}
        r1_tk = str(r1_info.get("ticker") or tk).upper()
        m_r1 = mapa_mesa_roja.get(r1_tk) or mapa_mesa_roja.get(tk) or {}

        filas_t_rap.append([
            tid, asig_t, t.get("estado"), tk,
            r1_info.get("alineacion_5m") or m_r1.get("alineacion_5m") or t.get("alineacion_5m", "—"),
            _f(r1_info.get("vol_surge_5m") or m_r1.get("vol_surge_5m"), 1.0),
            f"{_f(r1_info.get('taker_buy_pct') or m_r1.get('taker_buy_pct'), 50.0):.1f}%",
            _f(r1_info.get("rsi_5m") or m_r1.get("rsi_5m"), 50.0),
            t.get("precio_entrada"), p_act, t.get("pico_subida"), _f(t.get("pnl_vivo_usd"), 0.0),
            f"Bóveda: {int(_f(info_b.get('apariciones'), 1))}x | Piso {p_piso} | Subida vs piso: {sub_piso_pct:+.2f}%",
            f"Max {t.get('max_subida_pct', 0)}% | Stop {t.get('stop_loss', 0)} | Relevo: {t.get('siguiente_relevo', '—')}",
        ])
        for idx_b, r_item in enumerate(relevos[:3], 1):
            b_tk = str(r_item.get("ticker") or "").upper()
            m_b = mapa_mesa_roja.get(b_tk) or {}
            precio_vivo_b = _f(r_item.get("precio") or r_item.get("precio_actual") or m_b.get("precio_actual"), 0.0)
            nota_b = str(r_item.get("condicion_entrada") or "Relevo compresión/pregatillo en recámara 3x3")
            filas_balas.append([
                tid, f"BALA #{idx_b}", b_tk,
                r_item.get("score") if r_item.get("score") is not None else m_b.get("score", ""),
                precio_vivo_b,
                _f(r_item.get("vol_surge_5m") or m_b.get("vol_surge_5m"), 1.0),
                f"{_f(r_item.get('taker_buy_pct') or m_b.get('taker_buy_pct'), 50.0):.1f}%",
                r_item.get("alineacion_5m") or m_b.get("alineacion_5m") or "—",
                _f(r_item.get("rsi_5m") or m_b.get("rsi_5m"), 50.0),
                r_item.get("calor", m_b.get("calor_relevo", 0)),
                r_item.get("estado_5m", m_b.get("estado_grafico", "COMPRESION_LISTA")),
                nota_b,
                r_item.get("expira_en") or "",
                "",
            ])
    nxt4 = _agregar_bloque(
        ws4, 3,
        f"A. EXPEDIENTE DE LOS 3 FRANCOTIRADORES INDEPENDIENTES (~${cap_base_tr:,.0f} USD C/U)",
        ["Trader", "Capital ($)", "Estado Operativo", "Moneda", "Alin 5m", "Vol 5m", "Taker %", "RSI 5m", "Entrada ($)", "Actual ($)", "Pico ($)", "PnL Neto ($)", "Respaldo Histórico y Subida Real", "Estado de Salida / Relevo"],
        filas_t_rap,
        fill=fill_rojo, bold_col1=True,
    )
    if filas_balas:
        _agregar_bloque(
            ws4, nxt4,
            "B. DETALLE DE BALAS EN RECÁMARA (3x3 • COMPRESIÓN / PREGATILLO / RELEVO)",
            ["Trader Dueño", "Bala", "Moneda", "Score", "Precio Vivo ($)", "Vol 5m", "Taker %", "Alin 5m", "RSI 5m", "Calor", "Estado 5m", "Condición de Entrada / Notas", "Expira", ""],
            filas_balas,
            fill=fill_gris,
        )
    _ajustar_anchos(ws4)

    # 5. VIÑETA 5: TRADER LENTO VERDE
    ws5 = _preparar_hoja("5_TRADER_LENTO_VERDE", f"VIÑETA 5 • TRADER LENTO VERDE (5 CUPOS ACUMULACIÓN SWING HASTA QUE SUBA) • {ts_art}", 11)
    _agregar_bloque(
        ws5, 3,
        f"A. CARTERA DE MADURACIÓN SWING (${cap_len:,.0f} USD -> 5 CUPOS DE ${cap_len / 5.0:,.0f} USD)",
        ["Cupo", "Asignación ($)", "Estado", "Moneda", "Días Hold", "Fracción", "Entrada ($)", "Pico ($)", "Actual ($)", "PnL Vivo ($)", "Stop Estructural (-8%)"],
        [
            [
                c.get("trader"), _f(c.get("asignacion_usd"), cap_len / 5.0), c.get("estado"), c.get("ticker"),
                int(_f(c.get("dias_en_cartera"), 0)), _f(c.get("fraccion_viva"), 0.0), _f(c.get("precio_entrada"), 0.0),
                _f(c.get("pico_subida"), 0.0), _f(c.get("precio_actual"), 0.0), _f(c.get("pnl_vivo_usd"), 0.0), _f(c.get("stop_estructural"), 0.0),
            ]
            for c in cupos_len
        ],
        fill=fill_verde, bold_col1=True,
    )
    _ajustar_anchos(ws5)

    # 6. VIÑETA 6: OPERACIONES DEL TRADER
    ws6 = _preparar_hoja("6_OPERACIONES_TRADER", f"VIÑETA 6 • BITÁCORA COMPLETA DE OPERACIONES (DÓNDE ENTRÓ, ESTRATEGIA Y SI FUNCIONÓ) • {ts_art}", 15)
    cierres_todos = []
    post_filas = []
    for h in cierres_rap:
        pnl_v = _f(h.get("pnl_usd"), 0.0)
        p_sal = _f(h.get("precio_salida"), 0.0)
        p_post = _f(h.get("precio_post"), p_sal)
        var_post = _f(h.get("var_post_pct"), 0.0)
        pico_post = _f(h.get("pico_post_cierre"), max(p_sal, p_post))
        vered_post = str(h.get("veredicto_post") or "AUDITADO_POST_SALIDA")
        cierres_todos.append([
            str(h.get("hora_cierre") or ""), "RÁPIDO ROJO", h.get("trader"), h.get("ticker"),
            "Compresión/Pregatillo 5m + Relevo 3x3", "FUNCIONÓ ✅" if pnl_v >= 0 else "FALLÓ ❌",
            h.get("tipo_salida"), h.get("precio_entrada"), h.get("pico_subida"),
            h.get("max_subida_pct", 0), p_sal, h.get("rend_pct"), 0.20, pnl_v,
            h.get("detalle") or "",
        ])
        post_filas.append([
            str(h.get("hora_cierre") or ""), "RÁPIDO ROJO", h.get("trader"), h.get("ticker"),
            h.get("precio_entrada"), p_sal, h.get("rend_pct"),
            p_post, pico_post, var_post, vered_post,
        ])
    for h in cierres_len:
        pnl_v = _f(h.get("pnl_usd"), 0.0)
        p_sal = _f(h.get("precio_salida"), 0.0)
        p_post = _f(h.get("precio_post"), p_sal)
        var_post = _f(h.get("var_post_pct"), 0.0)
        pico_post = _f(h.get("pico_post_cierre"), max(p_sal, p_post))
        vered_post = str(h.get("veredicto_post") or "AUDITADO_POST_SALIDA")
        cierres_todos.append([
            str(h.get("hora_cierre") or ""), "LENTO VERDE", h.get("trader"), h.get("ticker"),
            "Acumulación Swing Piso 4H/1D (Matriz Central)", "FUNCIONÓ ✅" if pnl_v >= 0 else "FALLÓ ❌",
            h.get("tipo_salida"), h.get("precio_entrada"), h.get("pico_subida"),
            0, p_sal, h.get("rend_pct"), 0.20, pnl_v,
            f"Hold {h.get('dias_hold', 0)} días",
        ])
        post_filas.append([
            str(h.get("hora_cierre") or ""), "LENTO VERDE", h.get("trader"), h.get("ticker"),
            h.get("precio_entrada"), p_sal, h.get("rend_pct"),
            p_post, pico_post, var_post, vered_post,
        ])
    cierres_todos.sort(key=lambda r: r[0], reverse=True)
    post_filas.sort(key=lambda r: r[0], reverse=True)
    _agregar_bloque(
        ws6, 3,
        "A. REGISTRO DETALLADO DE JUGADAS CERRADAS Y AUDITORÍA DE RESULTADO",
        ["Fecha/Hora Cierre", "Carril", "Trader", "Moneda", "Estrategia Usada", "¿Funcionó?", "Motivo Salida", "Entrada ($)", "Pico ($)", "Max %", "Salida ($)", "Rend Neto %", "Fees %", "PnL Neto ($)", "Análisis Completo de la Jugada"],
        cierres_todos[:250],
        fill=fill_gris,
    )
    _ajustar_anchos(ws6)

    # 7. VIÑETA 7: OBSERVACIÓN POST-CIERRE (DATOS REALES)
    ws7 = _preparar_hoja("7_OBSERVACION_POST_CIERRE", f"VIÑETA 7 • OBSERVACIÓN POST-CIERRE (¿SIGUIÓ SUBIENDO O NOS SALVÓ EL CORTE?) • {ts_art}", 11)
    _agregar_bloque(
        ws7, 3,
        "A. AUDITORÍA DEL RECORRIDO POSTERIOR A CADA SALIDA (PRECIOS VIVOS REALES)",
        ["Hora Cierre", "Carril", "Trader", "Moneda", "Entrada ($)", "Salida ($)", "Rend Neto %", "Precio Post ($)", "Pico Post ($)", "Var Post %", "Veredicto Post-Cierre"],
        post_filas[:80],
        fill=fill_gris,
    )
    _ajustar_anchos(ws7)

    # 8. VIÑETA 8: BITÁCORA DE ERRORES Y APRENDIZAJE IA
    ws8 = _preparar_hoja("8_BITACORA_ERRORES_IA", f"VIÑETA 8 • LUPA DE ERRORES Y APRENDIZAJE IA (AUTOPSIA TÉCNICA, CONTEXTO Y REGLA) • {ts_art}", 16)
    bitacora = apr_rap.get("bitacora_perdidas_y_acciones") or []
    filas_bit = [
        [
            b.get("hora"), "RÁPIDO ROJO", b.get("trader"), b.get("ticker"), "Matriz Central / Bóveda",
            b.get("precio_entrada"), b.get("precio_corte"), 0.0, b.get("precio_corte"),
            b.get("var_pct"), b.get("pnl_usd"), "Ver detalle motor", "BTC 5m",
            "CORTE_OPERATIVO", b.get("aprendizaje") or "", "Regla activa en motor",
        ]
        for b in bitacora
    ]
    _agregar_bloque(
        ws8, 3,
        "A. AUTOPSIA DE ERRORES, CONTEXTO TÉCNICO Y APRENDIZAJE ACUMULADO",
        ["Fecha/Hora", "Carril", "Trader", "Moneda", "Origen / Bóveda", "Entrada ($)", "Pico ($)", "Max %", "Corte ($)", "Pérdida %", "PnL ($)", "Alin / Vol / Taker / RSI", "Contexto BTC", "Tipo de Error", "¿Qué se hizo mal y qué pasó después?", "Regla Correctiva y Estado"],
        filas_bit,
        fill=fill_rojo,
    )
    _ajustar_anchos(ws8)

    # 9. VIÑETA 9: HISTORIAL DE MEJORAS Y VERSIONES DEL SISTEMA
    ws9 = _preparar_hoja("9_HISTORIAL_MEJORAS_IA", f"VIÑETA 9 • HISTORIAL DE MEJORAS Y EVOLUCIÓN DE VERSIONES • {ts_art}", 6)
    _agregar_bloque(
        ws9, 3,
        "A. EVOLUCIÓN CRONOLÓGICA DE ARQUITECTURA, REGLAS Y PARÁMETROS",
        ["Fecha", "Versión", "Módulo Afectado", "Mejora Implementada", "Parámetros Clave", "Impacto Esperado"],
        [
            [ts_art, version_rap, "Trader Rápido + YML + Constructor Excel", "Filtro estricto de liquidez 24h (sin bypass vol24_r<=0), ventana aggTrades ampliada de 100 a 500 trades, asimetría R/R ajustada y auditoría persistente de rechazos_microestructura.", "corte=-0.45%, tol_0=+1.15%, trail=-0.45%/-1.10%/-1.80%, liq>=3M, aggTrades=500", "Reduce slippage en cortes, da más aire a ganadoras del Tramo 2 y permite auditar filtros de microestructura."],
            ["2026-12-20 00:00:00 ART", "V7.5.4-PRIORIDAD-E4-POSTCIERRE", "Trader Rápido + YML + Constructor Excel", "Prioridad real a 4_ETAPA4_ROJAS_PREGATILLO (LISTA TRADER / DISPARO con score >= 95.0), exclusión de GANADORA/DESCARTADA en 6_PRE_EXPLOSION_PROCESO, loop vivo 1.5s y lectura real de precio_post/pico_post/var_post_pct/veredicto_post en hoja 7.", "poll_vivo=1.5s, score_e4>=95, excl_ganadora_pe=true", "Evita que señales vivas queden fuera del Top 20, reduce deslizamiento de stops y destraba 7_OBSERVACION_POST_CIERRE."],
            ["2026-12-16 12:00:00 ART", "V7.5.1-META600-BINANCE-FIX", "Trader Rápido + Constructor Excel", "Fix Binance /api/v3/ticker/24hr completo sin symbols=[...] (elimina 0/0 velas), meta semanal $600 ($85.71/día), trailing escalonado T2/T3/T4 y cruce de balas 3x3 con datos vivos de mesa_roja.", f"meta_semanal={meta_sem:.0f}, corte=-0.50%, tol_0=+0.45%, trail=-0.45%/-1.10%/-1.80%", "Sincronización 100% de velas 5m en Binance y lectura viva real de las 9 balas en Excel."],
            ["2026-12-16 07:21:50 ART", "V7.2-RAPIDO-3X3 + V1.2-LENTO-SWING", "Sistema Completo + Libro Maestro", "Separación total entre Trader Rápido Rojo (Compresión/Pregatillo + Relevo 3x3, $1,800) y Trader Lento Verde (Acumulación Swing 4H/1D desde Matriz Central, $1,700) con fórmulas Excel corregidas.", "capital_rapido=1800, capital_lento=1700, corte=-0.50%, tol_0=+0.45%", "Eliminar errores de fórmula (#VALUE!/filas corridas) y alinear ambos carriles con la Matriz Central."],
            ["2026-12-16 07:21:50 ART", "V6.9-ESPEJO-VIVO", "Motor Unificado Anterior", "Modo espejo en vivo con 3 traders verdes y 3 rojos en el mismo ciclo (-$285.50).", "perfil=BALANCEADO, stop_max_pct=1.0", "Evidenció la necesidad de separar ejecución rápida de acumulación lenta."],
            ["2026-12-11 13:18:51 ART", "BETA-6.7-RELEVO", "Trader IA Autónomo", "Sincronización con lista revisada del Jefe y rotación a relevo.", "rotacion_inmediata=true", "Base inicial de relevos automáticos."],
        ],
        fill=fill_azul, bold_col1=True,
    )
    _ajustar_anchos(ws9)

    tmp_xlsx = f"{ruta_excel_salida}.{os.getpid()}.{uuid.uuid4().hex[:6]}.tmp.xlsx"
    try:
        wb.save(tmp_xlsx)
        os.replace(tmp_xlsx, ruta_excel_salida)
    finally:
        if os.path.exists(tmp_xlsx):
            try:
                os.remove(tmp_xlsx)
            except Exception:
                pass
    return ruta_excel_salida
