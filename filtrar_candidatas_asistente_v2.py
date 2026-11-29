"""
Exportador de candidatas para asistentes de traders integrado al flujo de panel-cripto.
Busca el Excel canónico ('AUDITORIA PRE EXPLOSION.xlsx') y cae al archivo indicado si no existe.
"""

import json
import os
import openpyxl
import pandas as pd


def _to_float_or_none(value):
    if value is None:
        return None
    text = str(value).strip()
    if text == "" or text == "-":
        return None
    num = pd.to_numeric(text, errors="coerce")
    return None if pd.isna(num) else float(num)


def _to_str_or_none(value):
    if value is None:
        return None
    text = str(value).strip()
    return None if (text == "" or text == "-") else text


def _read_sheet_table(wb, sheet_name, header_row=4):
    ws = wb[sheet_name]
    headers = [ws.cell(header_row, c).value for c in range(1, ws.max_column + 1)]
    rows = [
        [ws.cell(r, c).value for c in range(1, ws.max_column + 1)]
        for r in range(header_row + 1, ws.max_row + 1)
    ]
    df = pd.DataFrame(rows, columns=headers)
    col_moneda = "MONEDA" if "MONEDA" in df.columns else "Moneda"
    return df[df[col_moneda].notna()].copy()


def resolver_excel_fuente(fallback_path: str = "AUDITORIA_PRE_EXPLOSION (3).xlsx") -> str:
    # Evita archivos de prueba o parciales como AUDITORIA_SEMANAL_PRUEBA.xlsx
    for candidato in ("AUDITORIA PRE EXPLOSION.xlsx", "AUDITORIA_PRE_EXPLOSION.xlsx", fallback_path):
        if os.path.exists(candidato):
            return candidato
    raise FileNotFoundError(f"No se encontró archivo de auditoría válido ({fallback_path}).")


def construir_payload_asistente(
    excel_path: str = None,
    output_json_path: str = "candidatas_asistentes.json",
    top_piso: int = 10,
) -> dict:
    fuente_path = excel_path if (excel_path and os.path.exists(excel_path)) else resolver_excel_fuente()
    wb = openpyxl.load_workbook(fuente_path, data_only=True)

    df2 = _read_sheet_table(wb, "2_RADAR_ACTIVO_IA", header_row=4)
    df3 = _read_sheet_table(wb, "3_REGISTRO_MAESTRO", header_row=4)
    df6 = _read_sheet_table(wb, "6_TRAZABILIDAD_Y_PATRONES", header_row=4)

    df3["is_win"] = df3["Estado"] == "🏆 GANADORA"
    df3["is_conf"] = df3["Confluencia"].astype(str).str.startswith("SÍ")

    radar_set = set(df2["MONEDA"].astype(str).str.strip())
    candidatas = []

    for _, r2 in df2.iterrows():
        mon = str(r2["MONEDA"]).strip()
        m3 = df3[df3["Moneda"].astype(str).str.strip() == mon]
        m6 = df6[df6["Moneda"].astype(str).str.strip() == mon]
        last_m3 = m3.iloc[-1] if len(m3) > 0 else None
        row6 = m6.iloc[0] if len(m6) > 0 else None

        n_senales = int(len(m3))
        n_wins = int(m3["is_win"].sum()) if n_senales > 0 else 0
        conf_count = int(m3["is_conf"].sum()) if n_senales > 0 else 0

        ia_val = _to_float_or_none(r2.get("BLINDAJE"))
        ba_val = _to_float_or_none(r2.get("BIDS/ASKS"))
        fib_str = _to_str_or_none(r2.get("FIBONACCI"))
        precio_ref = _to_float_or_none(r2.get("PRECIO"))
        semaforo = _to_str_or_none(r2.get("SEMÁFORO"))
        pos_rango = _to_float_or_none(row6.get("Pos. Rango %")) if row6 is not None else None

        missing = []
        if ia_val is None:
            missing.append("blindaje_ia")
        if ba_val is None:
            missing.append("bids_asks")
        if fib_str is None:
            missing.append("fibonacci")

        score = 0
        if semaforo == "ROJO":
            score += 30
        elif semaforo == "VERDE":
            score += 20
        else:
            score += 10

        if conf_count > 0:
            score += 25
        if ia_val is not None and ia_val >= 0.85:
            score += 20
        elif ia_val is not None and ia_val >= 0.80:
            score += 12
        if pos_rango is not None and pos_rango <= 0.20:
            score += 15
        if len(missing) == 0:
            score += 10

        if conf_count > 0 and ia_val is not None and ia_val >= 0.80 and len(missing) == 0:
            confianza = "ALTA"
        elif (conf_count > 0 or (ia_val is not None and ia_val >= 0.80)) and len(missing) <= 1:
            confianza = "MEDIA"
        else:
            confianza = "BAJA_O_INCOMPLETA"

        subida_pico = _to_float_or_none(last_m3.get("Subida %")) if last_m3 is not None else None
        var_real = _to_float_or_none(last_m3.get("Var Real %")) if last_m3 is not None else None

        candidatas.append({
            "moneda": mon,
            "prioridad_score": score,
            "estado_senal": {
                "semaforo": semaforo,
                "accion_sugerida": _to_str_or_none(r2.get("ACCIÓN")),
                "certificada": _to_str_or_none(r2.get("CERTIFICADA")),
                "dictamen_ia": _to_str_or_none(r2.get("DICTAMEN IA")),
            },
            "metricas_lectura": {
                "precio_referencia": precio_ref,
                "blindaje_ia": ia_val,
                "bids_asks_ratio": ba_val,
                "fibonacci": fib_str,
                "maduracion_estimada": _to_str_or_none(r2.get("MADURACIÓN")),
            },
            "historial_moneda": {
                "senales_totales": n_senales,
                "ganadoras_historicas": n_wins,
                "conversion_historica": round(n_wins / n_senales, 4) if n_senales > 0 else None,
                "senales_con_confluencia_cazador": conf_count,
                "ultima_subida_pico_pct": round(subida_pico, 4) if subida_pico is not None else None,
                "ultima_var_real_pct": round(var_real, 4) if var_real is not None else None,
            },
            "estructura_trazabilidad": {
                "apariciones": int(_to_float_or_none(row6.get("Apariciones")) or 0) if row6 is not None else None,
                "escala_color": _to_str_or_none(row6.get("Escaló Color")) if row6 is not None else None,
                "estructura_actual": _to_str_or_none(row6.get("Estructura Actual")) if row6 is not None else None,
                "posicion_rango_pct": pos_rango,
                "prob_rebote_pct": _to_float_or_none(row6.get("Prob. Rebote %")) if row6 is not None else None,
                "precio_base_radar": _to_float_or_none(row6.get("$ Base Radar")) if row6 is not None else None,
                "precio_minimo": _to_float_or_none(row6.get("$ Mínimo")) if row6 is not None else None,
            },
            "calidad_dato": {
                "confianza_senal": confianza,
                "campos_faltantes": missing,
                "requiere_validacion_grafico": True,
            },
        })

    candidatas.sort(key=lambda item: item["prioridad_score"], reverse=True)

    piso_df = df6[
        (~df6["Moneda"].astype(str).str.strip().isin(radar_set))
        & (df6["Escaló Color"].astype(str).str.contains("SÍ", na=False))
        & (df6["Estructura Actual"].astype(str).str.contains("PISO|BASE", na=False))
    ].copy()
    piso_df["ap_num"] = pd.to_numeric(piso_df["Apariciones"], errors="coerce")
    piso_df["pr_num"] = pd.to_numeric(piso_df["Pos. Rango %"], errors="coerce")
    piso_df = piso_df.sort_values(by=["ap_num", "pr_num"], ascending=[False, True]).head(top_piso)

    watchlist_piso = []
    for _, r6 in piso_df.iterrows():
        mon = str(r6["Moneda"]).strip()
        m3 = df3[df3["Moneda"].astype(str).str.strip() == mon]
        watchlist_piso.append({
            "moneda": mon,
            "apariciones": int(r6["ap_num"]) if pd.notna(r6["ap_num"]) else None,
            "escalo_color": _to_str_or_none(r6.get("Escaló Color")),
            "estructura_actual": _to_str_or_none(r6.get("Estructura Actual")),
            "precio_actual": _to_float_or_none(r6.get("$ Actual")),
            "precio_base_radar": _to_float_or_none(r6.get("$ Base Radar")),
            "precio_minimo": _to_float_or_none(r6.get("$ Mínimo")),
            "posicion_rango_pct": float(r6["pr_num"]) if pd.notna(r6["pr_num"]) else None,
            "confluencias_historicas": int(m3["is_conf"].sum()) if len(m3) > 0 else 0,
            "ganadoras_historicas": int(m3["is_win"].sum()) if len(m3) > 0 else 0,
            "requiere_validacion_grafico": True,
        })

    payload = {
        "metadata": {
            "fuente": fuente_path,
            "total_senales": int(len(df3)),
            "total_monedas": int(len(df6)),
            "conversion_global": round(float(df3["is_win"].mean()), 4),
            "regla_asistente": (
                "Proponer escenarios con contexto de datos y pedir validacion en grafico antes de operar en Spot; "
                "nunca tratar campos faltantes (null) como cero."
            ),
        },
        "candidatas_radar_activo": candidatas,
        "watchlist_estructura_piso": watchlist_piso,
    }

    if output_json_path:
        with open(output_json_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, indent=2, ensure_ascii=False)

    return payload


if __name__ == "__main__":
    construir_payload_asistente(output_json_path="candidatas_asistentes.json")
