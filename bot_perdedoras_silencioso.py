import pandas as pd
from openpyxl import load_workbook

HIST_PATH = "HISTORIAL_PERDEDORAS_DIARIO.xlsx"
OUT_PATH = "PERDEDORAS_BINANCE_MAESTRO.xlsx"

# Opcionales si los tenés en la carpeta del workflow/export
GANADORAS_PATH = "MONEDAS_GANADORAS.xlsx"
PRE_EXPLOSION_PATH = "PRE_EXPLOSION.xlsx"
FAVORITAS_CSV = "favoritas_perdedoras.csv"  # columnas: Moneda,Tipo,Zona_Limite,Riesgo_Nota


def cargar_tickers_set(path, col_candidates=("Moneda", "Ticker", "Symbol")):
    try:
        xls = pd.ExcelFile(path)
        for sh in xls.sheet_names:
            df = pd.read_excel(path, sheet_name=sh)
            for c in col_candidates:
                if c in df.columns:
                    return set(df[c].dropna().astype(str).str.upper().str.strip())
    except Exception:
        pass
    return set()


def main():
    hist = pd.read_excel(HIST_PATH, sheet_name="DETALLE_ALERTAS")
    hist["Moneda"] = hist["Moneda"].astype(str).str.upper().str.strip()
    hist["Cambio (%)"] = pd.to_numeric(hist["Cambio (%)"], errors="coerce")

    # Limpieza: solo registros negativos reales para el historial de perdedoras
    perdedoras_limpias = hist[hist["Cambio (%)"] < 0].copy()

    resumen = (
        perdedoras_limpias.groupby("Moneda", as_index=False)
        .agg(
            Dias_Perdedora=("Fecha", "nunique"),
            Alertas_Negativas=("Cambio (%)", "count"),
            Peor_Caida_Pct=("Cambio (%)", "min"),
            Cambio_Prom_Pct=("Cambio (%)", "mean"),
            Ultimo_Precio=("Precio ($)", "last"),
            Ultima_Fecha=("Fecha", "max"),
        )
        .sort_values(["Dias_Perdedora", "Peor_Caida_Pct"], ascending=[False, True])
    )

    # Top 10 más recientes (última fecha disponible) como proxy de Top 10 vivo
    ultima_fecha = perdedoras_limpias["Fecha"].max()
    top10_vivo = (
        perdedoras_limpias[perdedoras_limpias["Fecha"] == ultima_fecha]
        .sort_values("Cambio (%)", ascending=True)
        .groupby("Moneda", as_index=False)
        .first()
        .head(10)
    )

    ganadoras_set = cargar_tickers_set(GANADORAS_PATH)
    pre_exp_set = cargar_tickers_set(PRE_EXPLOSION_PATH)

    cruce = resumen[["Moneda", "Dias_Perdedora", "Peor_Caida_Pct", "Ultima_Fecha"]].copy()
    cruce["En_Ganadoras"] = cruce["Moneda"].isin(ganadoras_set)
    cruce["En_Pre_Explosion"] = cruce["Moneda"].isin(pre_exp_set)
    cruce["Estado_Cruce"] = cruce.apply(
        lambda r: "GIRO_A_GANADORA"
        if r["En_Ganadoras"]
        else ("RADAR_PRE_EXPLOSION" if r["En_Pre_Explosion"] else "SOLO_CAIDA"),
        axis=1,
    )

    try:
        favoritas = pd.read_csv(FAVORITAS_CSV)
    except Exception:
        favoritas = pd.DataFrame(columns=["Moneda", "Tipo", "Zona_Limite", "Riesgo_Nota"])

    kpi = pd.DataFrame([
        {"Metrica": "Fecha_Corte_Historial", "Valor": str(ultima_fecha)},
        {"Metrica": "Monedas_Unicas_Con_Caida", "Valor": int(resumen["Moneda"].nunique())},
        {"Metrica": "Alertas_Negativas_Totales", "Valor": int(len(perdedoras_limpias))},
        {"Metrica": "Cruce_En_Ganadoras", "Valor": int(cruce["En_Ganadoras"].sum())},
        {"Metrica": "Cruce_En_Pre_Explosion", "Valor": int(cruce["En_Pre_Explosion"].sum())},
    ])

    with pd.ExcelWriter(OUT_PATH, engine="openpyxl") as writer:
        top10_vivo.to_excel(writer, sheet_name="1_TOP10_PERDEDORAS_VIVO", index=False)
        resumen.to_excel(writer, sheet_name="2_HISTORIAL_PERDEDORAS", index=False)
        favoritas.to_excel(writer, sheet_name="3_FAVORITAS_PERDEDORAS", index=False)
        cruce.to_excel(writer, sheet_name="4_CRUCE_GANADORAS_PRE_EXPLOSION", index=False)
        kpi.to_excel(writer, sheet_name="5_RESUMEN_EJECUTIVO_KPI", index=False)

    print(f"Generado: {OUT_PATH}")


if __name__ == "__main__":
    main()
