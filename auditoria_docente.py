
import pandas as pd
import numpy as np

# ============================================================
# Auditoría Académica de Desaprobación Docente
# Autor: ChatGPT
# Objetivo:
#   - Limpiar secciones.csv
#   - Calcular KPIs de desaprobación por Año, Docente, Ciclo y Nivel
#   - Exportar resultados a Excel
# ============================================================

INPUT_FILE = "secciones.csv"
OUTPUT_FILE = "Auditoria_Docente_Final.xlsx"


def limpiar_texto(df: pd.DataFrame) -> pd.DataFrame:
    """
    Elimina espacios innecesarios en nombres de columnas y valores de texto.
    """
    df = df.copy()
    df.columns = df.columns.str.strip()

    for col in df.select_dtypes(include="object").columns:
        df[col] = df[col].apply(lambda x: x.strip() if isinstance(x, str) else x)

    return df


def validar_columnas(df: pd.DataFrame) -> None:
    """
    Verifica que existan las columnas mínimas requeridas.
    """
    columnas_requeridas = {
        "IDSeccionC",
        "FecInicReal",
        "EstadoCurso",
        "Docente",
        "Ciclo",
        "Nivel",
        "Total_de_Estudiantes",
        "Cantidad_Aprobados",
        "Cantidad_Desaprobados",
    }

    faltantes = columnas_requeridas - set(df.columns)
    if faltantes:
        raise ValueError(
            f"Faltan columnas requeridas en el archivo CSV: {sorted(faltantes)}"
        )


def preparar_datos(ruta_csv: str) -> pd.DataFrame:
    """
    Carga, limpia y filtra el dataset según reglas de calidad de datos.
    """
    df = pd.read_csv(ruta_csv, encoding="utf-8")
    df = limpiar_texto(df)
    validar_columnas(df)

    # Conversión robusta de columnas numéricas
    columnas_numericas = [
        "Total_de_Estudiantes",
        "Cantidad_Aprobados",
        "Cantidad_Desaprobados",
        "Ciclo",
    ]
    for col in columnas_numericas:
        df[col] = pd.to_numeric(df[col], errors="coerce")

    # Conversión robusta de fecha para extraer el año
    df["FecInicReal_dt"] = pd.to_datetime(df["FecInicReal"], format="%Y-%m-%d", errors="coerce")
    df["Año"] = df["FecInicReal_dt"].dt.year

    # Filtros de calidad de datos
    df = df[df["EstadoCurso"].eq("FINALIZADO")]
    df = df[df["Docente"].notna()]
    df = df[~df["Docente"].eq("DOCENTE NO ASIGNADO")]
    df = df[df["Total_de_Estudiantes"].fillna(0) > 0]
    df = df[df["Año"].notna()]

    # Cálculo de tasa de desaprobación por sección
    df["Tasa_Desaprobacion"] = (
        df["Cantidad_Desaprobados"] / df["Total_de_Estudiantes"]
    )

    return df


def generar_kpis(df: pd.DataFrame) -> pd.DataFrame:
    """
    Agrupa por Año, Docente, Ciclo y Nivel y calcula indicadores clave.
    """
    kpi = (
        df.groupby(["Año", "Docente", "Ciclo", "Nivel"], dropna=False)
        .agg(
            Secciones_Dictadas=("IDSeccionC", "nunique"),
            Total_Alumnos=("Total_de_Estudiantes", "sum"),
            Total_Aprobados=("Cantidad_Aprobados", "sum"),
            Total_Desaprobados=("Cantidad_Desaprobados", "sum"),
            Media_Desaprobacion=("Tasa_Desaprobacion", "mean"),
            Mediana_Desaprobacion=("Tasa_Desaprobacion", "median"),
        )
        .reset_index()
    )

    kpi["Consistencia_Media_vs_Mediana"] = (
        kpi["Media_Desaprobacion"] - kpi["Mediana_Desaprobacion"]
    ).abs()

    kpi["Alerta_Retencion"] = kpi["Mediana_Desaprobacion"] > 0.07

    # Opcional: tasa global ponderada por volumen de alumnos
    kpi["Tasa_Global_Ponderada"] = (
        kpi["Total_Desaprobados"] / kpi["Total_Alumnos"]
    )

    # Orden solicitado: año más reciente primero y mediana de mayor a menor
    kpi = kpi.sort_values(
        by=["Año", "Mediana_Desaprobacion"],
        ascending=[False, False]
    ).reset_index(drop=True)

    # Reordenar columnas para presentación
    columnas_finales = [
        "Año",
        "Docente",
        "Ciclo",
        "Nivel",
        "Secciones_Dictadas",
        "Total_Alumnos",
        "Total_Aprobados",
        "Total_Desaprobados",
        "Tasa_Global_Ponderada",
        "Media_Desaprobacion",
        "Mediana_Desaprobacion",
        "Consistencia_Media_vs_Mediana",
        "Alerta_Retencion",
    ]
    kpi = kpi[columnas_finales]

    return kpi


def exportar_excel(df_detalle: pd.DataFrame, df_kpi: pd.DataFrame, ruta_salida: str) -> None:
    """
    Exporta los resultados a Excel con dos hojas:
      - Resumen_Auditoria
      - Detalle_Limpio
    """
    with pd.ExcelWriter(ruta_salida, engine="openpyxl") as writer:
        df_kpi.to_excel(writer, sheet_name="Resumen_Auditoria", index=False)
        df_detalle.to_excel(writer, sheet_name="Detalle_Limpio", index=False)

        wb = writer.book
        ws_resumen = writer.sheets["Resumen_Auditoria"]
        ws_detalle = writer.sheets["Detalle_Limpio"]

        # Congelar cabecera
        ws_resumen.freeze_panes = "A2"
        ws_detalle.freeze_panes = "A2"

        # Ajustar anchos aproximados
        for ws in [ws_resumen, ws_detalle]:
            for col_cells in ws.columns:
                max_len = 0
                col_letter = col_cells[0].column_letter
                for cell in col_cells:
                    try:
                        val_len = len(str(cell.value)) if cell.value is not None else 0
                        if val_len > max_len:
                            max_len = val_len
                    except Exception:
                        pass
                ws.column_dimensions[col_letter].width = min(max_len + 2, 35)

        # Formato porcentaje en columnas clave del resumen
        columnas_pct_resumen = {
            "I",  # Tasa_Global_Ponderada
            "J",  # Media_Desaprobacion
            "K",  # Mediana_Desaprobacion
            "L",  # Consistencia_Media_vs_Mediana
        }
        for col in columnas_pct_resumen:
            for cell in ws_resumen[col][1:]:
                cell.number_format = "0.00%"

        # Formato porcentaje en detalle
        # Buscar columna Tasa_Desaprobacion
        encabezados = {cell.value: cell.column_letter for cell in ws_detalle[1]}
        if "Tasa_Desaprobacion" in encabezados:
            col = encabezados["Tasa_Desaprobacion"]
            for cell in ws_detalle[col][1:]:
                cell.number_format = "0.00%"


def main():
    df_limpio = preparar_datos(INPUT_FILE)
    df_kpi = generar_kpis(df_limpio)
    exportar_excel(df_limpio, df_kpi, OUTPUT_FILE)

    print("Proceso completado con éxito.")
    print(f"Filas procesadas (detalle limpio): {len(df_limpio):,}")
    print(f"Grupos generados (resumen KPI): {len(df_kpi):,}")
    print(f"Archivo exportado: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()


# ============================================================
# BLOQUE ADICIONAL: Gráfico de evolución por docente con Plotly
# ============================================================
# Uso sugerido:
#   1. Ejecutar el script principal.
#   2. Luego ejecutar este bloque en un notebook o script aparte.
#
# import pandas as pd
# import plotly.express as px
#
# # Reutilizar df_limpio desde preparar_datos(...)
# df_limpio = preparar_datos("secciones.csv")
#
# docente_objetivo = "NOMBRE DEL DOCENTE"
#
# evolucion = (
#     df_limpio[df_limpio["Docente"] == docente_objetivo]
#     .groupby("Año", as_index=False)
#     .agg(
#         Secciones=("IDSeccionC", "nunique"),
#         Mediana_Desaprobacion=("Tasa_Desaprobacion", "median"),
#         Media_Desaprobacion=("Tasa_Desaprobacion", "mean"),
#         Total_Alumnos=("Total_de_Estudiantes", "sum"),
#     )
#     .sort_values("Año")
# )
#
# fig = px.line(
#     evolucion,
#     x="Año",
#     y="Mediana_Desaprobacion",
#     markers=True,
#     hover_data=["Secciones", "Media_Desaprobacion", "Total_Alumnos"],
#     title=f"Evolución de la desaprobación - {docente_objetivo}",
# )
# fig.update_yaxes(tickformat=".0%")
# fig.show()
