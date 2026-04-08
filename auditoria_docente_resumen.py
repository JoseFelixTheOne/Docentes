import pandas as pd

INPUT_FILE = "secciones.csv"
OUTPUT_FILE = "Auditoria_Docente_Final.xlsx"
FINAL_STATUS = "FINALIZADO"
UNASSIGNED_TEACHER = "DOCENTE NO ASIGNADO"
RETENTION_THRESHOLD = 0.07


def clean_headers(df: pd.DataFrame) -> pd.DataFrame:
    """Limpia espacios en blanco en los nombres de columnas."""
    df = df.copy()
    df.columns = df.columns.str.strip()
    return df


def clean_text_columns(df: pd.DataFrame) -> pd.DataFrame:
    """Limpia espacios en columnas de texto sin alterar valores nulos."""
    df = df.copy()
    text_columns = df.select_dtypes(include="object").columns
    for column in text_columns:
        df[column] = df[column].apply(lambda value: value.strip() if isinstance(value, str) else value)
    return df


def validate_required_columns(df: pd.DataFrame) -> None:
    """Valida que el archivo contenga todas las columnas necesarias."""
    required_columns = {
        "IDSeccionC",
        "FecInicReal",
        "EstadoCurso",
        "DNI_Docente",
        "Docente",
        "Ciclo",
        "Nivel",
        "Total_de_Estudiantes",
        "Cantidad_Aprobados",
        "Cantidad_Desaprobados",
    }

    missing_columns = required_columns - set(df.columns)
    if missing_columns:
        raise ValueError(
            f"Faltan columnas requeridas en el CSV: {sorted(missing_columns)}"
        )


def load_and_prepare_data(file_path: str) -> pd.DataFrame:
    """Carga, limpia y prepara el dataset para el cálculo de KPIs."""
    df = pd.read_csv(file_path, encoding="utf-8")
    df = clean_headers(df)
    df = clean_text_columns(df)
    validate_required_columns(df)

    numeric_columns = [
        "Total_de_Estudiantes",
        "Cantidad_Aprobados",
        "Cantidad_Desaprobados",
        "Ciclo",
    ]
    for column in numeric_columns:
        df[column] = pd.to_numeric(df[column], errors="coerce")

    df["FecInicReal"] = pd.to_datetime(df["FecInicReal"], format="mixed", errors="coerce")
    df["Año"] = df["FecInicReal"].dt.year

    course_status = df["EstadoCurso"].astype("string").str.upper().str.strip()
    teacher_name = df["Docente"].astype("string").str.upper().str.strip()

    valid_rows = (course_status == FINAL_STATUS) & (teacher_name != UNASSIGNED_TEACHER)
    df = df.loc[valid_rows].copy()
    df = df[df["Total_de_Estudiantes"].fillna(0) > 0]
    df = df[df["Año"].notna()]

    df["Tasa_Desaprobacion"] = (
        df["Cantidad_Desaprobados"] / df["Total_de_Estudiantes"]
    )
    df["Supera_7_Porciento"] = df["Tasa_Desaprobacion"] > RETENTION_THRESHOLD

    return df


def build_summary(df: pd.DataFrame) -> pd.DataFrame:
    """Construye el resumen principal de KPIs por docente."""
    group_columns = ["Año", "DNI_Docente", "Docente", "Ciclo", "Nivel"]

    summary = (
        df.groupby(group_columns, dropna=False)
        .agg(
            Veces_Dictadas=("IDSeccionC", "nunique"),
            Veces_Mayor_7=("Supera_7_Porciento", "sum"),
            Total_Alumnos=("Total_de_Estudiantes", "sum"),
            Total_Aprobados=("Cantidad_Aprobados", "sum"),
            Total_Desaprobados=("Cantidad_Desaprobados", "sum"),
            Media_Desaprobacion=("Tasa_Desaprobacion", "mean"),
            Mediana_Desaprobacion=("Tasa_Desaprobacion", "median"),
        )
        .reset_index()
    )

    summary["Consistencia"] = (
        summary["Media_Desaprobacion"] - summary["Mediana_Desaprobacion"]
    ).abs()

    summary["Alerta"] = summary["Mediana_Desaprobacion"] > RETENTION_THRESHOLD

    summary = summary.sort_values(
        by=["Año", "Docente", "Ciclo", "Mediana_Desaprobacion"],
        ascending=[True, True, True, False]
    ).reset_index(drop=True)

    ordered_columns = [
        "Año",
        "DNI_Docente",
        "Docente",
        "Ciclo",
        "Nivel",
        "Veces_Dictadas",
        "Veces_Mayor_7",
        "Total_Alumnos",
        "Total_Aprobados",
        "Total_Desaprobados",
        "Media_Desaprobacion",
        "Mediana_Desaprobacion",
        "Consistencia",
        "Alerta",
    ]
    return summary[ordered_columns]


def export_summary_to_excel(summary: pd.DataFrame, output_path: str) -> None:
    """Exporta el resumen principal a una sola hoja de Excel."""
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        summary.to_excel(writer, sheet_name="Resumen_Auditoria", index=False)

        worksheet = writer.sheets["Resumen_Auditoria"]
        worksheet.freeze_panes = "A2"

        for column_cells in worksheet.columns:
            max_length = 0
            column_letter = column_cells[0].column_letter
            for cell in column_cells:
                cell_value = "" if cell.value is None else str(cell.value)
                max_length = max(max_length, len(cell_value))
            worksheet.column_dimensions[column_letter].width = min(max_length + 2, 35)

        percentage_columns = {
            "K",  # Media_Desaprobacion
            "L",  # Mediana_Desaprobacion
            "M",  # Consistencia
        }
        for column_letter in percentage_columns:
            for cell in worksheet[column_letter][1:]:
                cell.number_format = "0.00%"


def main() -> None:
    prepared_data = load_and_prepare_data(INPUT_FILE)
    summary = build_summary(prepared_data)
    export_summary_to_excel(summary, OUTPUT_FILE)

    print("Proceso completado con éxito.")
    print(f"Filas analizadas: {len(prepared_data):,}")
    print(f"Grupos resumidos: {len(summary):,}")
    print(f"Archivo generado: {OUTPUT_FILE}")


if __name__ == "__main__":
    main()


# ============================================================
# BLOQUE OPCIONAL: Evolución de la desaprobación de un docente
# ============================================================
# Requiere: pip install plotly
#
# import plotly.express as px
#
# df_preparado = load_and_prepare_data("secciones.csv")
# docente_objetivo = "NOMBRE DEL DOCENTE"
#
# evolucion = (
#     df_preparado[df_preparado["Docente"] == docente_objetivo]
#     .groupby("Año", as_index=False, dropna=False)
#     .agg(
#         Veces_Dictadas=("IDSeccionC", "nunique"),
#         Media_Desaprobacion=("Tasa_Desaprobacion", "mean"),
#         Mediana_Desaprobacion=("Tasa_Desaprobacion", "median"),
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
#     hover_data=["Veces_Dictadas", "Media_Desaprobacion", "Total_Alumnos"],
#     title=f"Evolución de la desaprobación - {docente_objetivo}",
# )
# fig.update_yaxes(tickformat=".0%")
# fig.show()
