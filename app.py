import streamlit as st
import pandas as pd
import io

# ==========================================
# CONFIGURACIÓN Y CONSTANTES
# ==========================================
st.set_page_config(
    page_title="Auditoría Docente | Centro de Idiomas Continental",
    page_icon="📊",
    layout="wide"
)

FINAL_STATUS = "FINALIZADO"
UNASSIGNED_TEACHER = "DOCENTE NO ASIGNADO"
RETENTION_THRESHOLD = 0.07

# ==========================================
# FUNCIONES DE PROCESAMIENTO (TU LÓGICA)
# ==========================================
def clean_headers(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    df.columns = df.columns.str.strip()
    return df

def clean_text_columns(df: pd.DataFrame) -> pd.DataFrame:
    df = df.copy()
    text_columns = df.select_dtypes(include="object").columns
    for column in text_columns:
        df[column] = df[column].apply(lambda value: value.strip() if isinstance(value, str) else value)
    return df

def validate_required_columns(df: pd.DataFrame) -> None:
    required_columns = {
        "IDSeccionC", "FecInicReal", "EstadoCurso", "DNI_Docente",
        "Docente", "Ciclo", "Nivel", "Total_de_Estudiantes",
        "Cantidad_Aprobados", "Cantidad_Desaprobados",
    }
    missing_columns = required_columns - set(df.columns)
    if missing_columns:
        raise ValueError(f"El archivo no tiene el formato correcto. Faltan las siguientes columnas: {', '.join(sorted(missing_columns))}")

def load_and_prepare_data(file_obj) -> pd.DataFrame:
    df = pd.read_csv(file_obj, encoding="utf-8")
    df = clean_headers(df)
    df = clean_text_columns(df)
    validate_required_columns(df)

    numeric_columns = ["Total_de_Estudiantes", "Cantidad_Aprobados", "Cantidad_Desaprobados", "Ciclo"]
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

    df["Tasa_Desaprobacion"] = df["Cantidad_Desaprobados"] / df["Total_de_Estudiantes"]
    df["Supera_7_Porciento"] = df["Tasa_Desaprobacion"] > RETENTION_THRESHOLD

    return df

def build_summary(df: pd.DataFrame) -> pd.DataFrame:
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

    summary["Consistencia"] = (summary["Media_Desaprobacion"] - summary["Mediana_Desaprobacion"]).abs()
    summary["Alerta"] = summary["Mediana_Desaprobacion"] > RETENTION_THRESHOLD

    summary = summary.sort_values(
        by=["Año", "Docente", "Ciclo", "Mediana_Desaprobacion"],
        ascending=[True, True, True, False]
    ).reset_index(drop=True)

    ordered_columns = [
        "Año", "DNI_Docente", "Docente", "Ciclo", "Nivel", "Veces_Dictadas",
        "Veces_Mayor_7", "Total_Alumnos", "Total_Aprobados", "Total_Desaprobados",
        "Media_Desaprobacion", "Mediana_Desaprobacion", "Consistencia", "Alerta"
    ]
    return summary[ordered_columns]

def convert_df_to_excel(summary: pd.DataFrame) -> bytes:
    output = io.BytesIO()
    with pd.ExcelWriter(output, engine="openpyxl") as writer:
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

        percentage_columns = {"K", "L", "M"}
        for column_letter in percentage_columns:
            for cell in worksheet[column_letter][1:]:
                cell.number_format = "0.00%"
                
    return output.getvalue()

# ==========================================
# INTERFAZ DE USUARIO (UI)
# ==========================================
st.title("📊 Auditoría de Desaprobación Docente")
st.markdown("""
Esta herramienta procesa el reporte de secciones y genera un resumen consolidado de los docentes que superan el **7% de desaprobación**, listo para ser auditado.
""")

st.divider()

# Carga de archivo
uploaded_file = st.file_uploader("📂 Sube el archivo de secciones en formato CSV", type=["csv"])

if uploaded_file is not None:
    try:
        with st.spinner('Procesando datos...'):
            # Ejecutar pipeline
            prepared_data = load_and_prepare_data(uploaded_file)
            summary_df = build_summary(prepared_data)
            excel_data = convert_df_to_excel(summary_df)
        
        st.success("¡Archivo procesado con éxito!")
        
        # Métricas de resumen
        col1, col2, col3 = st.columns(3)
        col1.metric("Filas Analizadas", f"{len(prepared_data):,}")
        col2.metric("Grupos Resumidos", f"{len(summary_df):,}")
        # Filtramos donde Alerta es True, seleccionamos el DNI y contamos los valores únicos
        docentes_unicos_alerta = summary_df[summary_df['Alerta']]['DNI_Docente'].nunique()
        col3.metric("Docentes Únicos en Alerta", f"{docentes_unicos_alerta:,}")
        
        st.divider()
        
        # Vista previa de la tabla
        st.subheader("Vista Previa de Resultados")
        
        # Formateamos la vista previa para que se vea bien en la web sin afectar el DF original
        display_df = summary_df.copy()
        for col in ['Media_Desaprobacion', 'Mediana_Desaprobacion', 'Consistencia']:
            display_df[col] = display_df[col].apply(lambda x: f"{x:.2%}")
            
        st.dataframe(display_df, use_container_width=True, hide_index=True)

        st.divider()
        
        # Botón de descarga
        st.download_button(
            label="📥 Descargar Reporte Final en Excel",
            data=excel_data,
            file_name="Auditoria_Docente_Final.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            type="primary" # Lo resalta visualmente
        )

    except ValueError as e:
        st.error(f"❌ Error de validación: {e}")
    except Exception as e:
        st.error(f"❌ Ocurrió un error inesperado al procesar el archivo: {e}")
else:
    st.info("👆 Esperando a que subas un archivo CSV para comenzar.")