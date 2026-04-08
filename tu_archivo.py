import streamlit as st
import pandas as pd
import numpy as np

# Configuración de la página
st.set_page_config(page_title="Auditoría Académica", layout="wide")

st.title("🧼 Sistema de Auditoría de Docentes")
st.markdown("""
Esta herramienta analiza el desempeño docente basándose en el **% de desaprobación**. 
El umbral de alerta institucional es del **7%**.
""")

# 1. Carga de Archivo
uploaded_file = st.file_uploader("Sube tu archivo 'secciones.csv'", type=["csv"])

if uploaded_file is not None:
    # Leer datos
    df = pd.read_csv(uploaded_file)
    df.columns = df.columns.str.strip() # Limpiar nombres de columnas

    # 2. Aplicar Filtros Profesionales
    # Solo cursos finalizados, con docente y con alumnos
    df = df[df['EstadoCurso'].str.upper() == "FINALIZADO"]
    df = df[df['Docente'] != "DOCENTE NO ASIGNADO"]
    df = df[df['Total_de_Estudiantes'] > 0]

    # 3. Procesamiento de Fechas y Año
    df['FecInicReal'] = pd.to_datetime(df['FecInicReal'], errors='coerce')
    df['Año'] = df['FecInicReal'].dt.year

    # 4. Cálculo de KPI base
    df['Pct_Desap_Seccion'] = df['Cantidad_Desaprobados'] / df['Total_de_Estudiantes']

    # 5. Agrupación
    group_cols = ['Año', 'Docente', 'Ciclo', 'Nivel']
    resumen = df.groupby(group_cols).agg(
        N_Secciones      = ('Docente', 'count'),
        Total_Alumnos    = ('Total_de_Estudiantes', 'sum'),
        Media_Desapr     = ('Pct_Desap_Seccion', 'mean'),
        Mediana_Desapr   = ('Pct_Desap_Seccion', 'median')
    ).reset_index()

    # Cálculos adicionales
    resumen['Consistencia'] = (resumen['Media_Desapr'] - resumen['Mediana_Desapr']).abs()
    resumen['Alerta_7%'] = resumen['Mediana_Desapr'] > 0.07

    # --- INTERFAZ DE STREAMLIT ---
    
    # Métricas rápidas
    col1, col2, col3 = st.columns(3)
    col1.metric("Docentes Analizados", resumen['Docente'].nunique())
    col2.metric("Secciones Totales", resumen['N_Secciones'].sum())
    col3.metric("Casos de Alerta (>7%)", resumen['Alerta_7%'].sum())

    # Filtros visuales en la app
    st.sidebar.header("Filtros de Vista")
    filtro_nivel = st.sidebar.multiselect("Filtrar por Nivel", resumen['Nivel'].unique())
    
    if filtro_nivel:
        resumen = resumen[resumen['Nivel'].isin(filtro_nivel)]

    # Mostrar Tabla Principal
    st.subheader("📊 Reporte Consolidado")
    
    # Formatear porcentajes para la vista
    resumen_vista = resumen.copy()
    resumen_vista['Mediana_%'] = (resumen_vista['Mediana_Desapr'] * 100).round(2)
    
    # Resaltar filas con alerta
    def highlight_alert(row):
        return ['background-color: #ffcccc' if row['Alerta_7%'] else '' for _ in row]

    st.dataframe(resumen_vista.style.apply(highlight_alert, axis=1))

    # Botón de Descarga Excel
    st.subheader("📥 Exportar Resultados")
    # (Para descargar en Excel en Streamlit se usa un truco con BytesIO)
    import io
    buffer = io.BytesIO()
    with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
        resumen.to_excel(writer, index=False, sheet_name='Auditoria')
        
    st.download_button(
        label="Descargar Reporte en Excel",
        data=buffer,
        file_name="Auditoria_Docente.xlsx",
        mime="application/vnd.ms-excel"
    )

else:
    st.info("Por favor, sube el archivo CSV para comenzar el análisis.")