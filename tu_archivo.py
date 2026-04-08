import streamlit as st
import pandas as pd
import time

# 1. Configuración de la página (Título en la pestaña del navegador)
st.set_page_config(page_title="Data Master Pro", layout="wide")

# 2. Barra lateral (Sidebar) para controles globales
st.sidebar.header("Configuración")
color_tema = st.sidebar.color_picker("Elige un color para resaltar", "#00FFAA")
modo_estricto = st.sidebar.checkbox("Activar limpieza profunda")

# 3. Títulos y Textos
st.title("🧼 Dashboard de Limpieza de Datos")
st.markdown(f"Bienvenido. Esta herramienta usa **Python** para procesar tus CSV. [Color seleccionado: {color_tema}]")

# 4. Carga de Archivos (El corazón de tu app)
uploaded_file = st.file_uploader("Sube tu archivo CSV aquí", type=["csv"])

if uploaded_file is not None:
    # Leer datos
    df = pd.read_csv(uploaded_file)
    
    # 5. Layout: Dividir la pantalla en columnas
    col1, col2 = st.columns(2)
    
    with col1:
        st.subheader("Vista Previa")
        st.dataframe(df.head(10)) # Tabla interactiva
        
    with col2:
        st.subheader("Estadísticas Rápidas")
        st.write(f"Filas totales: {df.shape[0]}")
        st.write(f"Columnas detectadas: {df.shape[1]}")
        if st.button("Analizar Nulos"):
            st.warning(f"Tienes {df.isnull().sum().sum()} valores faltantes.")

    # 6. Widget de Selección
    columnas = df.columns.tolist()
    col_a_eliminar = st.multiselect("Selecciona columnas para eliminar", columnas)
    
    if st.button("🚀 Procesar y Limpiar"):
        with st.spinner('Limpiando datos...'):
            time.sleep(1) # Simulando proceso pesado
            
            # Lógica de limpieza
            df_final = df.drop(columns=col_a_eliminar)
            if modo_estricto:
                df_final = df_final.dropna()
                
            st.success("¡Datos listos!")
            st.balloons() # Animación festiva
            
            # 7. Botón de Descarga
            csv = df_final.to_csv(index=False).encode('utf-8')
            st.download_button(
                label="📥 Descargar CSV Limpio",
                data=csv,
                file_name="datos_procesados.csv",
                mime="text/csv"
            )
else:
    st.info("Esperando que subas un archivo...")