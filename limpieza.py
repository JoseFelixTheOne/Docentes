import pandas as pd
import numpy as np

# 1. Cargar datos
# Usamos el CSV que proporcionaste
df = pd.read_csv('secciones.csv')

# 2. Limpieza y Filtros de Seguridad
df.columns = df.columns.str.strip() # Limpiar espacios en los nombres de columnas

# FILTRO CRÍTICO: Solo cursos terminados
# Nota: Verifica en tu Excel si el texto exacto es "FINALIZADO" o "CONCLUIDO"
df = df[df['EstadoCurso'].str.upper() == "FINALIZADO"]

# Otros filtros necesarios
df = df[df['Docente'] != "DOCENTE NO ASIGNADO"] # Solo registros con profesor real
df = df[df['Total_de_Estudiantes'] > 0]         # Solo secciones con alumnos matriculados

# 3. Manejo de Fechas y Extracción del Año
# Convertimos la fecha de inicio y extraemos el año para el análisis histórico
df['FecInicReal'] = pd.to_datetime(df['FecInicReal'], errors='coerce')
df['Año'] = df['FecInicReal'].dt.year

# 4. Cálculo del KPI base por sección
# Calculamos el porcentaje decimal (0.0 a 1.0)
df['Pct_Desap_Seccion'] = df['Cantidad_Desaprobados'] / df['Total_de_Estudiantes']

# 5. Agrupación Multinivel (Año, Docente, Ciclo, Nivel)
group_cols = ['Año', 'Docente', 'Ciclo', 'Nivel']

resumen = df.groupby(group_cols).agg(
    N_Secciones      = ('Docente', 'count'),
    Total_Alumnos    = ('Total_de_Estudiantes', 'sum'),
    Total_Aprobados  = ('Cantidad_Aprobados', 'sum'),
    Total_Desapr     = ('Cantidad_Desaprobados', 'sum'),
    Media_Desapr     = ('Pct_Desap_Seccion', 'mean'),   # Promedio sensible a errores
    Mediana_Desapr   = ('Pct_Desap_Seccion', 'median') # Valor típico (más justo)
).reset_index()

# 6. Cálculo de Consistencia y Regla de Negocio (7%)
# Consistencia: ¿Qué tan lejos está su promedio de su mediana?
resumen['Consistencia'] = (resumen['Media_Desapr'] - resumen['Mediana_Desapr']).abs()

# Alerta: ¿Su desaprobación típica supera el límite institucional?
resumen['Alerta_Retencion_7%'] = resumen['Mediana_Desapr'] > 0.07

# 7. Preparación para Exportación (Formato Humano)
resumen['Media_Desapr_%'] = (resumen['Media_Desapr'] * 100).round(2)
resumen['Mediana_Desapr_%'] = (resumen['Mediana_Desapr'] * 100).round(2)

# Ordenamos: Primero los años más recientes y luego los profes con más desaprobación
resumen = resumen.sort_values(by=['Año', 'Mediana_Desapr'], ascending=[False, False])

# 8. Guardar en Excel
resumen.to_excel('Analisis_Docente_Finalizado.xlsx', index=False)

print("✅ Proceso completado exitosamente.")
print(f"📊 Se analizaron {len(resumen)} registros de docentes en cursos finalizados.")