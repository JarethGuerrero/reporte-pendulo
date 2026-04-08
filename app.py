import streamlit as st
import pandas as pd
import io

# 1. Configuración de la página
st.set_page_config(page_title="Reportes El Péndulo", layout="wide")
st.title("📊 Generador de Reportes de Reseñas")
st.markdown("Sube tu archivo crudo de Outscraper para generar el reporte limpio.")

# 2. Subir el archivo
archivo_subido = st.file_uploader("Carga el archivo Excel de Outscraper", type=['xlsx'])

if archivo_subido is not None:
    # Leer los datos
    df = pd.read_excel(archivo_subido)
    
    # 3. Limpieza inicial
    columnas_necesarias = ['author_title', 'review_rating', 'review_text', 'review_datetime_utc']
    
    if all(col in df.columns for col in columnas_necesarias):
        df = df[columnas_necesarias].copy()
        df.columns = ['Nombre', 'Calificación', 'Comentario', 'Fecha']
        
        # Convertir a formato de tiempo real para que Python lo entienda bien
        df['Fecha'] = pd.to_datetime(df['Fecha'], format='mixed', errors='coerce')
        
        # 4. Selector manual de fechas
        st.subheader("📅 1. Selecciona el periodo")
        fecha_minima = df['Fecha'].min().date()
        fecha_maxima = df['Fecha'].max().date()
        
        rango_fechas = st.date_input("Rango de fechas a analizar:", [fecha_minima, fecha_maxima])
        
        if len(rango_fechas) == 2:
            fecha_inicio, fecha_fin = rango_fechas
            
            # Filtramos comparando solo las fechas (sin horas)
            df_filtrado = df[(df['Fecha'].dt.date >= fecha_inicio) & (df['Fecha'].dt.date <= fecha_fin)].copy()
            
            # --- MAGIA DEL FORMATO MÉXICO (DD/MM/YYYY) ---
            df_filtrado['Fecha'] = df_filtrado['Fecha'].dt.strftime('%d/%m/%Y')
            # ---------------------------------------------
            
            # Limpieza de comentarios vacíos
            vacios_mask = df_filtrado['Comentario'].isna() | (df_filtrado['Comentario'].astype(str).str.strip() == '')
            total_vacios = vacios_mask.sum()
            df_comentarios = df_filtrado[~vacios_mask].copy()
            
            st.subheader("👀 2. Vista Previa de Comentarios")
            st.markdown("Aquí puedes leer los comentarios antes de descargar el reporte. *Puedes ordenar las columnas haciendo clic en los títulos.*")
            st.dataframe(df_comentarios, height=300, use_container_width=True)
            
            # 6. Calcular Métricas
            total_resenas = len(df_filtrado)
            metricas = df_filtrado['Calificación'].value_counts().sort_index(ascending=False).reset_index()
            metricas.columns = ['Estrellas', 'Cantidad']
            
            st.subheader("📈 3. Resumen del periodo seleccionado")
            col1, col2 = st.columns(2)
            with col1:
                st.write(f"**Total de reseñas (con o sin texto):** {total_resenas}")
                st.write(f"**Reseñas con 5 estrellas pero sin comentario:** {total_vacios}")
                st.dataframe(metricas, hide_index=True)
            with col2:
                st.bar_chart(metricas.set_index('Estrellas'))
            
            # 7. Generar el Excel final
            output = io.BytesIO()
            with pd.ExcelWriter(output, engine='xlsxwriter') as writer:
                metricas.to_excel(writer, sheet_name='Resumen', index=False, startrow=3)
                workbook = writer.book
                worksheet = writer.sheets['Resumen']
                
                # Aplicamos el formato México a los textos dentro del Excel
                txt_inicio = fecha_inicio.strftime('%d/%m/%Y')
                txt_fin = fecha_fin.strftime('%d/%m/%Y')
                
                worksheet.write(0, 0, f"Reporte de Reseñas: {txt_inicio} a {txt_fin}")
                worksheet.write(1, 0, f"Total de reseñas: {total_resenas}")
                worksheet.write(2, 0, f"Reseñas sin comentario de texto: {total_vacios}")
                
                # Gráfica de pastel
                chart = workbook.add_chart({'type': 'pie'})
                chart.add_series({
                    'name': 'Distribución de Calificaciones',
                    'categories': ['Resumen', 4, 0, 4 + len(metricas) - 1, 0],
                    'values':     ['Resumen', 4, 1, 4 + len(metricas) - 1, 1],
                    'data_labels': {'percentage': True}
                })
                chart.set_title({'name': 'Porcentaje de Estrellas'})
                worksheet.insert_chart('D4', chart)
                
                df_comentarios.to_excel(writer, sheet_name='Comentarios', index=False)
            
            # 8. Botón de descarga
            st.subheader("📥 4. Descargar Reporte")
            
            # Para el nombre del archivo usamos guiones porque Windows no acepta "/"
            nombre_archivo = f"Reporte_Pendulo_{fecha_inicio.strftime('%d-%m-%Y')}_a_{fecha_fin.strftime('%d-%m-%Y')}.xlsx"
            
            st.download_button(
                label="Descargar Excel Limpio y Graficado",
                data=output.getvalue(),
                file_name=nombre_archivo,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
            )
    else:
        st.error("El archivo no tiene las columnas correctas. Asegúrate de subir el archivo original de Outscraper.")