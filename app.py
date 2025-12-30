import streamlit as st
import pandas as pd
import io

# --- Configuración de la página ---
st.set_page_config(page_title="Limpiador de Nombres - Regantes", page_icon="💧", layout="centered")

# --- CSS para mejorar el aspecto (Opcional) ---
st.markdown("""
    <style>
    .main {
        padding-top: 2rem;
    }
    .stButton>button {
        width: 100%;
        background-color: #0068c9;
        color: white;
    }
    </style>
""", unsafe_allow_html=True)

st.title("💧 Extractor de Nombres")
st.markdown("Sube tu listado de regantes para extraer el **Nombre de Pila** y limpiar los apellidos automáticamente.")

# --- FUNCIÓN PRINCIPAL DE LIMPIEZA ---
def procesar_nombre(regante_str):
    """
    Detecta si es empresa (lo deja igual) o persona (quita los 2 apellidos).
    Maneja partículas como 'De', 'Del', 'La'.
    """
    if not isinstance(regante_str, str):
        return regante_str
    
    regante = regante_str.strip()
    regante_upper = regante.upper()
    
    # 1. LISTA DE EMPRESAS / ENTIDADES (Para dejarlas igual)
    # Buscamos palabras clave exactas o sufijos comunes
    company_keywords = [
        "S.L.", " S.L", "SOCIEDAD LIMITADA",
        "S.C.", " S.C", "SOCIEDAD CIVIL",
        "S.A.", " S.A", "SOCIEDAD ANONIMA",
        "C.B.", " C.B", "COMUNIDAD DE BIENES",
        "S.A.T.", " SAT ", "HERMANOS", "HNOS", "HNOS.",
        "AGRICOLA", "AGROVITICOLA", "GANADERIA", "EXPLOTACIONES", "AGRO",
        "AYUNTAMIENTO", "COMUNIDAD", "COOPERATIVA", "BODEGA",
        "PARROQUIA", "OBISPADO", "SCP", "C.P.", "EXCMO"
    ]
    
    # Si contiene alguna de las palabras clave de empresa, devolvemos el original
    # Usamos una tokenización simple para evitar falsos positivos (ej: 'CASA' contiene 'SA')
    words_clean = regante_upper.replace(",", " ").replace(".", " ").split()
    company_tokens = {"SL", "SC", "SA", "CB", "SAT", "HNOS", "HERMANOS", "AYUNTAMIENTO"}
    
    # Chequeo rápido por token exacto
    if any(token in company_tokens for token in words_clean):
        return regante
        
    # Chequeo por subcadena (para casos como ",S.L." pegado)
    for kw in company_keywords:
        if kw in regante_upper:
            return regante

    # 2. PROCESAMIENTO DE PERSONAS FÍSICAS
    
    # Caso A: Formato "Apellido, Nombre"
    if "," in regante:
        parts = regante.split(",", 1)
        if len(parts) > 1:
            return parts[1].strip()
    
    # Caso B: Formato "Apellido1 Apellido2 Nombre(s)"
    words = regante.split()
    
    # Partículas que NO son apellidos por sí solas
    particles = {'DE', 'DEL', 'LA', 'LAS', 'LOS', 'SAN', 'SANTA', 'EL', 'DA', 'DO', 'Y', 'I'}
    
    idx = 0
    surnames_found = 0
    
    # Bucle para saltar los dos primeros apellidos
    while idx < len(words) and surnames_found < 2:
        # Si la palabra actual es una partícula, avanzamos sin contarla como apellido
        while idx < len(words) and words[idx].upper() in particles:
            idx += 1
        
        # Consumimos el apellido real
        if idx < len(words):
            idx += 1
            surnames_found += 1
            
    # Si hemos saltado 2 bloques de apellidos, lo que queda es el nombre
    if idx < len(words):
        return " ".join(words[idx:])
    
    # Caso C: Solo hay 2 palabras (Ej: "Juan Perez" o "Perez Juan")
    # Asumimos que la lista viene ordenada por apellidos, así que "Perez Juan".
    elif len(words) == 2:
        return words[1]
    
    # Caso D: No pudimos extraer nada seguro, devolvemos original
    return regante

# --- INTERFAZ DE USUARIO ---

uploaded_file = st.file_uploader("Arrastra tu archivo Excel (.xlsx) o CSV aquí", type=['xlsx', 'csv'])

if uploaded_file is not None:
    try:
        # Cargar datos
        if uploaded_file.name.endswith('.csv'):
            df = pd.read_csv(uploaded_file)
        else:
            df = pd.read_excel(uploaded_file)
        
        st.info(f"Archivo cargado: **{uploaded_file.name}** ({len(df)} filas)")

        # Selector de columnas inteligente
        columns = df.columns.tolist()
        # Intentar encontrar 'REGANTE' automáticamente
        default_idx = columns.index('REGANTE') if 'REGANTE' in columns else 0
        
        col_regante = st.selectbox(
            "Selecciona la columna que tiene los Nombres Completos:", 
            columns, 
            index=default_idx
        )

        if st.button("🚀 Extraer Nombres y Generar Tabla"):
            with st.spinner('Procesando datos...'):
                # Aplicar la lógica
                df['NOMBRE_LIMPIO'] = df[col_regante].apply(procesar_nombre)
                
                # Crear un DataFrame limpio para mostrar
                df_resultado = df[[col_regante, 'NOMBRE_LIMPIO']].copy()
                df_resultado.columns = ['REGANTE ORIGINAL', 'NOMBRE EXTRAÍDO']
                
                # Mostrar tabla
                st.success("¡Proceso terminado!")
                st.dataframe(df_resultado, use_container_width=True)
                
                # Preparar descarga en Excel
                buffer = io.BytesIO()
                with pd.ExcelWriter(buffer, engine='xlsxwriter') as writer:
                    # Guardamos todas las columnas originales + la nueva
                    df.to_excel(writer, index=False, sheet_name='Datos Procesados')
                    
                    # Ajustar ancho de columnas automáticamente (estético)
                    worksheet = writer.sheets['Datos Procesados']
                    for i, col in enumerate(df.columns):
                        max_len = max(df[col].astype(str).map(len).max(), len(col)) + 2
                        worksheet.set_column(i, i, max_len)
                        
                buffer.seek(0)
                
                st.download_button(
                    label="📥 Descargar Excel Resultado",
                    data=buffer,
                    file_name="Regantes_Nombres_Extraidos.xlsx",
                    mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                )

    except Exception as e:
        st.error(f"Error al leer el archivo: {e}")