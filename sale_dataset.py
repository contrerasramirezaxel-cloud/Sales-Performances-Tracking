import pandas as pd

# --- 1. CONFIGURACIÓN INICIAL ---
# Define la ruta completa de tu archivo de entrada (Excel)
ruta_archivo_entrada = r'C:\Users\contr\OneDrive\Documentos\Sales_Dataset_2024.xlsx'
# Define la ruta para el archivo de salida (también Excel, como solicitaste)
ruta_archivo_salida = r'C:\Users\contr\OneDrive\Documentos\Sales_Dataset_2024_LIMPIO_PBI.xlsx'

# --- 2. CARGAR LOS DATOS ---
try:
    df = pd.read_excel(ruta_archivo_entrada)
    print(f"✅ Datos cargados exitosamente desde: {ruta_archivo_entrada}")
    print("\nPrimeras 5 filas del DataFrame original:")
    print(df.head())
    print("\nInformación del DataFrame original:")
    df.info()
except FileNotFoundError:
    print(f"❌ ERROR: El archivo no se encuentra en la ruta especificada: {ruta_archivo_entrada}")
    print("Por favor, verifica que la ruta y el nombre del archivo sean correctos.")
    exit()
except Exception as e:
    print(f"❌ ERROR al cargar el archivo: {e}")
    exit()

# --- 3. LIMPIEZA Y TRANSFORMACIÓN (MÁS ESPECÍFICA PARA PBI) ---

# 3.1. ESTANDARIZAR NOMBRES DE COLUMNAS A snake_case
# Esto es CRÍTICO para Power BI y DAX, evita errores y facilita el trabajo
df.columns = df.columns.str.lower().str.replace(' ', '_').str.replace('[^a-zA-Z0-9_]', '', regex=True)
print("\n✅ Nombres de columnas estandarizados a snake_case.")
print("Nuevos nombres de columnas:", df.columns.tolist())


# 3.2. TRATAMIENTO DE LA COLUMNA 'date'
df['date'] = pd.to_datetime(df['date'], errors='coerce')
df.dropna(subset=['date'], inplace=True) # Elimina filas con fecha no válida
print("\n✅ Columna 'date' convertida a tipo fecha y filas con fecha inválida eliminadas.")

# 3.3. LIMPIEZA DE COLUMNAS DE TEXTO (region, product, category, salesperson)
for col in ['region', 'product', 'category', 'salesperson']:
    if col in df.columns:
        df[col] = df[col].astype(str).str.strip().str.title()
    print(f"✅ Columna '{col}' estandarizada (texto).")

# 3.4. ASEGURAR TIPOS DE DATOS NUMÉRICOS Y RELLENAR NaN
for col in ['units_sold', 'unit_price', 'revenue', 'cost', 'profit']:
    if col in df.columns:
        df[col] = pd.to_numeric(df[col], errors='coerce').fillna(0)
    print(f"✅ Columna '{col}' convertida a numérico y NaN/errores rellenados con 0.")

# 3.5. FILTRADO BÁSICO DE VALORES ILÓGICOS
# Asegurar que las ventas y unidades no sean negativas (a menos que haya una razón específica de negocio)
df = df[df['revenue'] >= 0]
df = df[df['units_sold'] >= 0]
print("\n✅ Filas con 'revenue' o 'units_sold' negativos eliminadas/filtradas.")


# 3.6. CREACIÓN DE COLUMNAS DE CALENDARIO (para Power BI, aunque se generen aquí)
df['year'] = df['date'].dt.year
df['month_num'] = df['date'].dt.month
df['month_name'] = df['date'].dt.strftime('%B')
df['quarter_num'] = df['date'].dt.quarter
df['day_of_week'] = df['date'].dt.day_name()
print("\n✅ Columnas de calendario (year, month_num, month_name, quarter_num, day_of_week) creadas.")

# 3.7. REORDENAR COLUMNAS PARA MEJOR VISIBILIDAD EN POWER BI
columnas_ordenadas = [
    'date', 'year', 'month_num', 'month_name', 'quarter_num', 'day_of_week',
    'region', 'category', 'product', 'salesperson',
    'units_sold', 'unit_price', 'revenue', 'cost', 'profit'
]
columnas_ordenadas_existentes = [col for col in columnas_ordenadas if col in df.columns]
df = df[columnas_ordenadas_existentes]
print("\n✅ Columnas reordenadas para mejor visualización en Power BI.")


# --- 4. VERIFICACIÓN FINAL ---
print("\nPrimeras 5 filas del DataFrame LIMPIO y PREPARADO PARA PBI:")
print(df.head())
print("\nInformación del DataFrame LIMPIO y PREPARADO PARA PBI:")
df.info()

# --- 5. GUARDAR EL DATAFRAME LIMPIO Y OPTIMIZADO EN FORMATO EXCEL ---
# Guardar como Excel. index=False para no guardar el índice de Pandas.
# Necesitarás tener 'openpyxl' instalado para escribir en Excel.
try:
    df.to_excel(ruta_archivo_salida, index=False)
    print(f"\n🎉 ¡Proceso completado! Datos LIMPIOS y OPTIMIZADOS para Power BI guardados en: {ruta_archivo_salida}")
    print("Este archivo Excel ya está listo para que lo revises y luego lo importes en Power BI.")
except Exception as e:
    print(f"❌ ERROR al guardar el archivo limpio en Excel: {e}")
    print("Asegúrate de tener 'openpyxl' instalado: pip install openpyxl")
