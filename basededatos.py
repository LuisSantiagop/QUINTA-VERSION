import pandas as pd
from sqlalchemy import create_engine

# Ruta del archivo Excel y base de datos
archivo_excel = 'Etiqueta AUDI interna.xls'
archivo_db = 'Etiqueta AUDI interna.db'

# Leer el archivo Excel (.xls) – lee la primera hoja por defecto
df = pd.read_excel(archivo_excel)

# Crear la conexión a la base de datos SQLite
engine = create_engine(f'sqlite:///{archivo_db}')

# Crear tabla (nombre sin espacios para evitar errores)
tabla_nombre = 'Etiqueta_AUDI_interna'

# Guardar DataFrame en la base de datos
df.to_sql(tabla_nombre, con=engine, if_exists='replace', index=False)

print(f'Datos importados a la base de datos "{archivo_db}" en la tabla "{tabla_nombre}".')
