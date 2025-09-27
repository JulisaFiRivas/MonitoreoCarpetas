import sqlite3

def crear_bd(path_db="contratos.db"):
    conn = sqlite3.connect(path_db)
    cursor = conn.cursor()
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS documentos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        tipo TEXT,                    -- "Archivo" o "Carpeta"
        contrato TEXT,               -- Nombre del contrato extraído de la ruta
        archivo TEXT,                -- Nombre del archivo/carpeta
        ruta_completa TEXT UNIQUE,   -- Ruta completa (UNIQUE evita duplicados)
        usuario TEXT,                -- Usuario que creó/modificó
        fecha TEXT,                  -- Fecha de primera detección
        fecha_modificacion TEXT      -- Última modificación
    )
    """)
    conn.commit()
    conn.close()

if __name__ == "__main__":
    crear_bd()
    print("Base de datos creada: contratos.db")
