import os
import time
import sqlite3
import datetime
import pandas as pd
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler
import win32security
import threading
import logging

# Configuración de logging para debug
logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

# Ruta de la carpeta de OneDrive donde están los contratos
CARPETA_CONTRATOS = r"C:\Users\julis\OneDrive\Contratos"

# Nombre del Excel que se creará dentro de la misma carpeta
EXCEL_PATH = os.path.join(CARPETA_CONTRATOS, "reporte_contratos.xlsx")

# Base de datos SQLite para llevar control interno
DB_PATH = os.path.join(CARPETA_CONTRATOS, "contratos.db")

# Lock para evitar conflictos de acceso concurrente
db_lock = threading.Lock()

def crear_bd_if_not_exists():
    """Crea la base de datos si no existe"""
    if not os.path.exists(DB_PATH):
        logger.info("Creando nueva base de datos...")
    
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    cursor.execute("""
    CREATE TABLE IF NOT EXISTS documentos (
        id INTEGER PRIMARY KEY AUTOINCREMENT,
        tipo TEXT,
        contrato TEXT,
        archivo TEXT,
        ruta_completa TEXT UNIQUE,
        usuario TEXT,
        fecha TEXT,
        fecha_modificacion TEXT
    )
    """)
    conn.commit()
    conn.close()
    logger.info("Base de datos inicializada correctamente")

def obtener_nombre_contrato(ruta_completa):
    """Extrae el nombre del contrato basándose en la estructura de carpetas"""
    try:
        # Obtiene la ruta relativa desde la carpeta de contratos
        ruta_relativa = os.path.relpath(ruta_completa, CARPETA_CONTRATOS)
        # Toma la primera carpeta como nombre del contrato
        partes = ruta_relativa.split(os.sep)
        if len(partes) > 1:
            return partes[0]  # Primera carpeta es el contrato
        return "Raíz"
    except:
        return "Desconocido"

def escanear_archivos_existentes():
    """Escanea todos los archivos existentes en la carpeta y los registra en BD"""
    logger.info("Escaneando archivos existentes...")
    contador = 0
    
    for root, dirs, files in os.walk(CARPETA_CONTRATOS):
        # Registrar carpetas
        for dir_name in dirs:
            dir_path = os.path.join(root, dir_name)
            if not es_archivo_ignorado(dir_name):
                registrar_en_bd_seguro("Carpeta", dir_path, obtener_usuario_archivo(dir_path), es_escaneo_inicial=True)
                contador += 1
        
        # Registrar archivos
        for file_name in files:
            file_path = os.path.join(root, file_name)
            if not es_archivo_ignorado(file_name):
                registrar_en_bd_seguro("Archivo", file_path, obtener_usuario_archivo(file_path), es_escaneo_inicial=True)
                contador += 1
    
    logger.info(f"Escaneo completado: {contador} elementos procesados")
    return contador

def es_archivo_ignorado(nombre):
    """Verifica si un archivo debe ser ignorado"""
    ignorados = [
        ".~", "~$", ".tmp", ".temp", "Thumbs.db", "desktop.ini", 
        "reporte_contratos.xlsx", "contratos.db", ".DS_Store"
    ]
    
    # Ignorar archivos que empiecen o terminen con patrones específicos
    for patron in ignorados:
        if nombre.startswith(patron) or nombre.endswith(patron):
            return True
    
    return False

def wait_for_complete(path, timeout=30, interval=0.5):
    """Espera hasta que el archivo termine de copiarse"""
    if os.path.isdir(path):  # si es carpeta, no esperamos
        return True
    
    prev_size = -1
    stable_count = 0
    elapsed = 0
    
    while elapsed < timeout:
        try:
            if not os.path.exists(path):
                time.sleep(interval)
                elapsed += interval
                continue
                
            current_size = os.path.getsize(path)
            
            if current_size == prev_size:
                stable_count += 1
                if stable_count >= 3:  # 3 checks consecutivos con el mismo tamaño
                    return True
            else:
                stable_count = 0
                
            prev_size = current_size
            time.sleep(interval)
            elapsed += interval
            
        except (OSError, IOError):
            time.sleep(interval)
            elapsed += interval
            
    logger.warning(f"Timeout esperando archivo: {path}")
    return False

def obtener_usuario_archivo(ruta):
    """Obtiene el usuario dueño del archivo o carpeta en Windows"""
    try:
        sd = win32security.GetFileSecurity(ruta, win32security.OWNER_SECURITY_INFORMATION)
        owner_sid = sd.GetSecurityDescriptorOwner()
        name, domain, _ = win32security.LookupAccountSid(None, owner_sid)
        return f"{domain}\\{name}"
    except Exception as e:
        logger.warning(f"Error al obtener usuario de {ruta}: {e}")
        return "Desconocido"

def registrar_en_bd_seguro(tipo, ruta_completa, usuario, es_escaneo_inicial=False):
    """Registra un archivo/carpeta en la BD de forma thread-safe"""
    with db_lock:
        try:
            conn = sqlite3.connect(DB_PATH)
            cursor = conn.cursor()
            
            # Verificar si ya existe
            cursor.execute("SELECT id, fecha FROM documentos WHERE ruta_completa = ?", (ruta_completa,))
            resultado = cursor.fetchone()
            
            nombre_archivo = os.path.basename(ruta_completa)
            contrato = obtener_nombre_contrato(ruta_completa)
            fecha_actual = datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S")
            
            if resultado is None:
                # Insertar nuevo registro
                cursor.execute("""
                INSERT INTO documentos (tipo, contrato, archivo, ruta_completa, usuario, fecha, fecha_modificacion) 
                VALUES (?, ?, ?, ?, ?, ?, ?)
                """, (tipo, contrato, nombre_archivo, ruta_completa, usuario, fecha_actual, fecha_actual))
                
                if not es_escaneo_inicial:
                    logger.info(f"✅ Nuevo {tipo.lower()}: {nombre_archivo} (Contrato: {contrato})")
                    
            else:
                # Actualizar registro existente con nueva fecha de modificación
                cursor.execute("""
                UPDATE documentos SET fecha_modificacion = ?, usuario = ? WHERE ruta_completa = ?
                """, (fecha_actual, usuario, ruta_completa))
                
                if not es_escaneo_inicial:
                    logger.info(f"🔄 Actualizado {tipo.lower()}: {nombre_archivo}")
            
            conn.commit()
            conn.close()
            
        except sqlite3.Error as e:
            logger.error(f"Error de base de datos: {e}")
        except Exception as e:
            logger.error(f"Error al registrar {ruta_completa}: {e}")

def generar_reporte():
    """Genera el reporte Excel desde la base de datos"""
    try:
        with db_lock:
            conn = sqlite3.connect(DB_PATH)
            df = pd.read_sql_query("""
                SELECT 
                    tipo,
                    contrato,
                    archivo,
                    ruta_completa,
                    usuario,
                    fecha as fecha_creacion,
                    fecha_modificacion
                FROM documentos 
                ORDER BY contrato, tipo DESC, fecha_modificacion DESC
            """, conn)
            conn.close()
        
        # Crear Excel con formato mejorado
        with pd.ExcelWriter(EXCEL_PATH, engine='openpyxl') as writer:
            df.to_excel(writer, sheet_name='Contratos', index=False)
            
            # Ajustar ancho de columnas
            worksheet = writer.sheets['Contratos']
            for column in worksheet.columns:
                max_length = 0
                column = [cell for cell in column]
                for cell in column:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except:
                        pass
                adjusted_width = min(max_length + 2, 50)
                worksheet.column_dimensions[column[0].column_letter].width = adjusted_width
        
        logger.info(f"📊 Reporte actualizado: {len(df)} registros en {EXCEL_PATH}")
        
    except PermissionError:
        logger.warning("⚠️ No se pudo actualizar el Excel (archivo en uso)")
    except Exception as e:
        logger.error(f"⚠️ Error al generar reporte: {e}")

class MonitorCarpeta(FileSystemEventHandler):
    def __init__(self):
        self.processing = set()  # Para evitar procesar el mismo archivo múltiples veces
    
    def on_created(self, event):
        ruta = event.src_path
        nombre = os.path.basename(ruta)
        
        # Evitar procesamiento duplicado
        if ruta in self.processing:
            return
        
        # Ignorar archivos del sistema y temporales
        if es_archivo_ignorado(nombre):
            logger.debug(f"Archivo ignorado: {nombre}")
            return
        
        self.processing.add(ruta)
        
        try:
            if event.is_directory:
                tipo = "Carpeta"
                logger.info(f"[EVENTO] Nueva carpeta detectada: {ruta}")
                # Las carpetas están listas inmediatamente
                usuario = obtener_usuario_archivo(ruta)
                registrar_en_bd_seguro(tipo, ruta, usuario)
                generar_reporte()
            else:
                tipo = "Archivo"
                logger.info(f"[EVENTO] Nuevo archivo detectado: {ruta}")
                
                # Esperar que termine la copia del archivo
                if wait_for_complete(ruta, timeout=60):
                    usuario = obtener_usuario_archivo(ruta)
                    registrar_en_bd_seguro(tipo, ruta, usuario)
                    generar_reporte()
                else:
                    logger.warning(f"  - El archivo {nombre} no terminó de copiarse correctamente")
                    
        finally:
            # Remover de processing después de un tiempo
            threading.Timer(5.0, lambda: self.processing.discard(ruta)).start()
    
    def on_moved(self, event):
        """Manejar archivos movidos/renombrados"""
        if not es_archivo_ignorado(os.path.basename(event.dest_path)):
            logger.info(f"[EVENTO] Archivo movido: {event.src_path} -> {event.dest_path}")
            # Tratar como nuevo archivo
            self.on_created(type('MockEvent', (), {
                'src_path': event.dest_path, 
                'is_directory': event.is_directory
            })())

def iniciar_monitor(ruta_carpeta):
    """Inicia el sistema de monitoreo"""
    logger.info("=== INICIANDO SISTEMA DE MONITOREO DE CONTRATOS ===")
    
    # Crear BD si no existe
    crear_bd_if_not_exists()
    
    # Verificar si es la primera ejecución
    conn = sqlite3.connect(DB_PATH)
    cursor = conn.cursor()
    cursor.execute("SELECT COUNT(*) FROM documentos")
    total_registros = cursor.fetchone()[0]
    conn.close()
    
    if total_registros == 0:
        logger.info("Primera ejecución detectada - escaneando archivos existentes...")
        escanear_archivos_existentes()
        generar_reporte()
        logger.info("Escaneo inicial completado")
    else:
        logger.info(f"BD existente con {total_registros} registros")
        generar_reporte()  # Actualizar Excel con datos actuales
    
    # Iniciar monitoreo en tiempo real
    event_handler = MonitorCarpeta()
    observer = Observer()
    observer.schedule(event_handler, ruta_carpeta, recursive=True)
    observer.start()
    
    logger.info(f"🔍 Monitoreando carpeta: {ruta_carpeta}")
    logger.info("💡 Presiona Ctrl+C para detener el monitoreo")
    
    try:
        while True:
            time.sleep(1)
    except KeyboardInterrupt:
        logger.info("Deteniendo monitoreo...")
        observer.stop()
    
    observer.join()
    logger.info("Sistema de monitoreo detenido")

if __name__ == "__main__":
    if not os.path.exists(CARPETA_CONTRATOS):
        logger.error(f"❌ La carpeta {CARPETA_CONTRATOS} no existe")
        input("Presiona Enter para salir...")
    else:
        iniciar_monitor(CARPETA_CONTRATOS)