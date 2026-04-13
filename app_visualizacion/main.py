import os
import sys
import psycopg2
import logging
import tkinter as tk
from tkinter import messagebox

# ── Resolver ruta base (funciona tanto en .py como en .exe) ───────────
if getattr(sys, 'frozen', False):
    # Ejecutando como .exe generado por PyInstaller
    BASE_DIR = sys._MEIPASS
    # Agregar BASE_DIR al path para que importe back.py y front.py
    if BASE_DIR not in sys.path:
        sys.path.insert(0, BASE_DIR)
else:
    # Ejecutando como script .py normal
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

# Configurar logging
logging.basicConfig(
    level=logging.INFO,
    format='%(asctime)s - %(levelname)s - %(message)s'
)
logger = logging.getLogger(__name__)
APP_VERSION = '1.1'
APP_NOMBRE = 'Sistema de Inventario de Equipos — Visualización'

def crear_conexion(user, password, host, dbname, port):
    """Crea una conexión directa a PostgreSQL"""
    try:
        os.environ.setdefault('PGCLIENTENCODING', 'UTF8')

        conn = psycopg2.connect(
            user=user,
            password=password,
            host=host,
            port=port,
            database=dbname,
            options="-c client_encoding=UTF8",
            sslmode='require',
            keepalives=1,
            keepalives_idle=30,
            keepalives_interval=10,
            keepalives_count=5,
            connect_timeout=15
        )

        conn.set_client_encoding('UTF8')
        logger.info("✓ Conexión establecida exitosamente")
        return conn

    except Exception as e:
        logger.error(f"Error al conectar: {e}")
        raise

def main():
    """Función principal de la aplicación"""

    # Configuración de conexión a Aiven Cloud
    DB_USER = os.getenv('DB_USER', 'avnadmin')
    DB_PASSWORD = os.getenv('DB_PASSWORD')
    DB_HOST = os.getenv('DB_HOST', 'elcubo2026-elcubo-2026.b.aivencloud.com')
    DB_NAME = os.getenv('DB_NAME', 'defaultdb')
    DB_PORT = int(os.getenv('DB_PORT', '17577'))

    if not DB_PASSWORD:
        logger.error("Falta la variable de entorno DB_PASSWORD")
        raise RuntimeError("Debes definir DB_PASSWORD para iniciar la aplicación")

    try:
        logger.info(f"Iniciando {APP_NOMBRE} v{APP_VERSION}...")
        logger.info(f"Conectando a {DB_HOST}:{DB_PORT}/{DB_NAME}...")

        # Importar módulos de la aplicación
        from back import InventarioDB
        from front import InventarioGUI

        # Crear configuración de BD
        db_config = {
            'user': DB_USER,
            'password': DB_PASSWORD,
            'host': DB_HOST,
            'dbname': DB_NAME,
            'port': DB_PORT
        }

        # Inicializar backend con configuración
        logger.info("Inicializando base de datos...")
        db = InventarioDB(db_config)
        logger.info("✓ Base de datos inicializada")

        # Crear interfaz gráfica
        logger.info("Iniciando interfaz gráfica...")
        root = tk.Tk()

        # Cargar ícono de la aplicación (respetando proporciones originales)
        try:
            icon_path = os.path.join(BASE_DIR, 'cubo.ico')
            if os.path.exists(icon_path):
                # iconbitmap → ícono en la barra de tareas de Windows
                root.iconbitmap(default=icon_path)

                # iconphoto → ícono en la barra de título sin estirar
                # Usamos PIL para cargar el .ico a su tamaño original
                try:
                    from PIL import Image, ImageTk
                    img = Image.open(icon_path)
                    # Seleccionar el frame de mayor resolución disponible en el .ico
                    best = img
                    try:
                        sizes = []
                        i = 0
                        while True:
                            img.seek(i)
                            sizes.append((img.size, i))
                            i += 1
                    except EOFError:
                        pass
                    if sizes:
                        # Elegir el tamaño más grande disponible
                        best_idx = max(sizes, key=lambda x: x[0][0] * x[0][1])[1]
                        img.seek(best_idx)
                        best = img.copy()
                    best = best.convert("RGBA")
                    photo = ImageTk.PhotoImage(best)
                    root.iconphoto(True, photo)
                    # Mantener referencia para que no sea recolectada por el GC
                    root._icon_photo = photo
                except Exception:
                    pass  # Si PIL falla, iconbitmap ya está aplicado

                logger.info("✓ Ícono cargado")
        except Exception as icon_err:
            logger.warning(f"No se pudo cargar el ícono: {icon_err}")

        app = InventarioGUI(root, db)

        logger.info("✓ Aplicación lista")
        logger.info("="*60)
        logger.info(f"{APP_NOMBRE} v{APP_VERSION} - Iniciado")
        logger.info("="*60)

        # Ejecutar aplicación
        root.mainloop()

        logger.info("Aplicación terminada.")

    except ImportError as e:
        logger.error(f"Error al importar módulos: {e}")
        messagebox.showerror(
            "Error de Importación",
            f"No se pudieron cargar los módulos necesarios:\n{e}"
        )
    except Exception as e:
        logger.error(f"Error crítico en la aplicación: {e}")
        messagebox.showerror(
            "Error Crítico",
            f"Ocurrió un error inesperado:\n{e}\n\nRevise el log para más detalles."
        )
        raise

if __name__ == "__main__":
    main()
