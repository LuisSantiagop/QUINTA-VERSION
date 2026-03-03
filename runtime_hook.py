# runtime_hook.py
import os
import sys
import traceback

def setup_environment():
    """Configura el entorno para el ejecutable"""
    try:
        # Si estamos en un ejecutable, agregar el directorio temporal al path
        if getattr(sys, 'frozen', False):
            # Directorio donde está el ejecutable
            base_dir = sys._MEIPASS if hasattr(sys, '_MEIPASS') else os.path.dirname(sys.executable)
            
            # Agregar al path para importaciones
            if base_dir not in sys.path:
                sys.path.insert(0, base_dir)
                
    except Exception as e:
        print(f"Error en runtime hook: {e}")

# Ejecutar la configuración
setup_environment()