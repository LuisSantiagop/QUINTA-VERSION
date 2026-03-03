import PyInstaller.__main__
import os
import shutil

def build_exe():
    print("🔨 Construyendo ejecutable...")
    
    # Verificar que el archivo Excel existe
    excel_files = ['Etiqueta AUDI interna.xls', 'Etiqueta AUDI interna.xlsx']
    excel_found = False
    
    for excel_file in excel_files:
        if os.path.exists(excel_file):
            print(f"✅ Archivo de datos encontrado: {excel_file}")
            excel_found = True
            break
    
    if not excel_found:
        print("⚠️  Advertencia: No se encontró el archivo Excel")
        print("   El ejecutable se creará, pero necesitarás el archivo Excel en la misma carpeta")
    
    # Opciones de PyInstaller
    args = [
        'main.py',              # Tu archivo principal
        '--name=ScannerAUDI',   # Nombre del ejecutable
        '--onefile',            # Un solo archivo .exe
        '--windowed',           # Sin consola (usar --console si quieres ver la consola)
        '--icon=icon.ico',      # Opcional: icono personalizado
        '--add-data=Etiqueta AUDI interna.xls;.',  # Incluir archivo Excel
        '--hidden-import=pandas',
        '--hidden-import=openpyxl',
        '--hidden-import=fuzzywuzzy',
        '--hidden-import=pyautogui',
        '--hidden-import=pywin32',
        '--hidden-import=PIL',
        '--clean',              # Limpiar cache
        '--noconfirm',          # No preguntar para sobrescribir
    ]
    
    # Ejecutar PyInstaller
    PyInstaller.__main__.run(args)
    
    print("✅ Ejecutable creado exitosamente!")
    print("📁 Los archivos necesarios estarán en la carpeta 'dist'")

if __name__ == "__main__":
    build_exe()